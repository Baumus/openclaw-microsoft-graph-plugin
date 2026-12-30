import {retainedRows,type RetentionView} from "./connection-retention.js";
import {confirmedFolder,folderSnapshot} from "./connection-children.js";
import { randomUUID } from "node:crypto";
import { logicalFiles } from "./connection-paths.js";
import { connectionCoverage, type SourceEvidence } from "./connection-coverage.js";
import { scopedCandidates } from "./connection-view.js";
import { stageFeed, type FeedItem, type FeedPage } from "./connection-feed.js";

export class FeedFailure extends Error {
  readonly retryAt:number;
  constructor(readonly status:number, header:string|null) {
    super("feed_unavailable");
    const value=header?.trim() ?? "";
    const now=Date.now();
    const deadline=/^[0-9]+$/.test(value) ? now+Number(value)*1000 : Date.parse(value);
    this.retryAt=Math.max(now+30000,Number.isNaN(deadline)?0:deadline);
  }
}

type Target = {drive:string; item:string};
type Snapshot = {revision:string; checkpoint?:string; successMs:number; rows:Map<string, FeedItem>};
const key = (t:Target) => JSON.stringify([t.drive,t.item]);

// One partition per immutable connection generation. No agent-facing API.
export function connectionQueue(roots:(Target & {localOnly?:boolean})[], current:()=>boolean,
  load:(target:Target,cursor:string|undefined,signal:AbortSignal)=>Promise<FeedPage>,
  store?:ReturnType<typeof import("./connection-store.js").generationStore>,
  children?:(url:string,signal:AbortSignal)=>Promise<unknown>, retention?:readonly RetentionView[], authority?:string) {
  const probes=new Set<string>();
  const scans=new Map<string,ReturnType<typeof folderSnapshot>>();
  if(roots.length>1024) throw Error("target_limit");
  const snapshots = new Map<string, Snapshot>();
  const pending = new Map<string,ReturnType<typeof stageFeed>>();
  const due = new Map<string,number>();
  let targets = new Map<string,Target>();
  let revision = 0;
  // Only in-flight positive hints may survive a checkpoint-only refresh.
  // Cursors and negative evidence remain bound to every publication.
  let candidateRevision = 0;
  const instance=randomUUID();
  const failed = new Set<string>();
  const confirmed = new Set<string>();
  const dormant = new Map<string,Snapshot>();
  const saved = store?.read();
  let version = saved?.revision ?? 0;
  let invalid = false;
  const localOnly = new Set(roots.filter(r=>r.localOnly).map(key));
  const rootIds = [...new Set(roots.map(key))].sort();
  if (saved?.data) {
    const state = JSON.parse(saved.data.toString("utf8"));
    // Discard incompatible bases before restoring even dormant targets.
    if (retention && (!authority || state.authority!==authority)) {
      persist();
    } else {
      if (state.format !== 1 || JSON.stringify(state.roots)!==JSON.stringify(rootIds) ||
          !Array.isArray(state.feeds) || state.feeds.length>1024) throw Error("invalid_generation");
      // Never bootstrap remote discovery from disk alone.
      for (const [id,checkpoint,rows] of state.feeds) {
        if (typeof id!=="string" || typeof checkpoint!=="string" || !checkpoint ||
            !Array.isArray(rows) || snapshots.has(id) || dormant.has(id)) throw Error("invalid_generation");
        if (localOnly.has(id)) continue; // Never import Delta rows into a local-only folder.
        (rootIds.includes(id)?snapshots:dormant).set(id,{revision:String(version),successMs:0,checkpoint,rows:new Map(rows)});
      }
      revision=version;
    }
  }
  function persist() {
    if (!store) return;
    invalid=true;
    const feeds=[...snapshots.keys()].flatMap(id=>{
      const s=snapshots.get(id);
      return s?.checkpoint ? [[id,s.checkpoint,[...s.rows]]] : [];
    });
    const data=Buffer.from(JSON.stringify({format:1,roots:rootIds,authority,feeds}));
    if (!store.publish(version,data)) throw Error("stale_generation");
    version++;
    invalid=false;
  }
  function reconcile() {
    const reachable = new Map(roots.map(t=>[key(t),t]));
    for (const [id,anchor] of reachable) {
      const snapshot = snapshots.get(id);
      if (!snapshot || !confirmed.has(id)) continue;
      // Traverse local folders only; remote edges start separate feeds.
      const children = new Map<string, FeedItem[]>();
      for (const row of snapshot.rows.values()) {
        const siblings = children.get(row.parent) ?? [];
        siblings.push(row);
        children.set(row.parent,siblings);
      }
      const folders = new Set([anchor.item]);
      for (const folder of folders) {
        for (const row of children.get(folder) ?? []) {
          if (!row.folder) continue;
          if (row.target) reachable.set(key(row.target),row.target);
          else folders.add(row.id);
        }
      }
    }
    for (const id of targets.keys()) if (!reachable.has(id)) {
      failed.delete(id);
      confirmed.delete(id);
      snapshots.delete(id);
      pending.delete(id);
      scans.delete(id);
      probes.delete(id);
      due.delete(id);
    }
    // A stored checkpoint never schedules a target. Only a currently
    // confirmed path may reclaim it, and its own children stay fenced.
    for (const id of reachable.keys()) {
      const previous=dormant.get(id);
      if (previous) {
        snapshots.set(id,previous);
        dormant.delete(id);
      }
    }
    targets = reachable;
    for (const id of targets.keys()) if (!due.has(id)) due.set(id,0);
  }
  reconcile();
  let busy = false;
  let throttledUntil=store?.retryAt() ?? 0;
  const run = async (signal:AbortSignal) => {
    if (busy) throw Error("busy_partition");
    busy = true;
    try {
      if (invalid) throw Error("stale_generation");
      if (!current() || signal.aborted) throw Error("obsolete_partition");
      if (Date.now()<throttledUntil) return throttledUntil;
      const id = [...due.keys()].find(k=>due.get(k)! <= Date.now());
      if (id !== undefined) {
        const target = targets.get(id)!;
        const prior = snapshots.get(id);
        const publish=(changes:readonly import("./connection-feed.js").Change[],checkpoint:string|undefined,successMs:number)=>{
            if (!targets.has(id) || snapshots.get(id)!==prior || !current()) return false;
            const rows = new Map<string,FeedItem>(checkpoint && prior?.checkpoint ? prior.rows : undefined);
            for (const row of changes) {
              if ("deleted" in row && row.id===target.item) throw new FeedFailure(404,null);
              if ("deleted" in row) rows.delete(row.id);
              else rows.set(row.id,row);
            }
            const unique=new Set(targets.keys());
            let total=rows.size;
            for(const [k,s] of snapshots) if(k!==id) total+=s.rows.size;
            if(total>250000) throw Error("partition_limit");
            for(const row of rows.values()) if(row.target && unique.add(key(row.target)).size>1024) throw Error("target_limit");
            const before=rows.size;
            if(retention) {
              const accepted=retainedRows(retention,t=>key(t)===id?rows.values():snapshots.get(key(t))?.rows.values());
              for(const [item,row] of rows) if(!accepted.has(row)) rows.delete(item);
            }
            const mixed=rows.size!==before;
            if(changes.length || mixed || !checkpoint || !prior?.checkpoint ||
               !confirmed.has(id) || failed.has(id)) candidateRevision++;
            snapshots.set(id,{revision:String(++revision),rows,checkpoint:mixed?undefined:checkpoint,successMs:mixed?0:successMs});
            failed.delete(id);
            confirmed.add(id);
            reconcile();
            persist();
            return true;
        };
        const scan=scans.get(id);
        const probing=probes.has(id);
        const pass = pending.get(id) ?? stageFeed({
          current, load:(cursor,s)=>load(target,cursor,s),
          partial:changes=>publish(changes,undefined,0),
          commit:(_,changes,checkpoint,successMs)=>publish(changes,checkpoint,successMs)
        }, prior ?? {revision:"0"});
        due.delete(id);
        try {
          if((probes.delete(id) || (localOnly.has(id) && !scan)) && children) {
            if(await confirmedFolder(target,children,signal,current)) {
              scans.set(id,folderSnapshot(target,current,children));
              due.set(id,0);
            } else due.set(id,Date.now()+30000);
          } else if(scan) {
            const rows=await scan(signal);
            if(rows) {
              if(!publish(localOnly.has(id) ? rows.filter(row=>!row.target) : rows,undefined,0)) throw Error("obsolete_snapshot");
              scans.delete(id);
            }
            due.set(id,rows ? Date.now()+120000 : 0);
          } else if (await pass(signal,1)==="pending") {
            pending.set(id,pass);
            due.set(id,0);
          } else {
            pending.delete(id);
            due.set(id,Date.now()+120000);
          }
        } catch (e) {
          scans.delete(id);
          failed.add(id);
          if(!localOnly.has(id) && !scan && children && e instanceof FeedFailure && e.status===501 && current()) {
            pending.delete(id);
            confirmed.delete(id);
            snapshots.delete(id);
            revision++;
            candidateRevision++;
            reconcile();
            persist();
            scans.set(id,folderSnapshot(target,current,children));
            due.set(id,0);
            return Date.now();
          }
          pending.delete(id);
          if (e instanceof FeedFailure && [401,403,404,410].includes(e.status)) {
            candidateRevision++;
            dormant.clear();
            confirmed.delete(id);
            snapshots.delete(id);
            revision++;
            reconcile();
            persist();
          }
          if(!probing && !scan && children && e instanceof FeedFailure &&
             (e.status===403 || e.status===404) && !rootIds.includes(id) && targets.has(id) && current()) {
            probes.add(id);
            due.set(id,0);
            return Date.now();
          }
          if (e instanceof FeedFailure && e.status===429) {
            throttledUntil=e.retryAt;
            store?.defer(throttledUntil);
          }
          due.set(id,e instanceof FeedFailure ? e.retryAt : Date.now()+30000);
          throw e;
        }
      }
      let next = Date.now()+120000;
      for (const time of due.values()) next = Math.min(next,time);
      return next;
    } finally { busy = false; }
  };
  // Private to the host: callers cannot choose a physical feed as a new root.
  return Object.assign(run,{
    needsReload:()=>invalid,
    // Host-only: a miss over the entire reachable tree implies a miss in
    // any narrower authorized projection. Never disclose a hit or its path.
    proveMiss(root:Target, authorized:()=>boolean, allowed:(path:string,row:FeedItem)=>boolean, match:(path:string)=>boolean, onStale?:()=>void, scope?:{directory:string;directOnly:boolean}) {
      const start=revision;
      const ready=()=>!invalid && !busy && revision===start && current() && authorized() &&
        rootIds.includes(key(root)) && confirmed.has(key(root));
      if(!ready()) return undefined;
      const directory=scope?.directory ?? "";
      const prefix=directory ? directory+"/" : "";
      let reached=0;
      const evidence:SourceEvidence[]=[];
      const tree=logicalFiles(root,t=>{
        const id=key(t);
        const snapshot=snapshots.get(id);
        if(!snapshot?.checkpoint || !confirmed.has(id) || failed.has(id) || pending.has(id)) return undefined;
        evidence.push({kind:"delta",terminal:!!snapshot.checkpoint,successMs:snapshot.successMs,
          generation:snapshot.revision,checkpointGeneration:snapshot.revision});
        return snapshot.rows.values();
      },(path,row)=>{
        const parent=path.slice(0,Math.max(0,path.lastIndexOf("/")));
        // Ancestor instructions apply even when ordinary sibling files do not.
        const ancestor=row.folder ? prefix.startsWith(path+"/") :
          (parent==="" || prefix.startsWith(parent+"/")) && path.slice(path.lastIndexOf("/")+1).toLowerCase()==="agents.md";
        const within=path.startsWith(prefix) && (!scope?.directOnly || (!row.folder && parent===directory));
        return (ancestor || within) && allowed(path,row)===true;
      },100000,path=>{if(path===directory) reached++;});
      if(reached!==1) return undefined;
      if(!tree.complete || tree.files.some(file=>match(file.path)) || !ready()) return undefined;
      const proof=connectionCoverage(evidence,true,Date.now(),{deterministic:true,exhausted:true,anyHit:false});
      if(proof.status==="stale") onStale?.();
      return proof.status==="synced" && proof.noMatch ? proof.oldest : undefined;
    },
    pageGeneration:()=>instance+":"+revision,
    candidates(root:Target, gate:Omit<Parameters<typeof scopedCandidates>[1],"source">,
      match:(path:string)=>boolean, limit:number) {
      const start=candidateRevision;
      const active=()=>!invalid && candidateRevision===start && current() && gate.current() &&
        rootIds.includes(key(root)) && confirmed.has(key(root));
      return scopedCandidates(root,{
        ...gate,current:active,
        source:t=>active() && confirmed.has(key(t)) ? snapshots.get(key(t))?.rows.values() : undefined
      },match,limit);
    }
  });
}
