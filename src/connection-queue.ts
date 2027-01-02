
import {retainedRows,type RetentionView} from "./connection-retention.js";
import {RootVersionConflict,PartialRootLinks,confirmedFolder,folderSnapshot,rootLinkCheck} from "./connection-children.js";
import { randomUUID } from "node:crypto";
import { logicalFiles } from "./connection-paths.js";
import { connectionCoverage, type SourceEvidence } from "./connection-coverage.js";
import { scopedCandidates, type FeedProgress, type ProjectionGap } from "./connection-view.js";
import { FeedFailure, partitionRows, stageFeed, type FeedItem, type FeedPage } from "./connection-feed.js";

export { FeedFailure } from "./connection-feed.js";

type Target = {drive:string; item:string};
type Snapshot = {savedAt?:number;revision:string; checkpoint?:string; successMs:number; rows:Map<string, FeedItem>};
const key = (t:Target) => JSON.stringify([t.drive,t.item]);

type RootReset = "root_version_reset" | "root_checkpoint_reset";

// One partition per immutable connection generation. No agent-facing API.
export function connectionQueue(roots:(Target & {localOnly?:boolean;discoverLinks?:boolean;reconcileLinks?:boolean})[], current:()=>boolean,
  load:(target:Target,cursor:string|undefined,signal:AbortSignal)=>Promise<FeedPage>,
  store?:ReturnType<typeof import("./connection-store.js").generationStore>,
  children?:(url:string,signal:AbortSignal)=>Promise<unknown>, retention?:readonly RetentionView[], authority?:string,
  narrowing?:{authority:string;roots:string[];version:number},
  onReset?:(reason:RootReset, discardedLinked:boolean)=>void) {
  const probes=new Set<string>();
  const missingFolders=new Set<string>();
  const scans=new Map<string,ReturnType<typeof folderSnapshot>>();
  if(roots.length>1024) throw Error("target_limit");
  const snapshots = new Map<string, Snapshot>();
  const bootstrap = new WeakMap<Snapshot,number>();
  const pending = new Map<string,{pass:ReturnType<typeof stageFeed>; paused?:AbortSignal}>();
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
  const staged=new Map<string,{bytes:number;rows:number}>();
  const sizes=new WeakMap<Snapshot,number>();
  function checkBudget(replace?:string,next?:Snapshot){
    let bytes=0,count=0;
    function charge(s:Snapshot){
      let size=sizes.get(s);
      if(size===undefined){
        size=Buffer.byteLength(s.checkpoint??"");
        for(const row of s.rows.values()) size+=Buffer.byteLength(JSON.stringify(row))+1;
        sizes.set(s,size);
      }
      bytes+=size;
      count+=s.rows.size;
    }
    for(const [k,s] of snapshots) if(k!==replace) charge(s);
    for(const s of dormant.values()) charge(s);
    for(const [k,p] of staged) if(k!==replace){bytes+=p.bytes;count+=p.rows;}
    if(next) charge(next);
    if(bytes>96*1024*1024 || count>partitionRows) throw Error("partition_limit");
  }
  const saved = store?.read(true);
  let version = saved?.revision ?? 0;
  let invalid = false;
  const localOnly = new Set(roots.filter(r=>r.localOnly).map(key));
  const rootIds = [...new Set(roots.map(key))].sort();
  if(narrowing && (!retention || !authority || narrowing.version!==version ||
      !rootIds.every(id=>narrowing.roots.includes(id)))) throw Error("stale_generation");
  if (saved?.data) {
    const state = JSON.parse(saved.data.toString("utf8"));
    // A pre-block reader sees no checkpoints and must start from scratch.
    // Keep roots and authority in the same authenticated envelope.
    if (state.format===1 && Object.hasOwn(state,"blockFeeds")) {
      if (!Array.isArray(state.feeds) || state.feeds.length || !Number.isSafeInteger(state.blocks) ||
          state.blocks<0 || state.blocks>4096) throw Error("invalid_generation");
      state.format=2;
      state.feeds=state.blockFeeds;
    }
    // Discard incompatible bases before restoring even dormant targets.
    if(narrowing && state.authority!==narrowing.authority) throw Error("stale_generation");
    if (!narrowing && retention && (!authority || state.authority!==authority)) {
      persist();
    } else {
      if (![1,2].includes(state.format) || JSON.stringify(state.roots)!==JSON.stringify(narrowing?.roots ?? rootIds) ||
          !Array.isArray(state.feeds) || state.feeds.length>1024) throw Error("invalid_generation");
      if(state.format===2){
        const pages=state.blocks ? store!.blocks(version,state.blocks) : undefined;
        for(const feed of state.feeds){
          const count=feed[2];
          if(!Number.isSafeInteger(count)||count<0||count>partitionRows) throw Error("invalid_generation");
          const rows=new Map<string,FeedItem>();
          while(rows.size<count){
            const page=pages?.next();
            if(!page || page.done) throw Error("missing_block");
            const items:FeedItem[]=JSON.parse(page.value.toString("utf8"));
            if(!items.length) throw Error("invalid_generation");
            for(const item of items){
              if(rows.has(item.id)) throw Error("invalid_generation");
              rows.set(item.id,item);
            }
          }
          if(rows.size!==count) throw Error("invalid_generation");
          feed[2]=rows;
        }
        if(pages && !pages.next().done) throw Error("invalid_generation");
      }
      // Never bootstrap remote discovery from disk alone.
      for (const [id,checkpoint,rows,savedAt=saved.written] of state.feeds) {
        if (typeof id!=="string" || typeof checkpoint!=="string" || !checkpoint ||
            !(state.format===2 ? rows instanceof Map : Array.isArray(rows)) || snapshots.has(id) || dormant.has(id)) throw Error("invalid_generation");
        if (localOnly.has(id)) continue; // Never import Delta rows into a local-only folder.
        if(!Number.isSafeInteger(savedAt)||savedAt<=Date.now()-86400000||savedAt>Date.now()) continue;
        (rootIds.includes(id)?snapshots:dormant).set(id,{savedAt,revision:String(version),successMs:0,checkpoint,rows:new Map(rows)});
      }
      checkBudget();
      revision=version;
      if(narrowing) {
        // Reproject only authenticated terminal bases, never live or staged rows.
        // A filtered base cannot safely resume Delta. persist prunes links
        // orphaned by dropping an entire mixed feed; nothing is confirmed.
        const accepted=retainedRows(retention!,t=>(snapshots.get(key(t)) ?? dormant.get(key(t)))?.rows.values());
        for(const feeds of [snapshots,dormant]) for(const [id,s] of feeds) {
          for(const row of s.rows.values()) if(!accepted.has(row)) {
            feeds.delete(id);
            break;
          }
        }
      }
    }
  }
  // Fence even a first publication racing an empty partition.
  if(narrowing) persist();
  function persist() {
    if (!store) return;
    invalid=true;
    // Retain nested bases only through remaining links. This does not add
    // targets to the scheduler or grant visibility to unconfirmed feeds.
    const retained=new Map(snapshots);
    for(const s of retained.values()){
      if(!s.checkpoint) continue;
      for(const row of s.rows.values()){
        if(!row.target) continue;
        const id=key(row.target),child=dormant.get(id);
        if(child && child.savedAt!>Date.now()-86400000) retained.set(id,child);
      }
    }
    for(const id of dormant.keys()) if(!retained.has(id)) dormant.delete(id);
    const feeds=[...retained].filter(([,s])=>s.checkpoint);
    const stamp=(s:Snapshot)=>s.savedAt===undefined?[]:[s.savedAt];
    // Preserve the compact legacy representation for small generations.
    let smallBytes=0;
    for(const [,s] of feeds){
      smallBytes+=Buffer.byteLength(s.checkpoint!);
      for(const row of s.rows.values()){
        smallBytes+=Buffer.byteLength(JSON.stringify(row))+Buffer.byteLength(JSON.stringify(row.id))+4;
        if(smallBytes>524288) break;
      }
      if(smallBytes>524288) break;
    }
    if(smallBytes<=524288){
      const compact=Buffer.from(JSON.stringify({format:1,roots:rootIds,authority,
        feeds:feeds.map(([id,s])=>[id,s.checkpoint,[...s.rows],...stamp(s)])}));
      if(!store.publish(version,compact)) throw Error("stale_generation");
      version++;
      invalid=false;
      return;
    }
    function* chunks(){
      for(const [,s] of feeds){
        let parts:string[]=[],size=2;
        for(const row of s.rows.values()){
          const part=JSON.stringify(row);
          const length=Buffer.byteLength(part)+1;
          if(length>524286) throw Error("block_limit");
          if(size+length>524288){
            yield Buffer.from("["+parts.join(",")+"]");
            parts=[];size=2;
          }
          parts.push(part);size+=length;
        }
        if(parts.length) yield Buffer.from("["+parts.join(",")+"]");
      }
    }
    let blocks=0;
    for(const _ of chunks()) blocks++;
    const data=Buffer.from(JSON.stringify({format:1,roots:rootIds,authority,blocks,feeds:[],
      blockFeeds:feeds.map(([id,s])=>[id,s.checkpoint,s.rows.size,...stamp(s)])}));
    if (!store.publish(version,data,chunks())) throw Error("stale_generation");
    version++;
    invalid=false;
  }
  function reconcile() {
    let discardedLinked=false;
    const reachable = new Map(roots.map(t=>[key(t),t]));
    for (const [id,anchor] of reachable) {
      const snapshot = snapshots.get(id);
      if (!snapshot || !confirmed.has(id)) continue;
      // Traverse local folders only; remote edges start separate feeds.
      const children = new Map<string, FeedItem[]>();
      for (const row of snapshot.rows.values()) {
        if(!row.folder) continue;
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
      staged.delete(id);
      // Roots always remain reachable. Only linked Delta passes can be removed here.
      if(pending.delete(id)) discardedLinked=true;
      scans.delete(id);
      probes.delete(id);
      missingFolders.delete(id);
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
    return discardedLinked;
  }
  reconcile();
  // Diagnostic only: a running probe is no longer eligible for edge proof.
  let probingId:string|undefined;
  let busy = false;
  let refreshingDrive:string|undefined;
  const idleWaiters = new Set<()=>void>();
  let throttledUntil=store?.retryAt() ?? 0;
  const run = async (signal:AbortSignal) => {
    if (busy) throw Error("busy_partition");
    busy = true;
    try {
      if (invalid) throw Error("stale_generation");
      if (!current() || signal.aborted) {
        for(const [id,entry] of pending) if(entry.paused) {
          pending.delete(id);
          staged.delete(id);
        }
        throw Error("obsolete_partition");
      }
      if (Date.now()<throttledUntil) return throttledUntil;
      const id = [...due.keys()].find(k=>due.get(k)! <= Date.now());
      if (id !== undefined) {
        const target = targets.get(id)!;
        refreshingDrive=target.drive;
        if(missingFolders.delete(id)) candidateRevision++;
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
            if(total>partitionRows) throw Error("partition_limit");
            for(const row of rows.values()) if(row.target && unique.add(key(row.target)).size>1024) throw Error("target_limit");
            checkBudget(id,{rows,checkpoint,revision:"",successMs});
            const before=rows.size;
            if(retention) {
              const accepted=retainedRows(retention,t=>key(t)===id?rows.values():snapshots.get(key(t))?.rows.values());
              for(const [item,row] of rows) if(!accepted.has(row)) rows.delete(item);
            }
            const mixed=rows.size!==before;
            // An identical delta replay advances the cursor, not the candidate view.
            const changed=changes.some(row=>"deleted" in row ||
              JSON.stringify(prior?.rows.get(row.id))!==JSON.stringify(row));
            if(changed || mixed || !checkpoint || !prior?.checkpoint ||
               !confirmed.has(id) || failed.has(id)) candidateRevision++;
            snapshots.set(id,{revision:String(++revision),rows,checkpoint:mixed?undefined:checkpoint,successMs:mixed?0:successMs});
            failed.delete(id);
            confirmed.add(id);
            reconcile();
            persist();
            return true;
        };
        const reserve=(bytes:number,rows:number)=>{staged.set(id,{bytes,rows});checkBudget();};
        const scan=scans.get(id);
        const probing=probes.has(id);
        let provisional=false;
        let deltaBudget:{bytes:number;rows:number}|undefined;
        const checkLinks=(rows:Map<string,FeedItem>,deleted?:Set<string>)=>children && rootLinkCheck(target,rows,async(url,signal)=>{
              try {return await children(url,signal);}
              catch(error){
                if(error instanceof FeedFailure && [401,404,429].includes(error.status)) throw error;
                throw Error("unresolved_root_links");
              }
            },deleted,(bytes,count)=>reserve(bytes+(deltaBudget?.bytes??0),count+(deltaBudget?.rows??0)));
        const started=prior && bootstrap.get(prior);
        let deferredCheck:ReturnType<typeof rootLinkCheck>;
        const resume:ReturnType<typeof stageFeed>=async s=>{
          if(!prior?.checkpoint || started===undefined) throw Error("obsolete_snapshot");
          if(!deferredCheck){
            bootstrap.delete(prior);
            deferredCheck=checkLinks(prior.rows,new Set());
            if(!deferredCheck) throw Error("unresolved_root_links");
            return "pending";
          }
          const extra=await deferredCheck(s);
          if(s.aborted || !current()) throw Error("obsolete_feed");
          if(extra===undefined) return "pending";
          if(!publish(extra,prior.checkpoint,started)) throw Error("obsolete_feed");
          return "published";
        };
        const continuation=pending.get(id);
        if(continuation?.paused?.aborted) {
          pending.delete(id);
          staged.delete(id);
        }
        const pass = pending.get(id)?.pass ?? (started!==undefined ? resume : stageFeed({
          reserve,
          priorRow:item=>prior?.rows.get(item),
          current, load:(cursor,s)=>load(target,cursor,s),
          supplement:changes=>{
            if(!children || localOnly.has(id) || !roots.some(r=>r.reconcileLinks && key(r)===id)) return;
            const discover=roots.some(r=>r.reconcileLinks && r.discoverLinks && key(r)===id);
            if(!discover && confirmed.has(id) && prior?.checkpoint && !changes.some(row=>!("deleted" in row) &&
              row.parent===target.item && row.folder && !row.target)) return;
            const rows=new Map(prior?.checkpoint ? prior.rows : undefined);
            for(const row of changes){
              if("deleted" in row){
                if(row.id===target.item) return;
                rows.delete(row.id);
              } else rows.set(row.id,row);
            }
            // Preserve the initial five-second reader batch. A file-only
            // bootstrap can seed hits, but cannot prove absence until checked.
            if(discover && !prior && rows.size && changes.every(row=>!("deleted" in row) && !row.folder)){
              provisional=true;
              return;
            }
            deltaBudget=staged.get(id);
            return checkLinks(rows,discover ? new Set(changes.filter(row=>"deleted" in row).map(row=>row.id)) : undefined);
          },
          partial:changes=>publish(changes,undefined,0),
          commit:(_,changes,checkpoint,successMs)=>{
            if(!publish(changes,checkpoint,provisional?0:successMs)) return false;
            const snapshot=snapshots.get(id);
            if(provisional && snapshot?.checkpoint) bootstrap.set(snapshot,successMs);
            return true;
          }
        }, prior ?? {revision:"0"}));
        due.delete(id);
        let suspended=false;
        try {
          if((probes.delete(id) || (localOnly.has(id) && !scan)) && children) {
            probingId=id;
            if(await confirmedFolder(target,children,signal,current)) {
              scans.set(id,folderSnapshot(target,current,children,reserve));
              due.set(id,0);
            } else due.set(id,Date.now()+30000);
          } else if(scan) {
            const rows=await scan(signal);
            if(rows) {
              if(!publish(localOnly.has(id) ? rows.filter(row=>!row.target) : rows,undefined,0)) throw Error("obsolete_snapshot");
              staged.delete(id);
              scans.delete(id);
            }
            due.set(id,rows ? Date.now()+120000 : 0);
          } else {
            const result=await pass(signal,1);
            if(typeof result==="object") {
              // Keep both the in-memory pass and its existing reservation.
              // The ordinary failure path still fences misses and backs off.
              suspended=pending.get(id)?.pass===pass && staged.has(id) && !invalid &&
                targets.has(id) && snapshots.get(id)===prior && !signal.aborted && current();
              if(suspended) pending.set(id,{pass,paused:signal});
              throw result.throttled;
            }
            if(result==="pending") {
              pending.set(id,{pass});
              due.set(id,0);
            } else {
              staged.delete(id);
              pending.delete(id);
              const published=snapshots.get(id);
              // One worker tick to start the reader, then its five-second window.
              due.set(id,Date.now()+(published && bootstrap.has(published)?6000:120000));
            }
          }
        } catch (e) {
          if(!suspended) staged.delete(id);
          scans.delete(id);
          if(e instanceof PartialRootLinks && current() && !signal.aborted)
            publish(e.changes,undefined,0);
          if(probing && e instanceof FeedFailure && e.status===404 && current() && !signal.aborted) missingFolders.add(id);
          failed.add(id);
          if(!localOnly.has(id) && !scan && children && e instanceof FeedFailure && e.status===501 && current()) {
            pending.delete(id);
            confirmed.delete(id);
            snapshots.delete(id);
            revision++;
            candidateRevision++;
            reconcile();
            persist();
            scans.set(id,folderSnapshot(target,current,children,reserve));
            due.set(id,0);
            return Date.now();
          }
          if(!suspended) pending.delete(id);
          if ((e instanceof RootVersionConflict && current() && !signal.aborted) ||
              (e instanceof FeedFailure && [401,403,404,410].includes(e.status))) {
            candidateRevision++;
            // A 410 expires only this feed. persist() prunes dormant bases
            // no longer linked from remaining checkpoints; access loss still
            // quarantines all dormant data before the next publication.
            if (e instanceof FeedFailure && e.status!==410) dormant.clear();
            confirmed.delete(id);
            const removed=snapshots.delete(id);
            revision++;
            const discardedLinked=reconcile();
            persist();
            if(removed && rootIds.includes(id) && onReset) {
              try {
                if(e instanceof RootVersionConflict) onReset("root_version_reset",discardedLinked);
                else if(e instanceof FeedFailure && e.status===410 && prior?.checkpoint)
                  onReset("root_checkpoint_reset",discardedLinked);
              } catch { /* Preserve the original failure and retry schedule. */ }
            }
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
          // Back off only this linked folder. A denied probe stays failed,
          // never missing: it cannot nominate an edge for exclusion.
          if(probing && e instanceof FeedFailure && !e.providerDelay &&
             (e.status===403 || (e.status===404 && missingFolders.has(id))) &&
             !rootIds.includes(id) && targets.has(id) && current() && !signal.aborted) {
            due.set(id,Math.max(e.retryAt,Date.now()+60000));
            return Date.now();
          }
          due.set(id,e instanceof FeedFailure ? e.retryAt : Date.now()+30000);
          throw e;
        }
      }
      let next = Date.now()+120000;
      for (const time of due.values()) next = Math.min(next,time);
      return next;
    } finally {
      probingId=undefined;
      refreshingDrive=undefined;
      busy = false;
      for (const wake of idleWaiters) wake();
    }
  };
  // Private to the host: callers cannot choose a physical feed as a new root.
  return Object.assign(run,{
    narrowingBase() {
      if(invalid || !authority || !retention) throw Error("stale_generation");
      return {authority,roots:[...rootIds],version};
    },
    needsReload:()=>invalid,
    // A wakeup is not evidence. Callers must rebind and prove the miss anew.
    waitForIdle(signal:AbortSignal) {
      if (!busy || signal.aborted || idleWaiters.size>=16) return;
      return new Promise<void>(resolve=>{
        const wake=()=>{
          idleWaiters.delete(wake);
          clearTimeout(timer);
          signal.removeEventListener("abort",wake);
          resolve();
        };
        const timer=setTimeout(wake,250);
        idleWaiters.add(wake);
        signal.addEventListener("abort",wake,{once:true});
      });
    },
    // Host-only: a miss over the entire reachable tree implies a miss in
    // any narrower authorized projection. Never disclose a hit or its path.
    proveMiss(root:Target, authorized:()=>boolean, allowed:(path:string,row:FeedItem)=>boolean, match:(path:string,drive:string,row:Readonly<FeedItem>)=>boolean, onLimited?:(proof:Exclude<ReturnType<typeof connectionCoverage>,{status:"synced"|"unavailable"}>)=>void, scope?:{directory:string;directOnly:boolean;onRootPending?:()=>void}) {
      const start=revision;
      const ready=()=>!invalid && revision===start && current() && authorized() &&
        rootIds.includes(key(root)) && confirmed.has(key(root));
      if(!ready() || (busy && !scope && !onLimited)) return undefined;
      const directory=scope?.directory ?? "";
      const prefix=directory ? directory+"/" : "";
      let reached=0,matched=false;
      // A scoped walk includes linked drives. A refresh on any of them
      // fences the proof, even when it targets another alias of that drive.
      let refreshing=busy && (!scope || refreshingDrive===undefined);
      const evidence:SourceEvidence[]=[];
      const tree=logicalFiles(root,t=>{
        if(t.drive===refreshingDrive) refreshing=true;
        const id=key(t);
        const snapshot=snapshots.get(id);
        if(!snapshot?.checkpoint || !confirmed.has(id) || failed.has(id)) return undefined;
        if(pending.has(id)) {
          if(id===key(root)) scope?.onRootPending?.();
          return undefined;
        }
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
      },undefined,path=>{if(path===directory) reached++;},(file,row)=>{matched ||= match(file.path,file.driveId,row);});
      if(reached!==1) return undefined;
      if(matched || !ready()) return undefined;
      const proof=connectionCoverage(evidence,tree.complete && !refreshing,Date.now(),{deterministic:true,exhausted:true,anyHit:false});
      if(proof.status==="stale" || proof.status==="partial") onLimited?.(proof);
      return proof.status==="synced" && proof.noMatch ? proof.oldest : undefined;
    },
    pageGeneration:()=>instance+":"+revision,
    candidates(root:Target, gate:Omit<Parameters<typeof scopedCandidates>[1],"source">,
      match:(path:string)=>boolean, limit:number,
      checkMissing?:(target:Target,path:string,active:()=>boolean)=>Promise<boolean>) {
      const start=candidateRevision;
      const rootId=key(root);
      const classify=(id:string):ProjectionGap=>{
        const state=scans.has(id)?"scan":probes.has(id) || probingId===id?"probe":
          missingFolders.has(id)?"missing":failed.has(id)?"failed":
          !confirmed.has(id)?"unconfirmed":"other";
        return `${id===rootId?"root":"link"}_${state}`;
      };
      // Sample only the first unresolved link. During load the active key
      // is absent from due; pending survives between continuation pages.
      const progressOf=(id:string):FeedProgress=>{
        if(!targets.has(id)) return "unscheduled";
        const now=Date.now();
        if(throttledUntil>now || (due.get(id)??0)>now) return "backoff";
        const continuation=pending.get(id);
        if(continuation) return continuation.pass.paging?.(now) ?? "paging";
        if(!due.has(id)) return "loading";
        return snapshots.has(id) ? "restored" : "queued";
      };
      let progress:FeedProgress|undefined;
      let gap:ProjectionGap|undefined;
      // A scheduled or failed folder probe only nominates an absent feed.
      // Every excluded edge still needs fresh source and destination proof.
      const needsProof=(target:Target)=>{
        const id=key(target);
        return !snapshots.has(id) && (probes.has(id) || missingFolders.has(id));
      };
      const excluded=new Map<string,Target>();
      const active=()=>!invalid && candidateRevision===start && current() && gate.current() &&
        rootIds.includes(key(root)) && confirmed.has(key(root)) &&
        [...excluded.values()].every(needsProof);
      return scopedCandidates(root,{
        ...gate,current:active,
        onFailure:reason=>{
          if(candidateRevision!==start) return gate.onFailure?.("stale_revision");
          if(reason==="unknown" && rootIds.includes(rootId) && !confirmed.has(rootId)) gap=classify(rootId);
          if(reason==="incomplete_projection" && gap==="link_unconfirmed" && progress)
            return gate.onFailure?.(reason,gap,progress);
          if(gap && (reason==="unknown" || reason==="incomplete_projection")) return gate.onFailure?.(reason,gap);
          gate.onFailure?.(reason);
        },
        allowed:(path,row)=>{
          if(!gate.allowed(path,row)) return false;
          if(checkMissing && row.target && needsProof(row.target)) {
            if(path.includes("/") || excluded.size>=8) {
              gap??=classify(key(row.target));
              throw Error("unverified_link");
            }
            excluded.set(path,row.target);
            return false;
          }
          return true;
        },
        prepareRoutes:async paths=>{
          if(gate.prepareRoutes && !await gate.prepareRoutes(paths)) return false;
          for(const [path,target] of excluded) {
            // Keep the first unresolved source on refusal or exception only.
            gap=classify(key(target));
            if(!active() || !await checkMissing?.(target,path,active)) return false;
            gap=undefined;
          }
          return active();
        },
        source:t=>{
          if(!active()) return undefined;
          const id=key(t);
          const rows=confirmed.has(id) ? snapshots.get(id)?.rows.values() : undefined;
          if(!rows && !gap) {
            gap=classify(id);
            if(gap==="link_unconfirmed") progress=progressOf(id);
          }
          return rows;
        }
      },match,limit);
    }
  });
}
