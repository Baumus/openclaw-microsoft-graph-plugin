import {logicalFiles} from "./connection-paths.js";
import {partitionRows,type FeedItem} from "./connection-feed.js";

type Target={drive:string;item:string};
type FileRef={driveId:string;itemId:string;path:string};
type View={
  current:()=>boolean;
  requireComplete?:boolean;
  uniquePhysical?:boolean;
  prepareRoutes?:(paths:string[])=>Promise<boolean>;
  preflight:(root:Target)=>Promise<boolean>;
  source:(target:Target)=>Iterable<FeedItem>|undefined;
  allowed:(path:string,row:FeedItem)=>boolean;
  revalidate:(file:Readonly<FileRef>)=>Promise<boolean>;
};

// Internal only. current binds caller, policy, session and snapshot revision.
// Revalidation must verify the live route including all aliases and instructions.
export async function scopedCandidates(root:Target,view:View,match:(path:string)=>boolean,limit:number) {
  const denied={status:"unavailable",files:[]} as const;
  try {
    if(!Number.isSafeInteger(limit)||limit<1||limit>100||!view.current()) return denied;
    if(await view.preflight(root)!==true || !view.current()) return denied;
    const files:FileRef[]=[];
    const seen=new Set<string>();
    const key=(file:FileRef)=>JSON.stringify([file.driveId,file.itemId]);
    const routeKey=(file:FileRef)=>JSON.stringify([file.driveId,file.itemId,file.path]);
    const identities=new Set<string>(),output=new Set<string>();
    const routes:FileRef[]=[];
    // Reuse one physical index for both traversals. Never accumulate all
    // logical paths merely to find the aliases of a few matching items.
    const indexes=new Map<string,Map<string,FeedItem[]>>();
    const decisions=new Uint8Array(Math.ceil(partitionRows/8));
    let checked=0,replayed=0;
    const walk=(visit:(file:FileRef)=>void,replay=false)=>logicalFiles(root,t=>{
      if(replay) return undefined;
      return view.source(t);
    },(path,row)=>{
      // Identical traversal of the same indexes, with no second invocation
      // of the stateful route/ambiguity guard.
      const i=replay?replayed++:checked++;
      const mask=1<<(i%8),slot=i>>3;
      if(replay){
        if(i>=checked) throw Error("route_drift");
        return !!(decisions[slot]!&mask);
      }
      if(view.allowed(path,row)!==true) return false;
      decisions[slot]=decisions[slot]!|mask;
      return true;
    },undefined,undefined,visit,indexes);
    const projected=walk(file=>{
      if(!match(file.path)) return;
      if(view.uniquePhysical){
        identities.add(key(file));
        if(identities.size>limit || output.size>=200) throw Error("route_limit");
      } else {
        if(routes.length>=limit) return;
        routes.push(file);
      }
      output.add(routeKey(file));
    });
    if(!view.current() || (view.requireComplete && !projected.complete)) return denied;
    if(view.uniquePhysical && identities.size){
      const aliases=walk(file=>{
        if(!identities.has(key(file))) return;
        if(routes.length>=200) throw Error("route_limit");
        routes.push(file);
      },true);
      if(replayed!==checked || !view.current() || aliases.exhausted || (view.requireComplete && !aliases.complete)) return denied;
    }
    if(routes.length && view.prepareRoutes && (!await view.prepareRoutes(routes.map(f=>f.path)) || !view.current())) return denied;
    // A metadata mismatch invalidates every alias of this identity, including
    // earlier matches. A lost session/revision or exception still fails the request.
    const rejected=new Set<string>();
    for(const file of routes){
      const identity=JSON.stringify([file.driveId,file.itemId]);
      if(view.uniquePhysical){
        if(!seen.has(identity) && files.length===limit) return denied;

      } else if(files.length===limit) return view.current()?{status:"partial" as const,files}:denied;
      if(!view.current()) return denied;
      if(rejected.has(identity)) continue;
      const verified=await view.revalidate(Object.freeze(file));
      if(!view.current()) return denied;
      if(verified!==true){
        if(!view.uniquePhysical || verified!==false) return denied;
        rejected.add(identity);
        continue;
      }
      if(!output.has(routeKey(file)) || (view.uniquePhysical && seen.has(identity))) continue;
      seen.add(identity);
      files.push(file);
    }
    // Traversal alone cannot establish synchronized coverage or a definitive miss.
    const accepted=files.filter(file=>!rejected.has(key(file)));
    if(rejected.size && !accepted.length) return denied;
    return view.current()?{status:"partial" as const,files:accepted}:denied;
  } catch {return denied;}
}
