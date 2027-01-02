import {logicalFiles} from "./connection-paths.js";
import {partitionRows,type FeedItem,type PagingSample} from "./connection-feed.js";

type Target={drive:string;item:string};
type FileRef={driveId:string;itemId:string;path:string};
export type FeedProgress="queued"|"loading"|"paging"|"backoff"|"unscheduled"|"restored"|PagingSample;
export type ProjectionGap=`${"root"|"link"}_${"unconfirmed"|"missing"|"probe"|"scan"|"failed"|"other"}`;
export type ProjectionReason="incomplete_projection"|"ambiguous_alias"|"budget_exhausted"|"stale_revision"|"unknown";
export const ambiguousAlias=Symbol("ambiguous_alias");
const routeLimit=Symbol("route_limit");

// A partial traversal may supply hints only for callers not requiring completeness.
// Alias replay has always rejected exhaustion even for those callers.
export function projectionFailure(walk:{complete:boolean;exhausted?:boolean},strict:boolean,replay=false):ProjectionReason|undefined {
  if(walk.exhausted && (replay || (strict && !walk.complete))) return "budget_exhausted";
  if(strict && !walk.complete) return "incomplete_projection";
  return undefined;
}

type View={
  onFailure?:(reason:ProjectionReason,gap?:ProjectionGap,progress?:FeedProgress)=>void;
  current:()=>boolean;
  requireComplete?:boolean;
  uniquePhysical?:boolean;
  // Only for hits with independent end-to-end live proof of each matching path.
  independentRoutes?:boolean;
  preflightRoute?:(path:string)=>Promise<boolean>;
  // Only when preflight and preparation depend solely on the parent chain.
  directoryScopedPreflight?:boolean;
  prepareRoutes?:(paths:string[])=>Promise<boolean>;
  preflight:(root:Target)=>Promise<boolean>;
  source:(target:Target)=>Iterable<FeedItem>|undefined;
  allowed:(path:string,row:FeedItem)=>boolean;
  revalidate:(file:Readonly<FileRef>)=>Promise<boolean>;
};

// Internal only. current binds caller, policy, session and snapshot revision.
// Revalidation must verify the complete live route including instructions.
export async function scopedCandidates(root:Target,view:View,match:(path:string)=>boolean,limit:number) {
  const deny=(reason:ProjectionReason="unknown")=>{
    try { view.onFailure?.(reason); } catch { /* diagnostic only */ }
    return {status:"unavailable",files:[]} as const;
  };
  try {
    if(!Number.isSafeInteger(limit)||limit<1||limit>100||!view.current()) return deny();
    if(await view.preflight(root)!==true || !view.current()) return deny();
    const independent=view.independentRoutes && view.uniquePhysical && !view.requireComplete;
    const preflightRoute=independent ? view.preflightRoute : undefined;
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
    const parent=(path:string)=>path.slice(0,Math.max(0,path.lastIndexOf("/")));
    const samples=new Map<string,string>();
    let overflow=false;
    const retain=(file:FileRef,checkIdentity:boolean)=>{
      identities.add(key(file));
      if((checkIdentity && identities.size>limit) || output.size>=200) throw routeLimit;
      if(independent) routes.push(file);
      output.add(routeKey(file));
    };
    const projected=walk(file=>{
      if(!match(file.path)) return;
      if(view.uniquePhysical){
        // Keep only one representative per directory beyond the route cap.
        // Preparation still checks the full ancestor union before any I/O.
        if(preflightRoute && view.directoryScopedPreflight){
          samples.set(parent(file.path),file.path);
          if(samples.size>101) throw routeLimit;
          if(routes.length>=200){overflow=true;return;}
        }
        retain(file,!preflightRoute);
      } else if(routes.length<limit){
        routes.push(file);
        output.add(routeKey(file));
      }
    });
    if(!view.current()) return deny();
    if(independent && projected.exhausted) return deny("budget_exhausted");
    if(independent && !projected.complete && !routes.length) return deny("incomplete_projection");
    const failure=projectionFailure(projected,!!view.requireComplete);
    if(failure) return deny(failure);
    if(view.uniquePhysical && !independent && identities.size){
      const aliases=walk(file=>{
        if(!identities.has(key(file))) return;
        if(routes.length>=200) throw routeLimit;
        routes.push(file);
      },true);
      if(replayed!==checked || !view.current()) return deny();
      const aliasFailure=projectionFailure(aliases,!!view.requireComplete,true);
      if(aliasFailure) return deny(aliasFailure);
    }
    const paths=overflow ? [...samples.values()] : routes.map(f=>f.path);
    if(paths.length && view.prepareRoutes && (!await view.prepareRoutes(paths) || !view.current())) return deny();
    if(preflightRoute && overflow){
      const ready=new Set<string>();
      for(const [directory,path] of samples){
        const permitted=await preflightRoute(path);
        if(!view.current()) return deny();
        if(permitted===true) ready.add(directory);
      }
      if(!ready.size) return deny();
      identities.clear();
      routes.length=0;
      output.clear();
      const replay=walk(file=>{
        if(ready.has(parent(file.path)) && match(file.path)) retain(file,true);
      },true);
      if(replay.exhausted) return deny("budget_exhausted");
      if(replayed!==checked || !routes.length || !view.current()) return deny();
    } else if(preflightRoute && identities.size>limit){
      identities.clear();
      let ready=0;
      for(const file of routes){
        const permitted=await preflightRoute(file.path);
        if(!view.current()) return deny();
        if(permitted!==true) continue;
        identities.add(key(file));
        if(identities.size>limit) return deny("budget_exhausted");
        routes[ready++]=file;
      }
      if(!ready) return deny();
      routes.length=ready;
    }
    // Strict readers veto the identity. Independent hits discard only the
    // failed path; session and revision drift still invalidate the whole view.
    const rejected=new Set<string>();
    for(const file of routes){
      const identity=JSON.stringify([file.driveId,file.itemId]);
      if(view.uniquePhysical){
        if(!seen.has(identity) && files.length===limit) return deny();

      } else if(files.length===limit) return view.current()?{status:"partial" as const,files}:deny();
      if(!view.current()) return deny();
      if(rejected.has(identity)) continue;
      const verified=await view.revalidate(Object.freeze(file));
      if(!view.current()) return deny();
      if(verified!==true){
        if(!view.uniquePhysical || verified!==false) return deny();
        if(!independent) rejected.add(identity);
        continue;
      }
      if(!output.has(routeKey(file)) || (view.uniquePhysical && seen.has(identity))) continue;
      seen.add(identity);
      files.push(file);
    }
    // Traversal alone cannot establish synchronized coverage or a definitive miss.
    const accepted=files.filter(file=>!rejected.has(key(file)));
    if((rejected.size || (independent && routes.length)) && !accepted.length) return deny();
    return view.current()?{status:"partial" as const,files:accepted}:deny();
  } catch(error) {
    return deny(error===ambiguousAlias?"ambiguous_alias":error===routeLimit?"budget_exhausted":"unknown");
  }
}
