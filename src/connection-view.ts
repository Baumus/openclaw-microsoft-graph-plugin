import {logicalFiles} from "./connection-paths.js";
import type {FeedItem} from "./connection-feed.js";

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
    const projected=logicalFiles(root,t=>view.source(t),(path,row)=>view.allowed(path,row)===true);
    if(!view.current() || (view.requireComplete && !projected.complete)) return denied;
    const files:FileRef[]=[];
    const seen=new Set<string>();
    // Restrict output, not authorization: every alias of a selected item
    // must pass the same checks, including aliases outside the requested path.
    const selected=projected.files.filter(file=>match(file.path));
    const key=(file:FileRef)=>JSON.stringify([file.driveId,file.itemId]);
    const identities=new Set(selected.map(key));
    const routes=view.uniquePhysical ? projected.files.filter(f=>identities.has(key(f))) : selected;
    if(view.uniquePhysical && (routes.length>200 || identities.size>limit)) return denied;
    if(routes.length && view.prepareRoutes && (!await view.prepareRoutes(routes.map(f=>f.path)) || !view.current())) return denied;
    const output=new Set(selected);
    for(const file of routes){
      const identity=JSON.stringify([file.driveId,file.itemId]);
      if(view.uniquePhysical){
        if(!seen.has(identity) && files.length===limit) return denied;

      } else if(files.length===limit) return view.current()?{status:"partial" as const,files}:denied;
      if(!view.current()||await view.revalidate(Object.freeze(file))!==true||!view.current()) return denied;
      if(!output.has(file) || (view.uniquePhysical && seen.has(identity))) continue;
      seen.add(identity);
      files.push(file);
    }
    // Traversal alone cannot establish synchronized coverage or a definitive miss.
    return view.current()?{status:"partial" as const,files}:denied;
  } catch {return denied;}
}
