import {logicalFiles} from "./connection-paths.js";
import type {FeedItem} from "./connection-feed.js";

type Target={drive:string;item:string};
type FileRef={driveId:string;itemId:string;path:string};
type View={
  current:()=>boolean;
  requireComplete?:boolean;
  uniquePhysical?:boolean;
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
    let routes=0;
    for(const file of projected.files){
      if(!match(file.path)) continue;
      const identity=JSON.stringify([file.driveId,file.itemId]);
      if(view.uniquePhysical){
        if(!seen.has(identity) && files.length===limit) return denied;
        if(++routes>200) return denied;
      } else if(files.length===limit) return view.current()?{status:"partial" as const,files}:denied;
      if(!view.current()||await view.revalidate(Object.freeze(file))!==true||!view.current()) return denied;
      if(view.uniquePhysical && seen.has(identity)) continue;
      seen.add(identity);
      files.push(file);
    }
    // Traversal alone cannot establish synchronized coverage or a definitive miss.
    return view.current()?{status:"partial" as const,files}:denied;
  } catch {return denied;}
}
