import { ambiguousAlias, type FeedProgress, type ProjectionGap, type ProjectionReason } from "./connection-view.js";
import { feedUrl } from "./connection-page.js";
import { routeRanker } from "./onedrive-filename-index.js";
import { graphRequest, safeId, safeDriveItem } from "./graph.js";
import { resolveOneDriveShortcutPath } from "./onedrive-shortcuts.js";
import type { AllowedRoot } from "./policy.js";
import type { connectionQueue } from "./connection-queue.js";
import type { FeedItem } from "./connection-feed.js";

export type ConnectionPhase="projection"|"prepare"|"verify"|"empty";
// Bounded fallback for exact and ranked filename requests without additional filters.
// Treat the queue only as a source of hints; verify every equivalent route
// before disclosing even one logical path.
export async function exactConnectionHits(queue:ReturnType<typeof connectionQueue>,root:AllowedRoot,
  token:string,signal:AbortSignal,exact:string,current:()=>boolean,
  prepare:(directories:string[])=>Promise<boolean>, directory="", directOnly=false, ranked=false, phase?:(value:ConnectionPhase,reason?:ProjectionReason,gap?:ProjectionGap,progress?:FeedProgress)=>void) {
  const score=ranked ? routeRanker(exact) : undefined;
  const prefix=directory ? directory+"/" : "";
  const matches=(path:string)=>path.startsWith(prefix) &&
    (!directOnly || !path.slice(prefix.length).includes("/")) &&
    (score ? Number.isFinite(score(path)) : fold(path.slice(path.lastIndexOf("/")+1))===exact);
  const pins:NonNullable<AllowedRoot["shortcut_bindings"]>=[];
  const rows=new Map<string,FeedItem>();
  const routes = new Map<string, Set<string>>();
  const identity = (file: {driveId: string; itemId: string}) =>
    JSON.stringify([file.driveId, file.itemId]);
  const verified=new Map<string,ReturnType<typeof safeDriveItem>>();
  const directories=new Set<string>([""]);
  const strict={...root,shortcut_bindings:pins};
  const guarded:typeof fetch=(url,init)=>{
    if(!current()) throw Error("access_denied");
    return fetch(url,init);
  };
  const fold=(s:string)=>s.normalize("NFC").toLocaleLowerCase("en-US");

  let projecting=true;
  phase?.("projection");
  const result=await queue.candidates({drive:root.drive_id,item:root.item_id},{
    onFailure:(reason,gap,progress)=>{
      if(projecting) phase?.("projection",reason,gap,progress);
      else if(gap) phase?.("prepare",undefined,gap);
    },
    current,uniquePhysical:true,requireComplete:true,preflight:async()=>current(),
    allowed:(path,row)=>{
      if(rows.has(path)) throw ambiguousAlias;
      rows.set(path,row);
      if(row.target) {
        const parent=path.slice(0,Math.max(0,path.lastIndexOf("/")));
        const enclosing=pins.filter(p=>parent===p.path || parent.startsWith(p.path+"/"))
          .sort((a,b)=>b.path.length-a.path.length)[0];
        pins.push({path,alias_drive_id:enclosing?.drive_id??root.drive_id,alias_item_id:row.id,
          drive_id:row.target.drive,item_id:row.target.item});
      }
      return true;
    },
    prepareRoutes:async paths=>{
      projecting=false;
      phase?.("prepare");
        for(const path of paths){
          const parts=path.split("/");
          for(let i=1;i<parts.length;i++) directories.add(parts.slice(0,i).join("/"));
          if(directories.size>101) return false;
        }
      return await prepare([...directories]) && current();
    },
    revalidate:async file=>{
      phase?.("verify");
      const row=rows.get(file.path);
      if(!row?.version) return false;
      const {metadata,ref}=await resolveOneDriveShortcutPath(strict,file.path,token,signal,guarded,
        undefined,undefined,undefined,false,true,undefined,undefined,false,
        {drive:file.driveId,id:file.itemId,parent:row.parent,version:row.version});
      if(!current() || ref.drive!==file.driveId || ref.id!==file.itemId || !metadata.file ||
        metadata.folder || metadata.eTag!==row.version || metadata.parentReference?.id!==row.parent ||
        metadata.name!==row.name) return false;
      const key = identity(file);
      const paths = routes.get(key) ?? new Set<string>();
      if(matches(file.path)) paths.add(file.path);
      routes.set(key, paths);
      verified.set(file.path,safeDriveItem(root,metadata));
      return true;
    }
  },matches,100,async (target,path,active)=>{
    // Only direct links under the prepared drive root; replay each source
    // before contacting its pinned destination. Never trust a cached edge alone.
    if(root.path!=="/" || root.shortcut_bindings || !root.include_descendants || !active()) return false;
    const source=await graphRequest(token,
      "/drives/"+safeId(root.drive_id)+"/items/"+safeId(root.item_id)+":/"+encodeURIComponent(path)+":?$select=id,name,parentReference,remoteItem",
      {signal},guarded);
    if(!active() || source?.id!==rows.get(path)?.id || source.name!==path ||
      source.parentReference?.driveId!==root.drive_id || source.parentReference?.id!==root.item_id ||
      source.remoteItem?.id!==target.item || source.remoteItem.parentReference?.driveId!==target.drive ||
      !source.remoteItem.folder || source.remoteItem.file) return false;
    const url=feedUrl(target).split("/delta?")[0]+"?$select=id";
    const response=await guarded(url,{headers:{Authorization:"Bearer "+token},signal,redirect:"error"});
    await response.body?.cancel();
    return response.status===404 && active();
  });
  if(result.status==="partial" && !result.files.length) phase?.("empty");
  if(!result.files.length || !current()) return [];
  // Only identities accepted after complete alias replay may contribute a route.
  const compare=(a:string,b:string)=>score ? score(a)-score(b) || (a<b ? -1 : a>b ? 1 : 0) : 0;
  const files=result.files.map(file=>score
    ? {...file,path:[...routes.get(identity(file))!].sort(compare)[0]!}
    : file);
  if(score) files.sort((a,b)=>compare(a.path,b.path));
  return files.map(f => ({
    ...verified.get(f.path)!,
    parent: null,
    relative_path: f.path,
    alias_paths: [...routes.get(identity(f))!].sort(),
  }));
}
