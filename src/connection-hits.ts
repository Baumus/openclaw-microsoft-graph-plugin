import { routeRanker } from "./onedrive-filename-index.js";
import { safeDriveItem } from "./graph.js";
import { resolveOneDriveShortcutPath } from "./onedrive-shortcuts.js";
import type { AllowedRoot } from "./policy.js";
import type { connectionQueue } from "./connection-queue.js";
import type { FeedItem } from "./connection-feed.js";

// Bounded fallback for exact and ranked filename requests without additional filters.
// Treat the queue only as a source of hints; verify every equivalent route
// before disclosing even one logical path.
export async function exactConnectionHits(queue:ReturnType<typeof connectionQueue>,root:AllowedRoot,
  token:string,signal:AbortSignal,exact:string,current:()=>boolean,
  prepare:(directories:string[])=>Promise<boolean>, directory="", directOnly=false, ranked=false) {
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

  const result=await queue.candidates({drive:root.drive_id,item:root.item_id},{
    current,uniquePhysical:true,requireComplete:true,preflight:async()=>current(),
    allowed:(path,row)=>{
      if(rows.has(path)) throw Error("ambiguous_view");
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
        for(const path of paths){
          const parts=path.split("/");
          for(let i=1;i<parts.length;i++) directories.add(parts.slice(0,i).join("/"));
          if(directories.size>101) return false;
        }
      return await prepare([...directories]) && current();
    },
    revalidate:async file=>{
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
  },matches,100);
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
