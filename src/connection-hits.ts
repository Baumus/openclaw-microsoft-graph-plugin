import { ambiguousAlias, type FeedProgress, type ProjectionGap, type ProjectionReason } from "./connection-view.js";
import { routeRanker } from "./onedrive-filename-index.js";
import { safeDriveItem } from "./graph.js";
import { resolveOneDriveShortcutPath } from "./onedrive-shortcuts.js";
import type { AllowedRoot } from "./policy.js";
import type { connectionQueue } from "./connection-queue.js";
import type { FeedItem } from "./connection-feed.js";

export type ConnectionPhase="projection"|"prepare"|"verify"|"empty";
// Bounded fallback for exact and ranked filename requests without additional filters.
// Treat the queue as hints. Verify matching paths independently before deduplication.
export async function exactConnectionHits(queue:ReturnType<typeof connectionQueue>,root:AllowedRoot,
  token:string,signal:AbortSignal,exact:string,current:()=>boolean,
  prepare:(directories:string[])=>Promise<boolean>, directory="", directOnly=false, ranked=false, phase?:(value:ConnectionPhase,reason?:ProjectionReason,gap?:ProjectionGap,progress?:FeedProgress)=>void,
  acknowledged?:(rule:{relativePath:string;drive:string;item:string;version?:string})=>boolean) {
  const score=ranked ? routeRanker(exact) : undefined;
  const prefix=directory ? directory+"/" : "";
  const matches=(path:string)=>path.startsWith(prefix) &&
    (!directOnly || !path.slice(prefix.length).includes("/")) &&
    (score ? Number.isFinite(score(path)) : fold(path.slice(path.lastIndexOf("/")+1))===exact);
  const pins:NonNullable<AllowedRoot["shortcut_bindings"]>=[];
  const rows=new Map<string,FeedItem>();
  const nestedRules=new Map<string,string[]>();
  const routes = new Map<string, Set<string>>();
  const identity = (file: {driveId: string; itemId: string}) =>
    JSON.stringify([file.driveId, file.itemId]);
  const verified=new Map<string,ReturnType<typeof safeDriveItem>>();
  const ancestors=(path:string)=>{
    const parts=path.split("/");
    if(parts.length>101) throw Error("directory_limit");
    return parts.map((_,i)=>parts.slice(0,i).join("/"));
  };
  const directories=new Set<string>([""]);
  const prepared=new Map<string,boolean>();
  const strict={...root,shortcut_bindings:pins};
  const guarded:typeof fetch=(url,init)=>{
    if(!current()) throw Error("access_denied");
    return fetch(url,init);
  };
  const fold=(s:string)=>s.normalize("NFC").toLocaleLowerCase("en-US");

  const preflightRoute=async(path:string)=>{
    const parent=path.slice(0,Math.max(0,path.lastIndexOf("/")));
    if(!prepared.has(parent)){
      prepared.set(parent,false);
      try {
        const chain=ancestors(path);
        if(!current() || !await prepare(chain)) return false;
        // A cached acknowledgement can predate the confirmed Delta rows.
        // Bind each nested rule to its logical path and enclosing drive.
        if(root.agents_instructions==="trusted"){
          let drive=root.drive_id;
          for(const directory of chain){
            drive=rows.get(directory)?.target?.drive ?? drive;
            const rules=nestedRules.get(directory);
            if(!rules) continue;
            if(rules.length!==1) return false;
            const relativePath=rules[0]!;
            const rule=rows.get(relativePath)!;
            if(!acknowledged?.({relativePath,drive,item:rule.id,version:rule.version})) return false;
          }
        }
        prepared.set(parent,true);
      } catch {
        return false;
      }
    }
    return prepared.get(parent)===true && current();
  };

  let projecting=true;
  phase?.("projection");
  const result=await queue.candidates({drive:root.drive_id,item:root.item_id},{
    onFailure:(reason,gap,progress)=>{
      if(projecting || reason==="budget_exhausted") phase?.("projection",reason,gap,progress);
      else if(gap) phase?.("prepare",undefined,gap);
    },
    current,uniquePhysical:true,independentRoutes:true,preflight:async()=>current(),
    allowed:(path,row)=>{
      if(rows.has(path)) throw ambiguousAlias;
      rows.set(path,row);
      if(!row.folder && path.includes("/") && fold(row.name)==="agents.md"){
        const parent=path.slice(0,path.lastIndexOf("/"));
        const rules=nestedRules.get(parent) ?? [];
        rules.push(path);
        nestedRules.set(parent,rules);
      }
      if(row.target) {
        const parent=path.slice(0,Math.max(0,path.lastIndexOf("/")));
        const enclosing=pins.filter(p=>parent===p.path || parent.startsWith(p.path+"/"))
          .sort((a,b)=>b.path.length-a.path.length)[0];
        pins.push({path,alias_drive_id:enclosing?.drive_id??root.drive_id,alias_item_id:row.id,
          drive_id:row.target.drive,item_id:row.target.item});
      }
      return true;
    },
    preflightRoute,directoryScopedPreflight:true,
    prepareRoutes:async paths=>{
      projecting=false;
      for(const path of paths){
        for(const dir of ancestors(path)) directories.add(dir);
        if(directories.size>101) return false;
      }
      return current();
    },
    revalidate:async file=>{
      phase?.("prepare");
      try {
        if(!await preflightRoute(file.path) || !current()) return false;
        phase?.("verify");
        const row=rows.get(file.path);
        if(!row?.version) return false;
        const {metadata,ref}=await resolveOneDriveShortcutPath(strict,file.path,token,signal,guarded,
          undefined,undefined,undefined,false,true,undefined,undefined,false,
          {drive:file.driveId,id:file.itemId,parent:row.parent,version:row.version});
        if(!current() || ref.drive!==file.driveId || ref.id!==file.itemId || !metadata.file ||
          metadata.folder || metadata.eTag!==row.version || metadata.parentReference?.id!==row.parent ||
          metadata.name!==row.name) return false;
        const item=safeDriveItem(root,metadata);
        const key = identity(file);
        const paths = routes.get(key) ?? new Set<string>();
        if(matches(file.path)) paths.add(file.path);
        routes.set(key, paths);
        verified.set(file.path,item);
        return true;
      } catch {
        // A provider or instruction failure proves nothing about another path.
        // scopedCandidates rechecks the shared authority after every await.
        return false;
      }
    }
  },matches,100);
  if(result.status==="partial" && !result.files.length) phase?.("empty");
  if(!result.files.length || !current()) return [];
  // Only live-verified paths contribute to ordering or alias output.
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
