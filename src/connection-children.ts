import {decodeChanges,feedUrl} from "./connection-page.js";
import type {FeedItem} from "./connection-feed.js";

type Target={drive:string;item:string};
// Snapshot-only fallback. One authenticated request per worker turn, never
// a delta checkpoint. The caller must discard this closure on any failure.
export function folderSnapshot(root:Target,current:()=>boolean,
  request:(url:string,signal:AbortSignal)=>Promise<unknown>,
  reserve?:(bytes:number,rows:number)=>void) {
  const folders=[root.item];
  const seen=new Set([root.item]);
  const pages=new Set<string>();
  const rows:FeedItem[]=[];
  let index=0,bytes=0,closed=false;
  let cursor:string|undefined;
  return async (signal:AbortSignal):Promise<FeedItem[]|undefined>=>{
    if(closed || !current() || signal.aborted) throw Error("obsolete_snapshot");
    closed=true;
    const target={drive:root.drive,item:folders[index]!};
    const endpoint=feedUrl(target).replace("/delta?","/children?");
    const url=cursor??endpoint;
    if(pages.has(url) || pages.size>=2048) throw Error("snapshot_limit");
    pages.add(url);
    const raw=await request(url,signal);
    if(!current() || signal.aborted) throw Error("obsolete_snapshot");
    if(!raw || typeof raw!=="object" || Array.isArray(raw)) throw Error("invalid_snapshot");
    const page=raw as Record<string,unknown>;
    bytes+=Buffer.byteLength(JSON.stringify(page));
    if(bytes>32*1024*1024 || !Array.isArray(page.value) || "@odata.deltaLink" in page)
      throw Error("invalid_snapshot");
    reserve?.(bytes,rows.length+page.value.length);
    for(const entry of page.value) {
      // Reuse the feed's strict metadata decoder, without accepting any
      // provider checkpoint or following a shortcut as a local folder.
      const row=decodeChanges(target,{value:[entry]})[0];
      if(!row || "deleted" in row || row.parent!==target.item || seen.has(row.id) || rows.length>=100000)
        throw Error("invalid_snapshot_item");
      seen.add(row.id);
      rows.push(row);
      if(row.folder && !row.target) folders.push(row.id);
    }
    const next=page["@odata.nextLink"];
    if(next!==undefined) {
      const prefix=endpoint.split("?")[0]+"?";
      if(typeof next!=="string" || !next.startsWith(prefix) || next.length<=prefix.length ||
        next.length>16384 || /[#\s\\]/.test(next) || pages.has(next)) throw Error("invalid_cursor");
      cursor=next;
    } else {
      cursor=undefined;
      if(++index===folders.length) return rows;
    }
    closed=false;
    return undefined;
  };
}

// A denied collection is not evidence that the item itself is readable.
// Probe only a policy anchor or discovered linked folder, never a caller URL.
export async function confirmedFolder(target:Target,request:(url:string,s:AbortSignal)=>Promise<unknown>,
  signal:AbortSignal,current:()=>boolean) {
  if(!current() || signal.aborted) return false;
  const url=feedUrl(target).split("/delta?")[0]+"?$select=id,parentReference,folder,remoteItem,file";
  const item=await request(url,signal) as Record<string,unknown>|null;
  const parent=item?.parentReference as Record<string,unknown>|undefined;
  return current() && !signal.aborted && item?.id===target.item &&
    parent?.driveId===target.drive && !!item.folder && typeof item.folder==="object" &&
    !Array.isArray(item.folder) && !("remoteItem" in item) && !("file" in item) && !("deleted" in item);
}

// A Delta folder can lack its remoteItem facet. Only supplement a known
// direct child; never import a new item, replace a binding or follow a URL.
export function rootLinkCheck(root:Target,rows:ReadonlyMap<string,FeedItem>,
  request:(url:string,signal:AbortSignal)=>Promise<unknown>) {
  const candidates=new Map<string,FeedItem>();
  for(const row of rows.values())
    if(row.folder && row.parent===root.item && !row.target) candidates.set(row.id,row);
  for(const row of rows.values()) candidates.delete(row.parent);
  if(!candidates.size) return;
  return async (signal:AbortSignal)=>{
    const raw=await request(feedUrl(root).replace("/delta?","/children?"),signal);
    if(!raw || typeof raw!=="object" || "@odata.nextLink" in raw || "@odata.deltaLink" in raw)
      throw Error("unresolved_root_links");
    const changes=decodeChanges(root,raw);
    const seen=new Set<string>(),names=new Set<string>();
    const recovered:FeedItem[]=[];
    for(const row of changes){
      if("deleted" in row || row.parent!==root.item || seen.has(row.id) || names.has(row.name)) throw Error("unresolved_root_links");
      seen.add(row.id);
      names.add(row.name);
      const base=candidates.get(row.id);
      if(!base) continue;
      if(!row.folder || row.name!==base.name || !base.version?.trim() || base.version!==row.version)
        throw Error("unresolved_root_links");
      candidates.delete(row.id);
      if(row.target) recovered.push({...base,target:row.target});
    }
    if(candidates.size) throw Error("unresolved_root_links");
    return recovered;
  };
}
