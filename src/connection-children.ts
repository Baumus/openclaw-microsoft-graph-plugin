import {decodeChanges,feedUrl} from "./connection-page.js";
import type {Change,FeedItem} from "./connection-feed.js";

export class RootVersionConflict extends Error {
  constructor(){super("unresolved_root_links");}
}
export class PartialRootLinks extends Error {
  constructor(readonly changes:Change[]){super("unresolved_root_links");}
}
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
// direct child unless discovery explicitly permits new versioned root links.
export function rootLinkCheck(root:Target,rows:ReadonlyMap<string,FeedItem>,
  request:(url:string,signal:AbortSignal)=>Promise<unknown>,deleted?:ReadonlySet<string>,
  reserve?:(bytes:number,rows:number)=>void) {
  const candidates=new Map<string,FeedItem>();
  for(const row of rows.values())
    if(row.folder && row.parent===root.item && !row.target) candidates.set(row.id,row);
  for(const row of rows.values()) candidates.delete(row.parent);
  if(!deleted && !candidates.size) return;
  const occupied=new Set<string>();
  const canonical=(name:string)=>name.normalize("NFC").toLowerCase();
  for(const row of rows.values()) if(row.parent===root.item && !row.listingOnly) occupied.add(canonical(row.name));
  const first=feedUrl(root).replace("/delta?","/children?");
  const prefix=first.slice(0,first.indexOf("?")+1);
  const pages=new Set<string>(),seen=new Set<string>(),names=new Set<string>();
  const recovered:Change[]=[];
  if(deleted) for(const row of rows.values())
    if(row.listingOnly) recovered.push({id:row.id,deleted:true});
  let cursor=first,bytes=0;
  return async (signal:AbortSignal)=>{
    pages.add(cursor);
    const raw=await request(cursor,signal);
    if(!raw || typeof raw!=="object" || Array.isArray(raw) || "@odata.deltaLink" in raw)
      throw Error("unresolved_root_links");
    const next="@odata.nextLink" in raw ? raw["@odata.nextLink"] : undefined;
    if("@odata.nextLink" in raw && (typeof next!=="string" || !next.startsWith(prefix) ||
      next.length<=prefix.length || next.length>16384 || /[#\s\\\x00-\x1f\x7f]/.test(next) ||
      pages.has(next) || pages.size>=2048)) throw Error("unresolved_root_links");
    const changes=decodeChanges(root,raw);
    bytes+=Buffer.byteLength(JSON.stringify(raw));
    if(bytes>96*1024*1024 || seen.size+changes.length>300000) throw Error("feed_limit");
    reserve?.(bytes,seen.size+changes.length);
    for(const row of changes){
      if("deleted" in row || row.parent!==root.item || seen.has(row.id) || names.has(canonical(row.name))) throw Error("unresolved_root_links");
      seen.add(row.id);
      names.add(canonical(row.name));
      if(deleted && row.target && (!rows.has(row.id) || rows.get(row.id)?.listingOnly)) {
        if(deleted.has(row.id) || !row.version?.trim() || occupied.has(canonical(row.name)))
          throw Error("unresolved_root_links");
        recovered.push({...row,listingOnly:true});
        continue;
      }
      const known=rows.get(row.id);
      // A stale Delta cursor may keep replaying the old alias indefinitely.
      // Never discard just one route: siblings can share descendants.
      if(deleted && row.target && known && known.parent===root.item &&
        known.folder && known.name===row.name && known.version?.trim() &&
        row.version?.trim() && known.version!==row.version) throw new RootVersionConflict();
      if(deleted && known?.target && !known.listingOnly){
        if(known.parent!==root.item || known.name!==row.name || !known.version?.trim() ||
          known.version!==row.version || known.target.drive!==row.target?.drive ||
          known.target.item!==row.target?.item) throw Error("unresolved_root_links");
        continue;
      }
      const base=candidates.get(row.id);
      if(deleted && row.target && !base) throw Error("unresolved_root_links");
      if(!base) continue;
      if(!row.folder || row.name!==base.name || !base.version?.trim() || base.version!==row.version)
        throw Error("unresolved_root_links");
      candidates.delete(row.id);
      if(row.target) recovered.push({...base,target:row.target});
    }
    if(typeof next==="string"){cursor=next;return undefined;}
    if(candidates.size) throw Error("unresolved_root_links");
    let incomplete=false;
    if(deleted) for(const row of rows.values())
      if(row.parent===root.item && row.target && !row.listingOnly && !seen.has(row.id)){
        // Delta-only links can seed live-verified hits but not a checkpoint.
        if(!row.version?.trim() || names.has(canonical(row.name))) throw Error("unresolved_root_links");
        incomplete=true;
      }
    if(incomplete) throw new PartialRootLinks([...rows.values(),...recovered]);
    return recovered;
  };
}
