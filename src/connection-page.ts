import {checkpointToken,checkpointUrl} from "./connection-token.js";
import type {Change, FeedPage} from "./connection-feed.js";

function identifier(value:unknown) {
  if(typeof value !== "string" || !/^[a-zA-Z0-9!_-]{1,512}$/.test(value)) throw Error("invalid_identity");
  return value;
}
type Target={drive:string;item:string};
export function feedUrl(t:Target,cursor?:string) {
  const base="https://graph.microsoft.com/v1.0/drives/"+identifier(t.drive)+"/items/"+identifier(t.item)+"/delta";
  if(cursor===undefined) return base+"?$select=id,parentReference,name,folder,file,remoteItem,deleted,eTag";
  if(!cursor.startsWith(base+"?") || cursor.length<=base.length+1 || cursor.length>16384 ||
    /[#\s\\]/.test(cursor)) throw Error("invalid_cursor");
  return cursor;
}
function record(v:unknown):Record<string,unknown> {
  if(!v || typeof v!=="object" || Array.isArray(v)) throw Error("invalid_metadata");
  return v as Record<string,unknown>;
}
export function decodeChanges(t:Target,raw:unknown):Change[] {
  const page=record(raw);
  if(!Array.isArray(page.value)) throw Error("invalid_page");
  const changes:Change[]=page.value.flatMap((value:unknown):Change|Change[]=>{
    const row=record(value);
    const id=identifier(row.id);
    if(row.deleted!==undefined) { record(row.deleted); return {id,deleted:true}; }
    if(id===t.item) {
      record(row.folder);
      if(row.remoteItem!==undefined || row.file!==undefined ||
         (row.parentReference!==undefined && record(row.parentReference).driveId!==t.drive))
        throw Error("invalid_anchor");
      return [];
    }
    const parent=record(row.parentReference);
    if(parent.driveId!==t.drive || typeof row.name!=="string" || !row.name || /[\\/\x00]/.test(row.name)) throw Error("invalid_metadata");
    const remote=row.remoteItem===undefined?undefined:record(row.remoteItem);
    const data=remote??row;
    const folder=data.folder!==undefined;
    record(folder?data.folder:data.file);
    return {id,parent:identifier(parent.id),name:row.name,folder,
      ...(remote && folder ? {target:{drive:identifier(record(remote.parentReference).driveId),item:identifier(remote.id)}}:{}),
      ...(typeof row.eTag==="string"?{version:row.eTag}:{})};
  });
  return changes;
}
export function decodePage(t:Target,raw:unknown):FeedPage {
  const page=record(raw);
  const changes=decodeChanges(t,page);
  const next=page["@odata.nextLink"], end=page["@odata.deltaLink"];
  if(typeof next==="string" && end===undefined) return {changes,next:feedUrl(t,next)};
  if(typeof end==="string" && next===undefined) return {changes,checkpoint:feedUrl(t,end)};
  throw Error("invalid_page");
}

export async function boundedFeedBody(response:Response,limit=4194304):Promise<unknown> {
  if(!response.body || !Number.isSafeInteger(limit) || limit<=0) throw Error("invalid_body");
  const reader=response.body.getReader();
  const chunks:Buffer[]=[];
  let size=0;
  try {
    for(;;) {
      const {done,value}=await reader.read();
      if(done) break;
      size+=value.byteLength;
      if(size>limit) {await reader.cancel(); throw Error("oversize_page");}
      chunks.push(Buffer.from(value));
    }
    return JSON.parse(new TextDecoder("utf-8",{fatal:true}).decode(Buffer.concat(chunks)));
  } finally { reader.releaseLock(); }
}

// Only in-flight next links are URLs; stored checkpoints are opaque tokens.
export function resumeFeedUrl(t:Target,cursor?:string) {
  if(cursor===undefined || cursor.startsWith("https://")) return feedUrl(t,cursor);
  return checkpointUrl(feedUrl(t),cursor);
}

export function checkpointPage(t:Target,raw:unknown):FeedPage {
  const page=decodePage(t,raw);
  if(page.checkpoint===undefined) return page;
  const params=new URL(page.checkpoint).searchParams;
  if(!params.has("token") && !params.has("$skiptoken")) return {changes:page.changes,partial:true};
  return {changes:page.changes,checkpoint:checkpointToken(page.checkpoint)};
}
