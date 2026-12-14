import type {AllowedRoot} from "./policy.js";
import type {Pin} from "./documents.js";
import {parseDriveItemResponse,GRAPH,drivePath,graphRequest,graphDigestRequest,safeId} from "./graph.js";
import {followsOneDriveShortcuts} from "./onedrive-shortcuts.js";

export async function version(root:AllowedRoot, relativePath:string, token:string, signal:AbortSignal, ack?:string):Promise<Pin> {
  if(followsOneDriveShortcuts(root)) throw new Error("unsupported_document_shortcut");
  const item=await graphRequest(token,drivePath(root,relativePath)+"?$select=id,name,eTag,file,parentReference,remoteItem",{signal});
  if(!item.file || item.remoteItem || !item.id || item.name!==relativePath.split("/").at(-1) ||
    !item.eTag || typeof item.eTag!=="string" || item.parentReference?.driveId!==root.drive_id)
    throw new Error("invalid_document_version");
  safeId(item.id);
  return {rootLabel:root.label,relativePath,drive:root.drive_id,root:root.item_id,id:item.id,etag:item.eTag,ack};
}

export function unchanged(a:Pin,b:Pin){
  if(a.id!==b.id || a.drive!==b.drive || a.root!==b.root || a.etag!==b.etag ||
    a.relativePath!==b.relativePath || a.rootLabel!==b.rootLabel) throw new Error("document_version_conflict");
}

export async function verifyBytes(root:AllowedRoot, pin:Pin, token:string, signal:AbortSignal, sha256:string){
  const read=await graphDigestRequest(token,`/drives/${safeId(pin.drive)}/items/${safeId(pin.id)}/content`,16*1024*1024,signal);
  unchanged(pin,await version(root,pin.relativePath,token,signal));
  return read.sha256===sha256;
}

// No replacement or session fallback. A 201 is acceptance, not proof of stored content.
export async function createCopy(root:AllowedRoot,path:string,token:string,signal:AbortSignal,bytes:Buffer,accepted?:(id:string,etag:string)=>void){
  if(path.includes("/") || followsOneDriveShortcuts(root)) throw new Error("unsupported_document_destination");
  const response=await fetch(GRAPH+drivePath(root,path,"/content")+"?@microsoft.graph.conflictBehavior=fail",{
    method:"PUT",redirect:"error",signal,body:new Uint8Array(bytes),
    headers:{authorization:"Bearer "+token,"if-none-match":"*","content-type":"application/octet-stream"},
  });
  if(response.status===201){
    try {
      const item=await parseDriveItemResponse(response) as {id?:string;eTag?:string};
      if(typeof item?.id==="string" && item.id && typeof item.eTag==="string" && item.eTag)
        accepted?.(item.id,item.eTag);
    } catch { /* Acceptance stands even if its identity cannot be verified. */ }
    return "accepted" as const;
  }
  await response.body?.cancel().catch(()=>{});
  if(response.status===409 || response.status===412) return "conflict" as const;
  throw new Error("uncertain_document_write");
}
