import type {AllowedRoot} from "./policy.js";
import type {Pin} from "./documents.js";
import {parseDriveItemResponse,GRAPH,drivePath,graphRequest,graphDigestRequest,safeId} from "./graph.js";
import {followsOneDriveShortcuts,resolveOneDriveShortcutPath} from "./onedrive-shortcuts.js";

export async function version(root:AllowedRoot, relativePath:string, token:string, signal:AbortSignal, ack?:string, fetchFn: typeof fetch = fetch):Promise<Pin> {
  // Use the same authorized route as download. Its ordered identities include
  // the configured root, each alias and target, and the final physical item.
  const target = followsOneDriveShortcuts(root)
    ? await resolveOneDriveShortcutPath(root,relativePath,token,signal,fetchFn,undefined,undefined,undefined,false,true)
    : undefined;
  const drive = target?.ref.drive ?? root.drive_id;
  const item=target ? target.metadata : await graphRequest(token,drivePath(root,relativePath)+"?$select=id,name,eTag,file,parentReference,remoteItem",{signal},fetchFn);
  if(!item?.file || item.folder || item.remoteItem || !item.id ||
    (target ? target.canonicalName : item.name)!==relativePath.split("/").at(-1) ||
    !item.eTag || typeof item.eTag!=="string" || item.parentReference?.driveId!==drive)
    throw new Error("invalid_document_version");
  safeId(item.id);
  return {rootLabel:root.label,relativePath,drive,route:target?.route,root:root.item_id,id:item.id,etag:item.eTag,ack};
}

export function unchanged(a:Pin,b:Pin){
  if(a.route!==b.route || a.id!==b.id || a.drive!==b.drive || a.root!==b.root || a.etag!==b.etag ||
    a.relativePath!==b.relativePath || a.rootLabel!==b.rootLabel) throw new Error("document_version_conflict");
}

async function compareBytes(root:AllowedRoot, pin:Pin, token:string, signal:AbortSignal, sha256:string, fetchFn: typeof fetch = fetch){
  const read=await graphDigestRequest(token,`/drives/${safeId(pin.drive)}/items/${safeId(pin.id)}/content`,16*1024*1024,signal,fetchFn);
  const after = await version(root, pin.relativePath, token, signal, undefined, fetchFn);
  return { after, matches: read.sha256 === sha256 };
}

export async function verifyBytes(root: AllowedRoot, pin: Pin, token: string, signal: AbortSignal, sha256: string, fetchFn: typeof fetch = fetch) {
  const { after, matches } = await compareBytes(root, pin, token, signal, sha256, fetchFn);
  unchanged(pin, after);
  return matches;
}

export async function verifyCopy(
  root: AllowedRoot, path: string, token: string, signal: AbortSignal,
  accepted: { id: string; etag: string } | undefined, sha256: string,
) {
  if (!accepted) return "unavailable" as const;
  const before = await version(root, path, token, signal);
  if (before.id !== accepted.id) return "unavailable" as const;
  if (before.etag !== accepted.etag) return "later_revision" as const;
  const { after, matches } = await compareBytes(root, before, token, signal, sha256);
  if (after.id !== accepted.id) return "unavailable" as const;
  if (after.etag !== accepted.etag) return "later_revision" as const;
  return matches ? "verified" as const : "discrepancy" as const;
}

// One version only: no wildcard, list or whitespace-normalized header.
const singleVersion = /^(?:"[^"\x00-\x1f\x7f]+"|[A-Za-z0-9._-]+)$/;

// The last awaited operation before PUT is the path lookup. Never refresh the condition.
export async function replaceOriginal(root:AllowedRoot,pin:Pin,token:string,signal:AbortSignal,
  bytes:Buffer, current:()=>void, accepted:(id:string,etag:string)=>void) {
  if (pin.route || followsOneDriveShortcuts(root)) return "failed" as const;
  try {
    unchanged(pin, await version(root,pin.relativePath,token,signal));
    if (!singleVersion.test(pin.etag)) return "failed" as const;
    signal.throwIfAborted();
    current();
  } catch (error) {
    return error instanceof Error && error.message==="document_version_conflict" ? "conflict" as const : "failed" as const;
  }
  const response=await fetch(GRAPH+`/drives/${safeId(pin.drive)}/items/${safeId(pin.id)}/content`,{
    method:"PUT",redirect:"error",signal,body:new Uint8Array(bytes),
    headers:{authorization:"Bearer "+token,"if-match":pin.etag,"content-type":"application/octet-stream"},
  });
  return writeOutcome(response,200,(id,etag)=>{
    if (id===pin.id && etag!==pin.etag) accepted(id,etag);
  });
}

// No replacement or session fallback for create-only requests.
export async function createCopy(root:AllowedRoot,path:string,token:string,signal:AbortSignal,bytes:Buffer,accepted?:(id:string,etag:string)=>void){
  if(path.includes("/") || followsOneDriveShortcuts(root)) throw new Error("unsupported_document_destination");
  const response=await fetch(GRAPH+drivePath(root,path,"/content")+"?@microsoft.graph.conflictBehavior=fail",{
    method:"PUT",redirect:"error",signal,body:new Uint8Array(bytes),
    headers:{authorization:"Bearer "+token,"if-none-match":"*","content-type":"application/octet-stream"},
  });
  return writeOutcome(response,201,accepted);
}

async function writeOutcome(response:Response, success:number, accepted?:(id:string,etag:string)=>void){
  if(response.status===success){
    try {
      const item=await parseDriveItemResponse(response) as {id?:string;eTag?:string};
      if(typeof item?.id==="string" && item.id && typeof item.eTag==="string" && singleVersion.test(item.eTag))
        accepted?.(item.id,item.eTag);
    } catch { /* Acceptance stands even if its identity cannot be verified. */ }
    return "accepted" as const;
  }
  await response.body?.cancel().catch(()=>{});
  if(response.status===409 || response.status===412) return "conflict" as const;
  // A single, non-redirected PUT: authentication/authorization refusal
  // excludes application. Never generalize this to timeouts or server errors.
  if (response.status === 401 || response.status === 403) return "failed" as const;
  throw new Error("uncertain_document_write");
}
