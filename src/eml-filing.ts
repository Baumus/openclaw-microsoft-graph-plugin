import { graphRequest, graphDigestRequest, drivePath, safeId, OUTLOOK_ATTACHMENT_MAX_BYTES } from "./graph.js";
import type { AllowedRoot } from "./policy.js";

type Binding = { agentId?: string; sessionId?: string; sessionKey?: string };
type Proof = { sourceSha256: string; sourceByteSize: number };
const receipts = new Map<string, Proof & { owner: string; expires: number }>();
function owner(ctx: Binding, account?: string) {
  return ctx.agentId && ctx.sessionId && ctx.sessionKey
    ? JSON.stringify([ctx.agentId, ctx.sessionId, ctx.sessionKey, account]) : undefined;
}

// Only the completed, version-checked export mints a receipt. No message content or IDs.
export function rememberExport(ctx: Binding, account: string | undefined, result: Proof & {artifact:{uri:string}}) {
  const identity = owner(ctx, account);
  const now = Date.now();
  for (const [uri, receipt] of receipts) if (receipt.expires <= now) receipts.delete(uri);
  if (identity && receipts.size < 1024) receipts.set(result.artifact.uri, {
    owner: identity, expires: now + 600_000, sourceSha256: result.sourceSha256, sourceByteSize: result.sourceByteSize,
  });
  return result;
}

export function claimExport(ctx: Binding, account: string | undefined, uri: string, proof: Proof) {
  const entry = receipts.get(uri);
  if (!entry || entry.expires <= Date.now() || entry.owner !== owner(ctx, account) ||
      entry.sourceSha256 !== proof.sourceSha256 || entry.sourceByteSize !== proof.sourceByteSize)
    throw Error("access_denied");
  receipts.delete(uri);
  return entry.expires;
}

export function isFiling(uri: string) {
  return receipts.has(uri) || uri.toLowerCase().startsWith("media://inbound/graphmimeexport---");
}

// A matching read after a lost response confirms contents, never attribution.
export async function inspectFiling(root: AllowedRoot, path: string, token: string, signal: AbortSignal,
  proof: Proof, acceptedId: string | undefined, current: () => void) {
  const metadata = async () => {
    current();
    const item = await graphRequest(token, drivePath(root,path)+"?$select=id,name,size,eTag,file,folder,remoteItem,parentReference",{signal});
    current();
    if (!item?.file || item.folder || item.remoteItem || !item.id || !item.eTag ||
        item.parentReference?.driveId !== root.drive_id || item.name !== path.split("/").at(-1) ||
        item.size !== proof.sourceByteSize || (acceptedId && item.id !== acceptedId)) throw Error("filing_mismatch");
    return item;
  };
  try {
    const before = await metadata();
    current();
    const bytes = await graphDigestRequest(token,"/drives/"+safeId(root.drive_id)+"/items/"+safeId(before.id)+"/content",
      OUTLOOK_ATTACHMENT_MAX_BYTES,signal);
    const after = await metadata();
    if (after.id !== before.id || after.eTag !== before.eTag) return "unverified";
    return bytes.bytes === proof.sourceByteSize && bytes.sha256 === proof.sourceSha256 ? "verified" : "discrepancy";
  } catch (error) {
    return error instanceof Error && error.message === "filing_mismatch" ? "discrepancy" : "unverified";
  }
}
