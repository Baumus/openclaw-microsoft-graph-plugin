import { createHash } from "node:crypto";
import { draftInventory, withoutDraftFile } from "./draft-inventory.js";

export type SyncUpload = {
  clientKey: string;
  replaceId?: string;
  attachmentName: string;
  attachmentContentType: string;
  attachmentMediaUri: string;
  sourceSha256: string;
  sourceByteSize: number;
};
export type SyncSet = { keep: string[]; remove: string[]; uploads: SyncUpload[] };

export function syncPlan(inventory: ReturnType<typeof draftInventory>, snapshot: string,
  account: string | null, messageId: string, desired: SyncSet) {
  const { keep, remove, uploads } = desired;
  if (!Array.isArray(keep) || !Array.isArray(remove) || !Array.isArray(uploads) ||
      keep.length > 512 || remove.length + uploads.length > 10 || inventory.size + uploads.length > 512)
    throw Error("invalid_attachment_set");
  const targets = new Set<string>();
  const classify = (id: string, destructive: boolean) => {
    if (typeof id !== "string" || !inventory.has(id) || targets.has(id)) throw Error("invalid_attachment_set");
    if (destructive) {
      if (id === "." || id === "..") throw Error("invalid_attachment_set");
      withoutDraftFile(inventory, id);
    }
    targets.add(id);
  };
  keep.forEach(id => classify(id, false));
  remove.forEach(id => classify(id, true));
  const keys = new Set<string>(), files = new Set<string>();
  const ordered = [...uploads].map(u => {
    if (!u || typeof u.clientKey !== "string" || !/^[A-Za-z0-9_-]{1,64}$/.test(u.clientKey) ||
        keys.has(u.clientKey) || typeof u.sourceSha256 !== "string" || !/^[0-9a-f]{64}$/.test(u.sourceSha256) ||
        !Number.isSafeInteger(u.sourceByteSize) || u.sourceByteSize < 1 ||
        typeof u.attachmentName !== "string" || !u.attachmentName.trim() ||
        typeof u.attachmentContentType !== "string" || !u.attachmentContentType.trim() ||
        typeof u.attachmentMediaUri !== "string" || !u.attachmentMediaUri.startsWith("media://inbound/"))
      throw Error("invalid_attachment_set");
    const file = JSON.stringify([u.attachmentName, u.sourceSha256]);
    if (files.has(file)) throw Error("invalid_attachment_set");
    files.add(file);
    keys.add(u.clientKey);
    if (u.replaceId !== undefined) classify(u.replaceId, true);
    return { clientKey: u.clientKey, replaceId: u.replaceId, attachmentName: u.attachmentName,
      attachmentContentType: u.attachmentContentType, sourceSha256: u.sourceSha256, sourceByteSize: u.sourceByteSize,
      attachmentMediaUri: u.attachmentMediaUri };
  }).sort((a,b) => a.clientKey < b.clientKey ? -1 : 1);
  if (targets.size !== inventory.size) throw Error("invalid_attachment_set");
  const publicUploads = ordered.map(({ attachmentMediaUri: _, ...info }) => info);
  const plan = { keep: [...keep].sort(), remove: [...remove].sort(),
    add: publicUploads.filter(u => u.replaceId === undefined), replace: publicUploads.filter(u => u.replaceId !== undefined) };
  const binding = createHash("sha256").update(JSON.stringify(["sync-v1", account, messageId, snapshot, plan, ordered])).digest("hex");
  return { plan, binding, ordered };
}
