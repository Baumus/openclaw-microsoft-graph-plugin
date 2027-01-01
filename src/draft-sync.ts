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

// Only an unambiguous preview can skip critical approval before schema validation.
export function isSyncPreview(p: Record<string, unknown>) {
  const desired = p.desired as Partial<SyncSet> | undefined;
  return (p.apply === undefined || p.apply === false) && p.binding === undefined &&
    typeof p.messageId === "string" && !!p.messageId.trim() &&
    typeof p.expectedChangeKey === "string" && !!p.expectedChangeKey.trim() &&
    Array.isArray(desired?.keep) && Array.isArray(desired.remove) && Array.isArray(desired.uploads);
}

export function validateSyncRequest(p: Record<string, unknown>) {
  if (!p.desired || p.messageId === "." || p.messageId === ".." ||
      typeof p.expectedChangeKey !== "string" || !p.expectedChangeKey.trim() || p.expectedChangeKey.length > 1024 ||
      (p.apply === true ? typeof p.binding !== "string" : p.binding !== undefined)) throw Error("invalid_attachment_set");
}

type SyncStep =
  | { kind: "upload"; label: string; file: SyncUpload }
  | { kind: "remove"; label: string; attachmentId: string };

// Preserve failure precedence: inspect destructive targets first, then check
// the cumulative limit immediately before preparing each staged file.
export function* syncPreflight(steps: readonly SyncStep[], maxBytes: number) {
  for (const step of steps) if (step.kind === "remove") yield step;
  let total = 0;
  for (const step of steps) {
    if (step.kind !== "upload") continue;
    total += step.file.sourceByteSize;
    if (total > maxBytes) throw Error("invalid_attachment_set");
    yield step;
  }
}

export function syncPlan(inventory: ReturnType<typeof draftInventory>, snapshot: string,
  account: string | null, request: { messageId: string; desired: SyncSet; apply?: boolean; binding?: string }) {
  const { messageId, desired } = request;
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
  if (request.apply === true && request.binding !== binding) throw Error("item_conflict");

  // Derive both effects and recovery labels from the bound classification.
  const steps: SyncStep[] = [];
  for (const file of ordered) steps.push({ kind: "upload", label: "upload:" + file.clientKey, file });
  const removals = [...plan.remove, ...plan.replace.map(file => file.replaceId!)];
  for (const attachmentId of removals) steps.push({ kind: "remove", label: "remove:" + attachmentId, attachmentId });
  return { plan, binding, steps };
}
