import { createHash } from "node:crypto";
import type { syncPlan } from "./draft-sync.js";

// Display only. Never feed compact references into approval or execution bindings.
function label(value: unknown, limit = 36) {
  const raw = String(value);
  const safe = raw.replace(/[^a-zA-Z0-9._+/@=-]/g, "_");
  if (safe === raw && raw.length <= limit) return raw;
  const ref = createHash("sha256").update(raw).digest("hex").slice(0, 16);
  return safe.slice(0, limit - 26) + "~" + safe.slice(-8) + "#" + ref;
}

export function draftReview(account: string, p: Record<string, unknown>, identity: string,
  plan?: ReturnType<typeof syncPlan>["plan"]) {
  const target = "Account " + label(account) + "; draft " + label(p.messageId) + "; version " + label(p.expectedChangeKey);
  if (plan) return target + "; keep " + plan.keep.length + ", add " + plan.add.length +
    ", replace " + plan.replace.length + ", remove " + plan.remove.length +
    ". Check full preview binding: " + identity + ". Verify uploads before permanent removal. Partial changes may remain.";
  const removal = target + "; permanently remove attachment " + label(p.attachmentId) + "; snapshot " + identity.slice(0, 16);
  if (p.action === "remove_attachment") return removal;
  return removal + "; first upload and verify " + label(p.attachmentName, 48) +
    " (" + label(p.attachmentContentType) + ", " + p.sourceByteSize + " bytes), SHA-256 " + p.sourceSha256 +
    ". Both files may remain if removal fails.";
}
