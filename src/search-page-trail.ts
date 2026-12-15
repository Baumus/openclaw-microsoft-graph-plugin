import { createHash } from "node:crypto";

// Save hashes rather than accumulating provider URLs. Histories belong to one
// logical branch, not the physical target (two permitted aliases can overlap).
export type PageTrail = { trail?: string[] };
export function advanceLink(lane: PageTrail, next: string | undefined) {
  if (!next) return;
  const key = createHash("sha256").update(next).digest("base64url");
  const trail = lane.trail ??= [];
  if (trail.includes(key)) throw new Error("provider_page_loop");
  if (trail.length >= 512) throw new Error("provider_page_limit");
  trail.push(key);
}
