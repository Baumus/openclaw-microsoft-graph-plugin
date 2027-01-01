import { expect, it } from "vitest";
import { draftInventory } from "./draft-inventory.js";
import { isSyncPreview, syncPlan, syncPreflight, validateSyncRequest, type SyncSet } from "./draft-sync.js";
const inventory = draftInventory(["a", "b", "inline"].map(id => ({
  id, name: "same.txt", isInline: id === "inline", "@odata.type": "#microsoft.graph.fileAttachment",
})));
const upload = { clientKey: "new", sourceSha256: "a".repeat(64), sourceByteSize: 1,
  attachmentName: "same.txt", attachmentContentType: "text/plain", attachmentMediaUri: "media://inbound/test" };
const desired = { keep: ["inline", "a"], remove: ["b"], uploads: [upload] };
const plan = (set: SyncSet, snapshot = "v1") => syncPlan(inventory, snapshot, "account", { messageId: "draft", desired: set });
it("binds by ID, snapshot and digest, not name or caller order", () => {
  const result = plan(desired);
  expect(result).toEqual(plan({ ...desired, keep: ["a", "inline"] }));
  expect(result.binding).not.toBe(plan(desired, "v2").binding);
  expect(result.binding).not.toBe(plan({ ...desired, uploads: [{ ...upload, sourceSha256: "b".repeat(64) }] }).binding);
  expect(JSON.stringify(result.plan)).not.toContain("media://");
});
it("requires complete disjoint classifications and protects inline files", () => {
  for (const patch of [{ keep: [] }, { remove: ["b","a"] }, { keep: ["a"], remove: ["inline","b"] },
    { remove: ["unknown"] }, { uploads: [{ ...upload, replaceId: "a" }] }, { uploads: [upload, upload] },
    { uploads: [upload, { ...upload, clientKey: "other" }] }])
    expect(() => plan({ ...desired, ...patch })).toThrow();
});
it("represents an achieved inventory with no writes", () => {
  expect(plan({ keep: [...inventory.keys()], remove: [], uploads: [] }).plan)
    .toEqual({ keep: ["a","b","inline"], remove: [], add: [], replace: [] });
});

const request = { messageId: "draft", expectedChangeKey: "v1", desired };
it("does not exempt ambiguous or bound requests from critical approval", () => {
  expect(isSyncPreview(request)).toBe(true);
  for (const patch of [{ apply: true }, { apply: null }, { binding: "old" },
    { expectedChangeKey: " " }, { desired: { keep: [] } }])
    expect(isSyncPreview({ ...request, ...patch })).toBe(false);
  for (const patch of [{ apply: true }, { binding: "old" }, { expectedChangeKey: "x".repeat(1025) }])
    expect(() => validateSyncRequest({ ...request, ...patch })).toThrow("invalid_attachment_set");
});

it("recomputes the same plan on apply and rejects stale state, account or staged source", () => {
  const preview = plan(desired);
  const apply = { ...request, apply: true, binding: preview.binding };
  expect(syncPlan(inventory, "v1", "account", apply)).toEqual(preview);
  expect(() => syncPlan(inventory, "v2", "account", apply)).toThrow("item_conflict");
  expect(() => syncPlan(inventory, "v1", "other", apply)).toThrow("item_conflict");
  const changed = { ...desired, uploads: [{ ...upload, attachmentMediaUri: "media://inbound/other" }] };
  expect(() => syncPlan(inventory, "v1", "account", { ...apply, desired: changed })).toThrow("item_conflict");
});

it("never implicitly removes omitted IDs or replaces protected files", () => {
  expect(() => plan({ ...desired, keep: ["inline"] })).toThrow("invalid_attachment_set");
  expect(() => plan({ ...desired, keep: ["a"], uploads: [{ ...upload, replaceId: "inline" }] }))
    .toThrow("protected_attachment");
});

it("orders writes and receipts together but preflights removals before staged bytes", () => {
  const replacement = { ...upload, clientKey: "first", replaceId: "a", attachmentName: "replacement" };
  const set = { ...desired, keep: ["inline"], uploads: [upload, replacement] };
  const result = plan(set);
  expect(result).toEqual(plan({ ...set, uploads: [replacement, upload] }));
  expect(result.steps.map(step => step.label)).toEqual(["upload:first", "upload:new", "remove:b", "remove:a"]);
  expect([...syncPreflight(result.steps, 2)].map(step => step.label))
    .toEqual(["remove:b", "remove:a", "upload:first", "upload:new"]);
  const seen: string[] = [];
  expect(() => {
    for (const step of syncPreflight(result.steps, 1)) seen.push(step.label);
  }).toThrow("invalid_attachment_set");
  expect(seen).toEqual(["remove:b", "remove:a", "upload:first"]);
});
