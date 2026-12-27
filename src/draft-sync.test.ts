import { expect, it } from "vitest";
import { draftInventory } from "./draft-inventory.js";
import { syncPlan, type SyncSet } from "./draft-sync.js";
const inventory = draftInventory(["a", "b", "inline"].map(id => ({
  id, name: "same.txt", isInline: id === "inline", "@odata.type": "#microsoft.graph.fileAttachment",
})));
const upload = { clientKey: "new", sourceSha256: "a".repeat(64), sourceByteSize: 1,
  attachmentName: "same.txt", attachmentContentType: "text/plain", attachmentMediaUri: "media://inbound/test" };
const desired = { keep: ["inline", "a"], remove: ["b"], uploads: [upload] };
const plan = (set: SyncSet, snapshot = "v1") => syncPlan(inventory, snapshot, "account", "draft", set);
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
