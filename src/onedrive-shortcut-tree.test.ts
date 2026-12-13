import { expect, it, vi } from "vitest";
import { previewOneDriveShortcutTree } from "./onedrive-shortcuts.js";
import type { AllowedRoot } from "./policy.js";

const root: AllowedRoot = { label: "preview", path: "/", drive_id: "local", item_id: "root",
  include_descendants: true, permissions: { read: true, write: true, delete: false }, agents: {} };
const folder = (id: string, name: string, driveId: string, parent: string) =>
  ({ id, name, folder: {}, parentReference: { driveId, id: parent } });
const target = folder("a", "Shared", "sp", "outside");
const nested = folder("b", "Nested", "other", "outside-too");
const alias = { ...folder("link", "Alias", "local", "root"), remoteItem: target };
const nestedAlias = { ...folder("link2", "Alias2", "sp", "a"), remoteItem: nested };
const fixture = (changed = false) => vi.fn<typeof fetch>(async input => {
  const path = new URL(String(input)).pathname;
  const responses: Record<string, unknown> = {
    "/v1.0/drives/local/items/root": folder("root", "root", "local", "parent"),
    "/v1.0/drives/local/items/root/children": { value: [alias] },
    "/v1.0/drives/local/items/root:/Alias:": changed ? { ...alias, remoteItem: nested } : alias,
    "/v1.0/drives/sp/items/a": target,
    "/v1.0/drives/sp/items/a/children": { value: [nestedAlias] },
    "/v1.0/drives/sp/items/a:/Alias2:": nestedAlias,
    "/v1.0/drives/other/items/b": nested,
    "/v1.0/drives/other/items/b/children": { value: [] },
  };
  if (!(path in responses)) throw new Error("unexpected request: " + path);
  return Response.json(responses[path]);
});

it("previews nested folder shortcuts together without changing root rights", async () => {
  const fetcher = fixture();
  expect(await previewOneDriveShortcutTree(root, "synthetic", undefined, fetcher)).toEqual([
    { path: "Alias", alias_drive_id: "local", alias_item_id: "link", drive_id: "sp", item_id: "a" },
    { path: "Alias/Alias2", alias_drive_id: "sp", alias_item_id: "link2", drive_id: "other", item_id: "b" },
  ]);
  expect(root.shortcut_bindings).toBeUndefined();
  expect(fetcher.mock.calls.every(([, options]) => !options?.method || options.method === "GET")).toBe(true);
});

it("rejects the whole preview when an alias changes after listing", async () => {
  await expect(previewOneDriveShortcutTree(root, "synthetic", undefined, fixture(true))).rejects.toThrow("invalid_continuation");
});
