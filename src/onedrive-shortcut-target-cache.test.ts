import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { expect, it } from "vitest";
import { rememberShortcutTarget, shortcutCacheFile, shortcutTargetKnown } from "./onedrive-shortcut-target-cache.js";

it("remembers a verified destination without silently replacing it", async () => {
  const dir = await mkdtemp(join(tmpdir(), "graph-shortcut-"));
  try {
    const file = shortcutCacheFile(dir, ["root", "drive", "root-id", "Shared"]);
    expect(await shortcutTargetKnown(file, "first")).toBe(false);
    await rememberShortcutTarget(file, "first");
    expect(await shortcutTargetKnown(file, "first")).toBe(true);
    await expect(rememberShortcutTarget(file, "second")).rejects.toThrow("shortcut_target_changed");
    expect(await shortcutTargetKnown(file, "first")).toBe(true);
    expect(await shortcutTargetKnown(shortcutCacheFile(dir, ["other root", "drive", "root-id", "Shared"]), "first")).toBe(false);
  } finally { await rm(dir, { recursive: true, force: true }); }
});

it("does not allow two concurrent first approvals to silently overwrite each other", async () => {
  const dir = await mkdtemp(join(tmpdir(), "graph-shortcut-"));
  try {
    const file = shortcutCacheFile(dir, ["root"]);
    const results = await Promise.allSettled(["first", "second"].map(id => rememberShortcutTarget(file, id)));
    expect(results.map(x => x.status).sort()).toEqual(["fulfilled", "rejected"]);
    expect(await shortcutTargetKnown(file, results[0].status === "fulfilled" ? "first" : "second")).toBe(true);
  } finally { await rm(dir, { recursive: true, force: true }); }
});
