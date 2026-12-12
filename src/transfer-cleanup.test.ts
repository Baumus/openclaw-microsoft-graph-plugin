import { mkdtemp, readdir, readFile, rm, stat, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { setResolvePluginStateDir } from "./plugin-state.js";
import { protectDownload, reconcileTransfers, withTransfer } from "./transfer-cleanup.js";

let dir: string;
beforeEach(async () => {
  dir = await mkdtemp(join(tmpdir(), "graph-transfer-test-"));
  vi.stubEnv("OPENCLAW_STATE_DIR", dir);
  setResolvePluginStateDir(() => dir);
});
afterEach(async () => {
  vi.unstubAllEnvs();
  Reflect.deleteProperty(globalThis, Symbol.for("@baumus/openclaw-microsoft-graph/plugin-state-dir-resolver"));
  await rm(dir, { recursive: true, force: true });
});

const future = () => Date.now() + 2 * 86400000;
async function* bytes() { yield Buffer.alloc(1024 * 1024, 17); }
const save = (kind: "document" | "download") => withTransfer(kind, writer =>
  writer(bytes(), "application/octet-stream", "inbound", 1024 * 1024, "fixture.bin", "fixture.bin"));

it("reclaims allocated bytes after expiry, not approvals, originals, legacy files or committed results", async () => {
  const file = await save("download");
  const kept = await save("document");
  const other = join(dir, "media/inbound/legacy.bin");
  await writeFile(other, "legacy");
  const original = join(dir, "source.bin");
  await writeFile(original, "original");
  expect((await stat(file.path)).blocks).toBeGreaterThan(0);
  await reconcileTransfers(dir);
  const release = protectDownload("media://inbound/" + file.id, true)!;
  await reconcileTransfers(dir, future());
  expect((await stat(file.path)).size).toBe(1024 * 1024);
  release();
  await reconcileTransfers(dir, future());
  await expect(stat(file.path)).rejects.toMatchObject({ code: "ENOENT" });
  expect((await stat(kept.path)).size).toBe(1024 * 1024);
  expect(await readFile(other, "utf8")).toBe("legacy");
  expect(await readFile(original, "utf8")).toBe("original");
  await reconcileTransfers(dir, future());
});

it("rolls back a partially published document batch on validation failure", async () => {
  await expect(withTransfer("document", async writer => {
    await writer(bytes(), "application/octet-stream", "inbound", 1024 * 1024, "fixture.bin");
    throw new Error("validation");
  })).rejects.toThrow("validation");
  expect(await readdir(join(dir, "media/inbound"))).toEqual([]);
});

it("recovers a dead writer from disk, never a live writer or replaced file", async () => {
  const file = await save("download");
  const journal = join(dir, "baumus-msgraph-transfers-v1");
  const path = join(journal, (await readdir(journal))[0]);
  const receipt = JSON.parse(await readFile(path, "utf8"));
  receipt.status = "writing";
  await writeFile(path, JSON.stringify(receipt));
  await reconcileTransfers(dir, future());
  expect((await stat(file.path)).size).toBe(1024 * 1024);
  receipt.pid = 99999999;
  await writeFile(path, JSON.stringify(receipt));
  await reconcileTransfers(dir);
  await expect(stat(file.path)).rejects.toMatchObject({ code: "ENOENT" });
  const changed = await save("download");
  await writeFile(changed.path, "replacement");
  await reconcileTransfers(dir, future());
  expect(await readFile(changed.path, "utf8")).toBe("replacement");
});
