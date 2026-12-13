import { root } from "@openclaw/fs-safe";
import { mkdtemp, readdir, readFile, rename, rm, stat, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { setResolvePluginStateDir } from "./plugin-state.js";
import { registerDocumentSetup } from "./document-setup.js";
import { transferStorage, protectDownload, reconcileTransfers, withTransfer } from "./transfer-cleanup.js";

let dir: string;
beforeEach(async () => {
  dir = await mkdtemp(join(tmpdir(), "graph-transfer-test-"));
  vi.stubEnv("OPENCLAW_STATE_DIR", dir);
  setResolvePluginStateDir(() => dir);
});
afterEach(async () => {
  vi.restoreAllMocks();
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
  expect(await transferStorage()).toMatchObject({ usedBytes: 1048576, reclaimedBytes: 0 });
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
  expect(await transferStorage()).toMatchObject({ usedBytes: 0, reclaimedBytes: 1048576 });
});

it("rolls back a partially published document batch on validation failure", async () => {
  await expect(withTransfer("document", async writer => {
    await writer(bytes(), "application/octet-stream", "inbound", 1024 * 1024, "fixture.bin");
    throw new Error("validation");
  })).rejects.toThrow("validation");
  expect(await readdir(join(dir, "media/inbound"))).toEqual([]);
  expect(await transferStorage()).toEqual({ usedBytes: 0, reclaimedBytes: 1048576, lastSuccessAt: null });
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

const journal = () => join(dir, "baumus-msgraph-transfers-v1");
type State = Awaited<ReturnType<typeof root>>;
const prototype = async (): Promise<State> => Object.getPrototypeOf(await root(dir));

it.each([false, true])("restores a swap after validation without overwriting a new arrival (collision=%s)", async collision => {
  const file = await save("download");
  const proto = await prototype();
  const move = proto.move;
  const [batch] = await readdir(journal());
  const held = join(journal(), batch + ".0");
  vi.spyOn(proto, "move").mockImplementationOnce(async function (this: State, from, to, options) {
    await rename(file.path, join(dir, "original"));
    await writeFile(file.path, Buffer.alloc(1024 * 1024, 42));
    await move.call(this, from, to, options);
    if (collision) await writeFile(file.path, "new arrival");
  });
  if (collision) {
    await expect(reconcileTransfers(dir, future())).rejects.toThrow("transfer_cleanup_deferred");
    expect(await readFile(file.path, "utf8")).toBe("new arrival");
    expect((await readFile(held))[0]).toBe(42);
    await rename(file.path, join(dir, "arrival"));
  }
  await reconcileTransfers(dir, future());
  expect((await readFile(file.path))[0]).toBe(42);
  await expect(stat(held)).rejects.toMatchObject({ code: "ENOENT" });
});

it("serializes late pins with removal and never unlinks a new inbound file", async () => {
  const file = await save("download");
  const uri = "media://inbound/" + file.id;
  const proto = await prototype();
  const remove = proto.remove;
  vi.spyOn(proto, "remove").mockImplementationOnce(async function (this: State, path, options) {
    await writeFile(file.path, "new inbound", { flag: "wx" });
    expect(() => protectDownload(uri)).toThrow("transfer_cleanup_in_progress");
    expect(() => protectDownload(uri, true)).toThrow("transfer_cleanup_in_progress");
    await remove.call(this, path, options);
  });
  await reconcileTransfers(dir, future());
  expect(await readFile(file.path, "utf8")).toBe("new inbound");
  protectDownload(uri)!();
});

it("releases a failed reservation and recovers a claimed file after interruption", async () => {
  const file = await save("download");
  const uri = "media://inbound/" + file.id;
  const proto = await prototype();
  const [batch] = await readdir(journal());
  const held = join(journal(), batch + ".0");
  vi.spyOn(proto, "remove").mockRejectedValueOnce(new Error("interrupted"));
  await expect(reconcileTransfers(dir, future())).rejects.toThrow("transfer_cleanup_deferred");
  expect((await stat(held)).size).toBe(1024 * 1024);
  expect(await transferStorage()).toEqual({ usedBytes: 1048576, reclaimedBytes: 0, lastSuccessAt: null });
  await writeFile(file.path, "replacement");
  const release = protectDownload(uri)!;
  try {
    await reconcileTransfers(dir, future());
    expect((await stat(held)).size).toBe(1024 * 1024);
  } finally { release(); }
  await reconcileTransfers(dir, future());
  expect(await readdir(journal())).toEqual([]);
  expect(await readFile(file.path, "utf8")).toBe("replacement");
});

it("reports only current verified bytes on admin status, even on unsupported hosts", async () => {
  const api = { registerGatewayMethod: vi.fn() };
  registerDocumentSetup(api, async () => ({ supported: false, hardenedAvailable: false }));
  const [, handler, scope] = api.registerGatewayMethod.mock.calls[0];
  expect(scope).toEqual({ scope: "operator.admin" });
  async function status() {
    const respond = vi.fn();
    await handler({ params: { action: "status" }, respond });
    return respond.mock.calls[0][1].storage;
  }
  const file = await save("download");
  const path = join(journal(), (await readdir(journal()))[0]);
  const batch = JSON.parse(await readFile(path, "utf8"));
  batch.files.push(batch.files[0]);
  await writeFile(path, JSON.stringify(batch));
  expect(await status()).toEqual({ usedBytes: 1048576, reclaimedBytes: 0, lastSuccessAt: null });
  await writeFile(file.path, "replacement");
  expect((await status()).usedBytes).toBe(0);
  await rm(file.path);
  const now = future();
  await reconcileTransfers(dir, now);
  expect(await status()).toEqual({ usedBytes: 0, reclaimedBytes: 0, lastSuccessAt: now });
  setResolvePluginStateDir(() => { throw Error(dir); });
  expect(await status()).toEqual({ usedBytes: null, reclaimedBytes: null, lastSuccessAt: null });
});

it("persists partial progress without advancing a failed sweep or double counting on retry", async () => {
  await save("download");
  await save("download");
  const first = Date.now();
  await reconcileTransfers(dir, first);
  const proto = await prototype();
  const remove = proto.remove;
  let claims = 0;
  vi.spyOn(proto, "remove").mockImplementation(async function (this: State, path, options) {
    if (path.endsWith(".0") && ++claims === 2) throw Error("interrupted");
    await remove.call(this, path, options);
  });
  const now = future();
  await expect(reconcileTransfers(dir, now)).rejects.toThrow("transfer_cleanup_deferred");
  vi.resetModules();
  const restarted = await import("./transfer-cleanup.js");
  expect(await restarted.transferStorage()).toEqual({ usedBytes: 1048576, reclaimedBytes: 1048576, lastSuccessAt: first });
  await restarted.reconcileTransfers(dir, now + 1);
  await restarted.reconcileTransfers(dir, now + 2);
  expect(await restarted.transferStorage()).toEqual({ usedBytes: 0, reclaimedBytes: 2097152, lastSuccessAt: now + 2 });
});

it("does not present unreadable evidence as empty storage", async () => {
  await save("download");
  await writeFile(join(journal(), (await readdir(journal()))[0]), "{");
  await writeFile(join(dir, "baumus-msgraph-transfer-storage-v1.json"), "invalid");
  expect(await transferStorage()).toEqual({ usedBytes: null, reclaimedBytes: null, lastSuccessAt: null });
});

it("serializes concurrent failed-transfer cleanup without losing increments", async () => {
  await Promise.all([1, 2, 3].map(async size => {
    await expect(withTransfer("document", async writer => {
      async function* data() { yield Buffer.alloc(size); }
      await writer(data(), "application/octet-stream", "inbound", 1024, "fixture.bin");
      throw Error("rollback");
    })).rejects.toThrow("rollback");
  }));
  expect(await transferStorage()).toEqual({ usedBytes: 0, reclaimedBytes: 6, lastSuccessAt: null });
});

it("keeps an uncertain cumulative total unknown after interrupted accounting", async () => {
  await save("download");
  const proto = await prototype();
  const write = proto.write;
  let writes = 0;
  vi.spyOn(proto, "write").mockImplementation(async function (this: State, path, data, options) {
    if (++writes === 2) throw Error("interrupted");
    await write.call(this, path, data, options);
  });
  const now = future();
  await expect(reconcileTransfers(dir, now)).rejects.toThrow("transfer_cleanup_deferred");
  expect(await transferStorage()).toEqual({ usedBytes: 0, reclaimedBytes: null, lastSuccessAt: null });
  await reconcileTransfers(dir, now + 1);
  expect(await transferStorage()).toEqual({ usedBytes: 0, reclaimedBytes: null, lastSuccessAt: now + 1 });
});
