import { randomUUID } from "node:crypto";
import { hostname } from "node:os";
import { basename, resolve } from "node:path";
import { root } from "@openclaw/fs-safe";
import { saveMediaStream, type SavedMedia } from "openclaw/plugin-sdk/media-store";
import { stagingOwnerStatus, workspaceStagingProcessIdentity } from "./stage-workspace-file.js";
import { getResolvePluginStateDir } from "./plugin-state.js";

const JOURNAL = "baumus-msgraph-transfers-v1";
const DAY = 24 * 60 * 60_000;
const secure = { symlinks: "reject", hardlinks: "reject" } as const;
const mutation = { private: true, mutationSymlinks: "reject" } as const;
const uuid = /^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/;
type Receipt = { id: string; identity: string };
type RecordV1 = {
  batch: string; pid: number; host: string; created: number;
  files: Receipt[]; status: "writing" | "download" | "failed";
} & Awaited<ReturnType<typeof workspaceStagingProcessIdentity>>;
type State = Awaited<ReturnType<typeof root>>;

const pinKey = Symbol.for("@baumus/openclaw-microsoft-graph/transfer-pins");
const globals = globalThis as Record<symbol, unknown>;
const pins = (globals[pinKey] ??= new Map()) as Map<string, Set<symbol>>;

// Approval admission has a bounded lifetime. Execution holds an independent
// reference through the final provider read, even across repeated imports.
export function protectDownload(uri: unknown, admission = false) {
  if (typeof uri !== "string" || !uri.startsWith("media://inbound/")) return;
  const id = uri.slice("media://inbound/".length);
  if (!validId(id)) return;
  const refs = pins.get(id) ?? new Set<symbol>();
  const token = Symbol();
  refs.add(token);
  pins.set(id, refs);
  const release = () => {
    refs.delete(token);
    if (!refs.size && pins.get(id) === refs) pins.delete(id);
  };
  if (admission) setTimeout(release, 15 * 60_000).unref();
  return release;
}

function validId(id: unknown): id is string {
  return typeof id === "string" && id.length <= 255 && basename(id) === id &&
    !/[\\/\x00-\x1f]/.test(id) && /(?:^|---)[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}(?:\.[^./]+)?$/.test(id);
}

async function identity(state: State, id: string) {
  const file = await state.open("media/inbound/" + id, secure);
  try {
    const s = await file.handle.stat({ bigint: true });
    if (!s.isFile() || s.nlink !== 1n) throw new Error("invalid_transfer_file");
    return [s.dev, s.ino, s.ctimeNs, s.size].join(":");
  } finally { await file.handle.close(); }
}

function missing(error: unknown) {
  return ["ENOENT", "not-found"].includes((error as NodeJS.ErrnoException)?.code ?? "");
}

async function reclaim(state: State, record: RecordV1) {
  for (const { id, identity: expected } of record.files) {
    if (pins.has(id)) return;
    try {
      if (await identity(state, id) !== expected || pins.has(id)) return;
      await state.remove("media/inbound/" + id, mutation);
    } catch (error) { if (!missing(error)) throw error; }
  }
  await state.remove(JOURNAL + "/" + record.batch, mutation);
}

// Never infer ownership from inbound filenames, directory age or user input.
export async function reconcileTransfers(dir: string, now = Date.now()) {
  const state = await root(dir, secure);
  const entries = await state.list(JOURNAL, { withFileTypes: true }).catch(error => {
    if (missing(error)) return [];
    throw error;
  });
  let failed = false;
  for (const entry of entries) {
    if (!entry.isFile || !uuid.test(entry.name)) continue;
    try {
      const file = await state.open(JOURNAL + "/" + entry.name, secure);
      let record: RecordV1;
      try {
        if (file.stat.size > 16384) continue;
        record = JSON.parse(await file.handle.readFile("utf8"));
      } finally { await file.handle.close(); }
      if (record?.batch !== entry.name || !Number.isSafeInteger(record.created) || record.created <= 0 ||
          !Number.isSafeInteger(record.pid) || record.pid <= 0 || !Array.isArray(record.files) ||
          !record.files.every(f => validId(f?.id) && typeof f.identity === "string")) continue;
      if (record.status === "writing") {
        const owner = await stagingOwnerStatus(record);
        if (!owner.ownerGone || owner.ownerActive) continue;
      } else if (record.status === "download") {
        if (now - record.created < DAY) continue;
      } else if (record.status !== "failed") continue;
      await reclaim(state, record);
    } catch (error) { if (!missing(error)) failed = true; }
  }
  if (failed) throw new Error("transfer_cleanup_deferred");
}

type Save = typeof saveMediaStream;
export async function withTransfer<T>(kind: "download" | "document", work: (save: Save) => Promise<T>): Promise<T> {
  const dir = getResolvePluginStateDir()?.();
  if (!dir) return work(saveMediaStream);
  const state = await root(dir, secure);
  await state.mkdir(JOURNAL, mutation);
  const record: RecordV1 = {
    batch: randomUUID(), pid: process.pid, host: hostname(), created: Date.now(),
    ...await workspaceStagingProcessIdentity(), status: "writing", files: [],
  };
  const path = JOURNAL + "/" + record.batch;
  await state.create(path, JSON.stringify(record), mutation);
  const persist = () => state.write(path, JSON.stringify(record), mutation);
  const save: Save = async (...args): Promise<SavedMedia> => {
    const saved = await saveMediaStream(...args);
    if (!validId(saved.id) || saved.path !== resolve(dir, "media/inbound", saved.id))
      throw new Error("invalid_transfer_file");
    record.files.push({ id: saved.id, identity: await identity(state, saved.id) });
    await persist();
    return saved;
  };
  try {
    const result = await work(save);
    if (kind === "document") await state.remove(path, mutation);
    else {
      record.created = Date.now();
      record.status = "download";
      await persist();
    }
    return result;
  } catch (error) {
    record.status = "failed";
    await persist().catch(() => undefined);
    await reclaim(state, record).catch(() => undefined);
    throw error;
  }
}
