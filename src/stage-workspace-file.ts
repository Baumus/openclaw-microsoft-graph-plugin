import { execFile } from "node:child_process";
import { createHash, randomUUID } from "node:crypto";
import { constants } from "node:fs";
import { lstat, mkdir, open, readFile, readdir, readlink, realpath, statfs } from "node:fs/promises";
import { hostname } from "node:os";
import { basename, dirname, join, resolve } from "node:path";
import { root as secureRoot, type OpenResult } from "@openclaw/fs-safe";
import { saveMediaStream } from "openclaw/plugin-sdk/media-store";
import { sanitizeAttachmentName } from "./attachment-download.js";
import { ONEDRIVE_WRITE_MAX_BYTES, validTransferContentType } from "./graph.js";

import { QUOTA_LOCK_ATTEMPTS } from "./staging-lock-limits.js";

type WorkspaceStagingPhase = "source_open" | "owner_init" | "quota_reserve" | "media_save" | "receipt_validate" | "quota_publish";

export class WorkspaceStagingError extends Error {
  readonly category: string;
  constructor(readonly phase: WorkspaceStagingPhase, error: unknown) {
    super("workspace_file_unavailable");
    const code = error && typeof error === "object" ? (error as { code?: unknown }).code : undefined;
    this.category = typeof code === "string" && [
      "ENOENT", "EEXIST", "EACCES", "ENOSPC", "not-found", "path-mismatch",
      "symlink-not-allowed", "hardlink-not-allowed",
    ].includes(code) ? code : "other";
  }
}

const CHUNK_BYTES = 4 * 1024 * 1024;
export const WORKSPACE_STAGING_QUOTA_BYTES = 128 * 1024 * 1024;
const WORKSPACE_STAGING_FILE_MAX_BYTES = 64 * 1024 * 1024;
const MAX_WORKSPACE_STAGING_RESERVATIONS = 64;
const STAGING_NAMESPACE = "baumus-msgraph-workspace-staging";
const STAGING_SUBDIR = `inbound/${STAGING_NAMESPACE}`;
const STALE_STAGING_AGE_MS = 8 * 24 * 60 * 60_000;
const RECONCILIATION_INTERVAL_MS = 60 * 60_000;
const OWNER_FILE = ".workspace-staging-owner";
const QUOTA_LOCK = ".workspace-staging-quota-lock";
const LOCK_OWNER = ".workspace-staging-lock-owner";
const RESERVATION_FILE = /^\.workspace-staging-reservation-([0-9a-f-]{36})$/;
const RUN_ID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/;
const STAGED_FILE = /^(?:[\p{L}\p{N}._-]{1,60}---)?[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}(?:\.[a-z0-9]{1,16})?$/u;
const STAGED_TEMP = /^\.[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}\.[0-9]+\.[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}\.tmp$/;
function systemText(file: string, args: string[]): Promise<string | undefined> {
  return new Promise((done) => {
    execFile(file, args, { encoding: "utf8", timeout: 1_000, maxBuffer: 4_096 }, (error, stdout) => {
      const value = !error && typeof stdout === "string" ? stdout.trim() : "";
      done(value || undefined);
    });
  });
}

const pidNamespace = process.platform === "darwin"
  ? Promise.resolve("platform:darwin")
  : readlink("/proc/self/ns/pid").catch(() => undefined);
const bootId = process.platform === "darwin"
  ? systemText("/usr/sbin/sysctl", ["-n", "kern.boottime"]).then((value) => {
      const seconds = /\bsec\s*=\s*(\d+)/.exec(value ?? "")?.[1];
      return seconds ? `darwin:${seconds}` : undefined;
    })
  : readFile("/proc/sys/kernel/random/boot_id", "utf8").then((value) => value.trim(), () => undefined);

async function processStart(pid: number): Promise<string | undefined> {
  const stat = await readFile(`/proc/${pid}/stat`, "utf8").catch(() => undefined);
  const fields = stat?.slice(stat.lastIndexOf(")") + 2).trim().split(/\s+/);
  if (fields?.length && fields.length > 19 && /^\d+$/.test(fields[19])) return fields[19];
  if (process.platform !== "darwin" || !Number.isSafeInteger(pid) || pid <= 0) return undefined;
  const value = await systemText("/bin/ps", ["-o", "lstart=", "-p", String(pid)]);
  return value ? createHash("sha256").update(`darwin:${value}`).digest("hex") : undefined;
}

function validProcessStart(value: unknown): value is string {
  return typeof value === "string" && (/^\d+$/.test(value) || /^[0-9a-f]{64}$/.test(value));
}

export async function workspaceStagingProcessIdentity(pid = process.pid) {
  return { pidNamespace: await pidNamespace, bootId: await bootId, processStart: await processStart(pid) };
}

async function stagingAncestors(stateDir: string): Promise<boolean> {
  const suppliedRoot = resolve(stateDir);
  const supplied = await lstat(suppliedRoot).catch((error: NodeJS.ErrnoException) => {
    if (error.code === "ENOENT") return undefined;
    throw error;
  });
  if (!supplied) return false;
  if (!supplied.isDirectory() || supplied.isSymbolicLink()) throw new Error("workspace_staging_namespace_invalid");
  const canonicalRoot = await realpath(suppliedRoot);
  const canonical = await lstat(canonicalRoot);
  if (!canonical.isDirectory() || canonical.dev !== supplied.dev || canonical.ino !== supplied.ino)
    throw new Error("workspace_staging_namespace_invalid");
  const path = join(canonicalRoot, "media", STAGING_SUBDIR);
  const parts: string[] = [canonicalRoot];
  for (let current = path; current !== canonicalRoot; current = dirname(current)) {
    if (current === dirname(current)) throw new Error("workspace_staging_namespace_invalid");
    parts.push(current);
  }
  for (const part of parts) {
    const entry = await lstat(part).catch((error: NodeJS.ErrnoException) => {
      if (error.code === "ENOENT") return undefined;
      throw error;
    });
    if (!entry) return false;
    if (!entry.isDirectory() || entry.isSymbolicLink()) throw new Error("workspace_staging_namespace_invalid");
  }
  return true;
}

async function quotaUsage(directory: string): Promise<{ bytes: number; count: number }> {
  const usage = { bytes: 0, count: 0 };
  async function walk(path: string, depth: number): Promise<void> {
    // Cleanup can remove an entry after readdir: absent bytes consume no quota.
    // Reservations and publication remain serialized by the existing quota lock.
    const entries = await readdir(path, { withFileTypes: true }).catch((error: NodeJS.ErrnoException) => {
      if (depth > 0 && error.code === "ENOENT") return [];
      throw error;
    });
    for (const entry of entries) {
      if (depth === 0 && !RUN_ID.test(entry.name)) {
        if (entry.name === QUOTA_LOCK) continue;
        throw new Error("workspace_staging_quota_exceeded");
      }
      if (depth === 1 && entry.name === OWNER_FILE) continue;
      const file = join(path, entry.name);
      const info = await lstat(file).catch((error: NodeJS.ErrnoException) => {
        if (error.code === "ENOENT") return undefined;
        throw error;
      });
      if (!info) continue;
      if (info.isSymbolicLink() || (info.isFile() && info.nlink !== 1)) throw new Error("workspace_staging_quota_exceeded");
      if (info.isDirectory() && depth < 2) {
        if (depth === 1) usage.count++;
        await walk(file, depth + 1);
      }
      else if (info.isFile() && depth > 0) {
        if (depth === 1 && RESERVATION_FILE.test(entry.name)) {
          if (info.size > 64) throw new Error("workspace_staging_quota_exceeded");
          const content = await readFile(file, "utf8").catch((error: NodeJS.ErrnoException) => {
            if (error.code === "ENOENT") return undefined;
            throw error;
          });
          if (content === undefined) continue;
          const value: unknown = JSON.parse(content);
          if (!Number.isSafeInteger(value) || (value as number) < 0 || (value as number) > ONEDRIVE_WRITE_MAX_BYTES) throw new Error("workspace_staging_quota_exceeded");
          usage.bytes += value as number;
        } else usage.bytes += info.size;
        usage.count++;
      } else throw new Error("workspace_staging_quota_exceeded");
      if (!Number.isSafeInteger(usage.bytes) || usage.count > MAX_WORKSPACE_STAGING_RESERVATIONS)
        throw new Error("workspace_staging_quota_exceeded");
    }
  }
  await walk(directory, 0);
  return usage;
}

type LockIdentity = { dev: number | bigint; ino: number | bigint };

class QuotaLockChanged extends Error {
  constructor() { super("workspace_staging_namespace_invalid"); }
}

async function checkedLock(stateDir: string, identity: LockIdentity): Promise<ReturnType<typeof secureRoot>> {
  if (!await stagingAncestors(stateDir)) throw new Error("workspace_staging_namespace_invalid");
  const directory = join(resolve(stateDir), "media", STAGING_SUBDIR);
  const lock = join(directory, QUOTA_LOCK);
  const current = await lstat(lock);
  if (!current.isDirectory() || current.isSymbolicLink()) throw new Error("workspace_staging_namespace_invalid");
  if (current.dev !== identity.dev || current.ino !== identity.ino) throw new QuotaLockChanged();
  return secureRoot(lock, { symlinks: "reject", hardlinks: "reject" });
}

async function removeLock(stateDir: string, identity: LockIdentity, token?: string): Promise<void> {
  const lock = await checkedLock(stateDir, identity);
  if (token) {
    const owner = await lock.open(LOCK_OWNER, { symlinks: "reject", hardlinks: "reject" });
    try {
      const marker = JSON.parse(await owner.handle.readFile({ encoding: "utf8" }));
      if (marker?.token !== token || owner.stat.nlink !== 1) throw new Error("workspace_staging_namespace_invalid");
    } finally { await owner.handle.close(); }
    await checkedLock(stateDir, identity);
    await lock.remove(LOCK_OWNER, { mutationSymlinks: "reject" });
  }
  await checkedLock(stateDir, identity);
  const namespace = await secureRoot(join(resolve(stateDir), "media", STAGING_SUBDIR), { symlinks: "reject", hardlinks: "reject" });
  await namespace.remove(QUOTA_LOCK, { mutationSymlinks: "reject" });
}

async function recoverQuotaLock(stateDir: string): Promise<void> {
  if (!await stagingAncestors(stateDir)) throw new Error("workspace_staging_namespace_invalid");
  const directory = join(resolve(stateDir), "media", STAGING_SUBDIR);
  const path = join(directory, QUOTA_LOCK);
  const identity = await lstat(path).catch((error: NodeJS.ErrnoException) => {
    if (error.code === "ENOENT") return undefined;
    throw error;
  });
  if (!identity) return;
  if (!identity.isDirectory() || identity.isSymbolicLink()) throw new Error("workspace_staging_namespace_invalid");
  const lock = await checkedLock(stateDir, identity);
  const entries = await lock.list(".").catch(async (error: NodeJS.ErrnoException) => {
    if (error.code !== "path-mismatch") throw error;
    if (!await stagingAncestors(stateDir)) throw new Error("workspace_staging_namespace_invalid");
    const current = await lstat(path).catch((failure: NodeJS.ErrnoException) => {
      if (failure.code === "ENOENT") return undefined;
      throw failure;
    });
    if (current && (!current.isDirectory() || current.isSymbolicLink())) throw error;
    return undefined;
  });
  if (!entries) return;
  if (entries.length > 1 || (entries.length === 1 && entries[0] !== LOCK_OWNER)) return;
  if (entries.length === 0) {
    const current = await lstat(path);
    if (current.dev !== identity.dev || current.ino !== identity.ino || !current.isDirectory()
      || Date.now() - Math.max(current.birthtimeMs, current.ctimeMs, current.mtimeMs) < STALE_STAGING_AGE_MS) return;
    await removeLock(stateDir, identity);
    return;
  }
  const owner = await lock.open(LOCK_OWNER, { symlinks: "reject", hardlinks: "reject" }).catch(() => undefined);
  if (!owner) return;
  let marker: { token?: unknown; pid?: unknown; host?: unknown; pidNamespace?: unknown; bootId?: unknown; processStart?: unknown };
  let original: string;
  try {
    if (!owner.stat.isFile() || owner.stat.nlink !== 1 || owner.stat.size > 512) return;
    original = await owner.handle.readFile({ encoding: "utf8" });
    marker = JSON.parse(original);
  } catch { return; }
  finally { await owner.handle.close(); }
  if (!marker || typeof marker.token !== "string" || !RUN_ID.test(marker.token)
    || !Number.isSafeInteger(marker.pid) || (marker.pid as number) <= 0 || typeof marker.host !== "string") return;
  if (marker.host !== hostname() || !marker.pidNamespace || marker.pidNamespace !== await pidNamespace) return;
  const currentBoot = await bootId;
  if (!currentBoot || typeof marker.bootId !== "string" || !marker.bootId) return;
  if (marker.bootId === currentBoot) {
    if (!validProcessStart(marker.processStart)) return;
    const currentStart = await processStart(marker.pid as number);
    if (currentStart === marker.processStart || (currentStart === undefined && processAlive(marker.pid as number))) return;
  }
  const current = await lstat(path);
  if (current.dev !== identity.dev || current.ino !== identity.ino || !current.isDirectory()) return;
  const stillOwner = await lock.open(LOCK_OWNER, { symlinks: "reject", hardlinks: "reject" });
  try {
    if (stillOwner.stat.dev !== owner.stat.dev || stillOwner.stat.ino !== owner.stat.ino
      || (await stillOwner.handle.readFile({ encoding: "utf8" })) !== original) return;
  } finally { await stillOwner.handle.close(); }
  await removeLock(stateDir, identity, marker.token);
}

async function withQuotaLock<T>(stateDir: string, action: (directory: string) => Promise<T>): Promise<T> {
  if (!await stagingAncestors(stateDir)) throw new Error("workspace_staging_namespace_invalid");
  const directory = join(resolve(stateDir), "media", STAGING_SUBDIR);
  const lock = join(directory, QUOTA_LOCK);
  for (let attempt = 0; attempt < QUOTA_LOCK_ATTEMPTS; attempt++) {
    try { await mkdir(lock); break; }
    catch (error) {
      if ((error as NodeJS.ErrnoException).code !== "EEXIST") throw error;
      await recoverQuotaLock(stateDir).catch((failure: NodeJS.ErrnoException) => {
        if (!(failure instanceof QuotaLockChanged) && failure.code !== "ENOENT" && failure.code !== "not-found") throw failure;
      });
      if (attempt === QUOTA_LOCK_ATTEMPTS - 1) throw new Error("workspace_staging_quota_exceeded");
      await new Promise((done) => setTimeout(done, 20));
    }
  }
  const identity = await lstat(lock);
  const token = randomUUID();
  let marked = false;
  try {
    const owned = await checkedLock(stateDir, identity);
    await owned.create(LOCK_OWNER, JSON.stringify({ token, pid: process.pid, host: hostname(), pidNamespace: await pidNamespace,
      bootId: await bootId, processStart: await processStart(process.pid) }), { private: true, mutationSymlinks: "reject" });
    marked = true;
    if (!await stagingAncestors(stateDir)) throw new Error("workspace_staging_namespace_invalid");
    return await action(directory);
  } finally {
    await removeLock(stateDir, identity, marked ? token : undefined);
  }
}

function processAlive(pid: number): boolean {
  try { process.kill(pid, 0); return true; }
  catch (error) { return (error as NodeJS.ErrnoException).code !== "ESRCH"; }
}

export async function stagingOwnerStatus(lease: { host?: unknown; pid?: unknown; pidNamespace?: unknown; bootId?: unknown; processStart?: unknown }) {
  const sameProcessScope = lease.host === hostname() && !!lease.pidNamespace && lease.pidNamespace === await pidNamespace;
  const currentBoot = await bootId;
  const knownBoot = sameProcessScope && typeof lease.bootId === "string" && !!lease.bootId && !!currentBoot;
  const sameBoot = knownBoot && lease.bootId === currentBoot;
  const oldBoot = knownBoot && !sameBoot;
  const knownOwner = sameBoot && validProcessStart(lease.processStart);
  const currentStart = knownOwner ? await processStart(lease.pid as number) : undefined;
  const ownerActive = (knownOwner && currentStart === lease.processStart)
    || (sameProcessScope && !oldBoot && currentStart === undefined && processAlive(lease.pid as number));
  const ownerGone = oldBoot || (knownOwner && (currentStart !== undefined || !processAlive(lease.pid as number)));
  return { ownerActive, ownerGone };
}

export type WorkspaceStagingLease = { cleanup(): Promise<void> };

export class WorkspaceStagingStore {
  readonly runId = randomUUID();
  private reservedBytes = 0;
  private reservations = 0;
  private readonly pending = new Map<string, { lease: WorkspaceStagingLease; timer: NodeJS.Timeout; sessionId?: string; toolName: string; onExpire: () => void; executing: boolean }>();
  private readonly starting = new Map<string, Promise<void>>();
  async waitForStartup(): Promise<void> { await Promise.all(this.starting.values()); }
  private readonly reconciling = new Map<string, NodeJS.Timeout>();
  private readonly owners = new Map<string, Promise<void>>();
  private readonly failedCleanups = new Set<WorkspaceStagingLease>();

  retryCleanup(lease: WorkspaceStagingLease): void { this.failedCleanups.add(lease); }

  async retryFailedCleanups(): Promise<void> {
    for (const lease of this.failedCleanups) {
      try { await lease.cleanup(); this.failedCleanups.delete(lease); }
      catch { this.failedCleanups.add(lease); }
    }
  }

  async ownRun(stateDir: string): Promise<void> {
    const key = resolve(stateDir);
    let owner = this.owners.get(key);
    if (!owner) {
      owner = (async () => {
        const directory = join(key, "media", STAGING_SUBDIR, this.runId);
        await stagingAncestors(key);
        const state = await secureRoot(key, { symlinks: "reject", hardlinks: "reject" });
        if (await lstat(directory).then(() => true, (error: NodeJS.ErrnoException) => { if (error.code === "ENOENT") return false; throw error; }))
          throw new Error("workspace_staging_namespace_invalid");
        await state.mkdir(`media/${STAGING_SUBDIR}/${this.runId}`, { mutationSymlinks: "reject", private: true });
        if (!await stagingAncestors(key)) throw new Error("workspace_staging_namespace_invalid");
        const identity = await lstat(directory);
        if (!identity.isDirectory() || identity.isSymbolicLink()) throw new Error("workspace_staging_namespace_invalid");
        const run = await secureRoot(directory, { symlinks: "reject", hardlinks: "reject" });
        await run.create(OWNER_FILE, JSON.stringify({ runId: this.runId, pid: process.pid, host: hostname(), pidNamespace: await pidNamespace, bootId: await bootId, processStart: await processStart(process.pid) }), { private: true, mutationSymlinks: "reject" });
        const current = await lstat(directory);
        if (current.dev !== identity.dev || current.ino !== identity.ino) throw new Error("workspace_staging_namespace_invalid");
      })();
      this.owners.set(key, owner);
      void owner.catch(() => { if (this.owners.get(key) === owner) this.owners.delete(key); });
    }
    await owner;
  }

  startReconciliation(stateDir: string, onFailure: (error: unknown) => void = () => undefined, recover?: (dir: string) => Promise<void>): void {
    const key = resolve(stateDir);
    if (this.reconciling.has(key)) return;
    const initial = Promise.all([
      reconcileWorkspaceStaging(key, this.runId).catch(onFailure),
      recover?.(key).catch(onFailure),
    ]).then(() => { this.starting.delete(key); });
    this.starting.set(key, initial);
    const timer = setInterval(() => {
      const activeDirectory = join(key, "media", STAGING_SUBDIR, this.runId);
      if (this.reservations) void open(activeDirectory, constants.O_RDONLY | constants.O_DIRECTORY | constants.O_NOFOLLOW).then(async (handle) => {
        try { await handle.utimes(new Date(), new Date()); }
        finally { await handle.close(); }
      }).catch(() => undefined);
      void this.retryFailedCleanups().catch(onFailure);
      void reconcileWorkspaceStaging(key, this.runId).catch(onFailure);
      void recover?.(key).catch(onFailure);
    }, RECONCILIATION_INTERVAL_MS);
    timer.unref();
    this.reconciling.set(key, timer);
  }

  reserve(size: number, sandbox = false): () => void {
    if (!Number.isSafeInteger(size) || size < 0 || this.reservations >= MAX_WORKSPACE_STAGING_RESERVATIONS || (sandbox ? size > ONEDRIVE_WRITE_MAX_BYTES : (size > WORKSPACE_STAGING_FILE_MAX_BYTES || size > WORKSPACE_STAGING_QUOTA_BYTES - this.reservedBytes))) throw new Error("workspace_staging_quota_exceeded");
    this.reservedBytes += size;
    this.reservations++;
    let released = false;
    return () => { if (!released) { released = true; this.reservedBytes -= size; this.reservations--; } };
  }

  async reserveShared(size: number, stateDir: string, sandbox = false): Promise<{ publish(): Promise<void>; release(): Promise<void> }> {
    const releaseLocal = this.reserve(size, sandbox);
    const name = `.workspace-staging-reservation-${randomUUID()}`;
    const runPath = join(resolve(stateDir), "media", STAGING_SUBDIR, this.runId);
    let created = false;
    try {
      await withQuotaLock(stateDir, async (directory) => {
        const usage = await quotaUsage(directory);
        const available = sandbox ? await statfs(directory, { bigint: true }).then(fs => fs.bavail * fs.bsize) : BigInt(WORKSPACE_STAGING_QUOTA_BYTES);
        if (BigInt(size) + BigInt(usage.bytes) > available || usage.count >= MAX_WORKSPACE_STAGING_RESERVATIONS)
          throw new Error("workspace_staging_quota_exceeded");
        const run = await secureRoot(runPath, { symlinks: "reject", hardlinks: "reject" });
        await run.create(name, String(size), { private: true, mutationSymlinks: "reject" });
        created = true;
      });
    } catch (error) {
      if (created) {
        const cleanup = { cleanup: async () => {
          await withQuotaLock(stateDir, async () => {
            const run = await secureRoot(runPath, { symlinks: "reject", hardlinks: "reject" });
            await run.remove(name, { mutationSymlinks: "reject" });
          });
          releaseLocal();
        } };
        await cleanup.cleanup().catch(() => this.retryCleanup(cleanup));
      } else releaseLocal();
      throw error;
    }
    let published = false;
    let removing: Promise<void> | undefined;
    const publish = () => removing ??= withQuotaLock(stateDir, async () => {
      const run = await secureRoot(runPath, { symlinks: "reject", hardlinks: "reject" });
      await run.remove(name, { mutationSymlinks: "reject" });
      published = true;
    }).catch((error) => { removing = undefined; throw error; });
    return {
      publish,
      release: async () => {
        if (!published) await publish();
        releaseLocal();
      },
    };
  }

  bind(toolCallId: string, toolName: string, lease: WorkspaceStagingLease, sessionId: string | undefined, onExpire: () => void): void {
    if (!toolCallId || this.pending.has(toolCallId)) throw new Error("approval_context_invalid_or_changed");
    const timer = setTimeout(() => { onExpire(); void this.cleanup(toolCallId).catch(() => undefined); }, 15 * 60_000);
    timer.unref();
    this.pending.set(toolCallId, { lease, timer, sessionId, toolName, onExpire, executing: false });
  }

  has(toolCallId: string): boolean { return this.pending.has(toolCallId); }

  beginExecution(toolCallId: string, toolName: string, sessionId?: string): void {
    const entry = this.pending.get(toolCallId);
    if (entry && entry.toolName === toolName && entry.sessionId === sessionId) {
      entry.executing = true;
      clearTimeout(entry.timer);
    }
  }

  async cleanup(toolCallId: string | undefined, toolName?: string, sessionId?: string): Promise<void> {
    if (!toolCallId) return;
    const entry = this.pending.get(toolCallId);
    if (!entry || (toolName && entry.toolName !== toolName) || (sessionId && entry.sessionId !== sessionId)) return;
    this.pending.delete(toolCallId);
    clearTimeout(entry.timer);
    try { await entry.lease.cleanup(); }
    catch (error) { this.retryCleanup(entry.lease); throw error; }
  }

  clearSession(sessionId: string): void {
    for (const [toolCallId, entry] of this.pending) if (entry.sessionId === sessionId && !entry.executing) {
      entry.onExpire();
      void this.cleanup(toolCallId).catch(() => undefined);
    }
  }
}

export async function reconcileWorkspaceStaging(stateDir: string, activeRunId?: string, now = Date.now()): Promise<void> {
  if (!await stagingAncestors(stateDir)) return;
  const directory = join(stateDir, "media", STAGING_SUBDIR);
  const namespace = await lstat(directory).catch((error: NodeJS.ErrnoException) => {
    if (error.code === "ENOENT") return undefined;
    throw error;
  });
  if (!namespace) return;
  if (!namespace.isDirectory() || namespace.isSymbolicLink()) throw new Error("workspace_staging_namespace_invalid");
  const namespaceRoot = await secureRoot(directory, { symlinks: "reject", hardlinks: "reject" });
  const failures: unknown[] = [];
  for (const entry of await namespaceRoot.list(".", { withFileTypes: true })) {
    if (!RUN_ID.test(entry.name) || entry.name === activeRunId || !entry.isDirectory) continue;
    const path = join(directory, entry.name);
    const identity = await lstat(path).catch(() => undefined);
    if (!identity?.isDirectory()) continue;
    try {
      const owner = await lstat(join(path, OWNER_FILE)).catch(() => undefined);
      if (!owner?.isFile() || owner.nlink !== 1 || owner.size > 512) continue;
      const run = await secureRoot(path, { symlinks: "reject", hardlinks: "reject" });
      const marker = await run.open(OWNER_FILE, { symlinks: "reject", hardlinks: "reject" });
      let lease: { runId?: unknown; pid?: unknown; host?: unknown; pidNamespace?: unknown; bootId?: unknown; processStart?: unknown };
      try { lease = JSON.parse(await marker.handle.readFile({ encoding: "utf8" })); }
      finally { await marker.handle.close(); }
      if (lease?.runId !== entry.name || !Number.isSafeInteger(lease.pid) || (lease.pid as number) <= 0 || typeof lease.host !== "string") continue;
      const { ownerActive, ownerGone } = await stagingOwnerStatus(lease);
      if (ownerActive || (!ownerGone && now - identity.mtimeMs < STALE_STAGING_AGE_MS)) continue;
      const current = await lstat(path);
      if (current.dev !== identity.dev || current.ino !== identity.ino
        || (!ownerGone && now - current.mtimeMs < STALE_STAGING_AGE_MS)) continue;
      if (!await stagingAncestors(stateDir)) throw new Error("workspace_staging_namespace_invalid");
      for (const file of await run.list(".", { withFileTypes: true })) {
        if (file.name === OWNER_FILE || (!STAGED_FILE.test(file.name) && !STAGED_TEMP.test(file.name) && !RESERVATION_FILE.test(file.name))) continue;
        if (file.isDirectory && STAGED_TEMP.test(file.name)) {
          const temporary = await lstat(join(path, file.name));
          if (!temporary.isDirectory()) continue;
          if (!await stagingAncestors(stateDir)) throw new Error("workspace_staging_namespace_invalid");
          await run.remove(file.name, { recursive: true, mutationSymlinks: "reject", maxEntries: 2048, maxDepth: 2 });
          continue;
        }
        if (!file.isFile) continue;
        const opened = await run.open(file.name, { symlinks: "reject", hardlinks: "reject" });
        try {
          if (!opened.stat.isFile() || opened.stat.nlink !== 1) continue;
        } finally { await opened.handle.close(); }
        if (!await stagingAncestors(stateDir)) throw new Error("workspace_staging_namespace_invalid");
        await run.remove(file.name, { mutationSymlinks: "reject" });
      }
      if ((await run.list(".")).length !== 1) continue;
      if (!await stagingAncestors(stateDir)) throw new Error("workspace_staging_namespace_invalid");
      await run.remove(OWNER_FILE, { mutationSymlinks: "reject" });
      const final = await lstat(path);
      if (final.dev === identity.dev && final.ino === identity.ino && final.isDirectory()) {
        if (!await stagingAncestors(stateDir)) throw new Error("workspace_staging_namespace_invalid");
        await namespaceRoot.remove(entry.name, { mutationSymlinks: "reject" }).catch((error: NodeJS.ErrnoException) => {
          if (error.code !== "ENOTEMPTY" && error.code !== "ENOENT" && error.code !== "not-empty") throw error;
        });
      }
    } catch (error) { failures.push(error); }
  }
  if (failures.length) throw new AggregateError(failures, "workspace_staging_reconciliation_failed");
}

const STORE_KEY = Symbol.for("@baumus/openclaw-microsoft-graph/workspace-staging");
export const workspaceStagingStore: WorkspaceStagingStore = ((globalThis as Record<symbol, unknown>)[STORE_KEY] as WorkspaceStagingStore | undefined)
  ?? ((globalThis as Record<symbol, unknown>)[STORE_KEY] = new WorkspaceStagingStore()) as WorkspaceStagingStore;
const EXTENSION_CONTENT_TYPES: Readonly<Record<string, string>> = {
  pdf: "application/pdf", txt: "text/plain", md: "text/markdown", csv: "text/csv", html: "text/html",
  json: "application/json", png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif",
  doc: "application/msword", ppt: "application/vnd.ms-powerpoint",
  docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  pptx: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
  webm: "video/webm",
};

export function workspaceFileContentType(relativePath: string): string {
  const extension = /\.([A-Za-z0-9]+)$/.exec(relativePath)?.[1]?.toLowerCase();
  return (extension && EXTENSION_CONTENT_TYPES[extension]) || "application/octet-stream";
}

export function validateWorkspaceRelativeFilePath(value: unknown): string {
  if (typeof value !== "string" || !value || value.length > 1024
    || value.startsWith("/") || /[\\\u0000-\u001f\u007f]/.test(value)
    || value.split("/").some((part) => !part || part === "." || part === "..")) {
    throw new Error("invalid_workspace_relative_path");
  }
  return value;
}

/** Copy a caller-owned workspace file into the host's private inbound store. No Graph access. */
export async function stageWorkspaceFile(
  workspaceDir: string | undefined,
  sourceRelativePath: unknown,
  contentType = "application/octet-stream",
  save: typeof saveMediaStream = saveMediaStream,
  signal?: AbortSignal,
  store = workspaceStagingStore,
  stateDir?: string,
) {
  const relativePath = validateWorkspaceRelativeFilePath(sourceRelativePath);
  if (typeof workspaceDir !== "string" || !workspaceDir) throw new Error("workspace_context_unavailable");
  if (!validTransferContentType(contentType)) throw new Error("invalid_content_type");
  let opened: OpenResult | undefined;
  try {
    signal?.throwIfAborted();
    const workspace = await secureRoot(workspaceDir, { symlinks: "reject", hardlinks: "reject" });
    opened = await workspace.open(relativePath, { symlinks: "reject", hardlinks: "reject" });
    const initial = opened.stat;
    if (!initial.isFile() || !Number.isSafeInteger(initial.size) || initial.size < 0) throw new Error("invalid_workspace_file");
    if (initial.size > ONEDRIVE_WRITE_MAX_BYTES) throw new Error("provider_file_too_large");
    const sameIdentity = (current: typeof initial) => current.isFile()
      && current.dev === initial.dev && current.ino === initial.ino
      && current.size === initial.size && current.mtimeMs === initial.mtimeMs
      && current.ctimeMs === initial.ctimeMs && current.nlink === initial.nlink;
    async function* chunks() {
      for (let offset = 0; offset < initial.size;) {
        signal?.throwIfAborted();
        const length = Math.min(CHUNK_BYTES, initial.size - offset);
        const buffer = Buffer.allocUnsafe(length);
        const { bytesRead } = await opened!.handle.read(buffer, 0, length, offset);
        if (bytesRead !== length) throw new Error("workspace_file_changed");
        offset += bytesRead;
        yield buffer;
      }
      if (!sameIdentity(await opened!.handle.stat())) throw new Error("workspace_file_changed");
    }
    return await stageUploadStream({ name: basename(relativePath), size: initial.size, chunks }, workspaceDir, contentType, save, signal, store, stateDir);
  } catch (error) {
    if (error instanceof WorkspaceStagingError || error instanceof DOMException || (error instanceof Error && ["provider_file_too_large", "workspace_staging_quota_exceeded", "workspace_file_changed"].includes(error.message))) throw error;
    throw new WorkspaceStagingError("source_open", error);
  } finally {
    await opened?.handle.close().catch(() => undefined);
  }
}

export async function stageUploadStream(
  source: { name: string; size: number; chunks(): AsyncIterable<Uint8Array> },
  workspaceDir: string,
  contentType = "application/octet-stream",
  save: typeof saveMediaStream = saveMediaStream,
  signal?: AbortSignal,
  store = workspaceStagingStore,
  stateDir?: string,
  sandbox = false,
) {
  if (!validTransferContentType(contentType)) throw new Error("invalid_content_type");
  if (!Number.isSafeInteger(source.size) || source.size < 0 || source.size > ONEDRIVE_WRITE_MAX_BYTES) throw new Error("provider_file_too_large");
  let phase: WorkspaceStagingPhase = "source_open";
  let release: (() => Promise<void>) | undefined;
  let publish: (() => Promise<void>) | undefined;
  let lease: WorkspaceStagingLease | undefined;
  try {
    signal?.throwIfAborted();
    if (stateDir) {
      phase = "owner_init";
      await store.ownRun(stateDir);
      phase = "quota_reserve";
      const reservation = await store.reserveShared(source.size, stateDir, sandbox);
      release = reservation.release;
      publish = reservation.publish;
    } else {
      const releaseLocal = store.reserve(source.size);
      release = async () => { releaseLocal(); };
    }
    const hash = createHash("sha256");
    let count = 0;
    async function* chunks() {
      for await (const chunk of source.chunks()) {
        signal?.throwIfAborted();
        count += chunk.byteLength;
        if (count > source.size) throw new Error("workspace_file_changed");
        hash.update(chunk);
        yield chunk;
      }
      if (count !== source.size) throw new Error("workspace_file_changed");
    }
    const name = sanitizeAttachmentName(source.name);
    signal?.throwIfAborted();
    phase = "media_save";
    const saved = await save(chunks(), contentType, `${STAGING_SUBDIR}/${store.runId}`, ONEDRIVE_WRITE_MAX_BYTES, name, name);
    phase = "receipt_validate";
    const runPath = join(resolve(stateDir ?? workspaceDir), "media", STAGING_SUBDIR, store.runId);
    if (typeof saved.path !== "string" || dirname(saved.path) !== runPath || resolve(saved.path) !== saved.path
      || !await stagingAncestors(stateDir ?? workspaceDir)) throw new Error("workspace_file_unavailable");
    const savedName = basename(saved.path);
    if (savedName === "." || savedName === ".." || saved.path !== join(runPath, savedName)) throw new Error("workspace_file_unavailable");
    let identity: Awaited<ReturnType<typeof lstat>> | undefined;
    let cleaning: Promise<void> | undefined;
    lease = { cleanup: () => cleaning ??= (async () => {
      if (!await stagingAncestors(stateDir ?? workspaceDir)) throw new Error("workspace_staging_namespace_invalid");
      const staging = await secureRoot(runPath, { symlinks: "reject", hardlinks: "reject" });
      const current = await staging.open(savedName, { symlinks: "reject", hardlinks: "reject" }).catch(() => undefined);
      if (!current) {
        const remaining = await lstat(saved.path).catch((error: NodeJS.ErrnoException) => {
          if (error.code === "ENOENT") return undefined;
          throw error;
        });
        if (remaining) throw new Error("workspace_file_unavailable");
        await release!();
        return;
      }
      try {
        if (!identity) throw new Error("workspace_file_unavailable");
        if (current.stat.dev !== identity.dev || current.stat.ino !== identity.ino || current.stat.nlink !== 1) {
          await release!();
          return;
        }
      } finally { await current.handle.close(); }
      await staging.remove(savedName, { mutationSymlinks: "reject" });
      await release!();
    })().catch((error) => { cleaning = undefined; throw error; }) };
    identity = await lstat(saved.path);
    if (typeof saved.id !== "string" || saved.id !== savedName) throw new Error("workspace_file_unavailable");
    if (!identity.isFile() || identity.nlink !== 1 || identity.size !== saved.size) throw new Error("workspace_file_unavailable");
    signal?.throwIfAborted();
    if (saved.size !== source.size || count !== source.size) throw new Error("workspace_file_changed");
    phase = "quota_publish";
    await publish?.();
    return { sourceMediaUri: `media://${STAGING_SUBDIR}/${store.runId}/${saved.id}`, sourceSha256: hash.digest("hex"), sourceByteSize: saved.size, lease };
  } catch (error) {
    if (lease) await lease.cleanup().catch(() => store.retryCleanup(lease!));
    else if (release) await release().catch(() => store.retryCleanup({ cleanup: release! }));
    if (error instanceof DOMException && error.name === "AbortError") throw error;
    if (error instanceof Error && ["provider_file_too_large", "workspace_staging_quota_exceeded", "workspace_file_changed"].includes(error.message)) throw error;
    throw new WorkspaceStagingError(phase, error);
  }
}
