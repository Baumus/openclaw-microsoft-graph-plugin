import { it, vi, expect } from "vitest";
import { mkdtempSync, rmSync, realpathSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { installedStorage, manageOneDriveSearchStorage as storage } from "./onedrive-search-storage.js";
import { catalogWorker } from "./catalog-worker.js";

vi.mock("./onedrive-search-tpm.js", () => ({tpmCredential: () => undefined}));

it("purges revoked storage on startup without search and preserves a sibling", async () => {
  const stateDir = realpathSync(mkdtempSync(join(process.platform === "linux" ? "/tmp" : tmpdir(), "catalog-revoke-")));
  const revoked = {stateDir, account:"@legacy", root:"old", agent:"main"};
  const sibling = {...revoked, root:"active"};
  vi.useFakeTimers();
  const worker = catalogWorker(() => [sibling], () => "valid", async () => ({state:"failed"}), () => ({stateDir, scopes:[sibling]}));
  try {
    for (const scope of [revoked,sibling]) expect(storage(scope,"enable").status).toBe("enabled");
    const before = installedStorage(revoked);
    const kept = installedStorage(sibling);
    worker.service.start();
    await vi.advanceTimersByTimeAsync(1100);
    expect(kept.current()).toBe(true);
    expect(storage(revoked,"status").status).toBe("disabled");
    expect(before.current()).toBe(false);
  } finally {
    await worker.service.stop();
    vi.useRealTimers();
    rmSync(stateDir,{recursive:true,force:true});
  }
});

it("cancels a pending page, fences a failed purge and retries before regrant", async () => {
  const {writeFileSync,unlinkSync,existsSync} = await import("node:fs");
  const stateDir = realpathSync(mkdtempSync(join(process.platform === "linux" ? "/tmp" : tmpdir(), "catalog-revoke-")));
  const scope = {stateDir, account:"@legacy", root:"scope", agent:"main"};
  let allowed = true;
  let release!: () => void;
  let late: boolean | undefined;
  let aborted = false;
  const authority = () => ({stateDir, scopes:allowed ? [scope] : []});
  const first = catalogWorker(() => [], () => "same", async (_, signal, current) => {
    signal.addEventListener("abort", () => { aborted = true; });
    await new Promise<void>(resolve => { release = resolve; });
    late = current();
    return {state:"failed"};
  }, authority);
  const next = catalogWorker(() => [], () => "same", async () => ({state:"failed"}), authority);
  vi.useFakeTimers();
  try {
    first.service.start();
    await vi.advanceTimersByTimeAsync(1050);
    const old = installedStorage(scope);
    const obstacle = join(old.directory,"unexpected");
    writeFileSync(obstacle,"untouched");
    allowed = false;
    await vi.advanceTimersByTimeAsync(1000);
    expect(aborted).toBe(true);
    expect(old.current()).toBe(false);
    expect(existsSync(obstacle)).toBe(true);
    expect(first.health(scope).state).toBe("failed");
    release();
    await first.service.stop();
    expect(late).toBe(false);
    allowed = true;
    expect(storage(scope,"enable").status).toBe("unavailable");
    unlinkSync(obstacle);
    next.service.start();
    await vi.advanceTimersByTimeAsync(1050);
    expect(installedStorage(scope).key.equals(old.key)).toBe(false);
  } finally {
    release?.();
    await first.service.stop();
    await next.service.stop();
    vi.useRealTimers();
    rmSync(stateDir,{recursive:true,force:true});
  }
});

it("blocks unknown authority and preserves data across transient failure", async () => {
  const stateDir = realpathSync(mkdtempSync(join(process.platform === "linux" ? "/tmp" : tmpdir(), "catalog-revoke-")));
  const scope = {stateDir, account:"@legacy", root:"scope", agent:"main"};
  let known = false;
  const build = vi.fn(async (): Promise<never> => { throw Error("timeout"); });
  const worker = catalogWorker(() => [], () => "same", build,
    () => known ? {stateDir, scopes:[scope]} : undefined);
  vi.useFakeTimers();
  try {
    expect(storage(scope,"enable").status).toBe("enabled");
    const old = installedStorage(scope);
    worker.service.start();
    await vi.advanceTimersByTimeAsync(1050);
    expect(build).not.toHaveBeenCalled();
    expect(old.current()).toBe(true);
    known = true;
    await vi.advanceTimersByTimeAsync(1050);
    expect(build).toHaveBeenCalledOnce();
    expect(old.current()).toBe(true);
  } finally {
    await worker.service.stop();
    vi.useRealTimers();
    rmSync(stateDir,{recursive:true,force:true});
  }
});
