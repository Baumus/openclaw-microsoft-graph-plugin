import { chmod, mkdir, mkdtemp, readdir, rm, symlink, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { managedSemanticEmbed, provisionSemanticRuntime, publishRuntime } from "./onedrive-semantic-setup.js";
import { runtimeDigest } from "./onedrive-semantic-integrity.js";
import { artifacts } from "./onedrive-semantic-release.js";

let root: string;
const request = vi.fn();
beforeEach(async () => {
  root = await mkdtemp(join(process.platform === "linux" ? "/tmp" : tmpdir(), "semantic-"));
  vi.stubGlobal("fetch", request.mockReset());
});
afterEach(async () => {
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
  await rm(root, { recursive: true, force: true });
});

it("never provisions on search, disable or an unsupported host", async () => {
  expect(await provisionSemanticRuntime(root, false)).toEqual({ ready: false, reason: "disabled" });
  await expect(managedSemanticEmbed(root)(["private synthetic"], new AbortController().signal))
    .rejects.toThrow(/^semantic_unavailable$/);
  vi.stubGlobal("process", Object.create(process, { arch: { value: "arm64" } }));
  expect(await provisionSemanticRuntime(root, true)).toEqual({ ready: false, reason: "unsupported_host" });
  expect(request).not.toHaveBeenCalled();
});

it("binds bytes and paths, rejecting added files and symlinks", async () => {
  const digest = () => runtimeDigest(root, new AbortController().signal);
  await writeFile(join(root, "python"), "abc");
  const original = await digest();
  await writeFile(join(root, "python"), "def");
  expect(await digest()).not.toBe(original);
  await writeFile(join(root, "python"), "abc");
  await mkdir(join(root, "extra"));
  expect(await digest()).not.toBe(original);
  await symlink("python", join(root, "alias"));
  await expect(digest()).rejects.toThrow();
});

const linux = it.runIf(process.platform === "linux" && process.arch === "x64");
linux.each(["redirect", "tamper", "interrupt"])("does not publish after %s or touch prior versions", async failure => {
  await mkdir(join(root, "semantic-previous"));
  await mkdir(join(root, ".install-orphan"));
  request.mockImplementation(() => {
    if (failure === "interrupt") throw Error("synthetic private URL");
    return failure === "redirect" ? Response.redirect("https://example.invalid/") : new Response("wrong bytes");
  });
  const result = await provisionSemanticRuntime(root, true);
  if (!result.ready && result.reason === "unsupported_host") return;
  expect(result).toEqual({ ready: false, reason: "download_failed" });
  expect(request).toHaveBeenCalledTimes(1);
  expect(request).toHaveBeenCalledWith(new URL(artifacts[0][1]), {
    signal: expect.any(AbortSignal), redirect: "manual", credentials: "omit", referrerPolicy: "no-referrer",
  });
  expect(await readdir(root)).toEqual([".install-orphan", "semantic-previous"]);
});

linux("refuses shared roots before download", async () => {
  await chmod(root, 0o770);
  expect(await provisionSemanticRuntime(root, true)).toMatchObject({ ready: false,
    reason: expect.stringMatching(/^(unsafe_storage|unsupported_host)$/) });
  expect(request).not.toHaveBeenCalled();
});

linux("concurrent scopes verify the winning installation and retain separate cancellation", async () => {
  const target = join(root, "runtime");
  const verify = vi.fn(async () => [[1]]);
  const scopes = [new AbortController(), new AbortController()];
  const dirs = await Promise.all(scopes.map(async () => {
    const dir = await mkdtemp(join(root, "payload-"));
    await writeFile(join(dir, "model"), "fixture");
    return dir;
  }));
  const reused = await Promise.all(scopes.map(({ signal }, i) =>
    publishRuntime(dirs[i]!, target, signal, verify)));
  expect(reused.sort()).toEqual([false, true]);
  expect(verify).toHaveBeenCalledTimes(1);
  expect(verify).toHaveBeenCalledWith(target, ["synthetic readiness check"], expect.any(AbortSignal));
  const other = await mkdtemp(join(root, "other-"));
  verify.mockRejectedValueOnce(Error("invalid"));
  await expect(publishRuntime(other, target, scopes[0]!.signal, verify)).rejects.toThrow("invalid");
  verify.mockImplementationOnce(async () => { scopes[0]!.abort(); return [[1]]; });
  await expect(publishRuntime(other, target, scopes[0]!.signal, verify)).rejects.toThrow();
  expect(scopes[1]!.signal.aborted).toBe(false);
  expect(await readdir(target)).toEqual(["model"]);
});

it("binds bytes beyond a digest chunk and honors cancellation", async () => {
  const file = join(root, "large");
  const data = Buffer.alloc(1024 * 1024 + 1);
  await writeFile(file, data);
  const controller = new AbortController();
  const original = await runtimeDigest(root, controller.signal);
  data[data.length - 1] = 1;
  await writeFile(file, data);
  expect(await runtimeDigest(root, controller.signal)).not.toBe(original);
  controller.abort();
  await expect(runtimeDigest(root, controller.signal)).rejects.toThrow();
});

it("yields and honors cancellation during digest traversal", async () => {
  await writeFile(join(root, "fixture"), Buffer.alloc(1024 * 1024));
  const controller = new AbortController();
  // Force the first yield after opening the file, independent of disk speed.
  let calls = 0;
  vi.spyOn(performance, "now").mockImplementation(() => ++calls <= 3 ? 0 : 5);
  const pending = runtimeDigest(root, controller.signal);
  setImmediate(() => controller.abort());
  await expect(pending).rejects.toThrow();
  expect(calls).toBeGreaterThanOrEqual(4);
  expect(controller.signal.aborted).toBe(true);
});
