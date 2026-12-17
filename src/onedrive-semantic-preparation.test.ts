vi.mock("./onedrive-dictionary.js", async original => ({ ...await original<typeof import("./onedrive-dictionary.js")>(), loadDictionary: vi.fn() }));
import { afterEach, expect, it, vi } from "vitest";
import { managedSemanticEmbed } from "./onedrive-semantic-setup.js";

const fake = vi.hoisted(() => ({
  idle: vi.fn(() => true), discard: vi.fn(), dispatch: vi.fn(async () => [[1]]),
  digest: vi.fn(async () => "6b31fbc7c13246e179fd7f5c5467aae828a6bb5576f6c23660fa36424aa602b6"),
}));
vi.mock("./onedrive-semantic.js", () => ({
  hasIdleSemanticWorker: fake.idle, discardSemanticWorker: fake.discard, embedLocal: fake.dispatch,
}));
vi.mock("./onedrive-semantic-integrity.js", () => ({ runtimeDigest: fake.digest }));
vi.mock("./onedrive-integrity-preflight.js", () => ({ preflightDigest: async () => (await fake.digest()) === "6b31fbc7c13246e179fd7f5c5467aae828a6bb5576f6c23660fa36424aa602b6" ? "098f5c927a7b376f6eb78781a4bab2ee0ca661f2fa0db7a7ea506912ccac53b5" : "changed" }));
vi.mock("node:fs/promises", async original => ({
  ...await original<typeof import("node:fs/promises")>(),
  readFile: async () => " avx2 ", lstat: async () => ({ uid: 0, mode: 0o700, isDirectory: () => true }),
}));
afterEach(() => { vi.unstubAllGlobals(); vi.clearAllMocks(); });
function setup() {
  vi.stubGlobal("process", Object.create(process, {
    platform: { value: "linux" }, arch: { value: "x64" }, getuid: { value: () => 0 },
  }));
  const life = new AbortController(), request = new AbortController(), deadline = new AbortController();
  const infer = managedSemanticEmbed("/synthetic", life.signal);
  const auth = vi.fn(() => true);
  return { life, request, deadline, auth, prepare: () => infer.prepare!(request.signal, auth) };
}
it.each(["request", "life", "deadline", "revoked", "tamper"] as const)("blocks dispatch on %s", async fault => {
  const f = setup();
  if (fault === "tamper") fake.digest.mockResolvedValueOnce("changed");
  const run = f.prepare()!;
  if (fault === "revoked") f.auth.mockReturnValue(false);
  else if (fault !== "tamper") f[fault].abort();
  await expect(run(["synthetic"], f.deadline.signal)).rejects.toThrow("semantic_unavailable");
  expect(fake.dispatch).not.toHaveBeenCalled();
  expect(fake.discard).toHaveBeenCalledOnce();
});
it("never prepares cold and checks again after retirement", async () => {
  const f = setup();
  fake.idle.mockReturnValueOnce(false);
  expect(f.prepare()).toBeUndefined();
  expect(fake.digest).not.toHaveBeenCalled();
  const run = f.prepare()!;
  fake.idle.mockReturnValueOnce(false);
  await run(["synthetic"], f.deadline.signal);
  expect(fake.digest).toHaveBeenCalledTimes(2);
  expect(fake.dispatch).toHaveBeenCalledOnce();
});
it("consumes a prepared digest only once", async () => {
  const f = setup();
  const run = f.prepare()!;
  await run(["first"], f.deadline.signal);
  expect(fake.digest).toHaveBeenCalledOnce();
  await run(["next"], f.deadline.signal);
  expect(fake.digest).toHaveBeenCalledTimes(2);
  expect(fake.dispatch).toHaveBeenCalledTimes(2);
});
it.each(["cold", "retired", "reused", "warm"] as const)("rechecks catalog during %s digest before dispatch", async route => {
  const f = setup();
  const infer = managedSemanticEmbed("/synthetic", f.life.signal);
  let live = true;
  const run = route === "cold" ? infer : infer.prepare!(f.request.signal, f.auth)!;
  if (route === "reused") {
    await run(["initial"], f.deadline.signal, () => live);
    fake.dispatch.mockClear();
  }
  if (route === "retired") {
    fake.idle.mockReturnValueOnce(false);
    fake.digest.mockResolvedValueOnce("6b31fbc7c13246e179fd7f5c5467aae828a6bb5576f6c23660fa36424aa602b6");
  }
  fake.digest.mockImplementationOnce(async () => {
    live = false;
    return "6b31fbc7c13246e179fd7f5c5467aae828a6bb5576f6c23660fa36424aa602b6";
  });
  await expect(run(["synthetic"], f.deadline.signal, () => live)).rejects.toThrow("semantic_unavailable");
  expect(live).toBe(false);
  expect(fake.dispatch).not.toHaveBeenCalled();
});
