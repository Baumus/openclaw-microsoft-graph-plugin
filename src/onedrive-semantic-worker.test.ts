import { readFileSync } from "node:fs";
import { chmod, mkdtemp, rm } from "node:fs/promises";
import { runtimeDigest } from "./onedrive-semantic-integrity.js";
import { managedSemanticEmbed } from "./onedrive-semantic-setup.js";
import { EventEmitter } from "node:events";
import { PassThrough } from "node:stream";
import { spawn } from "node:child_process";
import { afterEach, expect, it, vi } from "vitest";
import { embedLocal } from "./onedrive-semantic.js";

vi.mock("node:child_process", async importOriginal => ({
  ...await importOriginal<typeof import("node:child_process")>(), spawn: vi.fn(),
}));
vi.mock("./onedrive-semantic-integrity.js", () => ({ runtimeDigest: vi.fn() }));
afterEach(() => {
  vi.useRealTimers();
  vi.clearAllMocks();
});

function fixture() {
  const events = new EventEmitter();
  const child = Object.assign(events, {
    stdout: new PassThrough(), stdin: new PassThrough(),
    kill: vi.fn(() => events.emit("close", null)),
  });
  vi.mocked(spawn).mockReturnValueOnce(child as unknown as ReturnType<typeof spawn>);
  const controller = new AbortController();
  const run = () => embedLocal(["synthetic query"], controller.signal, "/synthetic/python", "/synthetic/model");
  return { child, controller, run };
}

it("sends input only over stdin and rejects concurrent workers", async () => {
  const { child, run } = fixture();
  const first = run();
  expect(child.stdin.read().toString()).toBe('["synthetic query"]');
  expect(JSON.stringify(vi.mocked(spawn).mock.calls)).not.toContain("synthetic query");
  expect(vi.mocked(spawn).mock.calls[0][2]?.env).toEqual({
    OPENBLAS_NUM_THREADS: "1", OMP_NUM_THREADS: "1", TOKENIZERS_PARALLELISM: "false",
  });
  await expect(run()).rejects.toThrow("semantic_unavailable");
  expect(spawn).toHaveBeenCalledTimes(1);
  const vectors = [Array(1024).fill(0.01)];
  child.stdout.write(JSON.stringify(vectors));
  child.emit("close", 0);
  expect(await first).toEqual(vectors);
});

it.each(["timeout", "abort", "oversize", "corrupt", "failed"])("fails closed on %s", async reason => {
  vi.useFakeTimers();
  const { child, controller, run } = fixture();
  const pending = run();
  if (reason === "abort") controller.abort();
  else if (reason === "timeout") vi.advanceTimersByTime(5000);
  else if (reason === "oversize") child.stdout.write(Buffer.alloc(1024 * 1024 + 1));
  else {
    child.stdout.write("synthetic diagnostic");
    child.emit("close", reason === "failed" ? 1 : 0);
  }
  await expect(pending).rejects.toThrow(/^semantic_unavailable$/);
  if (["abort", "timeout", "oversize"].includes(reason)) expect(child.kill).toHaveBeenCalledWith("SIGKILL");
});

function scoped() {
  const lifetime = new AbortController();
  const scope = { lifetime: lifetime.signal };
  const { child, controller } = fixture();
  const run = () => embedLocal(["synthetic"], controller.signal, "/python", "/model", "/packages", scope);
  const rows = [Array(1024).fill(0.01)];
  const reply = (seq: number, retire = false) => child.stdout.write(JSON.stringify([seq, retire, rows]) + "\n");
  return { child, controller, lifetime, run, rows, reply };
}

it("reuses a scoped worker until the idle deadline, not the previous request deadline", async () => {
  vi.useFakeTimers();
  const w = scoped();
  const first = w.run();
  w.reply(0);
  expect(await first).toEqual(w.rows);
  vi.advanceTimersByTime(6000);
  const second = w.run();
  w.reply(1);
  expect(await second).toEqual(w.rows);
  expect(spawn).toHaveBeenCalledTimes(1);
  vi.advanceTimersByTime(9999);
  expect(w.child.kill).not.toHaveBeenCalled();
  vi.advanceTimersByTime(1);
  expect(w.child.kill).toHaveBeenCalledWith("SIGKILL");
});

it("never lends a resident process to a different scope or a one-shot check", async () => {
  for (const w of [scoped(), scoped()]) {
    const pending = w.run();
    w.reply(0);
    await pending;
  }
  const check = fixture();
  const pending = check.run();
  check.child.stdout.write(JSON.stringify([Array(1024).fill(1)]));
  check.child.emit("close", 0);
  await pending;
  expect(spawn).toHaveBeenCalledTimes(3);
});

it.each(["request", "lifetime", "stale", "exit", "timeout"])("discards warm process on %s", async reason => {
  vi.useFakeTimers();
  const w = scoped();
  const first = w.run();
  w.reply(0);
  await first;
  const second = w.run();
  if (reason === "request") w.controller.abort();
  if (reason === "lifetime") w.lifetime.abort();
  if (reason === "stale") w.reply(0);
  if (reason === "exit") w.child.emit("close", 1);
  if (reason === "timeout") vi.advanceTimersByTime(5000);
  await expect(second).rejects.toThrow(/^semantic_unavailable$/);
  expect(w.child.kill).toHaveBeenCalledWith("SIGKILL");
});

it.skipIf(process.platform !== "linux" || process.arch !== "x64" ||
  !/\bavx2\b/.test(readFileSync("/proc/cpuinfo", "utf8"))).each(["digest", "permissions"])(
  "rechecks %s before sending warm input", async reason => {
    const root = await mkdtemp("/tmp/semantic-worker-");
    const lifetime = new AbortController();
    try {
      const w = fixture();
      const infer = managedSemanticEmbed(root, lifetime.signal);
      vi.mocked(runtimeDigest).mockResolvedValueOnce("6b31fbc7c13246e179fd7f5c5467aae828a6bb5576f6c23660fa36424aa602b6")
        .mockResolvedValue("invalid");
      w.child.stdin.once("data", () =>
        w.child.stdout.write(JSON.stringify([0, false, [Array(768).fill(1)]]) + "\n"));
      await infer(["first"], w.controller.signal);
      if (reason === "permissions") await chmod(root, 0o755);
      const input = vi.spyOn(w.child.stdin, "write");
      await expect(infer(["second"], w.controller.signal)).rejects.toThrow(/^semantic_unavailable$/);
      expect(input).not.toHaveBeenCalled();
      expect(runtimeDigest).toHaveBeenCalledTimes(reason === "permissions" ? 1 : 2);
      expect(w.child.kill).toHaveBeenCalledWith("SIGKILL");
    } finally {
      lifetime.abort();
      await rm(root, { recursive: true, force: true });
    }
  });

const fixtureRoot = process.env.GRAPH_SYNTHETIC_SEMANTIC_FIXTURE;
it.skipIf(!fixtureRoot)("matches real offline one-shot and resident vectors", async () => {
  vi.resetModules();
  const actual = await vi.importActual<typeof import("node:child_process")>("node:child_process");
  vi.mocked(spawn).mockImplementation(actual.spawn);
  vi.doUnmock("./onedrive-semantic-integrity.js");
  const { managedSemanticEmbed: realEmbed } = await import("./onedrive-semantic-setup.js");
  const lifetime = new AbortController();
  const cold = realEmbed(fixtureRoot!);
  const warm = realEmbed(fixtureRoot!, lifetime.signal);
  try {
    for (const count of [1, 16]) {
      const inputs = Array.from({ length: count }, (_, i) => "synthetic project file " + i + (count > 1 ? "\0folder" : ""));
      let reference: number[][] | undefined;
      for (const infer of [cold, cold, cold, warm, warm, warm, warm, warm]) {
        const launches = vi.mocked(spawn).mock.calls.length;
        const start = performance.now();
        const rows = await infer(inputs, AbortSignal.timeout(10000));
        console.log(count, infer === cold ? "cold" : "scoped", Math.round(performance.now() - start),
          vi.mocked(spawn).mock.calls.length - launches);
        reference ??= rows;
        expect(rows).toEqual(reference);
      }
    }
  } finally {
    lifetime.abort();
    const processes = vi.mocked(spawn).mock.results.filter(r => r.type === "return").map(r => r.value);
    await vi.waitFor(() => {
      for (const child of processes) {
        expect(child.exitCode != null || child.signalCode != null).toBe(true);
      }
    }, { timeout: 3000 });
  }
  expect(spawn).toHaveBeenCalled();
}, 120000);

it("requires a managed lifetime and limits dual inputs before spawning", async () => {
  const signal = new AbortController().signal;
  await expect(embedLocal(["query: test"],signal,"/python","/model","/packages",undefined,true)).rejects.toThrow("semantic_unavailable");
  await expect(embedLocal(Array(17).fill("passage: test"),signal,"/python","/model","/packages",{lifetime:signal},true)).rejects.toThrow("semantic_unavailable");
  expect(spawn).not.toHaveBeenCalled();
});

it("rejects a static frame on the isolated dual transport", async () => {
  const {child,controller}=fixture();
  const signal=controller.signal;
  const first=embedLocal(["query: synthetic"],signal,"/python","/model","/packages",{lifetime:signal},true);
  const args=vi.mocked(spawn).mock.calls[0][1] as readonly string[];
  expect(args[0]).toBe("-IBS");
  expect(args[2]).toContain("seccomp_load");
  expect(args[2]).toContain("model_quantized.onnx");
  expect(args[2]).toContain('opts.add_session_config_entry("session.intra_op.allow_spinning","0")');
  expect(args[2]).toContain("opts.intra_op_num_threads=1");
  expect(args[2]).not.toContain("model_int8.onnx");
  child.stdout.write(JSON.stringify([0,false,[Array(1024).fill(.01)]])+"\n");
  await expect(first).rejects.toThrow("semantic_unavailable");
  expect(child.kill).toHaveBeenCalled();
});

it.skipIf(!fixtureRoot)("reaps the real offline worker on in-flight scope revocation", async () => {
  vi.resetModules();
  vi.doUnmock("./onedrive-semantic-integrity.js");
  const actual = await vi.importActual<typeof import("node:child_process")>("node:child_process");
  vi.mocked(spawn).mockImplementation(actual.spawn);
  const { managedSemanticEmbed: realEmbed } = await import("./onedrive-semantic-setup.js");
  const lifetime = new AbortController();
  const infer = realEmbed(fixtureRoot!, lifetime.signal);
  const pending = infer(["query: synthetic"], AbortSignal.timeout(10000))
    .then(() => null, (error: unknown) => error);
  try {
    await Promise.race([
      vi.waitFor(() => expect(spawn).toHaveBeenCalledTimes(1), { timeout: 5000, interval: 10 }),
      pending.then(() => { throw Error("offline inference settled before in-flight revocation"); }),
    ]);
    const child = vi.mocked(spawn).mock.results[0].value;
    expect(child.pid).toBeGreaterThan(0);
    expect(child.exitCode).toBeNull();
    expect(child.signalCode).toBeNull();
    lifetime.abort();
    expect(await pending).toMatchObject({ message: "semantic_unavailable" });
    await vi.waitFor(() => expect(child.signalCode).toBe("SIGKILL"), { timeout: 3000 });
    await expect(infer(["query: synthetic"], AbortSignal.timeout(10000)))
      .rejects.toThrow("semantic_unavailable");
    expect(spawn).toHaveBeenCalledTimes(1);
  } finally {
    lifetime.abort();
    await pending;
  }
}, 15000);
