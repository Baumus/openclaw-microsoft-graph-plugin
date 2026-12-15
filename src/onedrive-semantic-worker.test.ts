import { EventEmitter } from "node:events";
import { PassThrough } from "node:stream";
import { spawn } from "node:child_process";
import { afterEach, expect, it, vi } from "vitest";
import { embedLocal } from "./onedrive-semantic.js";

vi.mock("node:child_process", () => ({ spawn: vi.fn() }));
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
  const vectors = [Array(384).fill(0.01)];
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
