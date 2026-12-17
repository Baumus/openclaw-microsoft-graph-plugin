import { createHash } from "node:crypto";
import { Worker } from "node:worker_threads";

let active = false;
type Idle = { root: string; worker: Worker; timer: NodeJS.Timeout };
const pool: (Idle | undefined)[] = [];
let serial = 0;

function start(root: string, lane: number) {
  const worker = new Worker(new URL("../dist/onedrive-integrity-worker.js", import.meta.url), {
    workerData: { root, lane }, env: {}, execArgv: [], resourceLimits: { maxOldGenerationSizeMb: 48 },
  });
  const discard = () => {
    const idle = pool[lane];
    if (idle?.worker === worker) {
      clearTimeout(idle.timer);
      pool[lane] = undefined;
    }
  };
  worker.on("error", discard);
  worker.once("exit", discard);
  return worker;
}

// Reuse only the thread, never a proof. One request at a time; an abort,
// failed read or change of directory retires the thread before reuse.
export async function preflightDigest(root: string, signal: AbortSignal): Promise<string> {
  if (active || signal.aborted) throw Error("semantic_unavailable");
  active = true;
  try {
    const stop = new AbortController();
    const check = AbortSignal.any([signal, stop.signal]);
    const tasks = [0, 1, 2].map(lane => digestPart(root, check, lane));
    try {
      const parts = await Promise.all(tasks);
      signal.throwIfAborted();
      return createHash("sha256").update(parts.join("")).digest("hex");
    } catch (error) {
      stop.abort();
      await Promise.allSettled(tasks);
      throw error;
    }
  } finally { active = false; }
}

async function digestPart(root: string, signal: AbortSignal, lane: number) {
  const previous = pool[lane];
  pool[lane] = undefined;
  if (previous) clearTimeout(previous.timer);
  if (previous && previous.root !== root) await previous.worker.terminate();
  signal.throwIfAborted();
  const worker = previous?.root === root ? previous.worker : start(root, lane);
  worker.ref();
  const id = ++serial;
  try {
    const hash = await new Promise<string>((resolve, reject) => {
      function cleanup() {
        signal.removeEventListener("abort", stop);
        worker.off("error", stop);
        worker.off("exit", stop);
        worker.off("messageerror", stop);
        worker.off("message", receive);
      }
      function stop() {
        cleanup();
        reject(Error("semantic_unavailable"));
      }
      function receive(reply: unknown) {
        if (signal.aborted || !reply || typeof reply !== "object" || !("id" in reply) ||
            reply.id !== id || !("hash" in reply) || typeof reply.hash !== "string" ||
            !/^[a-f0-9]{64}$/.test(reply.hash)) return stop();
        cleanup();
        resolve(reply.hash);
      }
      worker.once("error", stop);
      worker.once("exit", stop);
      worker.once("messageerror", stop);
      worker.once("message", receive);
      signal.addEventListener("abort", stop, { once: true });
      try { worker.postMessage(id); } catch { stop(); }
    });
    signal.throwIfAborted();
    worker.unref();
    pool[lane] = { root, worker, timer: setTimeout(() => {
      if (pool[lane]?.worker !== worker) return;
      pool[lane] = undefined;
      void worker.terminate();
    }, 15_000).unref() };
    return hash;
  } catch (error) {
    await worker.terminate();
    throw error;
  }
}
