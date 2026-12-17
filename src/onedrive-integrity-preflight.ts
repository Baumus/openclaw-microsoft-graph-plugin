import { Worker } from "node:worker_threads";

let active = false;
let idle: { root: string; worker: Worker; timer: NodeJS.Timeout } | undefined;
let serial = 0;

function start(root: string) {
  const worker = new Worker(new URL("../dist/onedrive-integrity-worker.js", import.meta.url), {
    workerData: root, env: {}, execArgv: [], resourceLimits: { maxOldGenerationSizeMb: 48 },
  });
  const discard = () => {
    if (idle?.worker === worker) {
      clearTimeout(idle.timer);
      idle = undefined;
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
    const previous = idle;
    idle = undefined;
    if (previous) clearTimeout(previous.timer);
    if (previous && previous.root !== root) await previous.worker.terminate();
    signal.throwIfAborted();
    const worker = previous?.root === root ? previous.worker : start(root);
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
      idle = { root, worker, timer: setTimeout(() => {
        if (idle?.worker !== worker) return;
        idle = undefined;
        void worker.terminate();
      }, 15_000).unref() };
      return hash;
    } catch (error) {
      await worker.terminate();
      throw error;
    }
  } finally { active = false; }
}
