import { Worker } from "node:worker_threads";

let active = false;

// Only preflight a resident interpreter. New spawns still verify inline.
// Never queue or retain a proof across requests.
export async function preflightDigest(root: string, signal: AbortSignal): Promise<string> {
  if (active || signal.aborted) throw Error("semantic_unavailable");
  active = true;
  try {
    const worker = new Worker(new URL("../dist/onedrive-integrity-worker.js", import.meta.url), {
      workerData: root, env: {}, execArgv: [], resourceLimits: { maxOldGenerationSizeMb: 48 },
    });
    try {
      return await new Promise<string>((resolve, reject) => {
        function stop() {
          signal.removeEventListener("abort", stop);
          reject(Error("semantic_unavailable"));
        }
        worker.once("error", stop);
        worker.once("exit", stop);
        worker.once("messageerror", stop);
        worker.once("message", hash => {
          if (signal.aborted || typeof hash !== "string" || !/^[a-f0-9]{64}$/.test(hash)) return stop();
          signal.removeEventListener("abort", stop);
          resolve(hash);
        });
        signal.addEventListener("abort", stop, { once: true });
        if (signal.aborted) stop();
      });
    } finally { await worker.terminate(); }
  } finally { active = false; }
}
