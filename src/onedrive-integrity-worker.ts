import { parentPort, workerData } from "node:worker_threads";
import { runtimeDigest } from "./onedrive-semantic-integrity.js";

// One managed directory per worker. No query, token or catalog data.
if (!parentPort || typeof workerData?.root !== "string" || ![0, 1, 2].includes(workerData.lane)) throw Error("semantic_unavailable");
const port = parentPort;
port.on("message", async id => {
  try {
    const hash = await runtimeDigest(workerData.root, AbortSignal.timeout(12_000), workerData.lane);
    port.postMessage({ id, hash });
  } catch { port.postMessage(null); }
});
