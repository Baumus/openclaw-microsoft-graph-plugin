import { parentPort, workerData } from "node:worker_threads";
import { runtimeDigest } from "./onedrive-semantic-integrity.js";

// One managed directory per worker. No query, token or catalog data.
if (!parentPort || typeof workerData !== "string") throw Error("semantic_unavailable");
const port = parentPort;
runtimeDigest(workerData, AbortSignal.timeout(12_000)).then(
  hash => port.postMessage(hash), () => port.postMessage(null),
);
