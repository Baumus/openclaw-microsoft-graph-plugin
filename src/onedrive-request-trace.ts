import { createHash, createHmac, randomBytes } from "node:crypto";
import { readFileSync } from "node:fs";

const generation = randomBytes(12).toString("hex");
const keySymbol = Symbol.for("@baumus/graph/onedrive-request-trace-key/v1");
const globals = globalThis as Record<symbol, unknown>;
let build: string | undefined;
const loadedAt = Date.now();

export function oneDriveRequestTrace(
  log: (event: string) => void, operation: "list" | "create",
  account: string | undefined, root: string, parent: string, fetchFn: typeof fetch = fetch,
): typeof fetch {
  const match = process.env.OPENCLAW_GRAPH_TRACE_FOLDER_SHA256;
  if (!match || Date.now() - loadedAt > 30 * 60_000 ||
      match !== createHash("sha256").update(JSON.stringify([account ?? null, root, parent])).digest("hex")) return fetchFn;
  const key = (globals[keySymbol] ??= randomBytes(32)) as Buffer;
  const fingerprint = (kind: string, value: string) => createHmac("sha256", key).update(kind + "\0" + value).digest("hex").slice(0, 24);
  const correlation = fingerprint("folder", match);
  const call = randomBytes(12).toString("hex");
  let remaining = 20;
  const wrapped: typeof fetch = async (input, init) => {
    let details: Record<string, unknown> | undefined;
    try {
      if (remaining > 0) {
        const url = new URL(String(input));
        const matched = /^\/v1\.0\/drives\/([^/]+)\/items\/([^/:]+)(.*)$/.exec(url.pathname);
        if (url.origin === "https://graph.microsoft.com" && matched) {
          const [, drive, item, suffix] = matched;
          const list = suffix.endsWith("/children");
          const write = suffix.endsWith("/content") || suffix.endsWith("/createUploadSession");
          const phase = list ? "list_children" : write ? "create_request" : "resolve";
          const byId = list ? suffix === "/children" : write && /^:\/[^/]+:\/(?:content|createUploadSession)$/.test(suffix);
          details = { phase, drive: fingerprint("drive", decodeURIComponent(drive)),
            parent: byId ? fingerprint("parent", decodeURIComponent(item)) : null,
            addressing: byId ? "item_id" : "path_or_metadata" };
          remaining--;
        }
      }
    } catch { /* observation never changes the request */ }
    const emit = (status: number | null) => {
      if (!details || Date.now() - loadedAt > 30 * 60_000) return;
      try {
        build ??= createHash("sha256").update(readFileSync(new URL(import.meta.url))).digest("hex");
        log(JSON.stringify({ event: "microsoft_graph_onedrive_target_trace", operation, correlation, call, build, generation, ...details, status }));
      } catch { /* observation never changes the result */ }
    };
    try {
      const response = await fetchFn(input, init);
      emit(response.status);
      return response;
    } catch (error) { emit(null); throw error; }
  };
  return wrapped;
}
