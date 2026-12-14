/** Synthetic Graph subset for the trusted, serialized pilot host. Create once per
 * Session. Bind the provided fetch only inside the isolated tool host (including
 * preflight and approval). Never install a network fallback or supply real auth.
 */
import { createHash } from "node:crypto";
import type { Session } from "./excel-pilot-supervisor.js";

const drive = "synthetic-drive";
const root = "synthetic-root";
const items = "https://graph.microsoft.com/v1.0/drives/" + drive + "/items/";
const paths = ["source.xlsx", "new.xlsx"] as const;
type Name = typeof paths[number];
const path = (name: Name) => items + root + ":/" + name + ":";
const id = (name: Name) => name === "source.xlsx" ? "source" : "copy";
const upload = path("new.xlsx") + "/content";
const limit = 256 * 1024;
const deny = (status = 403) => new Response(null, { status });

function metadata(name: Name, data: Buffer, version: string, status = 200) {
  // Source identity survives creation of a sibling. The destination version
  // is the bridge's combined version, not an assertion of successful readback.
  const eTag = name === "source.xlsx" ? createHash("sha256").update(data).digest("hex") : version;
  return Response.json({
    id: id(name), name, size: data.length, file: {}, eTag,
    parentReference: { driveId: drive, id: root },
  }, { status });
}

async function bodyBytes(body: RequestInit["body"], check: () => void) {
  if (body instanceof Uint8Array) {
    return body.length && body.length <= limit ? Buffer.from(body) : null;
  }
  // driveWriteSource supplies an async generator. Exhaust it so its integrity
  // checks and streamCompleted flag run before the sole store submission.
  if (!body || typeof body !== "object" || !(Symbol.asyncIterator in body)) return null;
  const chunks: Buffer[] = [];
  let size = 0;
  for await (const chunk of body as AsyncIterable<unknown>) {
    check();
    if (!(chunk instanceof Uint8Array) || !chunk.length || chunks.length >= 1024 ||
        (size += chunk.length) > limit) return null;
    chunks.push(Buffer.from(chunk));
  }
  return size ? Buffer.concat(chunks, size) : null;
}

export function pilotGraph(session: Pick<Session, "tool" | "signal" | "arm">) {
  let pin: string | undefined;
  const { signal, arm } = session;
  return async function tool<T>(invoke: (localFetch: typeof fetch) => Promise<T>): Promise<T> {
    signal.throwIfAborted();
    return session.tool(async store => {
      let active = true;
      const localFetch: typeof fetch = async (input, init = {}) => {
        function check() {
          if (!active) throw new Error("Expired synthetic Graph invocation");
          signal.throwIfAborted();
          init.signal?.throwIfAborted();
        }
        check();
        if (typeof input !== "string" || input.length > 1024) return deny();
        const headers = new Headers(init.headers);
        if (headers.get("authorization") !== "Bearer synthetic") return deny(401);
        const method = init.method ?? "GET";
        if (method === "PUT") {
          const routine = arm === "routine";
          if (input !== upload + (routine ? "?@microsoft.graph.conflictBehavior=fail" : "") ||
              (routine && init.redirect !== "error") || headers.has("if-match") ||
              headers.get("if-none-match") !== "*") return deny();
          if (!pin) return deny(412);
          const data = await bodyBytes(init.body, check);
          check();
          if (!data || (headers.has("content-length") && headers.get("content-length") !== String(data.length)))
            return deny(400);
          // Forward even a stale/duplicate submission: only the store owns the ledger.
          const result = await store.create(data, pin);
          check();
          if ("error" in result) return deny(result.error === "exists" ? 409 : 412);
          return metadata("new.xlsx", data, result.version, 201);
        }
        if (method !== "GET" || init.body != null || headers.has("range")) return deny();
        for (const name of paths) {
          const target = path(name);
          const content = input === target + "/content" || input === items + id(name) + "/content";
          if (!content && input !== target &&
              !(input.startsWith(target + "?$select=") &&
                /^[a-zA-Z]+(?:(?:,|%2C)[a-zA-Z]+)*$/.test(input.slice(target.length + 9)))) continue;
          const { data, version } = await store.read(name);
          check();
          if (data === null) return deny(404);
          if (!content) return metadata(name, data, version);
          if (name === "source.xlsx") pin ??= version;
          return new Response(new Uint8Array(data), {
            headers: { "content-length": String(data.length), "content-type": "application/octet-stream" },
          });
        }
        return deny();
      };
      try { return await invoke(localFetch); }
      finally { active = false; }
    });
  };
}
