import { createHash } from "node:crypto";

type Page = { key: string; chunks: Uint8Array[]; complete: boolean };
const lifetime = 5000;
const maxBytes = 4 * 1024 * 1024;

// One serial worker, one short-lived sequence. Record only bytes consumed by
// graphRequest; never tee a stream or retain requests, credentials or grants.
export function maintenanceTransport() {
  let batch: { generation: symbol; root: string; readers: Set<string>; pages: Page[];
    startedAt: number; expires: number; remaining: number; ready: boolean } | undefined;
  let timer: ReturnType<typeof setTimeout> | undefined;
  function clear() {
    clearTimeout(timer);
    batch?.pages.splice(0);
    batch = undefined;
  }
  function begin(generation: symbol, root: string, reader: string, current: () => boolean) {
    if (!batch || !batch.ready || batch.generation !== generation || batch.root !== root ||
        batch.readers.has(reader) || batch.readers.size >= 32 || performance.now() >= batch.expires) {
      clear();
      batch = { generation, root, readers: new Set(), pages: [], startedAt: Date.now(), expires: performance.now() + lifetime,
        remaining: maxBytes, ready: false };
      timer = setTimeout(clear, lifetime);
      timer.unref?.();
    }
    const active = batch;
    const replay = active.ready;
    active.ready = false;
    active.readers.add(reader);
    let offset = 0, consumed = 0;
    function discard() {
      if (batch === active) clear();
    }
    function valid() {
      if (batch !== active || performance.now() >= active.expires) return false;
      try { return current(); } catch { return false; }
    }
    const request: typeof fetch = async (url, init) => {
      const signal = init?.signal;
      if (signal?.aborted) {
        discard();
        signal.throwIfAborted();
      }
      if (!valid() || typeof url !== "string" || init?.method !== "GET" || init.body !== undefined ||
          !init.headers || Object.getPrototypeOf(init.headers) !== Object.prototype ||
          !("authorization" in init.headers) || !init.headers.authorization ||
          Object.keys(init).some(k => !["method","headers","redirect","body","signal"].includes(k))) {
        discard();
        return fetch(url, init);
      }
      const { authorization, ...headers } = init.headers;
      const key = createHash("sha256").update(JSON.stringify([url,init.redirect,headers])).update(authorization).digest("hex");
      // Match by position too: repeated containment probes within a build
      // must each see their own observation. Never resume after divergence.
      if (replay) {
        const page = active.pages[offset++];
        if (page?.key === key) {
          // A fetch can be cancelled after headers, including between reads.
          let index = 0;
          return new Response(new ReadableStream<Uint8Array>({
            pull(controller) {
              if (signal?.aborted || !valid()) {
                discard();
                controller.error(signal?.reason ?? Error("obsolete_maintenance"));
              } else if (index === page.chunks.length) {
                consumed++;
                controller.close();
              }
              else controller.enqueue(page.chunks[index++].slice());
            },
            cancel: discard,
          }, { highWaterMark: 0 }));
        }
        discard();
        return fetch(url, init);
      }
      const response = await fetch(url, init);
      if (!valid() || response.status !== 200 || !response.body || response.redirected || active.pages.length >= 64) {
        discard();
        return response;
      }
      const page: Page = { key, chunks: [], complete: false };
      active.pages.push(page);
      // Fetch may decompress the body; only identity lengths describe these bytes.
      const length = response.headers.get("content-encoding") ? null : response.headers.get("content-length");
      let received = 0;
      const body = response.body.pipeThrough(new TransformStream<Uint8Array, Uint8Array>({
        transform(chunk, controller) {
          received += chunk.byteLength;
          if (batch === active) {
            active.remaining -= chunk.byteLength;
            if (active.remaining < 0 || page.chunks.length >= 1024) discard();
            else page.chunks.push(new Uint8Array(chunk));
          }
          controller.enqueue(chunk);
        },
        flush() {
          if (length !== null && Number(length) !== received) {
            discard();
            throw Error("invalid_provider_response");
          }
          page.complete = valid() && !signal?.aborted;
        },
      }), { signal: signal ?? undefined });
      return new Response(body, { headers: response.headers });
    };
    return { request, startedAt: active.startedAt, finish(success: boolean) {
      if (!success || !valid() || !active.pages.length || !active.pages.every(p => p.complete) ||
          (replay && (offset !== active.pages.length || consumed !== offset))) discard();
      else active.ready = true;
    }};
  }
  return { begin, clear };
}
