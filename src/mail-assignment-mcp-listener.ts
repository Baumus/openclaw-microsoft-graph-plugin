import { createServer, type ServerOptions } from "node:https";
import type { AddressInfo, Socket } from "node:net";
import { createOutlookMcpHttpHandler } from "./mail-assignment-mcp-http.js";

type TlsMaterial = Required<Pick<ServerOptions, "cert" | "key" | "ca">>;

export async function startOutlookMcpListener(
  port: number,
  tls: TlsMaterial,
  call: Parameters<typeof createOutlookMcpHttpHandler>[0],
  pins: () => readonly string[],
  lifetime: AbortSignal,
) {
  lifetime.throwIfAborted();
  const admission = new AbortController();
  const active = new Set<Promise<void>>();
  const handler = createOutlookMcpHttpHandler(call, pins, AbortSignal.any([lifetime, admission.signal]));
  const server = createServer({
    cert: tls.cert, key: tls.key, ca: tls.ca, requestCert: true,
    rejectUnauthorized: true, minVersion: "TLSv1.2", handshakeTimeout: 5_000,
    requestTimeout: 10_000, headersTimeout: 5_000, maxHeaderSize: 8192,
  }, (req, res) => {
    if (admission.signal.aborted || lifetime.aborted) { res.writeHead(503).end(); return; }
    const work = handler(req, res);
    active.add(work);
    void work.then(() => active.delete(work), () => active.delete(work));
  });
  server.maxConnections = 16;
  const sockets = new Set<Socket>();
  server.on("connection", socket => {
    sockets.add(socket);
    socket.once("close", () => sockets.delete(socket));
  });
  let closing: Promise<void> | undefined;
  const stop = () => closing ??= new Promise<void>(resolve => {
    lifetime.removeEventListener("abort", onAbort);
    admission.abort();
    server.close(() => { void Promise.allSettled([...active]).then(() => resolve()); });
    for (const socket of sockets) socket.destroy();
  });
  const onAbort = () => { void stop(); };
  try {
    await new Promise<void>((resolve, reject) => {
      server.once("error", reject);
      server.listen(port, "127.0.0.1", () => {
        server.off("error", reject);
        resolve();
      });
    });
    lifetime.addEventListener("abort", onAbort, { once: true });
    lifetime.throwIfAborted();
    return { port: (server.address() as AddressInfo).port, stop };
  } catch (error) {
    await stop();
    throw error;
  }
}
