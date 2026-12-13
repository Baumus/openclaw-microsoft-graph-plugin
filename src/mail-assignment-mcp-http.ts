import type { IncomingMessage, ServerResponse } from "node:http";
import { TLSSocket } from "node:tls";
import { bindOutlookMcpPeer } from "./mail-assignment-mcp-peer.js";
import { outlookAssignmentMcpTool, type createOutlookAssignmentMcpHandler } from "./mail-assignment-mcp.js";

const versions = ["2025-11-25", "2025-06-18", "2025-03-26"];

/** Attach only to a TLS listener requiring client certificates. There is no
 * proxy-header fallback and no HTTP route that reads or selects assignments. */
export function createOutlookMcpHttpHandler(
  call: ReturnType<typeof createOutlookAssignmentMcpHandler>,
  currentPins: () => readonly string[],
  lifetime: AbortSignal,
) {
  return async (req: IncomingMessage, res: ServerResponse) => {
    const client = new AbortController();
    const disconnect = () => client.abort();
    res.once("close", disconnect);
    const signal = AbortSignal.any([lifetime, client.signal]);
    const send = (status: number, body?: unknown) => {
      if (res.destroyed || res.writableEnded) return;
      res.writeHead(status, body === undefined ? undefined : { "content-type": "application/json" });
      res.end(body === undefined ? undefined : JSON.stringify(body));
    };
    try {
      if (req.url !== "/mcp") return send(404);
      if (!(req.socket instanceof TLSSocket)) return send(403);
      let authority;
      try { authority = bindOutlookMcpPeer(req.socket, signal, currentPins); }
      catch { return send(403); }
      if (req.method !== "POST") { res.setHeader("Allow", "POST"); return send(405); }
      if (req.headers["content-type"]?.split(";")[0]?.trim() !== "application/json") return send(415);
      const chunks: Buffer[] = [];
      let size = 0;
      for await (const chunk of req.iterator({ destroyOnReturn: false })) {
        if (!Buffer.isBuffer(chunk) || (size += chunk.length) > 4096) {
          res.setHeader("Connection", "close");
          return send(413);
        }
        chunks.push(chunk);
      }
      authority.assertCurrent();
      const m = JSON.parse(Buffer.concat(chunks).toString("utf8"));
      if (!m || m.jsonrpc !== "2.0" || typeof m.method !== "string") return send(400);
      if (m.id === undefined) return send(m.method === "notifications/initialized" ? 202 : 400);
      if (typeof m.id !== "string" && !Number.isSafeInteger(m.id)) return send(400);
      let result: unknown;
      if (m.method === "initialize") {
        result = { protocolVersion: versions.includes(m.params?.protocolVersion) ? m.params.protocolVersion : versions[0],
          capabilities: { tools: {} }, serverInfo: { name: "msgraphassignments", version: "1" } };
      } else if (m.method === "tools/list") result = { tools: [outlookAssignmentMcpTool] };
      else if (m.method === "tools/call") result = await call(m.params?.name, m.params?.arguments, authority);
      else if (m.method === "ping") result = {};
      else return send(200, { jsonrpc: "2.0", id: m.id, error: { code: -32601, message: "Method not found" } });
      authority.assertCurrent();
      send(200, { jsonrpc: "2.0", id: m.id, result });
    } catch {
      send(400);
    } finally { res.off("close", disconnect); }
  };
}
