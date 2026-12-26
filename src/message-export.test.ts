import { expect, it, vi } from "vitest";
import { createHash } from "node:crypto";
import { exportMessageMime } from "./attachment-download.js";

const { stored } = vi.hoisted(() => ({ stored: [] as Buffer[] }));
vi.mock("openclaw/plugin-sdk/media-store", () => ({
  saveMediaStream: async (stream: AsyncIterable<Uint8Array>) => {
    const chunks = [];
    for await (const chunk of stream) chunks.push(Buffer.from(chunk));
    const data = Buffer.concat(chunks);
    stored.push(data);
    return { id:"private.eml", size:data.length };
  }
}));
const mime = Buffer.from(["Subject: Grüße", "MIME-Version: 1.0", "Content-Type: multipart/mixed; boundary=X", "",
  "--X","Content-Type: image/png","Content-Disposition: inline","Content-ID: <test>","Content-Transfer-Encoding: base64","","iVBORw==",
  "--X","Content-Type: application/octet-stream","Content-Disposition: attachment; filename=test.bin","Content-Transfer-Encoding: base64","","AAEC","--X--",""].join("\r\n"));

it.each(["ok","oversize","truncated","partial","cancel","revoked","drift","stale","wrong-id","empty"])("MIME export: %s", async mode => {
  stored.length = 0;
  const controller = new AbortController();
  let reads = 0, revoked = false;
  const calls: string[] = [];
  const fetchFn: typeof fetch = async (input, init) => {
    expect(init?.method).toBe("GET");
    expect(init?.redirect).toBe("error");
    const path = new URL(String(input)).pathname;
    calls.push(path);
    if (path === "/v1.0/me/messages/m") {
      reads++;
      return Response.json({id:mode==="wrong-id"?"other":"m",changeKey:mode==="stale" || (mode==="drift" && reads===2)?"v2":"v1"});
    }
    expect(path).toBe("/v1.0/me/messages/m/$value");
    if (mode==="cancel") controller.abort();
    if (mode==="revoked") revoked = true;
    return new Response(mode==="empty"?null:mime,{status:mode==="partial"?206:200,
      headers:mode==="truncated"?{"content-length":String(mime.length+1)}:{}});
  };
  const task = exportMessageMime({messageId:"m",expectedChangeKey:"v1",token:"fixture",readIdleTimeoutMs:1000,
    maxBytes:mode==="oversize"?mime.length-1:mime.length+2,fetchFn,signal:controller.signal,
    assertCurrent(){if(revoked) throw Error("access_denied");}});
  if(mode==="ok"){
    const result = await task;
    expect(stored).toEqual([mime]);
    expect(result).toMatchObject({sourceByteSize:mime.length,sourceSha256:createHash("sha256").update(mime).digest("hex"),
      artifact:{name:"message.eml",uri:"media://inbound/private.eml"}});
    expect(JSON.stringify(result)).not.toContain("Grüße");
    expect(reads).toBe(2);
  } else {
    await expect(task).rejects.toThrow();
    expect(stored).toEqual([]);
    if(mode==="stale" || mode==="wrong-id") expect(calls).toHaveLength(1);
  }
});
