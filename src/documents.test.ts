import { afterEach, describe, it, expect, vi } from "vitest";
import { createHash } from "node:crypto";
import { mkdtemp, mkdir, writeFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { connect } from "node:net";
import { spawn } from "node:child_process";
import { once } from "node:events";
import { setTimeout as sleep } from "node:timers/promises";
import { documentTool, admitDownload, endDocuments, processDocument } from "./documents.js";
import {
  beforeMicrosoftGraphToolCall,
  classifyApproval,
  concrete,
  openProtectedMediaUploadSource,
} from "./index.js";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";

const media = vi.hoisted(() => new Map<string, Buffer>());
vi.mock("openclaw/plugin-sdk/media-store", async (importOriginal) => ({
  ...(await importOriginal<typeof import("openclaw/plugin-sdk/media-store")>()),
  saveMediaStream: async (
    stream: AsyncIterable<Buffer>,
    contentType: string,
    _dir: string,
    _max: number,
    name: string,
  ) => {
    const chunks = [];
    for await (const b of stream) chunks.push(b);
    const data = Buffer.concat(chunks);
    const id = media.size + "-" + name;
    media.set("media://inbound/" + id, data);
    return { size: data.length, id, contentType };
  },
}));
const image = process.env.GRAPH_DOCUMENT_IMAGE;
const cfg = {
  enabled: true,
  policy: graphPolicyFixture(),
  documentRuntime: {
    agents: ["main"],
    image: image ?? "a".repeat(64),
    trustedDedicatedHost: true as const,
  },
};
const ctx = {
  agentId: "main",
  requesterProfile: { id: "synthetic" },
  sessionKey: "agent:main:test",
  sessionId: "doc-session",
  runId: "doc-run",
  assertInvocationCurrent: vi.fn(),
};
const sha = (b: Buffer) => createHash("sha256").update(b).digest("hex");
const bytes = Buffer.from("hello");
const source = {
  name: "source.txt",
  uri: "media://inbound/synthetic.txt",
  sizeBytes: bytes.length,
};
const read = vi.fn(async (uri: string) => media.get(uri) ?? bytes);
const prepare = { action: "prepare", code: "result=42", inputs: [], outputs: [] };
function input(account?: string) {
  const { documentId } = admitDownload(cfg, ctx, account, source, sha(bytes)) as {
    documentId: string;
  };
  expect(documentId).toMatch(/^[a-f0-9]{64}$/);
  return { ...prepare, inputs: [{ name: "a.txt", documentId }] };
}
afterEach(() => {
  endDocuments(ctx.sessionId);
  media.clear();
  vi.clearAllMocks();
});
describe("private document grants", () => {
  it("requires explicit host trust", () => {
    for (const trustedDedicatedHost of [undefined, false]) {
      const runtime = {
        ...cfg.documentRuntime,
        trustedDedicatedHost,
      } as unknown as typeof cfg.documentRuntime;
      expect(
        admitDownload({ ...cfg, documentRuntime: runtime }, ctx, undefined, source, sha(bytes)),
      ).toEqual({});
    }
  });
  it.skipIf(!image)("a wrong ticket receives no private bytes", async () => {
    const job = await processDocument(cfg, ctx, undefined, input(), read);
    const path = "/run/user/" + process.getuid!() + "/graph-" + sha(Buffer.from(job.jobId!));
    const socket = connect(path);
    const received: Buffer[] = [];
    socket.on("data", (chunk) => received.push(Buffer.from(chunk)));
    const closed = once(socket, "close");
    socket.write(Buffer.alloc(32));
    await closed;
    expect(received).toHaveLength(0);
    await expect(
      processDocument(cfg, ctx, undefined, { action: "collect", jobId: job.jobId }, read),
    ).rejects.toThrow("not_connected");
  });
  it("off by default; no new handle on a non-admitted download", () => {
    expect(
      admitDownload({ ...cfg, documentRuntime: undefined }, ctx, undefined, source, sha(bytes)),
    ).toEqual({});
    for (const c of [
      { ...ctx, agentId: "other" },
      { ...ctx, sessionId: undefined },
      { ...ctx, sandboxed: true },
      { ...ctx, requesterProfile: undefined },
      { ...ctx, runId: undefined },
      { ...ctx, assertInvocationCurrent: undefined },
      {
        ...ctx,
        assertInvocationCurrent() {
          throw Error();
        },
      },
    ]) {
      expect(admitDownload(cfg, c, undefined, source, sha(bytes))).toEqual({});
    }
  });
  it("fails closed for missing trust, stale grants and invalid jobs", async () => {
    const p = input();
    for (const c of [
      { ...ctx, sessionId: "other" },
      { ...ctx, runId: "other" },
      { ...ctx, requesterProfile: { id: "other" } },
    ])
      await expect(processDocument(cfg, c, undefined, p, read)).rejects.toThrow();
    for (const config of [
      { ...cfg, enabled: false },
      { ...cfg, policy: {} },
      { ...cfg, documentRuntime: { ...cfg.documentRuntime, agents: [] } },
    ])
      await expect(processDocument(config, ctx, undefined, p, read)).rejects.toThrow();
    for (const job of [
      { ...p, code: "" },
      { ...p, image: cfg.documentRuntime.image },
      { ...p, outputs: [{ name: "../x.txt" }] },
      { ...p, inputs: [{ name: "a.txt", documentId: source.uri }] },
      { ...p, inputs: [{ name: "a.txt", documentId: "0".repeat(64) }] },
    ])
      await expect(processDocument(cfg, ctx, undefined, job, read)).rejects.toThrow();
    expect(read).not.toHaveBeenCalled();
    await expect(
      processDocument(cfg, ctx, undefined, p, async () => Buffer.from("other")),
    ).rejects.toThrow();
    endDocuments(ctx.sessionId);
    await expect(processDocument(cfg, ctx, undefined, p, read)).rejects.toThrow();
  });
  it.each([undefined, "named"])(
    "binds account %s and rejects cross-account consumption",
    async (account) => {
      const p = input(account);
      await expect(
        processDocument(cfg, ctx, account ? "other" : "named", p, read),
      ).rejects.toThrow();
      expect(read).not.toHaveBeenCalled();
      await expect(
        processDocument(cfg, ctx, account, p, read, AbortSignal.abort()),
      ).rejects.toThrow();
    },
  );
  it("requires a critical one-time snapshot, including when warning approvals are off", async () => {
    const event = { toolName: documentTool, toolCallId: "doc-critical", params: prepare };
    const gate = await beforeMicrosoftGraphToolCall(
      { ...cfg, warningApprovalsRequired: false },
      event,
      ctx,
      {},
      undefined,
      undefined,
      undefined,
      async () => ctx,
    );
    expect(gate?.requireApproval).toMatchObject({
      severity: "critical",
      allowedDecisions: ["allow-once", "deny"],
    });
    expect(classifyApproval(documentTool, { action: "collect" })).toBe("none");
    const execute = vi.fn(async () => ({ ok: true }));
    const tool = concrete(
      documentTool,
      {},
      ctx.agentId,
      ctx.sessionId,
      { info: vi.fn(), warn: vi.fn(), error: vi.fn() } as any,
      execute,
    );
    await tool.execute("no-approval", prepare);
    expect(execute).not.toHaveBeenCalled();
    await gate!.requireApproval!.onResolution("allow-once");
    await tool.execute(event.toolCallId, { ...prepare, code: "result=43" });
    expect(execute).not.toHaveBeenCalled();
  });
});
it.skipIf(!image)(
  "native launcher round trip, private readback, reuse, session-independent files",
  async () => {
    for (const account of [undefined, "named"]) {
      const p = input(account);
      const session = Object.freeze({ ...ctx, workspaceDir: "/not-mounted", sandboxed: false });
      const invoke = async (params: unknown) =>
        processDocument(cfg, session, account, params, read);
      async function job(params: unknown) {
        const prepared = await invoke(params);
        expect(prepared.command).toBe("/usr/local/bin/graph-document-run " + prepared.jobId);
        const child = spawn(process.execPath, ["documents/runner.mjs", prepared.jobId!], {
          stdio: "ignore",
        });
        const exit = once(child, "exit");
        const collect = { action: "collect", jobId: prepared.jobId };
        try {
          for (let i = 0; i < 100; i++) {
            await sleep(30);
            try {
              const value = await invoke(collect);
              expect((await exit)[0]).toBe(0);
              await expect(invoke(collect)).rejects.toThrow();
              return value;
            } catch (e) {
              if ((e as Error).message !== "invalid_document_runner_not_connected") throw e;
            }
          }
          throw Error("launcher did not connect");
        } finally {
          if (child.exitCode === null) child.kill();
        }
      }
      const a = await job({
        ...p,
        code: "from pathlib import Path\nPath(outputs[0]).write_text(Path(inputs[0]).read_text()+'!')",
        outputs: [{ name: "out.txt" }],
      });
      const file = a.artifacts![0];
      expect(file).toMatchObject({
        name: "out.txt",
        sizeBytes: 6,
        sha256: sha(Buffer.from("hello!")),
        mimeType: "text/plain",
      });
      expect(a.media?.outbound).toBe(false);
      // Exercise the existing protected upload reader with a synthetic media store only.
      const temp = await mkdtemp(join(tmpdir(), "graph-test-"));
      try {
        await mkdir(join(temp, "media", "inbound"), { recursive: true });
        await writeFile(join(temp, "media", "inbound", file.id), media.get(file.uri)!);
        const handle = await openProtectedMediaUploadSource(file.uri, temp);
        try {
          expect(handle.sha256).toBe(file.sha256);
          expect(handle.size).toBe(file.sizeBytes);
          await handle.assertUnchanged();
        } finally {
          await handle.close();
        }
      } finally {
        await rm(temp, { recursive: true, force: true });
      }
      const b = await job({
        ...prepare,
        code: "result=open(inputs[0]).read()",
        inputs: [{ name: "in.txt", documentId: file.documentId }],
      });
      expect(b.result).toBe("hello!");
    }
  },
  120000,
);
