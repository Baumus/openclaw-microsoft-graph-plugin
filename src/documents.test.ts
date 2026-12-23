import { afterEach, describe, it, expect, vi } from "vitest";
import { createHash } from "node:crypto";
import { mkdtemp, mkdir, writeFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { connect, Server } from "node:net";
import fs from "node:fs/promises";
import { fileURLToPath } from "node:url";
import { spawn } from "node:child_process";
import { once } from "node:events";
import { setTimeout as sleep } from "node:timers/promises";
import { documentTool, admitDownload, endDocuments, processDocument } from "./documents.js";
import {
  beforeMicrosoftGraphToolCall,
  classifyApproval, lifecycleResult,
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
describe("document launcher selection", () => {
  const runner = fileURLToPath(new URL("../documents/runner.mjs", import.meta.url));
  const invoke = (launcher?: "packaged" | "hardened") =>
    processDocument(
      {
        ...cfg,
        documentRuntime: launcher ? { ...cfg.documentRuntime, launcher } : cfg.documentRuntime,
      },
      ctx,
      undefined,
      prepare,
      read,
    );

  // Synthetic Linux installation and transport; never execute the returned command.
  function host(overrides: Record<string, object> = {}, version = "26.1.0") {
    vi.stubGlobal("process", Object.create(process, {
      platform: { value: "linux" },
      versions: { value: { ...process.versions, node: version } },
      getuid: { value: () => 1234 },
    }));
    const system = ["/usr/bin/node", "/usr/bin/env"];
    vi.spyOn(fs, "lstat").mockImplementation(async (path) => {
      const file = system.includes(String(path)) || path === runner;
      return {
        isFile: () => file,
        isDirectory: () => !file,
        uid: system.includes(String(path)) || ["/", "/usr", "/usr/bin"].includes(String(path))
          ? 0
          : 1234,
        mode: path === "/run/user/1234" ? 0o700 : 0o755,
        nlink: 1,
        size: 8192,
        dev: 1,
        ino: 2,
        ...overrides[String(path)],
      } as Awaited<ReturnType<typeof fs.lstat>>;
    });
    vi.spyOn(fs, "stat").mockResolvedValue({ dev: 1, ino: 2 } as Awaited<ReturnType<typeof fs.stat>>);
    return vi.spyOn(Server.prototype, "listen").mockImplementation(function (this: Server, ...args) {
      const ready = args.at(-1);
      if (typeof ready === "function") ready();
      return this;
    });
  }
  afterEach(() => {
    vi.restoreAllMocks();
    vi.unstubAllGlobals();
  });
  it.each([undefined, "hardened"] as const)("keeps the wrapper for %s", async (launcher) => {
    host({}, "24.16.0");
    const result = await invoke(launcher);
    expect(result.command).toBe("/usr/local/bin/graph-document-run " + result.jobId);
  });
  it("uses only the verified packaged runner and one-use ID under clean Node", async () => {
    host();
    const result = await invoke("packaged");
    expect(result.jobId).toMatch(/^[a-f0-9]{64}$/);
    expect(result.command).toBe("/usr/bin/env -i /usr/bin/node " + runner + " " + result.jobId);
  });
  it.each(["timeout", "disconnect", "success"])("native handoff: %s", async (mode) => {
    const listen = host();
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
    try {
      const job = await invoke("packaged");
      const collect = { action: "collect", jobId: job.jobId };
      expect(job.execution).toMatchObject({
        steps: ["native_exec", "collect", "process.poll"],
        execOptions: { host: "gateway", yieldMs: 1500, awaitResults: false },
        doNotWaitForExit: true, doNotPollBeforeCollect: true,
        collect: { ...collect, timeoutMs: 180000 },
      });
      expect(lifecycleResult(documentTool, job)).toMatchObject({nextAction: expect.stringContaining("Never poll")});
      const take = (context = ctx) => processDocument({...cfg, documentRuntime:{...cfg.documentRuntime, launcher:"packaged"}}, context, undefined, collect, read);
      await expect(take()).rejects.toThrow("not_connected");
      const socket = Object.assign(new (await import("node:events")).EventEmitter(), {
        read: () => Buffer.from(job.jobId, "hex"), setTimeout: vi.fn(),
        destroyed: false, destroy() { this.destroyed = true; }, write: vi.fn(),
        async *[Symbol.asyncIterator]() { yield Buffer.from('{"files":[],"result":42}'); },
      });
      (listen.mock.instances[0] as Server).emit("connection", socket);
      socket.emit("readable");
      if (mode === "success") {
        await expect(take()).resolves.toMatchObject({ok:true, result:42});
        expect(socket.write).toHaveBeenCalledOnce();
      } else {
        if (mode === "disconnect") socket.emit("end");
        else vi.advanceTimersByTime(150000);
        expect(socket.destroyed).toBe(true);
        expect(socket.write).not.toHaveBeenCalled();
        const error = mode === "timeout" ? "invalid_document_collect_timeout" : "invalid_document_runner_disconnected";
        await expect(take({...ctx, sessionId:"different"})).rejects.toThrow("invalid_document_request");
        await expect(take()).rejects.toThrow(error);
        expect(lifecycleResult(documentTool, {ok:false,error})).toMatchObject({
          code:error, mutationApplied:false, nextAction:expect.stringContaining("Never replay a write"),
        });
      }
      await expect(take()).rejects.toThrow();
    } finally { endDocuments(ctx.sessionId); vi.useRealTimers(); }
  });
  it("does not accept custom launchers or caller paths", async () => {
    await expect(invoke("/tmp/custom" as "packaged")).rejects.toThrow("access_denied");
    await expect(processDocument(cfg, ctx, undefined, { ...prepare, launcher: "packaged" }, read))
      .rejects.toThrow("invalid_document_request");
  });
  it.each([
    [runner, { isFile: (): boolean => false }],
    [runner, { mode: 0o664 }],
    [runner, { uid: 5678 }],
    [runner, { nlink: 2 }],
    [join(runner, ".."), { isDirectory: (): boolean => false }],
    [join(runner, ".."), { mode: 0o777 }],
    ["/usr/bin/node", { mode: 0o644 }],
    ["/usr/bin/node", { isFile: (): boolean => false }],
    ["/usr/bin/env", { uid: 1234 }],
  ] as const)("rejects an unsafe %s before listening", async (path, override) => {
    const listen = host({ [path]: override });
    await expect(invoke("packaged")).rejects.toThrow("invalid_document_packaged_launcher");
    expect(listen).not.toHaveBeenCalled();
  });
  it("accepts a separate system Node and group mode below a private state root", async () => {
    host({ [join(runner, "../..")]: { mode: 0o700 }, [join(runner, "..")]: { mode: 0o775 },
      "/usr/bin/node": {ino: 3} }, "24.16.0");
    expect((await invoke("packaged")).command).toContain("/usr/bin/node ");
  });
  it("rejects modified runner bytes", async () => {
    const listen = host();
    vi.spyOn(fs, "readFile").mockResolvedValue(Buffer.from("modified"));
    await expect(invoke("packaged")).rejects.toThrow("invalid_document_packaged_launcher");
    expect(listen).not.toHaveBeenCalled();
  });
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
  it("requires a real id for pinned downloads and keeps optional admission optional", () => {
    const pin = {} as NonNullable<Parameters<typeof admitDownload>[5]>;
    const missing = { ...ctx, requesterProfile: undefined, requesterSenderId: undefined };
    expect(admitDownload(cfg, missing, undefined, source, sha(bytes))).toEqual({});
    const failed = admitDownload(cfg, missing, undefined, source, sha(bytes), pin);
    expect(lifecycleResult("onedrive_download", failed)).toMatchObject({
      ok: false, downloadSucceeded: true, documentReady: false, code: "document_requester_missing",
      phase: "failed", nextAction: expect.stringContaining("authenticated"), retrySafety: "safe_after_correction",
    });
    expect(admitDownload(cfg, ctx, undefined, source, sha(bytes), pin)).toMatchObject({documentId: expect.stringMatching(/^[a-f0-9]{64}$/)});
    expect(admitDownload(cfg, {...ctx, backgroundRun:true}, undefined, source, sha(bytes), pin)).toMatchObject({error:"document_context_denied"});
    expect(admitDownload(cfg, ctx, undefined, source, "bad", pin)).toMatchObject({error:"document_registration_failed"});
    expect(admitDownload({...cfg,documentRuntime:undefined}, ctx, undefined, source, sha(bytes), pin)).toMatchObject({error:"document_runtime_unavailable"});
  });
  it("isolates autonomous principals and honors per-agent opt-out", async () => {
    const auto = {...ctx, requesterProfile: undefined,
      inputProvenance:{kind:"internal_system", sourceTool:"session_goal_continue"}};
    const disabled = {...cfg, documentRuntime:{...cfg.documentRuntime, autonomousByAgent:{main:false}}};
    const issue = (conf: typeof cfg, c: Parameters<typeof admitDownload>[1]) =>
      admitDownload(conf, c, undefined, source, sha(bytes)) as {documentId?:string};
    const id = issue(cfg, auto).documentId;
    expect(id).toMatch(/^[a-f0-9]{64}$/);
    expect(issue(disabled, auto)).toEqual({});
    expect(issue(disabled, {...auto, requesterSenderId:"transport"})).toEqual({});
    expect(issue(disabled, ctx).documentId).toBeTruthy();
    expect(issue(cfg, {...auto,inputProvenance:{kind:"external_user"}})).toEqual({});
    expect(issue(cfg, {...auto,agentId:"other"})).toEqual({});
    expect(issue(cfg, {...auto,assertInvocationCurrent:undefined})).toEqual({});
    const request = {...prepare,inputs:[{name:"a.txt",documentId:id}]};
    for (const other of [ctx,{...auto, requesterProfile:{id:"main"},inputProvenance:undefined},
      {...auto,runId:"other"},{...auto,sessionId:"other"}])
      await expect(processDocument(cfg,other,undefined,request,read)).rejects.toThrow();
    await expect(processDocument(cfg,auto,"other",request,read)).rejects.toThrow();
    await expect(processDocument(cfg,auto,undefined,input(),read)).rejects.toThrow();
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
  it.each([true, false])("keeps preparation offline without a plugin prompt (warnings=%s)", async (warningApprovalsRequired) => {
    const config = { ...cfg, warningApprovalsRequired };
    const event = { toolName: documentTool, toolCallId: "doc-local", params: prepare };
    const check = (c: typeof config) =>
      beforeMicrosoftGraphToolCall(c, event, ctx, {}, undefined, undefined, undefined, async () => ctx);
    expect(await check(config)).toBeUndefined();
    expect(await check({ ...config, enabled: false })).toMatchObject({ block: true });
    expect(classifyApproval(documentTool, prepare)).toBe("none");
    expect(classifyApproval(documentTool, { action: "collect" })).toBe("none");
    expect(classifyApproval(documentTool, { action: "unknown" })).toBe("critical");
    const execute = vi.fn(async () => ({ ok: true }));
    let current = true;
    const tool = concrete(
      documentTool,
      {},
      ctx.agentId,
      ctx.sessionId,
      { info: vi.fn(), warn: vi.fn(), error: vi.fn() } as any,
      execute,
      undefined,
      async () => current,
    );
    await tool.execute(event.toolCallId, prepare);
    await tool.execute("retry", { ...prepare, code: "result=43" });
    current = false;
    await tool.execute("stale", prepare);
    expect(execute).toHaveBeenCalledTimes(2);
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
