import { execFileSync } from "node:child_process";
import { randomUUID } from "node:crypto";
import fs from "node:fs/promises";
import { connect, Server } from "node:net";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, expect, it, vi } from "vitest";
import entry from "./index.js";
import { documentTool, endDocuments } from "./documents.js";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";
import { routineProgram } from "./routine-schema.js";

vi.mock("./credential.js", () => ({
  tokenForAuthorizedOperation: vi.fn(async () => "synthetic"),
  readCredential: vi.fn(), exchangeRefreshToken: vi.fn(), selectScope: vi.fn(),
}));

const workbook = `
import io,sys,zipfile
b = io.BytesIO()
s = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
with zipfile.ZipFile(b, "w") as z:
    z.writestr("[Content_Types].xml", "<Types/>")
    z.writestr("xl/workbook.xml", f'<workbook xmlns="{s}" xmlns:r="{r}"><sheets><sheet name="Orders" r:id="r1"/></sheets></workbook>')
    z.writestr("xl/_rels/workbook.xml.rels", f'<Relationships><Relationship Id="r1" Type="{r}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>')
    z.writestr("xl/worksheets/sheet1.xml", f'<worksheet xmlns="{s}"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>')
sys.stdout.buffer.write(b.getvalue())
`;

// Only the fixed, locally generated program for this synthetic intent is run.
const worker = `
import json,sys,base64,pathlib
job = json.load(sys.stdin)
inputs,outputs = [],[]
for i,item in enumerate(job["inputs"]):
    p = pathlib.Path(f"in{i}.xlsx")
    p.write_bytes(base64.b64decode(item["data"]))
    inputs.append(str(p))
if job["outputs"]: outputs.append("out.xlsx")
scope = dict(inputs=inputs, outputs=outputs)
exec(job["code"],scope)
print(json.dumps(dict(result=scope["result"], files=[base64.b64encode(pathlib.Path(p).read_bytes()).decode() for p in outputs])))
`;

let dir: string;
const ctx = {
  agentId: "main", sessionId: "synthetic-routine", sessionKey: "agent:main:synthetic",
  requesterProfile: { id: "synthetic" }, runId: "run", assertInvocationCurrent: vi.fn(),
};
afterEach(async () => {
  endDocuments(ctx.sessionId);
  vi.restoreAllMocks();
  vi.unstubAllEnvs();
  if (dir) await fs.rm(dir, {recursive:true, force:true});
});

async function host(value = 2, writable = true, abortDuringCheck = false, alias = "source.xlsx") {
  dir = await fs.mkdtemp(join(tmpdir(), "routine-"));
  vi.stubEnv("OPENCLAW_STATE_DIR", dir);
  const policy = graphPolicyFixture();
  const root = policy.services.onedrive.allowed_roots[0];
  delete root.agents_instructions;
  root.agents.main.permissions.read = true;
  root.agents.main.permissions.write = writable;
  const source = execFileSync("python3", ["-I", "-c", workbook]);
  const writes: Buffer[] = [];
  const state = {revision:"revision", sourceId:"source", readback: "normal", mismatch:false, status:201};
  const controller = new AbortController();
  let checking = false;
  let contentRead = false;
  const graph = vi.spyOn(globalThis, "fetch").mockImplementation(async (url, init) => {
    const path = String(url);
    if (checking) controller.abort();
    const copy = path.includes("copy.xlsx") || path.endsWith("/items/copy/content");
    if (init?.method === "PUT") {
      writes.push(Buffer.from(init.body as Uint8Array));
      if (state.readback === "malformed") return new Response("{", {status:201});
      if (state.status === 0) throw new Error("lost response");
      if (state.status !== 201) return new Response(null, {status:state.status});
    }
    const readingCopy = copy && init?.method !== "PUT";
    if (readingCopy && state.readback === "denied") return new Response(null, {status:403});
    const data = copy && !state.mismatch ? writes[0] : source;
    if (path.endsWith("/content")) {
      if (readingCopy) contentRead = true;
      return new Response(new Uint8Array(data));
    }
    const replaced = readingCopy && contentRead && state.readback === "replaced";
    const advanced = readingCopy && contentRead && state.readback === "advanced";
    return Response.json({
      id: copy ? (replaced ? "other" : "copy") : state.sourceId, name: copy ? "copy.xlsx" : "source.xlsx",
      size: data.length + (readingCopy && state.readback === "normalized" ? 1 : 0),
      file: {}, eTag: copy ? (advanced || readingCopy && state.readback === "later" ? "B" : "revision") : state.revision, parentReference: {driveId: root.drive_id},
    }, {status: init?.method === "PUT" ? 201 : 200});
  });

  // Redirect only the synthetic runner's socket to the private test directory.
  const lstat = fs.lstat;
  vi.spyOn(fs, "lstat").mockImplementation(((path: string, ...args: any[]) =>
    lstat(path === "/run/user/" + process.getuid!() ? dir : path, ...args)) as typeof fs.lstat);
  const listen = Server.prototype.listen;
  const socketPath = join(dir, "worker.sock");
  vi.spyOn(Server.prototype, "listen").mockImplementation(function (this: Server, ...args: any[]) {
    return listen.call(this, socketPath, args.at(-1));
  } as typeof listen);
  const factories: Record<string, any> = {};
  const hooks: Record<string, any> = {};
  entry.register({
    pluginConfig: { enabled: true, policy, documentRuntime: {
      agents: ["main"], image: "a".repeat(64), trustedDedicatedHost: true,
    }},
    runtime: { state: {resolveStateDir: () => dir}, agent: { session: {
      getSessionEntryAsync: async () => ({sessionId: ctx.sessionId}),
    }}},
    registerTool: (factory: any, options: any) => { factories[options.name] = factory; },
    on: (name: string, hook: any) => { hooks[name] = hook; },
    logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() },
  } as any);
  const upload = "onedrive_upload";
  const download = "onedrive_download";
  const tools: Record<string, any> = {};
  for (const name of [upload, download, documentTool]) {
    expect(factories[name]).toMatchObject({contextVersion: 2});
    tools[name] = factories[name].create(ctx);
  }
  async function call(toolName: string, params: any) {
    const toolCallId = randomUUID();
    const outcome = await hooks.before_tool_call({toolName, toolCallId, params}, ctx);
    const execute = async () => (await tools[toolName].execute(toolCallId, outcome?.params ?? params, controller.signal)).details;
    return {outcome, execute};
  }
  async function offline(tool: string, params: any) {
    const {outcome, execute} = await call(tool, params);
    expect(outcome?.block, outcome?.blockReason).not.toBe(true);
    expect(outcome?.requireApproval).toBeUndefined();
    const result = await execute();
    expect(result).toMatchObject({ok:true});
    return result;
  }
  const intent = {action:"set_values", sheet:"Orders", range:"A1", values:[[{type:"number",value}]]};
  const copy = {rootLabel:root.label, relativePath:"copy.xlsx"};
  const file = await offline(download, {rootLabel:root.label, relativePath:"source.xlsx", bindVersion:true});
  expect(file.documentId).toMatch(/^[a-f0-9]{64}$/);
  const prepared = await offline(documentTool, {
    action:"prepare", inputs:[{name:alias,documentId:file.documentId}], routine:{intent,copy},
  });
  async function collect({jobId,command}: any, verify: boolean) {
    expect(command).toBe("/usr/local/bin/graph-document-run " + jobId);
    // The server stops listening as soon as the launch ticket is authenticated.
    const close = Server.prototype.close;
    let ready!: () => void;
    const authenticated = new Promise<void>(resolve => { ready = resolve; });
    const spy = vi.spyOn(Server.prototype, "close").mockImplementationOnce(function(this: Server) {
      ready();
      return close.call(this);
    });
    const socket = connect(socketPath);
    socket.write(Buffer.from(jobId, "hex"));
    await authenticated;
    spy.mockRestore();
    if (abortDuringCheck) {
      checking = true;
      let received = 0;
      const closed = new Promise<void>(resolve => socket.once("close", () => resolve()));
      socket.on("data", chunk => { received += Buffer.byteLength(chunk); });
      const {execute} = await call(documentTool, {action:"collect",jobId});
      await expect(execute()).resolves.toMatchObject({ok:false});
      await closed;
      expect(controller.signal.aborted).toBe(true);
      expect(received).toBe(0);
      checking = false;
      const retry = await call(documentTool, {action:"collect",jobId});
      expect(await retry.execute()).toMatchObject({ok:false});
      return {noOp:true};
    }
    const reply = async () => {
      let raw = "";
      for await (const chunk of socket) {
        raw += chunk;
        if (!raw.endsWith("\n")) continue;
        const { job } = JSON.parse(raw);
        expect(job.code).toBe(await routineProgram(intent, verify));
        socket.end(execFileSync("python3", ["-I", "-c", worker], {cwd:dir, input:JSON.stringify(job)}));
        return;
      }
    };
    const [result] = await Promise.all([offline(documentTool, {action:"collect",jobId}), reply()]);
    return result;
  }
  const first = await collect(prepared, false);
  const result = first.noOp ? first : await collect(first, true);
  return {result, graph, writes, state, approve: () => call(upload, result.params)};
}

const linuxTest = it.runIf(process.platform === "linux" && !!process.getuid?.());

linuxTest.each([409, 412, 0])("never repeats a conflict or ambiguous dispatch (%i)", async status => {
  const {approve,writes,state} = await host();
  const {outcome, execute} = await approve();
  await outcome.requireApproval.onResolution("allow-once");
  state.status = status;
  expect(await execute()).toMatchObject({
    ok:false, writeStatus: status ? "conflict" : "uncertain",
    mutationApplied: status ? false : "unknown", retrySafety:"do_not_repeat", safeToRetry:false,
  });
  expect((await approve()).outcome.block).toBe(true);
  expect(writes).toHaveLength(1);
});

linuxTest("verifies and dispatches a registered copy once, then reads it back", async () => {
  const {result, graph, writes, approve} = await host();
  expect(result).toMatchObject({nextAction:"onedrive_upload",validation:"verified_locally"});
  const {outcome, execute} = await approve();
  expect(outcome.requireApproval?.description).toContain("copy.xlsx");
  expect(outcome.requireApproval?.description).toContain("content SHA-256");
  expect(outcome.params).toEqual(result.params);
  expect(writes).toHaveLength(0);
  await outcome.requireApproval.onResolution("allow-once");
  expect(await execute()).toMatchObject({ok:true, writeStatus:"accepted", verification:"verified"});
  expect(await execute()).toMatchObject({ok:false});
  expect((await approve()).outcome.block).toBe(true);
  expect(writes).toEqual([await fs.readFile(join(dir, "out.xlsx"))]);
  expect((await fs.readdir(dir)).filter(name => name.endsWith(".dispatch"))).toHaveLength(1);
  expect(graph.mock.calls.filter(([url]) => String(url).endsWith("/items/copy/content"))).toHaveLength(1);
});

linuxTest("returns no continuation for identical values", async () => {
  const {result,writes} = await host(1);
  expect(result.noOp).toBe(true);
  expect(await fs.readdir(join(dir, "media", "inbound"))).toHaveLength(1);
  expect(result.params).toBeUndefined();
  expect(writes).toHaveLength(0);
});

linuxTest.each(["sourceId", "revision"] as const)("stops if source %s changes during approval", async field => {
  const {approve,writes,state} = await host();
  const {outcome, execute} = await approve();
  state[field] = "later";
  await outcome.requireApproval.onResolution("allow-once");
  expect(await execute()).toMatchObject({
    ok:false, error:"document_version_conflict", writeStatus:"failed", mutationApplied:false,
  });
  expect(writes).toHaveLength(0);
});

linuxTest("preserves acceptance and discrepancy guidance after mismatched readback", async () => {
  const {approve,writes,state} = await host();
  const {outcome, execute} = await approve();
  await outcome.requireApproval.onResolution("allow-once");
  state.mismatch = true;
  expect(await execute()).toMatchObject({
    writeStatus:"accepted", verification:"discrepancy", phase:"partial", retrySafety:"do_not_repeat",
    nextAction:expect.stringContaining("do not overwrite"),
  });
  expect(writes).toHaveLength(1);
});

linuxTest.each([true,false])("does not dispatch after denial (write grant %s)", async writable => {
  const {approve,writes} = await host(2,writable);
  const {outcome, execute} = await approve();
  if (writable) await outcome.requireApproval.onResolution("deny");
  else expect(outcome).toMatchObject({block:true, blockReason:"access_denied"});
  expect(await execute()).toMatchObject({ok:false});
  expect(writes).toHaveLength(0);
});

linuxTest.each([
  ["malformed", "unavailable"],
  ["advanced", "later_revision"],
  ["replaced", "unavailable"],
  ["later", "later_revision"],
  ["denied", "unavailable"],
  ["normalized", "verified"],
])("separates provider acceptance from %s readback", async (mode, verification) => {
  const {approve, writes, state, graph} = await host();
  const {outcome, execute} = await approve();
  await outcome.requireApproval.onResolution("allow-once");
  state.readback = mode;
  expect(await execute()).toMatchObject({
    writeStatus:"accepted", mutationApplied:true, verification, safeToRetry:false,
  });
  const reads = graph.mock.calls.filter(([url]) => String(url).endsWith("/items/copy/content"));
  expect(reads).toHaveLength(["normalized", "advanced", "replaced"].includes(mode) ? 1 : 0);
  expect(writes).toHaveLength(1);
});

linuxTest.each(["deny", "cancelled", "timeout"])("retires the copy after %s", async decision => {
  const {approve, writes} = await host();
  const {outcome} = await approve();
  await outcome.requireApproval.onResolution(decision);
  expect((await approve()).outcome.block).toBe(true);
  expect(writes).toHaveLength(0);
});


linuxTest("delivers zero worker bytes if cancelled during source recheck", async () => {
  const {writes} = await host(2, true, true);
  expect(writes).toHaveLength(0);
});

linuxTest("keeps a valid input alias distinct from the verification candidate", async () => {
  const { result, writes } = await host(2, true, false, "verification.xlsx");
  expect(result).toMatchObject({nextAction:"onedrive_upload", validation:"verified_locally"});
  expect(writes).toHaveLength(0);
});
