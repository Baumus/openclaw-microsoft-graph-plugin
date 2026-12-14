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

// Only the fixed, locally generated program for this synthetic intent is run.
const worker = `
import json,sys,base64,pathlib
job = json.load(sys.stdin)
inputs,outputs = [],[]
for i,item in enumerate(job["inputs"]):
    p = pathlib.Path(f"in{i}" + pathlib.Path(item["name"]).suffix)
    p.write_bytes(base64.b64decode(item["data"]))
    inputs.append(str(p))
if job["outputs"]: outputs.append("out" + pathlib.Path(job["outputs"][0]["name"]).suffix)
scope = dict(inputs=inputs, outputs=outputs)
try:
    exec(job["code"],scope)
except ValueError as exc:
    # Report the actual verifier exception to the harness, not to the tool.
    if not scope.get("verify"): raise
    print(json.dumps(dict(rejected=str(exc))))
    sys.exit(0)
print(json.dumps(dict(result=scope["result"], files=[base64.b64encode(pathlib.Path(p).read_bytes()).decode() for p in outputs])))
`;

let dir: string;
const ctx = {
  agentId: "main", sessionId: "synthetic-routine", sessionKey: "agent:main:synthetic",
  requesterProfile: { id: "synthetic" }, runId: "run", assertInvocationCurrent: vi.fn(),
};
afterEach(async () => {
  endDocuments(ctx.sessionId);
  vi.useRealTimers();
  vi.restoreAllMocks();
  vi.unstubAllEnvs();
  if (dir) await fs.rm(dir, {recursive:true, force:true});
});


// Read the persisted package independently of both worker reports and upload buffers.
function snapshot(bytes: Buffer, inspectNotes = false) {
  return JSON.parse(execFileSync("python3", ["-IB", "-c", `
import io, json, sys, zipfile, xml.etree.ElementTree as ET
with zipfile.ZipFile(io.BytesIO(sys.stdin.buffer.read())) as archive:
    sheet = ET.fromstring(archive.read("xl/worksheets/sheet2.xml"))
    table = ET.fromstring(archive.read("xl/tables/table1.xml"))
    def rows(sheet):
        return [[r.get("r"), [[c.get("r"), c.get("t"), c.findtext(".//{*}t"),
                              c.findtext("{*}v"), c.findtext("{*}f"), c.get("s")]
                             for c in r.findall("{*}c")]]
              for r in sheet.findall(".//{*}row")]
    notes = archive.read("xl/worksheets/sheet1.xml")
    print(json.dumps(dict(
        rows=rows(sheet),
        table=table.get("ref"), filter=table.find("{*}autoFilter").get("ref"),
        notes=rows(ET.fromstring(notes)) if sys.argv[1] == "true" else notes.decode())))
`, String(inspectNotes)], {input: bytes, encoding: "utf8"}));
}

const linuxTest = it.runIf(process.platform === "linux" && !!process.getuid?.());

const appendCases = ["accepted", "existing key", "batch duplicate", "lost ack", "malformed second row"] as const;
linuxTest.each(appendCases)("registered append: %s", exercise);
linuxTest("registered set: persisted typed 2x2", () => exercise("matrix"));
linuxTest("registered set: reordered key repeated on saved copy is a no-op", () => exercise("keyed"));

const previewCases = ["corrected preview saved", "stale preview rejected"] as const;
linuxTest.each(previewCases)("registered set: T04 %s", exercise);

const corruptions = [
  ["wrong_record", "wrong cell value"],
  ["lost_formula_with_cached_value_intact", "unrelated package change"],
  ["changed_number_format", "unrelated package change"],
  ["missing_sheet_without_dangling_references", "package parts differ"],
  ["missing_drawing", "excel_unsupported_fidelity"],
] as const;
linuxTest.each(corruptions)("registered set: T08 rejects %s", (name, reason) => exercise({name, reason}));

// Reuse the preservation suite's exact mutations and reader assertions. The
// editing worker claims success; only the separate verifier can reject it.
function corruptedFixture(name: string) {
  return JSON.parse(execFileSync("python3", ["-IB", "-c", `
import base64, json, pathlib, sys
sys.path.insert(0, str(pathlib.Path("scripts").resolve()))
from test_excel_preservation import Preservation, x
class Capture(Preservation):
    def reject(self, reason, status="Paid"):
        super().reject(reason, status)
        encode = lambda path: base64.b64encode(path.read_bytes()).decode()
        print(json.dumps(dict(source=encode(self.source), candidate=encode(self.output), result=self.edit)))
case = Capture()
try:
    case.setUp()
    case.edit = case.run_excel(x.SET, [case.source], [case.output])
    getattr(case, "test_" + sys.argv[1])()
finally:
    case.doCleanups()
`, name], {encoding:"utf8"}));
}

async function exercise(scenario: typeof appendCases[number] | "matrix" | "keyed" | typeof previewCases[number]
  | {name:string; reason:string}) {
  const corruption = typeof scenario === "object" ? scenario : undefined;
  const fixture = corruption && corruptedFixture(corruption.name);
  const previewCase = scenario === "corrected preview saved" || scenario === "stale preview rejected";
  const matrix = scenario === "matrix" || previewCase;
  dir = await fs.mkdtemp(join(tmpdir(), "routine-"));
  vi.stubEnv("OPENCLAW_STATE_DIR", dir);
  const policy = graphPolicyFixture();
  const root = policy.services.onedrive.allowed_roots[0];
  delete root.agents_instructions;
  root.agents.main.permissions.read = true;
  root.agents.main.permissions.write = true;
  const sourceName = "source.xlsx";
  const copyName = "copy.xlsx";
  const source = fixture ? Buffer.from(fixture.source as string, "base64") : execFileSync("python3", ["-IB", "-c", `
import pathlib, runpy, sys
helpers = runpy.run_path("scripts/test_excel.py")
path = pathlib.Path(sys.argv[1]) / "orders.xlsx"
helpers["save"](path, helpers["fixture"](reverse=sys.argv[2] == "keyed"))
sys.stdout.buffer.write(path.read_bytes())
`, dir, String(scenario)]);

  const before = snapshot(source, matrix);
  const store = new Map([[sourceName, Buffer.from(source)]]);
  const writes: string[] = [];
  let sourceVersion = "v1";
  let reads = 0;
  vi.spyOn(globalThis, "fetch").mockImplementation(async (url, init) => {
    const path = String(url);
    const copy = path.includes(copyName) || path.endsWith("/items/copy/content") || path.endsWith("/items/copy");
    const name = copy ? copyName : sourceName;
    const method = init?.method ?? "GET";
    const put = method === "PUT";
    if (method !== "GET") writes.push(put ? name : method);
    if (put) {
      if (!init?.body) throw new Error("Missing copy body");
      store.set(name, Buffer.from(init.body as Uint8Array));
      if (scenario === "lost ack") throw Error("response lost after storage");
    }
    const data = store.get(name);
    if (!data) return new Response(null, {status:404});
    if (!put && path.endsWith("/content")) {
      if (copy) reads++;
      return new Response(new Uint8Array(data));
    }
    return Response.json({
      id: copy ? "copy" : "source", name, size: data.length, file: {},
      eTag: copy ? "v2" : sourceVersion, parentReference: {driveId: root.drive_id},
    }, {status: put ? 201 : 200});
  });
  const controller = new AbortController();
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

  const secondId = scenario === "existing key" ? "0018" : scenario === "batch duplicate" ? "0019" : "0020";
  const text = (value: string) => ({type:"text", value});
  const intent = matrix ? {
    action:"set_values", sheet:"Notes", range:"A1:B2",
    values:[[{type:"clear"}, text("=1+1")], [{type:"date", value:"2024-02-29"}, text("001234567890123456789")]],
  } : scenario === "keyed" || corruption ? {
    ...(corruption ? {expected:[[text("Open")]]} : {}),
    action:"set_values", table:"Orders", key:{column:"ID", value:text("0017")},
    columns:["Status"], values:[[text("Paid")]],
  } : {
    action:"append_rows", table:"Orders", columns:["Status","ID"], uniqueKey:"ID",
    rows:[[text("New"), text("0019")], scenario === "malformed second row" ? [text("Done")] : [text("Done"), text(secondId)]],
  };
  const copy = {rootLabel:root.label, relativePath:copyName};
  const file = await offline(download, {rootLabel:root.label, relativePath:sourceName, bindVersion:true});
  expect(file.documentId).toMatch(/^[a-f0-9]{64}$/);

  const request = (name: string, documentId: string, relativePath: string) => ({
    action:"prepare", inputs:[{name, documentId}], routine:{intent, copy:{...copy, relativePath}},
  });
  const params = request(sourceName, file.documentId, copyName);
  if (scenario === "malformed second row") {
    const {outcome, execute} = await call(documentTool, params);
    expect(outcome?.block).not.toBe(true);
    expect(outcome?.requireApproval).toBeUndefined();
    const refusal = await execute();
    expect(refusal).toMatchObject({ok:false, error:"invalid_document_request"});
    expect(refusal.command).toBeUndefined();
    expect(refusal.params).toBeUndefined();
    expect(Server.prototype.listen).not.toHaveBeenCalled();
    expect(writes).toEqual([]);
    expect(store).toEqual(new Map([[sourceName, source]]));
    return;
  }
  let verifierRejection: string | undefined;
  async function collect({jobId,command}: any, verify: boolean, expectedIntent = intent, inspect?: (bytes: Buffer) => void) {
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
    const reply = async () => {
      let raw = "";
      for await (const chunk of socket) {
        raw += chunk;
        if (!raw.endsWith("\n")) continue;
        const { job } = JSON.parse(raw);
        expect(job.code).toBe(await routineProgram(expectedIntent, verify));

        if (corruption) {
          expect(job.inputs.map((input: any) => input.data)).toEqual(
            verify ? [fixture.source, fixture.candidate] : [fixture.source]);
          if (!verify) {
            socket.end(JSON.stringify({result:fixture.result, files:[fixture.candidate]}));
            return;
          }
        }
        const response = execFileSync("python3", ["-IB", "-c", worker],
          {cwd:dir, input:JSON.stringify(job)});
        if (corruption) {
          const reply = JSON.parse(response.toString());
          if (corruption.name !== "missing_drawing") {
            verifierRejection = reply.rejected;
            // An unhandled verification exception produces no worker result.
            socket.end();
            return;
          }
          verifierRejection = "excel_" + reply.result.excelRefusal;
        }
        if (inspect) inspect(Buffer.from(JSON.parse(response.toString()).files[0], "base64"));
        if (scenario === "existing key" || scenario === "batch duplicate") {
          expect(JSON.parse(response.toString()).files).toEqual([source.toString("base64")]);
        }
        socket.end(response);
        return;
      }
    };
    const {execute} = await call(documentTool, {action:"collect",jobId});
    const [result] = await Promise.all([execute(), reply()]);
    return result;
  }

  // Preview has no upload token: applying requires a separate version-bound job.
  async function preview(proposal: typeof intent) {
    const job = await offline(documentTool, {...params, routine:{intent:proposal}});
    let candidate: ReturnType<typeof snapshot>;
    const edit = await collect(job, false, proposal, bytes => { candidate = snapshot(bytes, true); });
    const report = await collect(edit, true, proposal);
    expect(report).toMatchObject({
      ok:true, preview:true, validation:"verified_locally", mutationApplied:false,
      result:{sheet:"Notes", range:"A1:B2", count:4},
    });
    expect(report.nextAction).toContain("Preview only");
    expect(report.params).toBeUndefined();
    expect(report.writeStatus).toBeUndefined();
    expect(writes).toEqual([]);
    expect(store).toEqual(new Map([[sourceName, source]]));
    return {jobId:job.jobId, candidate, result:report.result};
  }

  let corrected;
  if (previewCase) {
    const draft = structuredClone(intent);
    draft.values![1][1] = text("wrong ID");
    const initial = await preview(draft);
    corrected = await preview(intent);
    expect(corrected.jobId).not.toBe(initial.jobId);
    const expected = structuredClone(initial.candidate);
    const b2 = expected.notes[1][1][1];
    expect(b2).toEqual(["B2", "inlineStr", "wrong ID", null, null, null]);
    b2[2] = "001234567890123456789";
    expect(corrected.candidate).toEqual(expected);
    if (scenario === "stale preview rejected") {
      sourceVersion = "v3";
      const launches = vi.mocked(Server.prototype.listen).mock.calls.length;
      const {outcome, execute} = await call(documentTool, params);
      expect(outcome?.block).not.toBe(true);
      expect(outcome?.requireApproval).toBeUndefined();
      const refusal = await execute();
      expect(refusal).toMatchObject({ok:false, error:"document_version_conflict", mutationApplied:false});
      expect(refusal.params).toBeUndefined();
      expect(refusal.command).toBeUndefined();
      expect(Server.prototype.listen).toHaveBeenCalledTimes(launches);
      expect(writes).toEqual([]);
      expect(store).toEqual(new Map([[sourceName, source]]));
      return;
    }
  }
  const prepared = await offline(documentTool, params);
  if (corrected) expect(prepared.jobId).not.toBe(corrected.jobId);
  const first = await collect(prepared, false);
  if (scenario === "existing key" || scenario === "batch duplicate") {
    expect(first).toMatchObject({ok:false, error:"excel_key_conflict", writeAttempted:false, safeToRetry:false});
    expect(first.nextAction).not.toBe(upload);
    expect(first.params).toBeUndefined();
    expect(writes).toEqual([]);
    expect([...store.keys()]).toEqual([sourceName]);
    expect(store.get(sourceName)).toEqual(source);
    return;
  }
  expect(first.ok).toBe(true);
  if (corruption) {
    expect(first.params).toBeUndefined();
    expect(first.jobId).not.toBe(prepared.jobId);
    expect(first.nextAction).not.toBe(upload);
    const refusal = await collect(first, true);
    expect(verifierRejection).toBe(corruption.reason);
    expect(refusal).toMatchObject({ok:false, error:corruption.name === "missing_drawing"
      ? "excel_unsupported_fidelity" : "invalid_document_worker_reply"});
    expect(refusal.nextAction).not.toBe(upload);
    expect(refusal.params).toBeUndefined();
    expect(refusal.command).toBeUndefined();
    expect(writes).toEqual([]);
    expect(store).toEqual(new Map([[sourceName, source]]));
    return;
  }
  const result = await collect(first, true);
  expect(result).toMatchObject({ok:true, nextAction:upload, validation:"verified_locally"});
  const {outcome, execute} = await call(upload, result.params);
  expect(writes).toEqual([]);
  await outcome.requireApproval.onResolution("allow-once");
  const receipt = await execute();
  if (scenario === "lost ack") {
    expect(receipt).toMatchObject({ok:false, writeStatus:"uncertain", mutationApplied:"unknown",
      verification:"unavailable", retrySafety:"do_not_repeat", safeToRetry:false});
  } else {
    expect(receipt).toMatchObject({ok:true, writeStatus:"accepted", verification:"verified"});
    expect(reads).toBe(1);
  }
  expect(await execute()).toMatchObject({ok:false});
  expect((await call(upload, result.params)).outcome.block).toBe(true);
  expect(writes).toEqual([copyName]);
  expect(store.get(sourceName)).toEqual(source);
  if (matrix) {
    expect(receipt.plannedChange).toMatchObject({sheet:"Notes", range:"A1:B2", count:4});
    const original = before.notes[0][1];
    expect(original.slice(0, 2)).toEqual([
      ["A1", null, null, "0", null, null], ["B1", "b", null, "0", null, null],
    ]);
    const persisted = snapshot(store.get(copyName)!, true);
    if (corrected) {
      expect(result.result).toEqual(corrected.result);
      expect(persisted).toEqual(corrected.candidate);
    }
    expect(persisted).toEqual({
      ...before, notes:[
        ["1", [["A1", null, null, null, null, null], ["B1", "inlineStr", "=1+1", null, null, null], ...original.slice(2)]],
        ["2", [["A2", "d", null, "2024-02-29", null, null], ["B2", "inlineStr", "001234567890123456789", null, null, null]]],
      ],
    });
    return;
  }
  if (scenario === "keyed") {
    const saved = Buffer.from(store.get(copyName)!);
    const expected = structuredClone(before);
    expect(expected.rows[2]).toEqual(["4", [
      ["A4", "inlineStr", "Open", null, null, null], ["B4", "inlineStr", "0017", null, null, null],
    ]]);
    expected.rows[2][1][0][2] = "Paid";
    expect(snapshot(saved)).toEqual(expected);
    // Fresh version-bound download, same session and intent, distinct prospective destination.
    const downloaded = await offline(download, {...copy, bindVersion:true});
    expect(downloaded.documentId).toMatch(/^[a-f0-9]{64}$/);
    expect(downloaded.documentId).not.toBe(file.documentId);
    expect(reads).toBeGreaterThan(1);
    const repeat = await offline(documentTool, request(copyName, downloaded.documentId, "repeat.xlsx"));
    const noOp = await collect(repeat, false);
    expect(noOp).toMatchObject({ok:true, noOp:true, result:{changed:false, count:0}});
    expect(noOp.nextAction).toContain("No changes needed");
    expect(noOp.writeStatus).toBeUndefined();
    expect(noOp.params).toBeUndefined();
    expect(noOp.command).toBeUndefined();
    expect(writes).toEqual([copyName]);
    expect(store).toEqual(new Map([[sourceName, source], [copyName, saved]]));
    return;
  }
  const cell = (address: string, value: string) => [address, "inlineStr", value, null, null, null];
  expect(snapshot(store.get(copyName)!)).toEqual({
    ...before, table:"A1:B6", filter:"A1:B6",
    rows:[
      ...before.rows.slice(0, 3),
      ["5", [cell("A5","0019"), cell("B5","New")]],
      ["6", [cell("A6","0020"), cell("B6","Done")]],
      ...before.rows.slice(3),
    ],
  });
}
