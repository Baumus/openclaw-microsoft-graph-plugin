import { execFileSync } from "node:child_process";
import { createVaultCredential } from "./credential-vault.js";
import { randomBytes, randomUUID } from "node:crypto";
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
    p = pathlib.Path(f"in{i}" + pathlib.Path(item["name"]).suffix)
    p.write_bytes(base64.b64decode(item["data"]))
    inputs.append(str(p))
if job["outputs"]: outputs.append("out" + pathlib.Path(job["outputs"][0]["name"]).suffix)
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
  vi.useRealTimers();
  vi.restoreAllMocks();
  vi.unstubAllEnvs();
  if (dir) await fs.rm(dir, {recursive:true, force:true});
});

async function host({
  compareMode = "", lookup = false, compare = false, pageExcel = false, wordRead = false, linkedRead = false, original = false, append = false, value = 2, writable = true, preview = false, oversizedRead = false, mixedPdf = false, abortDuringCheck = false, stall, format = "xlsx", alias = "source." + format,
}: {
  compareMode?: string;
  lookup?: boolean;
  compare?: boolean;
  wordRead?: boolean;
  pageExcel?: boolean;
  linkedRead?: boolean;
  original?: boolean;
  append?: boolean;
  value?: number;
  writable?: boolean;
  preview?: boolean;
  oversizedRead?: boolean;
  mixedPdf?: boolean;
  abortDuringCheck?: boolean;
  stall?: "recheck" | "edit" | "verify";
  format?: "xlsx" | "docx" | "pdf";
  alias?: string;
} = {}) {
  dir = await fs.mkdtemp(join(tmpdir(), "routine-"));
  vi.stubEnv("OPENCLAW_STATE_DIR", dir);
  const installed = process.env.GRAPH_OFFICE_ENTRY;
  const key = randomBytes(32).toString("base64url");
  if (installed) await createVaultCredential(dir,{tenant:"common",clientId:"test",refreshToken:"fixture-only-token",scopes:["Files.ReadWrite","Files.Read","Mail.Read","offline_access"]},key);
  const policy = graphPolicyFixture();
  if (original && append) Object.assign(policy.rules,{warningApprovalsByService:{onedrive:false}});
  const root = policy.services.onedrive.allowed_roots[0];
  delete root.agents_instructions;
  if (linkedRead) root.shortcut_bindings = [{path:"Shared", alias_drive_id:root.drive_id,
    alias_item_id:"alias", drive_id:"other-drive", item_id:"folder"}];
  root.agents.main.permissions.read = true;
  root.agents.main.permissions.write = writable;
  const sourceName = "source." + format;
  const copyName = "copy." + format;
  function fixture(label: string) {
    if (format === "xlsx") {
      if (append || lookup) return execFileSync("python3", ["-IB", "-c", `
import pathlib, runpy, sys
helpers = runpy.run_path("scripts/test_excel.py")
path = pathlib.Path(sys.argv[1]) / "orders.xlsx"
helpers["save"](path, helpers["fixture"]())
sys.stdout.buffer.write(path.read_bytes())
`, dir]);
      const fixtureCode = oversizedRead ? workbook.replace(
        '<c r="A1"><v>1</v></c>',
        '<c r="A1" t="inlineStr"><is><t>' + "Z".repeat(20000) + '</t></is></c>',
      ) : workbook;
      return execFileSync("python3", ["-I", "-c", fixtureCode]);
    }
    return execFileSync("python3", ["-IB", "-c", `
import pathlib, runpy, sys
kind, folder, label, mixed = sys.argv[1:5]
path = pathlib.Path(folder) / (label + "." + kind)
if kind == "docx":
    helpers=runpy.run_path("scripts/test_word.py")
    body=helpers["BODY"]
    if sys.argv[5]=="true":
        body=body.replace("<w:p>",'<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>')
    if sys.argv[6] and label=="Bravo":
        body=body.replace("prefix","changed") + "<w:p><w:r><w:t>added</w:t></w:r></w:p>"
    helpers["fixture"](path,body)
elif mixed == "true":
    runpy.run_path("scripts/test_pdf.py")["mixed_fixture"](path)
else:
    text = b"BT /F 12 Tf 10 260 Td (" + label.encode() + b") Tj ET"
    runpy.run_path("scripts/test_pdf.py")["fixture"](path, [(text, 0)])
sys.stdout.buffer.write(path.read_bytes())
`, format, dir, label, String(mixedPdf), String(lookup), compareMode]);
  }
  const source = fixture("Alpha");
  const second = compare ? fixture("Bravo") : format === "pdf" && !mixedPdf ? fixture("Bravo") : undefined;
  const writes: Buffer[] = [];
  const state = {applyBeforeLoss:false, persisted:[] as Buffer[], denySecond:false, driftSecond:false, revision:"revision", sourceId:"source", readback: "normal", mismatch:false, status:original ? 200 : 201};
  const controller = new AbortController();
  let checking = false;
  let entered!: () => void, release!: () => void;
  const started = new Promise<void>(resolve => { entered = resolve; });
  const held = new Promise<void>(resolve => { release = resolve; });
  let contentRead = false;
  const graph = vi.spyOn(globalThis, "fetch").mockImplementation(async (url, init) => {
    const path = String(url);
      if(installed && new URL(path).hostname==="login.microsoftonline.com") return Response.json({access_token:"fixture-only-access",expires_in:3600,scope:"Files.ReadWrite Files.Read Mail.Read",client_info:Buffer.from(JSON.stringify({uid:"11111111-1111-4111-8111-111111111111",utid:"22222222-2222-4222-8222-222222222222"})).toString("base64url")});
    if (checking && stall === "recheck") {
      entered();
      await held;
    } else if (checking) controller.abort();
    if (linkedRead) {
      if (path.includes(":/Shared:")) return Response.json({name:"Shared", id:"alias",
        parentReference:{driveId:root.drive_id,id:root.item_id},
        remoteItem:{id:"folder",parentReference:{driveId:"other-drive"}}});
      if (path.includes("/drives/other-drive/items/folder?")) return Response.json({
        id:"folder", name:"Canonical", folder:{}, parentReference:{driveId:"other-drive"}});
      if (path.endsWith("/content")) expect(path).toMatch(/\/drives\/other-drive\/items\/source\/content$/);
    }
    const copy = path.includes(copyName) || path.endsWith("/items/copy/content");
    const other = path.includes(("second."+format)) || path.endsWith("/items/second/content");
    if ((original || wordRead) && state.readback==="revoked") return new Response(null,{status:403});
    if (other && state.denySecond) return new Response(null, {status:403});
    if (init?.method === "PUT") {
      writes.push(Buffer.from(init.body as Uint8Array));
      if (state.status === 200 || state.status === 201 || (state.status === 0 && state.applyBeforeLoss)) {
        if (state.readback === "recompressed") {
          state.persisted.push(execFileSync("python3", ["-IB", "-c", `
import io, sys, zipfile
original = sys.stdin.buffer.read()
out = io.BytesIO()
with zipfile.ZipFile(io.BytesIO(original)) as src:
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED, compresslevel=1) as dst:
        for part in src.infolist():
            dst.writestr(part.filename, src.read(part))
    with zipfile.ZipFile(out) as saved:
        assert saved.namelist() == src.namelist()
        parts = list(zip(saved.infolist(), src.infolist()))
        assert all(saved.read(a) == src.read(b) for a, b in parts)
        assert any(a.compress_size != b.compress_size for a, b in parts)
sys.stdout.buffer.write(out.getvalue())
`], {input:writes[0]}));
        } else {
          // Return a valid but incorrect workbook with identical size and eTag.
          state.persisted.push(state.mismatch ? execFileSync("python3", ["-IB", "-c", `
import io, sys, zipfile
out = io.BytesIO()
with zipfile.ZipFile(io.BytesIO(sys.stdin.buffer.read())) as src, zipfile.ZipFile(out, "w") as dst:
    for info in src.infolist():
        data = src.read(info)
        if info.filename == "xl/worksheets/sheet1.xml":
            assert data.count(b">2<") == 1
            data = data.replace(b">2<", b">9<")
        dst.writestr(info, data)
sys.stdout.buffer.write(out.getvalue())
`], {input:writes[0]}) : Buffer.from(init.body as Uint8Array));
        }
      }
      if (state.readback === "malformed") return new Response("{", {status:state.status});
      if (state.status === 0) throw new Error("lost response");
      if (state.status !== 200 && state.status !== 201) return new Response(null, {status:state.status});
    }
    if (original && state.persisted.length) {
      const eTag=state.readback==="wildcard" ? "*" : state.readback==="unchanged" ? state.revision : "B";
      if (init?.method==="PUT") return Response.json({
        id:state.readback==="wrongId" ? "other" : state.sourceId,eTag,size:state.persisted[0].length,
      });
      if (state.readback==="missing" && path.endsWith("/content")) return new Response(null,{status:404});
      if (path.endsWith("/content")) {
        contentRead=true;
        return new Response(new Uint8Array(state.persisted[0]));
      }
      return Response.json({id:state.sourceId,name:sourceName,file:{},parentReference:{driveId:root.drive_id},
        size:state.persisted[0].length+1,eTag:contentRead && state.readback==="advanced" ? "C" : eTag});
    }
    const readingCopy = copy && init?.method !== "PUT";
    if (readingCopy && state.readback === "denied") return new Response(null, {status:403});
    if (readingCopy && state.readback === "missing" && path.endsWith("/content")) return new Response(null, {status:404});
    const data = copy ? state.persisted[0] ?? writes[0] : other ? second! : source;
    if (path.endsWith("/content")) {
      if (readingCopy) contentRead = true;
      return new Response(new Uint8Array(data));
    }
    const replaced = readingCopy && contentRead && state.readback === "replaced";
    const advanced = readingCopy && contentRead && state.readback === "advanced";
    return Response.json({
      id: copy ? (replaced ? "other" : "copy") : other ? "second" : state.sourceId,
      name: copy ? copyName : other ? ("second."+format) : sourceName,
      size: data.length + (copy && state.readback === "normalized" ? 1 : 0),
      file: {}, eTag: copy ? (advanced || readingCopy && state.readback === "later" ? "B" : "revision") : other && state.driftSecond ? "later" : state.revision, parentReference: linkedRead ? {driveId:"other-drive",id:"folder"} : {driveId: root.drive_id},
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
  const plugin=installed ? (await import(installed)).default : entry;
  plugin.register({
    pluginConfig: { enabled: true, policy, ...(installed?{credentialVaultKey:key}:{}), documentRuntime: {
      agents: ["main"], image: "a".repeat(64), trustedDedicatedHost: true,
    }},
    runtime: { state: {resolveStateDir: () => dir}, agent: { session: {
      getSessionEntryAsync: async () => ({sessionId: ctx.sessionId}),
    }}},
    registerTool: (factory: any, options: any) => { factories[options.name] = factory; },
    on: (name: string, hook: any) => { hooks[name] = hook; },
    logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() },
  } as any);
  const upload = original ? "onedrive_update" : "onedrive_upload";
  const download = "onedrive_download";
  const tools: Record<string, any> = {};
  for (const name of ["onedrive_update","onedrive_upload",download,documentTool]) {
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
  const intent = lookup ? (format==="docx" ? {action:"read_section",position:1} :
    {action:"find_rows",table:"Orders",criteria:[{column:"ID",equals:{type:"text",value:"0017"}}]}) : compare ? {action:"compare_"+format,limit:1} : wordRead ? {action:"read_body",limit:1} : append ? {
    action:"append_rows", table:"Orders", columns:["ID","Status"], uniqueKey:"ID",
    rows:[
      [{type:"text",value:"0019"}, {type:"text",value:"New"}],
      [{type:"text",value:"0020"}, {type:"text",value:"Done"}],
    ],
  } : oversizedRead || linkedRead ? {action:"read_range", sheet:"Orders", range:pageExcel?"A1:B1":"A1"}
    : mixedPdf ? {action:"extract_pdf"}
    : format === "docx"
    ? {action:"replace_text", scope:"body", find:"{{x}}", replacement:"A & B", expectedCount:1}
    : format === "pdf"
    ? {action:"merge_pdf", parts:[{source:2}, {source:1}]}
    : {action:"set_values", sheet:"Orders", range:"A1", values:[[{type:"number",value}]]};
  const copy = {rootLabel:root.label, relativePath:copyName};
  const sourcePath = {rootLabel:root.label, relativePath:linkedRead ? "Shared/"+sourceName : sourceName};
  if (linkedRead) expect((await offline(download, sourcePath)).bytes).toBe(source.length);
  const file = await offline(download, {...sourcePath, bindVersion:true, ...(linkedRead ? {sandboxCopy:true} : {})});
  if (linkedRead) expect(file.sandboxCopy).toMatchObject({ok:false, error:"sandbox_unavailable"});
  expect(file.documentId).toMatch(/^[a-f0-9]{64}$/);
  const inputs = [{name:alias, documentId:file.documentId}];
  if (second) {
    const next = await offline(download, {rootLabel:root.label, relativePath:("second."+format), bindVersion:true});
    inputs.push({name:("second."+format), documentId:next.documentId});
  }
  // Keep the registered hooks and Unix socket real; advance only the job deadline.
  if (stall) vi.useFakeTimers({toFake:["Date", "setTimeout", "clearTimeout"]});
  const prepared = await offline(documentTool, {
    action:"prepare", inputs, routine:lookup || compare || wordRead || linkedRead || preview || oversizedRead || mixedPdf ? {intent} : original ? {intent,replaceOriginal:true} : {intent,copy},
  });
  async function collect({jobId,command,expires}: any, verify: boolean, selection:object=intent, revoked=false) {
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
    if (revoked) {
      state.readback="revoked";
      let received=0;
      const closed=new Promise<void>(resolve=>socket.once("close",()=>resolve()));
      socket.on("data",chunk=>{received+=Buffer.byteLength(chunk)});
      const {execute}=await call(documentTool,{action:"collect",jobId});
      const failure=await execute();
      await closed;
      expect(received).toBe(0);
      return failure;
    }
    if (abortDuringCheck || stall === "recheck") {
      checking = true;
      let received = 0;
      const closed = new Promise<void>(resolve => socket.once("close", () => resolve()));
      socket.on("data", chunk => { received += Buffer.byteLength(chunk); });
      const {execute} = await call(documentTool, {action:"collect",jobId});
      const pending = execute();
      try {
        if (stall === "recheck") {
          await started;
          await vi.advanceTimersByTimeAsync(expires - Date.now());
        }
        await expect(pending).resolves.toMatchObject({ok:false});
        await closed;
        expect(controller.signal.aborted).toBe(abortDuringCheck);
      } finally {
        release();
      }
      await new Promise<void>(resolve => setImmediate(resolve));
      expect(received).toBe(0);
      checking = false;
      const retry = await call(documentTool, {action:"collect",jobId});
      expect(await retry.execute()).toMatchObject({ok:false});
      return {noOp:true};
    }
    const stalled = stall === (verify ? "verify" : "edit");
    let requestsAtDelivery: number | undefined;
    const reply = async () => {
      let raw = "";
      for await (const chunk of socket) {
        raw += chunk;
        if (!raw.endsWith("\n")) continue;
        const { job } = JSON.parse(raw);
        expect(job.code).toBe(await routineProgram(selection, verify));
        if (stalled) {
          // The authenticated worker has received the entire job but never replies.
          const closed = new Promise<void>(resolve => socket.once("close", () => resolve()));
          requestsAtDelivery = graph.mock.calls.length;
          expect(expires).toBeGreaterThan(Date.now());
          await vi.advanceTimersByTimeAsync(expires - Date.now());
          await closed;
          return;
        }
        const response=execFileSync("python3", ["-I", "-c", worker], {cwd:dir, input:JSON.stringify(job)});
        if(compareMode==="late") state.denySecond=true;
        socket.end(response);
        return;
      }
    };
    if (stalled) {
      const params = {action:"collect",jobId};
      const {execute} = await call(documentTool, params);
      const [failure] = await Promise.all([execute(), reply()]);
      const retry = await call(documentTool, params);
      expect(await retry.execute()).toMatchObject({ok:false});
      expect(requestsAtDelivery).toBeDefined();
      expect(graph.mock.calls.length).toBe(requestsAtDelivery);
      return failure;
    }
    if(compareMode==="late"){
      const {execute}=await call(documentTool,{action:"collect",jobId});
      return (await Promise.all([execute(),reply()]))[0];
    }
    const [result] = await Promise.all([offline(documentTool, {action:"collect",jobId}), reply()]);
    return result;
  }
  const first = await collect(prepared, false);
  const result = stall === "edit" || lookup || compare || wordRead || first.noOp || linkedRead || oversizedRead || mixedPdf ? first : await collect(first, true);
  return {result, graph, writes, state, resumeComparison:async(reverse=false,offset=1)=>{
    const selection={...intent,offset,pairVersion:result.result.pairVersion};
    const request=await call(documentTool,{action:"prepare",inputs:reverse?[...inputs].reverse():inputs,routine:{intent:selection}});
    const page=await request.execute();
    return compareMode==="pages" ? collect(page,false,selection) : page;
  }, continueWord: async (mode?:"collect"|"revoke") => {
    const selection={action:"read_body",limit:1,offset:result.result.nextOffset};
    const next = await call(documentTool,{action:"prepare",inputs,
      routine:{intent:selection}});
    const page=await next.execute();
    if (!mode) return page;
    expect(page.ok).toBe(true);
    return collect(page,false,selection,mode==="revoke");
  }, nextExcel:async()=>{
    const selection={...intent,offset:result.result.nextOffset};
    const next=await offline(documentTool,{action:"prepare",inputs,routine:{intent:selection}});
    return collect(next,false,selection);
  }, approve: (params = result.params, tool = upload) => call(tool, params)};
}

const linuxTest = it.runIf(process.platform === "linux" && !!process.getuid?.());

linuxTest("reads a bound workbook through a pinned folder without a sandbox or write grant", async () => {
  const {result, writes} = await host({linkedRead:true, writable:false});
  expect(result).toMatchObject({ok:true, result:{complete:true, returned:1}});
  expect(writes).toEqual([]);
});

linuxTest("requires one-time original append approval even without standard warnings",async()=>{
  const {approve,writes}=await host({original:true,append:true});
  const {outcome,execute}=await approve();
  expect(outcome.requireApproval?.allowedDecisions,outcome.blockReason).toEqual(["allow-once","deny"]);
  await outcome.requireApproval.onResolution("allow-once");
  expect(await execute()).toMatchObject({writeStatus:"accepted",verification:"verified",plannedChange:{action:"append_rows"}});
  expect(writes).toHaveLength(1);
});

linuxTest.each(["malformed","wrongId","unchanged","wildcard"])("accepts HTTP 200 without verifying or replaying invalid original receipt: %s",async mode=>{
  const {graph,writes,state,approve}=await host({original:true});
  const {outcome,execute}=await approve();
  await outcome.requireApproval.onResolution("allow-once");
  state.readback=mode;
  expect(await execute()).toMatchObject({
    writeStatus:"accepted",mutationApplied:true,verification:"unavailable",phase:"partial",
    retrySafety:"do_not_repeat",safeToRetry:false,
  });
  // No readback against a version not identified by the acceptance response.
  expect(graph.mock.calls.at(-1)?.[1]?.method).toBe("PUT");
  expect(await execute()).toMatchObject({ok:false});
  expect((await approve()).outcome.block).toBe(true);
  expect(writes).toHaveLength(1);
});

linuxTest.each(["normal","advanced","missing","mismatch","412","lost"])("replaces only the approved original: %s",async mode=>{
  const {result,graph,writes,state,approve}=await host({original:true});
  expect(result.nextAction).toBe("onedrive_update");
  expect((await approve(result.params,"onedrive_upload")).outcome.block).toBe(true);
  const {outcome,execute}=await approve();
  expect(outcome.requireApproval?.allowedDecisions,outcome.blockReason).toEqual(["allow-once","deny"]);
  expect(outcome.requireApproval.description).toContain("Replace the original XLSX");
  expect(writes).toHaveLength(0);
  await outcome.requireApproval.onResolution("allow-once");
  state.readback=mode;
  state.mismatch=mode==="mismatch";
  if(mode==="412") state.status=412;
  if(mode==="lost") { state.status=0; state.applyBeforeLoss=true; }
  const receipt=await execute();
  expect(receipt).toMatchObject({
    writeStatus:mode==="412"?"conflict":mode==="lost"?"uncertain":"accepted",
    verification:mode==="412"?"not_attempted":mode==="advanced"?"later_revision":mode==="mismatch"?"discrepancy":
      mode==="normal"?"verified":"unavailable",safeToRetry:false});
  const put=graph.mock.calls.findIndex(([,init])=>init?.method==="PUT");
  expect(String(graph.mock.calls[put-1][0])).toContain("source.xlsx");
  expect(String(graph.mock.calls[put][0])).toMatch(/\/items\/source\/content$/);
  expect(new Headers(graph.mock.calls[put][1]?.headers).get("if-match")).toBe("revision");
  expect((await approve()).outcome.block).toBe(true);
  expect(writes).toHaveLength(1);
});

linuxTest.each(["before","after","id","missing","revoked","deny","allow-always"])("retires original without PUT: %s",async mode=>{
  const {state,writes,approve}=await host({original:true});
  if(mode==="before") state.revision="B";
  const {outcome,execute}=await approve();
  const denied=mode==="deny" || mode==="allow-always";
  await outcome.requireApproval.onResolution(denied?mode:"allow-once");
  if(mode==="after") state.revision="B";
  if(mode==="id") state.sourceId="other";
  if(mode==="missing") state.revision="";
  if(mode==="revoked") state.readback="revoked";
  if(!denied) expect(await execute()).toMatchObject({writeStatus:mode==="missing" || mode==="revoked"?"failed":"conflict",mutationApplied:false});
  expect((await approve()).outcome.block).toBe(true);
  expect(writes).toHaveLength(0);
});

linuxTest.each([
  [409, "conflict"], [412, "conflict"],
  [401, "failed"], [403, "failed"],
  [408, "uncertain"], [504, "uncertain"], [0, "uncertain"],
] as const)("never repeats a %i dispatch (%s)", async (status, writeStatus) => {
  const {approve,writes,state} = await host();
  const {outcome, execute} = await approve();
  await outcome.requireApproval.onResolution("allow-once");
  state.status = status;
  expect(await execute()).toMatchObject({
    ok:false, writeStatus,
    mutationApplied: writeStatus === "uncertain" ? "unknown" : false,
    verification: writeStatus === "uncertain" ? "unavailable" : "not_attempted",
    retrySafety:"do_not_repeat", safeToRetry:false,
  });
  expect((await approve()).outcome.block).toBe(true);
  expect(writes).toHaveLength(1);
});

linuxTest("verifies and dispatches a registered copy once, then reads it back", async () => {
  const {result, graph, writes, approve} = await host();
  expect(result).toMatchObject({nextAction:"onedrive_upload",validation:"verified_locally",destination:{relativePath:"copy.xlsx"}});
  const {outcome, execute} = await approve();
  expect(outcome.requireApproval?.description).toContain("copy.xlsx");
  expect(outcome.requireApproval?.description).toContain("content SHA-256");
  expect(outcome.params).toEqual(result.params);
  expect(writes).toHaveLength(0);
  await outcome.requireApproval.onResolution("allow-once");
  const receipt = await execute();
  expect(receipt).toMatchObject({ok:true, writeStatus:"accepted", verification:"verified",
    plannedChange:{action:"set_values", sheet:"Orders", range:"A1", count:1}});
  expect(receipt.plannedChange).not.toHaveProperty("differences");
  expect(await execute()).toMatchObject({ok:false});
  expect((await approve()).outcome.block).toBe(true);
  expect(writes).toEqual([await fs.readFile(join(dir, "out.xlsx"))]);
  expect((await fs.readdir(dir)).filter(name => name.endsWith(".dispatch"))).toHaveLength(1);
  expect(graph.mock.calls.filter(([url]) => String(url).endsWith("/items/copy/content"))).toHaveLength(1);
});

linuxTest("returns no continuation for identical values", async () => {
  const {result,writes} = await host({value:1});
  expect(result.noOp).toBe(true);
  expect(result.nextAction).toContain("No changes needed");
  expect(result.writeStatus).toBeUndefined();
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

linuxTest("reports recompressed XLSX with identical parts as a byte discrepancy, not semantic loss", async () => {
  const {approve, writes, state} = await host({append:true});
  const {outcome, execute} = await approve();
  await outcome.requireApproval.onResolution("allow-once");
  state.readback = "recompressed";
  expect(await execute()).toMatchObject({
    writeStatus:"accepted", mutationApplied:true, verification:"discrepancy", phase:"partial",
    retrySafety:"do_not_repeat", safeToRetry:false,
    nextAction:"Investigate the mismatch in the accepted version; do not overwrite.",
  });
  expect(writes).toHaveLength(1);
  expect(state.persisted).toHaveLength(1);
  expect(state.persisted[0].equals(writes[0])).toBe(false);
});

linuxTest("preserves acceptance and discrepancy guidance after mismatched readback", async () => {
  const {approve,writes,state} = await host();
  const {outcome, execute} = await approve();
  await outcome.requireApproval.onResolution("allow-once");
  state.mismatch = true;
  expect(await execute()).toMatchObject({
    writeStatus:"accepted", mutationApplied:true, safeToRetry:false,
    verification:"discrepancy", phase:"partial", retrySafety:"do_not_repeat",
    nextAction:expect.stringContaining("do not overwrite"),
  });
  expect(state.persisted).toHaveLength(1);
  expect(state.persisted[0]).toHaveLength(writes[0].length);
  expect(state.persisted[0].equals(writes[0])).toBe(false);
  expect(await execute()).toMatchObject({ok:false});
  expect(writes).toHaveLength(1);
});

linuxTest.each([true,false])("does not dispatch after denial (write grant %s)", async writable => {
  const {approve,writes} = await host({writable});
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
  ["missing", "unavailable"],
  ["normalized", "verified"],
])("separates provider acceptance from %s readback", async (mode, verification) => {
  const {approve, writes, state, graph} = await host();
  const {outcome, execute} = await approve();
  await outcome.requireApproval.onResolution("allow-once");
  state.readback = mode;
  expect(await execute()).toMatchObject({
    writeStatus:"accepted", mutationApplied:true, verification, safeToRetry:false,
    phase:verification === "verified" ? "complete" : "partial", retrySafety:"do_not_repeat",
    nextAction:expect.stringContaining(verification === "verified" ? "No further action"
      : verification === "later_revision" ? "later revision" : "authorized readback"),
  });
  expect(state.persisted).toEqual(writes);
  expect(await execute()).toMatchObject({ok:false});
  const reads = graph.mock.calls.filter(([url]) => String(url).endsWith("/items/copy/content"));
  expect(reads).toHaveLength(["normalized", "advanced", "replaced", "missing"].includes(mode) ? 1 : 0);
  expect(writes).toHaveLength(1);
});

linuxTest.each(["deny", "cancelled", "timeout"])("retires the copy after %s", async decision => {
  const {approve, writes} = await host();
  const {outcome} = await approve();
  await outcome.requireApproval.onResolution(decision);
  expect((await approve()).outcome.block).toBe(true);
  expect(writes).toHaveLength(0);
});


linuxTest.each(["edit", "verify"] as const)("expires a stalled %s worker without fallback", async stall => {
  const {result, writes} = await host({stall});
  expect(result).toMatchObject({ok:false});
  for (const key of ["command", "jobId", "params", "artifacts", "media", "validation"]) {
    expect(result).not.toHaveProperty(key);
  }
  expect(result.nextAction).not.toMatch(/onedrive_upload|exec|python|fallback/i);
  expect(Server.prototype.listen).toHaveBeenCalledTimes(stall === "edit" ? 1 : 2);
  expect(await fs.readdir(dir)).not.toContain("worker.sock");
  expect((await fs.readdir(dir)).filter(name => name.endsWith(".dispatch"))).toHaveLength(0);
  expect(writes).toHaveLength(0);
});

linuxTest("expires during a pending source check without waiting for late metadata", async () => {
  const {writes} = await host({stall:"recheck"});
  expect(writes).toHaveLength(0);
  expect(Server.prototype.listen).toHaveBeenCalledTimes(1);
});

linuxTest("delivers zero worker bytes if cancelled during source recheck", async () => {
  const {writes} = await host({abortDuringCheck:true});
  expect(writes).toHaveLength(0);
});

linuxTest("keeps a valid input alias distinct from the verification candidate", async () => {
  const { result, writes } = await host({alias:"verification.xlsx"});
  expect(result).toMatchObject({nextAction:"onedrive_upload", validation:"verified_locally"});
  expect(writes).toHaveLength(0);
});

for (const format of ["docx", "pdf"] as const) {
  linuxTest.each(["cancelled", "stale", "denied", "occupied", "lost", "saved"] as const)(
    format + " copy: %s", async scenario => {
      const { result, approve, writes, state } = await host({
        writable:scenario !== "denied", alias:"verification." + format, format,
      });
      expect(result.validation).toBe("verified_locally");
      if (format === "pdf") {
        expect(result.result.pageMap).toEqual([
          {source:2, page:1, output:1}, {source:1, page:1, output:2},
        ]);
      } else {
        expect(result.result).toMatchObject({scope:"body", matchCount:1, changed:true});
      }
      expect(writes).toHaveLength(0);
      const {outcome, execute} = await approve();
      if (scenario === "denied") {
        expect(outcome).toMatchObject({block:true, blockReason:"access_denied"});
        expect(writes).toHaveLength(0);
        return;
      }
      await outcome.requireApproval.onResolution(scenario === "cancelled" ? "cancelled" : "allow-once");
      if (scenario === "stale") state.revision = "B";
      if (scenario === "occupied") state.status = 409;
      if (scenario === "lost") state.status = 0;
      const report = await execute();
      if (scenario === "cancelled" || scenario === "stale") {
        expect(report.ok).toBe(false);
        expect(writes).toHaveLength(0);
      } else {
        expect(report.writeStatus).toBe({occupied:"conflict", lost:"uncertain", saved:"accepted"}[scenario]);
        if (scenario === "saved") expect(report.verification).toBe("verified");
        expect(writes).toHaveLength(1);
      }
      expect((await approve()).outcome.block).toBe(true);
    },
  );
}

linuxTest("stops a PDF merge if the second source loses read access after approval", async () => {
  const {approve, writes, state} = await host({alias:"first.pdf", format:"pdf"});
  const {outcome, execute} = await approve();
  await outcome.requireApproval.onResolution("allow-once");
  state.denySecond = true;
  expect(await execute()).toMatchObject({ok:false, mutationApplied:false});
  expect(writes).toHaveLength(0);
});

linuxTest("verifies an Excel preview without a write grant or upload continuation", async () => {
  const {result, writes} = await host({preview:true, writable:false});
  expect(result).toMatchObject({
    preview:true, validation:"verified_locally", result:{count:1},
    sources:[{relativePath:"source.xlsx"}],
  });
  expect(result.params).toBeUndefined();
  expect(result.nextAction).toContain("Preview only");
  expect(result.writeStatus).toBeUndefined();
  expect(result.mutationApplied).toBe(false);
  expect(writes).toHaveLength(0);
});

linuxTest.each([
  {relativePath:"other.xlsx"},
  {accountId:"other"},
  {sourceSha256:"f".repeat(64)},
  {sourceByteSize:1},
  {sourceWorkspacePath:"different.xlsx"},
])("rejects changed copy parameters before approval: %j", async override => {
  const {approve, result, writes} = await host();
  const {outcome} = await approve({...result.params, ...override});
  expect(outcome.block).toBe(true);
  expect(outcome.requireApproval).toBeUndefined();
  expect(writes).toHaveLength(0);
});

linuxTest.each(["expired", "ended", "substituted"])("stops an approved copy when %s", async mode => {
  const {approve, writes} = await host();
  const {outcome, execute} = await approve();
  await outcome.requireApproval.onResolution("allow-once");
  if (mode === "expired") {
    const later = Date.now() + 301_000;
    vi.spyOn(Date, "now").mockReturnValue(later);
  } else if (mode === "ended") {
    endDocuments(ctx.sessionId);
  } else {
    const inbound = join(dir, "media", "inbound");
    const candidate = await fs.readFile(join(dir, "out.xlsx"));
    const matches = [];
    for (const file of await fs.readdir(inbound)) {
      const path = join(inbound, file);
      if ((await fs.readFile(path)).equals(candidate)) matches.push(path);
    }
    expect(matches).toHaveLength(1);
    candidate[0] ^= 1;
    await fs.writeFile(matches[0], candidate);
  }
  expect(await execute()).toMatchObject({ok:false});
  expect(writes).toHaveLength(0);
  expect((await approve()).outcome.block).toBe(true);
});

linuxTest("extracts a mixed PDF through the registered read-only tool without provider mutations", async () => {
  const {result, graph, writes} = await host({format:"pdf", mixedPdf:true, writable:false});
  expect(result).toMatchObject({
    ok:true, phase:"partial", code:"partial_results", mutationApplied:false,
    result:{
      coverage:{selected:3, withText:2, blank:1, partial:true},
      pages:[
        {page:1, status:"text", method:"embedded", text:"Alpha"},
        {page:2, status:"possible_scan", method:"local_ocr", gap:"ocr_uncertain", text:expect.stringMatching(/alpha\s+bravo/i)},
        {page:3, status:"blank", method:"none", text:""},
      ],
    },
  });
  expect(result.writeStatus).toBeUndefined();
  expect(result.params).toBeUndefined();
  expect(writes).toHaveLength(0);
  expect(graph).toHaveBeenCalled();
  for (const [url, init] of graph.mock.calls) {
    expect(init?.method ?? (url instanceof Request ? url.method : "GET")).toBe("GET");
  }
});

linuxTest("marks an oversized cell partial through the registered read-only tool", async () => {
  const {result, writes} = await host({oversizedRead:true, writable:false});
  expect(result).toMatchObject({
    ok:true, phase:"partial", code:"partial_results", mutationApplied:false,
    result:{complete:false, requested:1, returned:0, nextAddress:"A1", cells:[]},
  });
  expect(result.writeStatus).toBeUndefined();
  expect(result.nextAction).toContain("narrow");
  expect(writes).toHaveLength(0);
});

linuxTest("two simultaneous approved continuations dispatch at most one copy", async () => {
  const {approve, writes} = await host();
  const calls = await Promise.all([approve(), approve()]);
  await Promise.all(calls.map(({outcome}) => outcome.requireApproval.onResolution("allow-once")));
  const results = await Promise.all(calls.map(({execute}) => execute()));
  expect(results.filter(result => result.ok)).toHaveLength(1);
  expect(writes).toHaveLength(1);
  expect((await approve()).outcome.block).toBe(true);
});

linuxTest.each([
  [false, false], [false, true], [true, false], [true, true],
])("lost append response: original=%s, persisted=%s, no replay", async (original, applied) => {
  const {approve, writes, state, graph} = await host({original, append:true});
  state.status = 0;
  state.applyBeforeLoss = applied;
  const calls = await Promise.all([approve(), approve()]);
  await Promise.all(calls.map(({outcome}) => outcome.requireApproval.onResolution("allow-once")));
  const reports = await Promise.all(calls.map(({execute}) => execute()));
  expect(reports.every(report => !report.ok)).toBe(true);
  expect(reports).toContainEqual(expect.objectContaining({
    writeStatus:"uncertain", mutationApplied:"unknown", verification:"unavailable",
    retrySafety:"do_not_repeat", safeToRetry:false,
  }));
  expect((await approve()).outcome.block).toBe(true);
  expect(writes).toHaveLength(1);
  expect(state.persisted).toHaveLength(applied ? 1 : 0);
  if (original) {
    const [url, init] = graph.mock.calls.find(([,init]) => init?.method === "PUT")!;
    expect(String(url)).toMatch(/\/items\/source\/content$/);
    expect(new Headers(init?.headers).get("if-match")).toBe("revision");
  }
  // Restart the dispatcher with the actual claim created by the registered write.
  const claims = (await fs.readdir(dir, {recursive:true})).filter(name => name.endsWith(".dispatch"));
  expect(claims).toHaveLength(1);
  const retry = execFileSync(process.execPath, ["--input-type=module", "-e", `
    import { dirname, basename } from "node:path";
    import { dispatch } from "./src/routine-dispatch.ts";
    const path = process.argv[1];
    const receipt = await dispatch(dirname(path), basename(path, ".dispatch"),
      () => process.exit(71), async () => "unavailable");
    console.log(JSON.stringify(receipt));
  `, join(dir, claims[0])], {timeout:5000});
  expect(JSON.parse(retry.toString())).toMatchObject({
    writeStatus:"uncertain", mutationApplied:"unknown", safeToRetry:false,
  });
  if (applied) {
    const row = execFileSync("python3", ["-I", "-c", `
import io, sys, zipfile, json, xml.etree.ElementTree as ET
with zipfile.ZipFile(io.BytesIO(sys.stdin.buffer.read())) as archive:
    sheet = ET.fromstring(archive.read("xl/worksheets/sheet2.xml"))
    print(json.dumps([[c.get("r"), c.findtext(".//{*}t")] for c in sheet.findall(".//{*}c") if c.get("r") in ("A5","B5","A6","B6")]))
`], {input:state.persisted[0]});
    expect(JSON.parse(row.toString())).toEqual([["A5","0019"],["B5","New"],["A6","0020"],["B6","Done"]]);
  }
});

linuxTest.each(["xlsx","docx"] as const)("identifies the previewed %s version without a save ticket",async format=>{
  const {result,writes}=await host({format,preview:true,writable:false});
  expect(result).toMatchObject({preview:true,sourceVersion:expect.stringMatching(/^[a-f0-9]{64}$/),
    preservation:expect.stringContaining("guarantee"),mutationApplied:false,validation:"verified_locally"});
  if(format==="docx") expect(result.requestedText).toEqual({before:"{{x}}",after:"A & B"});
  else expect(result.result.differences[0]).toMatchObject({before:{address:"A1",value:1},after:{value:2}});
  expect(result.params).toBeUndefined();
  expect(writes).toEqual([]);
});

linuxTest.each([false,true])("returns a pinned DOCX page with continuation guidance (linked %s)",async linkedRead=>{
  const {result,writes}=await host({format:"docx",wordRead:true,linkedRead,writable:false});
  expect(result).toMatchObject({ok:true,phase:"partial",completeness:"partial",
    sources:[{rootLabel:expect.any(String),relativePath:expect.stringMatching(/docx$/),documentId:expect.any(String)}],
    result:{nextOffset:1,truncated:true},nextAction:expect.stringContaining("result.nextOffset")});
  expect(writes).toEqual([]);
});

linuxTest.each(["changed","revoked"])("refuses DOCX continuation after %s",async mode=>{
  const {state,continueWord,writes}=await host({format:"docx",wordRead:true,linkedRead:true,writable:false});
  if(mode==="changed") state.revision="new-version";
  else state.readback="revoked";
  const refused=await continueWord();
  expect(refused).toMatchObject({ok:false});
  expect(refused).not.toHaveProperty("jobId");
  expect(refused).not.toHaveProperty("result");
  expect(writes).toEqual([]);
});

linuxTest("collects the next DOCX block with the original receipt",async()=>{
  const {result,continueWord,writes}=await host({format:"docx",wordRead:true,writable:false});
  const page=await continueWord("collect");
  expect(page).toMatchObject({ok:true,sources:result.sources,result:{blocks:[{position:2}]}});
  expect(writes).toEqual([]);
});
linuxTest("withholds the DOCX job after revocation between prepare and collect",async()=>{
  const {continueWord,writes}=await host({format:"docx",wordRead:true,linkedRead:true,writable:false});
  const page=await continueWord("revoke");
  expect(page).toMatchObject({ok:false});
  expect(page).not.toHaveProperty("result");
  expect(writes).toEqual([]);
});

linuxTest("resumes after an oversized Excel cell on the same bound input",async()=>{
  const {result,nextExcel,writes}=await host({pageExcel:true,oversizedRead:true,writable:false});
  expect(result).toMatchObject({phase:"partial",nextAction:expect.stringContaining("nextOffset"),
    result:{incomplete:true,nextAddress:"A1",nextOffset:1,cells:[]}});
  expect(await nextExcel()).toMatchObject({ok:true,result:{complete:true,cells:[{address:"B1",type:"empty"}]}});
  expect(writes).toEqual([]);
});

linuxTest.each(["xlsx","docx"] as const)("compares two pinned %s inputs with no writes",async format=>{
  const {result,writes}=await host({format,compare:true,writable:false});
  expect(result).toMatchObject({ok:true,result:{changes:[],complete:true,pairVersion:expect.stringMatching(/^[a-f0-9]{64}$/)}});
  expect(result.sources).toHaveLength(2);
  expect(writes).toEqual([]);
});
linuxTest.each(["revoked","drift","reversed"])("withholds comparison on %s second input",async mode=>{
  const {state,resumeComparison,writes}=await host({format:"docx",compare:true,writable:false});
  state.denySecond=mode==="revoked";
  state.driftSecond=mode==="drift";
  const response=await resumeComparison(mode==="reversed");
  expect(response.ok).toBe(false);
  expect(response).not.toHaveProperty("result");
  expect(response).not.toHaveProperty("jobId");
  expect(writes).toEqual([]);
});
linuxTest.each(["xlsx","docx"] as const)("reads selected Office content from %s",async format=>{
  const {result,writes}=await host({format,lookup:true,writable:false});
  expect(result.ok).toBe(true);
  expect(result.sources).toHaveLength(1);
  if(format==="xlsx") expect(result.result.items).toMatchObject([{row:2,cells:expect.arrayContaining([expect.objectContaining({address:"A2"})])}]);
  else expect(result.result.blocks[0]).toMatchObject({position:1});
  expect(writes).toEqual([]);
});
linuxTest("compares two pinned pages in order", async()=>{
  const {result,resumeComparison,writes}=await host({format:"docx",compare:true,compareMode:"pages",writable:false});
  expect(result.result).toMatchObject({nextOffset:1,complete:false,changes:[{change:"deleted"}]});
  const page=await resumeComparison();
  expect(page).toMatchObject({ok:true,sources:result.sources,result:{pairVersion:result.result.pairVersion,changes:[{change:"added"}]}});
  const last=await resumeComparison(false,page.result.nextOffset);
  expect(last).toMatchObject({ok:true,sources:result.sources,result:{complete:true,totalChanges:3,changes:[{change:"added",after:{text:"added"}}]}});
  expect(writes).toEqual([]);
});
linuxTest("withholds comparison after late second-source revocation",async()=>{
  const {result,writes}=await host({format:"docx",compare:true,compareMode:"late",writable:false});
  expect(result.ok).toBe(false);
  expect(result).not.toHaveProperty("result");
  expect(writes).toEqual([]);
});
