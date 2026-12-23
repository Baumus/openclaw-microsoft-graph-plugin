import { execFileSync } from "node:child_process";
import { createHash, randomBytes, randomUUID } from "node:crypto";
import fs from "node:fs/promises";
import { connect, Server } from "node:net";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, expect, it, vi } from "vitest";
import { accountStateDir } from "./accounts.js";
import { recordLinks } from "./shortcut-upgrade.js";
import { vaultCredentialDirectory } from "./credential-vault.js";
import entry from "./index.js";
import { documentTool, endDocuments } from "./documents.js";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";

vi.mock("./credential.js", () => ({
  tokenForAuthorizedOperation: vi.fn(async () => "synthetic"),
  readCredential: vi.fn(), exchangeRefreshToken: vi.fn(), selectScope: vi.fn(),
}));

const ctx = {
  agentId: "main", sessionId: "legacy-test", sessionKey: "agent:main:legacy-test",
  requesterProfile: { id: "synthetic" }, runId: "legacy-run", assertInvocationCurrent: vi.fn(),
};
let dir: string;
afterEach(async () => {
  endDocuments(ctx.sessionId);
  vi.restoreAllMocks();
  vi.unstubAllEnvs();
  if (dir) await fs.rm(dir, { recursive: true, force: true });
});

const code = `from zipfile import ZipFile
with ZipFile(inputs[0]) as src, ZipFile(outputs[0], "w") as dst:
    for item in src.infolist():
        data = src.read(item)
        if item.filename == "xl/worksheets/sheet2.xml":
            assert data.count(b">Open<") == 1
            data = data.replace(b">Open<", b">Done<")
        dst.writestr(item, data)
result = {"changed": 1}`;

it.runIf(process.platform === "linux" && !!process.getuid?.()).each(["direct", "goal"])("T07: registered legacy Python edits a downloaded workbook and collects one private artifact (%s)", async mode => {
  dir = await fs.mkdtemp(join(tmpdir(), "legacy-"));
  vi.stubEnv("OPENCLAW_STATE_DIR", dir);
  const python = (program: string, input?: Buffer) =>
    execFileSync("python3", ["-ISB", "-c", program], { cwd: dir, input, timeout: 5000 });
  const source = execFileSync("python3", ["-ISB", "-c", `
import pathlib, runpy, sys
helpers = runpy.run_path("scripts/test_excel.py")
path = pathlib.Path(sys.argv[1]) / "source.xlsx"
helpers["save"](path, helpers["fixture"]())
sys.stdout.buffer.write(path.read_bytes())
`, dir], { timeout: 5000 });
  const policy = graphPolicyFixture();
  const root = policy.services.onedrive.allowed_roots[0];
  delete root.agents_instructions;
  root.agents.main.permissions.read = true;
  root.agents.main.permissions.write = false;
  const graph = vi.spyOn(globalThis, "fetch").mockImplementation(async (url, init) => {
    expect(init?.method ?? "GET").toBe("GET");
    if (String(url).endsWith("/content")) return new Response(new Uint8Array(source));
    return Response.json({
      id: "source", name: "source.xlsx", size: source.length, file: {}, eTag: "revision",
      parentReference: { driveId: root.drive_id },
    });
  });

  const {invoke, socketPath} = registerDocumentTools({policy}, undefined, mode === "goal");
  const file = await invoke("onedrive_download", {
    rootLabel: root.label, relativePath: "source.xlsx", bindVersion: true,
  });
  expect(file.documentId).toMatch(/^[a-f0-9]{64}$/);
  const reads = graph.mock.calls.length;
  const outputs = [{ name: "edited.xlsx", preserveFrom: 0 }];
  const prepared = await invoke(documentTool, {
    action: "prepare", code, inputs: [{ name: "source.xlsx", documentId: file.documentId }], outputs,
  });
  expect(prepared.jobId).toMatch(/^[a-f0-9]{64}$/);
  expect(prepared.command).toBe("/usr/local/bin/graph-document-run " + prepared.jobId);
  const collect = { action: "collect", jobId: prepared.jobId };
  const close = Server.prototype.close;
  const authenticated = new Promise<void>(resolve => {
    vi.spyOn(Server.prototype, "close").mockImplementationOnce(function (this: Server) {
      resolve();
      return close.call(this);
    });
  });
  const socket = connect(socketPath);
  try {
    socket.write(Buffer.from(prepared.jobId, "hex"));
    await authenticated;
    async function reply() {
      let raw = "";
      for await (const chunk of socket) {
        raw += chunk;
        if (!raw.endsWith("\n")) continue;
        const { job } = JSON.parse(raw);
        expect(job.code).toBe(code);
        expect(job.inputs).toEqual([{ name: "source.xlsx", data: source.toString("base64") }]);
        expect(job.outputs).toEqual(outputs);
        // Execute only the exact fixed fixture program, never a returned shell command.
        socket.end(python(`import json, base64, pathlib, sys
inputs, outputs = ["input.xlsx"], ["output.xlsx"]
pathlib.Path(inputs[0]).write_bytes(sys.stdin.buffer.read())
${job.code}
print(json.dumps(dict(result=result, files=[base64.b64encode(pathlib.Path(outputs[0]).read_bytes()).decode()])))`,
          Buffer.from(job.inputs[0].data, "base64")));
        return;
      }
      throw Error("missing legacy job");
    }
    const [done] = await Promise.all([invoke(documentTool, collect), reply()]);
    expect(done).toMatchObject({
      ok: true, result: { changed: 1 }, media: { outbound: false },
      artifacts: [{ name: "edited.xlsx", preserveFrom: 0, documentId: expect.stringMatching(/^[a-f0-9]{64}$/) }],
    });
    const [artifact] = done.artifacts;
    const saved = await fs.readFile(join(dir, "media", "inbound", artifact.id));
    expect(artifact.sizeBytes).toBe(saved.length);
    expect(artifact.sha256).toBe(createHash("sha256").update(saved).digest("hex"));
    python(`import io, sys, zipfile, xml.etree.ElementTree as ET
with zipfile.ZipFile("source.xlsx") as src, zipfile.ZipFile(io.BytesIO(sys.stdin.buffer.read())) as dst:
    sheet = "xl/worksheets/sheet2.xml"
    assert src.namelist() == dst.namelist()
    assert all(src.read(n) == dst.read(n) for n in src.namelist() if n != sheet)
    assert ET.fromstring(dst.read(sheet)).find(".//{*}c[@r='B2']/{*}is/{*}t").text == "Done"
`, saved);
    expect(await invoke(documentTool, collect)).toMatchObject({ ok: false });
    expect(graph).toHaveBeenCalledTimes(reads);
  } finally {
    socket.destroy();
  }
}, 15000);

it.skipIf(process.platform !== "linux" || !process.getuid?.()).each(["absent", "empty", "populated"])(
  "prepares a named-account download with %s shortcut inventory", async inventory => {
  dir = await fs.mkdtemp(join(tmpdir(), "doc-scope-"));
  vi.stubEnv("OPENCLAW_STATE_DIR", dir);
  // Preparation transports opaque bytes; no parser or native command runs.
  const source = Buffer.alloc(51200, 42);
  const policy = graphPolicyFixture();
  const root = policy.services.onedrive.allowed_roots[0];
  delete root.agents_instructions;
  root.agents.main.permissions.read = true;
  root.agents.main.permissions.write = true;
  const accountId = "fixture";
  const credentialVaultKey = randomBytes(32).toString("base64url");
  const accountDir = accountStateDir(dir, accountId);
  await fs.mkdir(vaultCredentialDirectory(accountDir), {recursive:true, mode:0o700});
  if (inventory !== "absent") recordLinks(accountDir, credentialVaultKey, root, inventory === "empty" ? [] :
    [{path:"Library",alias_drive_id:root.drive_id!,alias_item_id:"link",drive_id:"remote",item_id:"target"}]);
  const graph = vi.spyOn(globalThis, "fetch").mockImplementation(async (url, init) => {
    expect(init?.method ?? "GET").toBe("GET");
    if (String(url).endsWith("/content")) return new Response(new Uint8Array(source));
    return Response.json({
      id: "source", name: "Handbook.docx", size: source.length, file: {}, eTag: "revision",
      parentReference: { driveId: root.drive_id, id: root.item_id },
    });
  });

  const {invoke} = registerDocumentTools({accounts: {fixture: policy}, credentialVaultKey}, accountId);
  const file = await invoke("onedrive_download", {
    rootLabel: root.label, relativePath: "Handbook.docx",
  });
  expect(file, file.error).toMatchObject({ok:true});
  expect(file.documentId).toMatch(/^[a-f0-9]{64}$/);
  const reads = graph.mock.calls.length;
  const request = {action:"prepare", code:"result=42", inputs:[{name:"source.docx",documentId:file.documentId}], outputs:[]};
  expect(await invoke(documentTool, request)).toMatchObject({jobId: expect.stringMatching(/^[a-f0-9]{64}$/)});
  expect(graph.mock.calls).toHaveLength(reads);
});


function registerDocumentTools(config: Record<string, unknown>, accountId?: string, autonomous = false) {
  // Same private transport as routine.integration.test.ts; no native command is launched.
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
    pluginConfig: { enabled: true, ...config, documentRuntime: {
      agents: ["main"], image: "a".repeat(64), trustedDedicatedHost: true,
    }},
    runtime: { state: { resolveStateDir: () => dir }, agent: { session: {
      getSessionEntryAsync: async () => ({ sessionId: ctx.sessionId }),
    }}},
    registerTool: (factory: any, options: any) => { factories[options.name] = factory; },
    on: (name: string, hook: any) => { hooks[name] = hook; },
    logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() },
  } as any);
  async function invoke(toolName: string, args: object) {
    const params = accountId ? {accountId, ...args} : args;
    const caller = autonomous ? { ...ctx, requesterProfile: undefined,
      inputProvenance: {kind:"internal_system", sourceTool:"session_goal_continue"} } : ctx;
    const tool = factories[toolName].create(caller);
    const toolCallId = randomUUID();
    const gate = await hooks.before_tool_call({ toolName, toolCallId, params }, caller);
    expect(gate?.block, gate?.blockReason).not.toBe(true);
    expect(gate?.requireApproval).toBeUndefined();
    return (await tool.execute(toolCallId, gate?.params ?? params, new AbortController().signal)).details;
  }
  return {invoke, socketPath};
}
