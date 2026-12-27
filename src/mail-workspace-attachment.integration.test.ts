import { mkdtemp, mkdir, writeFile, rm, symlink, link, truncate, readdir } from "node:fs/promises";
import { join } from "node:path";
import { tmpdir } from "node:os";
import { afterEach, expect, it, vi } from "vitest";
vi.mock("./credential.js", () => ({
  tokenForAuthorizedOperation: vi.fn(async () => { throw new Error("synthetic_credential_gate"); }),
  readCredential: vi.fn(), selectScope: vi.fn(), exchangeRefreshToken: vi.fn(),
}));
import { tokenForAuthorizedOperation, readCredential } from "./credential.js";
import { workspaceStagingStore } from "./stage-workspace-file.js";
import entry from "./index.js";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";
let dir: string;
const previous = process.env.OPENCLAW_STATE_DIR;
afterEach(async () => {
  vi.clearAllMocks(); vi.restoreAllMocks();
  if (previous === undefined) delete process.env.OPENCLAW_STATE_DIR; else process.env.OPENCLAW_STATE_DIR = previous;
  if (dir) await rm(dir, { recursive: true, force: true });
});
async function stagedFiles(stateDir: string): Promise<string[]> {
  const root = join(stateDir, "media");
  const entries = await readdir(root, { recursive: true, withFileTypes: true });
  return entries.filter(entry => entry.isFile() && !entry.name.startsWith(".")).map(entry => join(entry.parentPath, entry.name));
}
async function setup(warnings = true, removal = false, wildcard = false) {
  // Keep the recurring recovery writer out of this disposable attachment fixture.
  vi.spyOn(workspaceStagingStore, "startReconciliation").mockImplementation(() => {});
  dir = await mkdtemp(join(tmpdir(), "mg-mail-workspace-"));
  const workspaceDir = join(dir, "workspace"), stateDir = join(dir, "state");
  await mkdir(workspaceDir); await mkdir(stateDir);
  process.env.OPENCLAW_STATE_DIR = stateDir;
  await writeFile(join(workspaceDir, "file.pdf"), "synthetic attachment");
  const hooks: Record<string, any> = {}, factories: any[] = [];
  const config = { enabled: true, warningApprovalsRequired: warnings, policy: graphPolicyFixture() };
  if (wildcard) Object.assign(config.policy.services.mail.agents, {"*": { operations:["read","remove_attachment"], resources:["me"] }});
  if (removal) config.policy.services.mail.agents.main.operations.push("remove_attachment");
  entry.register({ pluginConfig: config, runtime: { state: { resolveStateDir: () => stateDir } },
    logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() },
    on: (n: string, h: any) => hooks[n] = h, registerTool: (f: any) => factories.push(typeof f === "function" ? f : (f as { create: any }).create),
  } as never);
  const ctx = { agentId: "main", sessionId: dir, workspaceDir };
  const tool = factories.map(f => f(ctx)).find(t => t.name === "outlook_mail_write");
  const original = { action: "add_attachment", messageId: "synthetic-draft", attachmentName: "file.pdf", sourceWorkspacePath: "file.pdf" };
  const fetch = vi.spyOn(globalThis, "fetch").mockRejectedValue(new Error("unexpected_network"));
  return { ctx, tool, original, hooks, workspaceDir, stateDir, fetch };
}
it.each([true, false])("preserves actual Host merge and reaches credential gate (approval=%s)", async warnings => {
  const x = await setup(warnings);
  const result = await x.hooks.before_tool_call({ toolName: "outlook_mail_write", toolCallId: "mail-ok", params: x.original }, x.ctx);
  expect(result.block).not.toBe(true);
  expect(result.params.sourceWorkspacePath).toBe("file.pdf");
  expect(result.params).toEqual(x.original);
  if (result.requireApproval) await result.requireApproval.onResolution("allow-once");
  await x.tool.execute("mail-ok", { ...x.original, ...result.params });
  expect(tokenForAuthorizedOperation).toHaveBeenCalled();
  expect(x.fetch).not.toHaveBeenCalled();
});
it.each(["missing", "dual", "absolute", "traversal", "symlink", "hardlink", "caller"])("rejects %s before credentials/network", async kind => {
  const x = await setup();
  const params: any = { ...x.original };
  if (kind === "missing") delete params.sourceWorkspacePath;
  if (kind === "dual") params.attachmentMediaUri = "media://inbound/file.pdf";
  if (kind === "absolute") params.sourceWorkspacePath = join(x.workspaceDir, "file.pdf");
  if (kind === "traversal") params.sourceWorkspacePath = "../file.pdf";
  if (kind === "symlink") { await symlink("file.pdf", join(x.workspaceDir, "link.pdf")); params.sourceWorkspacePath = "link.pdf"; }
  if (kind === "hardlink") { await link(join(x.workspaceDir, "file.pdf"), join(x.workspaceDir, "link.pdf")); params.sourceWorkspacePath = "link.pdf"; }
  const result = await x.hooks.before_tool_call({ toolName: "outlook_mail_write", toolCallId: "mail-bad", params }, kind === "caller" ? { ...x.ctx, agentId: "fixture-reader" } : x.ctx);
  expect(result.block).toBe(true);
  expect(tokenForAuthorizedOperation).not.toHaveBeenCalled(); expect(readCredential).not.toHaveBeenCalled(); expect(x.fetch).not.toHaveBeenCalled();
});
it("transfers approved snapshot bytes after original source edits and cleans the private copy", async () => {
  const x = await setup();
  const result = await x.hooks.before_tool_call({ toolName: "outlook_mail_write", toolCallId: "mail-transfer", params: x.original }, x.ctx);
  await writeFile(join(x.workspaceDir, "file.pdf"), "new original bytes");
  await result.requireApproval.onResolution("allow-once");
  vi.mocked(tokenForAuthorizedOperation).mockResolvedValueOnce("synthetic-access-token");
  x.fetch.mockImplementationOnce(async (_url, init) => {
    const body = JSON.parse(String(init?.body));
    expect(Buffer.from(body.contentBytes, "base64").toString()).toBe("synthetic attachment");
    return new Response(JSON.stringify({ id: "synthetic-attachment", name: "file.pdf", size: 20 }));
  });
  const response = await x.tool.execute("mail-transfer", { ...x.original, ...result.params });
  expect(response.details.ok).toBe(true);
  expect(x.fetch).toHaveBeenCalledTimes(1);
  expect(await stagedFiles(x.stateDir)).toEqual([]);
});

it.each(["oversize", "no-workspace", "other-session"])("fails closed for %s before credentials", async kind => {
  const x = await setup();
  if (kind === "oversize") await truncate(join(x.workspaceDir, "file.pdf"), 64 * 1024 * 1024 + 1);
  const ctx = kind === "no-workspace" ? { agentId: "main", sessionId: "unbound" }
    : kind === "other-session" ? { ...x.ctx, sessionId: "unbound", workspaceDir: undefined } : x.ctx;
  const result = await x.hooks.before_tool_call({ toolName: "outlook_mail_write", toolCallId: "mail-extra-bad", params: x.original }, ctx);
  expect(result.block).toBe(true);
  expect(tokenForAuthorizedOperation).not.toHaveBeenCalled(); expect(x.fetch).not.toHaveBeenCalled();
});

it("rejects staged mutation between staging and approval", async () => {
  const x = await setup();
  const result = await x.hooks.before_tool_call({ toolName: "outlook_mail_write", toolCallId: "mail-before-approval", params: x.original }, x.ctx);
  await writeFile((await stagedFiles(x.stateDir))[0], "changed");
  await result.requireApproval.onResolution("allow-once");
  expect((await x.tool.execute("mail-before-approval", { ...x.original, ...result.params })).details.ok).toBe(false);
  expect(tokenForAuthorizedOperation).not.toHaveBeenCalled(); expect(x.fetch).not.toHaveBeenCalled();
});

it.each(["source-param", "staged-bytes"])("rejects changed %s after approval before credentials", async mutation => {
  const x = await setup();
  const result = await x.hooks.before_tool_call({ toolName: "outlook_mail_write", toolCallId: "mail-changed", params: x.original }, x.ctx);
  expect(result.requireApproval).toBeDefined();
  await result.requireApproval.onResolution("allow-once");
  const merged = { ...x.original, ...result.params };
  if (mutation === "source-param") merged.sourceWorkspacePath = "other.pdf";
  else await writeFile((await stagedFiles(x.stateDir))[0], "changed staged content");
  const response = await x.tool.execute("mail-changed", merged);
  expect(response.details.ok).toBe(false);
  expect(tokenForAuthorizedOperation).not.toHaveBeenCalled(); expect(readCredential).not.toHaveBeenCalled(); expect(x.fetch).not.toHaveBeenCalled();
});

it.each([true, false])("keeps native attachment input byte-stable and executes original params (approval=%s)", async warnings => {
  const x = await setup(warnings);
  const first = await x.hooks.before_tool_call({ toolName: "outlook_mail_write", toolCallId: `native-mail-${warnings}`, params: x.original }, x.ctx);
  expect(first.block).not.toBe(true);
  expect(first.params).toEqual(x.original);
  if (first.requireApproval) await first.requireApproval.onResolution("allow-once");
  await rm(join(x.workspaceDir, "file.pdf"));
  const second = await x.hooks.before_tool_call({ toolName: "outlook_mail_write", toolCallId: `native-mail-${warnings}`, params: x.original }, x.ctx);
  expect(second.block).not.toBe(true);
  expect(second.params).toEqual(x.original);
  if (second.requireApproval) await second.requireApproval.onResolution("allow-once");
  vi.mocked(tokenForAuthorizedOperation).mockResolvedValueOnce("synthetic-access-token");
  x.fetch.mockImplementationOnce(async (_url, init) => {
    expect(Buffer.from(JSON.parse(String(init?.body)).contentBytes, "base64").toString()).toBe("synthetic attachment");
    return Response.json({ id: "synthetic-attachment", name: "file.pdf", size: 20 });
  });
  expect((await x.tool.execute(`native-mail-${warnings}`, x.original)).details.ok).toBe(true);
  expect(x.fetch).toHaveBeenCalledTimes(1);
});

it("registers selective draft attachment removal with a distinct ID field", async () => {
  const { tool } = await setup();
  const fields = tool.parameters.properties;
  expect(fields.action.anyOf.map((item: { const: string }) => item.const)).toContain("remove_attachment");
  expect(fields.attachmentId.type).toBe("string");
});

it.each([false,true])("does not grant removal through legacy permissions or wildcard=%s", async wildcard => {
  const { tool, fetch, hooks, ctx } = await setup(false,false,wildcard);
  const params = {
    action: "remove_attachment", messageId: "draft", attachmentId: "file", expectedChangeKey: "v1",
  };
  const denial = await hooks.before_tool_call({ toolName: tool.name, toolCallId: "legacy-remove", params }, ctx);
  expect(denial).toMatchObject({ block: true, blockReason: "access_denied" });
  const result = await tool.execute("legacy-remove", params);
  expect(result.details.error).toBe("approval_context_invalid_or_changed");
  expect(tokenForAuthorizedOperation).not.toHaveBeenCalled();
  expect(fetch).not.toHaveBeenCalled();
});

it.each(["timeout","expired","stale","missing","foreign","item","reference","filename","unrelated","success", "drift", "deny", "lost-response", "403", "404", "missing-survivor", "unreadable", "late-edit", "paged", "duplicate", "wrong-parent", "loop", "inline", "cid", "location", "sent"])("removes precisely one authorized draft file: %s", async mode => {
  const x = await setup(false, true);
  vi.mocked(tokenForAuthorizedOperation).mockResolvedValue("fake");
  const file = { id: "first", name: "same.jpg", "@odata.type": "#microsoft.graph.fileAttachment", isInline: false };
  const keep = { ...file, id: "other" };
  const logo = {...keep, id:"logo", isInline:true, contentId:"signature"};
  if (mode === "item" || mode === "reference") file["@odata.type"] = "#microsoft.graph." + mode + "Attachment";
  const survivors = mode === "success" ? [keep,logo] : [keep];
  let files = [...survivors, file];
  let key = "v1";
  let deletes = 0;
  let aborted = false, readback = false;
  const timers: AbortController[] = [];
  if (mode === "timeout") vi.spyOn(AbortSignal,"timeout").mockImplementation(() => {
    const controller = new AbortController();
    timers.push(controller);
    return controller.signal;
  });
  let details = 0;
  x.fetch.mockImplementation(async (url, options) => {
    const path = new URL(String(url)).pathname;
    if (options?.method === "DELETE") {
      deletes++;
      expect(path).toBe("/v1.0/me/messages/draft/attachments/first");
      if (mode === "403" || mode === "404") return new Response(null, {status: Number(mode)});
      files = mode === "missing-survivor" ? [] : survivors;
      key = "v2";
      if (mode === "timeout") {
        timers.at(-1)!.abort(new DOMException("deadline","TimeoutError"));
        aborted = options.signal?.aborted === true;
        options.signal?.throwIfAborted();
      }
      if (mode === "lost-response") throw Error("offline");
      return new Response(null, { status: 204 });
    }
    if (aborted && path.endsWith("/attachments")) readback = true;
    if (mode === "unreadable" && deletes) return new Response(null, {status: 403});
    if (path.endsWith("/attachments/first")) {
      // Graph exposes these fields on fileAttachment, not the attachment base type.
      const fields = new URL(String(url)).searchParams.get("$select")?.split(",") ?? [];
      if (fields.includes("contentId") || fields.includes("contentLocation"))
        return new Response(null, { status: 400 });
      expect(fields).toEqual(expect.arrayContaining(["microsoft.graph.fileAttachment/contentId", "microsoft.graph.fileAttachment/contentLocation"]));
      if (++details === 2 && mode === "late-edit") key = "v3";
      return Response.json({...file, ...(mode === "inline" ? {isInline:true} : mode === "cid" ? {contentId:"logo"} : mode === "location" ? {contentLocation:"image"} : {})});
    }
    if (path.endsWith("/attachments") && ["paged","duplicate","loop","wrong-parent"].includes(mode) && !deletes) {
      if (new URL(String(url)).searchParams.has("$skip") && mode !== "loop")
        return Response.json({value: mode === "duplicate" ? [keep,file] : [file]});
      return Response.json({value:[keep], "@odata.nextLink": "https://graph.microsoft.com" +
        (mode === "wrong-parent" ? path.replace("/draft/", "/else/") : path) + "?$skip=1"});
    }
    if (path.endsWith("/attachments")) return Response.json({ value: files });
    if (path.endsWith("/messages/draft")) return Response.json({ id: "draft", isDraft: mode !== "sent", changeKey: key, subject: "unchanged" });
    throw Error("unexpected_request");
  });
  const params = { action: "remove_attachment", messageId: "draft", attachmentId: mode === "missing" ? "" : mode === "foreign" ? "another" : "first", expectedChangeKey: mode === "stale" ? "old" : key,
    ...(mode === "filename" ? {attachmentName:"same.jpg"} : mode === "unrelated" ? {subject:"unexpected"} : {}) };
  const pre = await x.hooks.before_tool_call({ toolName: x.tool.name, toolCallId: dir, params }, x.ctx);
  if (["stale","missing","foreign","item","reference","filename","unrelated","sent","inline","cid","location","duplicate","loop","wrong-parent"].includes(mode)) {
    expect(pre).toMatchObject({block:true});
    expect(deletes).toBe(0);
    vi.mocked(tokenForAuthorizedOperation).mockReset().mockRejectedValue(new Error("synthetic_credential_gate"));
    return;
  }
  expect(pre).toMatchObject({ requireApproval: { severity: "critical", allowedDecisions: ["allow-once", "deny"] } });
  if (mode === "drift") files = [file];
  await pre.requireApproval.onResolution(mode === "deny" ? "deny" : "allow-once");
  if (mode === "success") {
    const dispatch = await x.hooks.before_tool_call({toolName:x.tool.name, toolCallId:dir, params}, x.ctx);
    expect(dispatch.requireApproval).toBeUndefined();
    expect(dispatch.block).not.toBe(true);
  }
  const execute = () => x.tool.execute(dir, { ...params, ...pre.params });
  const clock = mode === "expired" ? vi.spyOn(Date,"now").mockReturnValue(Date.now()+86400000) : undefined;
  const outcome = await execute().finally(()=>clock?.mockRestore());
  if (mode === "timeout") {
    vi.mocked(AbortSignal.timeout).mockRestore();
    expect({aborted,readback}).toEqual({aborted:true,readback:true});
  }
  const success = ["timeout","success","lost-response","paged"].includes(mode);
  if (mode === "403" || mode === "404") expect(outcome.details).toMatchObject({httpStatus:Number(mode),mutationApplied:false,writeStatus:"failed"});
  if (mode === "missing-survivor") expect(outcome.details).toMatchObject({phase:"partial",mutationApplied:true});
  if (mode === "unreadable") expect(outcome.details).toMatchObject({mutationApplied:"unknown",safeToRetry:false});
  expect(outcome.details).toMatchObject(success ? { ok: true, verified: true, changeKey: "v2" } : { ok: false });
  expect((await execute()).details.ok).toBe(false);
  expect(deletes).toBe(["expired","drift","deny","late-edit"].includes(mode) ? 0 : 1);
  vi.mocked(tokenForAuthorizedOperation).mockReset().mockRejectedValue(new Error("synthetic_credential_gate"));
});
