import { mkdtemp, mkdir, writeFile, rm } from "node:fs/promises";
import { createHash } from "node:crypto";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it, vi } from "vitest";
import entry from "./index.js";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";
import { workspaceStagingStore } from "./stage-workspace-file.js";

vi.mock("./credential.js", async original => ({
  ...await original<typeof import("./credential.js")>(),
  tokenForAuthorizedOperation: vi.fn(async () => "synthetic-token"),
}));
vi.mock("./service-health.js", async original => ({
  ...await original<typeof import("./service-health.js")>(),
  automaticServiceHealth: async () => ({ status: "unknown" }),
}));

let dir: string;
afterEach(async () => {
  vi.restoreAllMocks();
  vi.unstubAllEnvs();
  if (dir) await rm(dir, { recursive: true, force: true });
});

const grants = ["read", "update", "remove_attachment", "replace_attachment"];
async function setup(operations = grants, wildcard = false, accountId?: string) {
  vi.spyOn(workspaceStagingStore, "startReconciliation").mockImplementation(() => {});
  const network = vi.spyOn(globalThis, "fetch").mockRejectedValue(Error("unexpected_network"));
  dir = await mkdtemp(join(tmpdir(), "mg-replace-"));
  const workspaceDir = join(dir, "workspace"), stateDir = join(dir, "state");
  await mkdir(workspaceDir);
  await mkdir(stateDir);
  vi.stubEnv("OPENCLAW_STATE_DIR", stateDir);
  const policy = graphPolicyFixture();
  policy.services.mail.agents.main.operations = [...operations];
  if (wildcard) Object.assign(policy.services.mail.agents, { "*": { operations: grants, resources: ["me"] } });
  const ctx = { agentId: "main", sessionId: dir, workspaceDir };
  const hooks: Record<string, any> = {}, tools: any[] = [];
  entry.register({
    pluginConfig: { enabled: true, warningApprovalsRequired: false, policy, ...(accountId ? { accounts: { [accountId]: policy } } : {}) },
    runtime: { state: { resolveStateDir: () => stateDir } },
    logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() },
    on: (name: string, handler: any) => { hooks[name] = handler; },
    registerTool: (factory: any) => tools.push((factory.create ?? factory)(ctx)),
  } as never);
  const tool = tools.find(t => t.name === "outlook_mail_write");
  return { ctx, hooks, tool, network };
}

it("registers replacement on outlook_mail_write", async () => {
  const { tool } = await setup(["read", "draft"]);
  expect(tool.parameters.properties.action.anyOf.map((v: any) => v.const)).toContain("replace_attachment");
});

function file(id: string, name: string, bytes: string, cid?: string) {
  return { id, name, bytes, size: Buffer.byteLength(bytes), "@odata.type": "#microsoft.graph.fileAttachment",
    contentType: name.endsWith(".png") ? "image/png" : "text/plain", isInline: !!cid, ...(cid ? { contentId: cid } : {}) };
}

function draft(id: string) {
  const recipient = (name: string) => [{ emailAddress: { address: name + "@example.org" } }];
  return {
    message: { id, changeKey: "v1", isDraft: true, conversationId: "thread-" + id, subject: "Subject " + id,
      toRecipients: recipient("to"), ccRecipients: recipient("cc"), bccRecipients: recipient("bcc"),
      body: { contentType: "HTML", content: '<p>' + id + '</p><img src="cid:signature">' } },
    files: [file("old1", "one.png", "old-one"), file("old2", "two.png", "old-two"),
      file("retain", "keep.txt", "keep"), file("logo", "logo.png", "inline", "signature")],
  };
}
type Draft = ReturnType<typeof draft>;
type Fixture = Awaited<ReturnType<typeof setup>>;
const metadata = ({ bytes: _bytes, ...entry }: Draft["files"][number]) => entry;
const source = (id: string, slot: number) => "replacement-" + id + "-" + slot;
const filename = (slot: number) => slot === 1 ? "one.png" : "two.png";

function provider(x: Fixture, drafts: Draft[], fault = "") {
  const trace: string[] = [], writes: string[] = [], unexpected: string[] = [];
  const timers: AbortController[] = [];
  let aborted = false;
  if (fault.endsWith("timeout")) vi.spyOn(AbortSignal, "timeout").mockImplementation(() => {
    const controller = new AbortController();
    timers.push(controller);
    return controller.signal;
  });
  const timeout = (signal?: AbortSignal | null) => {
    timers.at(-1)!.abort(new DOMException("deadline", "TimeoutError"));
    aborted = signal?.aborted === true;
    signal?.throwIfAborted();
    throw Error("timeout_signal_missing");
  };
  x.network.mockImplementation(async (url, init) => {
    const { origin, pathname } = new URL(String(url));
    const method = init?.method ?? "GET";
    const route = method + " " + pathname;
    if (method !== "GET") writes.push(route);
    const match = /^\/v1\.0\/me\/messages\/([^/]+)(?:\/attachments(?:\/([^/]+)(\/\$value)?)?)?$/.exec(pathname);
    const d = drafts.find(item => item.message.id === match?.[1]);
    const reject = () => { unexpected.push(route); return new Response(null, { status: 400 }); };
    if (!match || !d || origin !== "https://graph.microsoft.com") return reject();
    const [, id, target, raw] = match;
    const collection = pathname.endsWith("/attachments");
    const bump = () => { d.message.changeKey = "v" + (Number(d.message.changeKey.slice(1)) + 1); };
    if (method === "GET") {
      if (collection) {
        trace.push("inventory:" + id);
        return Response.json({ value: d.files.map(metadata) });
      }
      if (!target) {
        trace.push("draft:" + id);
        return Response.json(d.message);
      }
      const item = d.files.find(f => f.id === target);
      if (!item) return new Response(null, { status: 404 });
      const wantsBytes = raw || !new URL(String(url)).searchParams.has("$select") || String(url).includes("contentBytes");
      if (!wantsBytes) {
        const fields = new URL(String(url)).searchParams.get("$select");
        if (fields !== "id,isInline,microsoft.graph.fileAttachment/contentId,microsoft.graph.fileAttachment/contentLocation,name")
          return reject();
        if (fault === "metadata-400") {
          trace.push("metadata-400:" + target);
          return new Response(null, { status: 400 });
        }
      }
      if (wantsBytes) trace.push("bytes:" + target);
      const bytes = fault === "digest" && target.startsWith("new") ? "X".repeat(item.size) : item.bytes;
      if (raw) return new Response(bytes, { headers: { "content-type": item.contentType, "content-length": String(item.size) } });
      return Response.json({ ...metadata(item), ...(wantsBytes ? { contentBytes: Buffer.from(bytes).toString("base64") } : {}) });
    }
    if (method === "POST" && collection) {
      trace.push("upload");
      if (fault === "upload") return new Response(null, { status: 403 });
      const payload = JSON.parse(String(init?.body));
      const slot = payload.name === "one.png" ? 1 : 2;
      if (payload.contentType !== "image/png" || payload.isInline || payload["@odata.type"] !== "#microsoft.graph.fileAttachment") return reject();
      const added = file("new" + slot, payload.name, Buffer.from(payload.contentBytes, "base64").toString());
      d.files.push(added);
      if (fault === "ambiguous") d.files.push({ ...added, id: "another" });
      if (fault === "edit") d.message.subject = "intervening edit";
      if (fault !== "stale-version") bump();
      if (fault === "upload-timeout") timeout(init!.signal);
      return Response.json(fault === "ambiguous" ? {} : fault === "id-conflict" ? { ...metadata(added), id: "reportedA" } : metadata(added), { status: 201 });
    }
    if (method === "DELETE" && target && !raw) {
      trace.push("delete:" + target);
      if (fault === "removal") return new Response(null, { status: 403 });
      d.files = d.files.filter(f => f.id !== target && !(fault === "lost-survivor" && f.id === "retain"));
      bump();
      if (fault === "delete-timeout") timeout(init!.signal);
      return new Response(null, { status: 204 });
    }
    return reject();
  });
  return { trace, writes, unexpected, aborted: () => aborted };
}

async function prepare(x: Fixture, d: Draft, slot = 1, overrides: Record<string, unknown> = {}) {
  const { id: messageId, changeKey: expectedChangeKey } = d.message;
  const toolCallId = dir + "-" + messageId + "-" + slot;
  const sourceWorkspacePath = filename(slot);
  const bytes = source(messageId, slot);
  await writeFile(join(x.ctx.workspaceDir, sourceWorkspacePath), bytes);
  const params = { action: "replace_attachment", messageId, attachmentId: "old" + slot, expectedChangeKey,
    attachmentName: filename(slot), attachmentContentType: "image/png", sourceWorkspacePath, ...overrides };
  const gate = await x.hooks.before_tool_call({ toolName: x.tool.name, toolCallId, params }, x.ctx);
  const execute = async (change = {}) => (await x.tool.execute(toolCallId, { ...params, ...gate.params, ...change })).details;
  const repeat = () => x.hooks.before_tool_call({ toolName: x.tool.name, toolCallId, params }, x.ctx);
  return { gate, execute, bytes, params, repeat };
}

function critical(gate: any) {
  expect(gate, gate.blockReason).toMatchObject({ requireApproval: { severity: "critical", allowedDecisions: ["allow-once", "deny"] } });
}

const post = (id: string) => "POST /v1.0/me/messages/" + id + "/attachments";
const remove = (id: string, slot: number) => "DELETE /v1.0/me/messages/" + id + "/attachments/old" + slot;

describe.each(["remove_attachment", "replace_attachment"])("%s preflight", action => {
  it.each(["metadata-400", "sent"])("blocks %s without provider writes", async fault => {
    const x = await setup(), d = draft("alpha");
    if (fault === "sent") Object.assign(d.message, { isDraft: false });
    const before = structuredClone(d);
    const mock = provider(x, [d], fault);
    const gate = action === "replace_attachment" ? (await prepare(x, d)).gate :
      await x.hooks.before_tool_call({ toolName: x.tool.name, toolCallId: dir, params: {
        action, messageId: d.message.id, expectedChangeKey: d.message.changeKey, attachmentId: "old1",
      } }, x.ctx);
    expect(gate).toMatchObject({ block: true });
    expect(gate.requireApproval).toBeUndefined();
    if (fault === "metadata-400") {
      expect(mock.trace).toContain("metadata-400:old1");
      expect(gate.blockReason).toContain("provider_error_400");
    }
    expect(mock.unexpected).toEqual([]);
    expect(mock.writes).toEqual([]);
    expect(d).toEqual(before);
  });
});

it("replaces two images sequentially on each of two drafts without changing thread, recipients, body or inline assets", async () => {
  const x = await setup();
  const drafts = [draft("alpha"), draft("beta")];
  const initial = structuredClone(drafts);
  const { writes, trace, unexpected } = provider(x, drafts);
  const expectedWrites: string[] = [];
  for (const d of drafts) {
    const { id } = d.message;
    let key = d.message.changeKey;
    for (const slot of [1, 2]) {
      trace.length = 0;
      const { gate, execute, bytes, params } = await prepare(x, d, slot, { expectedChangeKey: key });
      critical(gate);
      expect(trace).toEqual(expect.arrayContaining(["draft:" + id, "inventory:" + id]));
      expect(writes).toEqual(expectedWrites);
      const display = JSON.stringify(gate.requireApproval);
      for (const part of [id, key, params.attachmentId, createHash("sha256").update(bytes).digest("hex")]) expect(display).toContain(part);
      await writeFile(join(x.ctx.workspaceDir, params.sourceWorkspacePath), "changed after staging");
      await gate.requireApproval.onResolution("allow-once");
      trace.length = 0;
      const result = await execute();
      expect(result).toMatchObject({ ok: true, verified: true, changeKey: d.message.changeKey });
      expect(result.changeKey).not.toBe(key);
      key = result.changeKey;
      expectedWrites.push(post(id), remove(id, slot));
      expect(writes).toEqual(expectedWrites);
      const upload = trace.indexOf("upload"), deletion = trace.indexOf("delete:old" + slot);
      expect(trace.slice(0, upload)).toEqual(expect.arrayContaining(["draft:" + id, "inventory:" + id]));
      expect(trace.slice(upload + 1, deletion)).toEqual(expect.arrayContaining(["bytes:new" + slot, "draft:" + id, "inventory:" + id]));
      expect(trace.slice(deletion + 1)).toContain("inventory:" + id);
    }
  }
  expect(unexpected).toEqual([]);
  for (const [i, d] of drafts.entries()) {
    expect(d.message).toEqual({ ...initial[i].message, changeKey: "v5" });
    expect(d.files).toEqual([...initial[i].files.slice(2), ...[1, 2].map(slot =>
      file("new" + slot, filename(slot), source(d.message.id, slot)))]);
  }
});

it.each(["upload", "ambiguous", "id-conflict", "digest", "edit", "stale-version", "removal", "upload-timeout", "delete-timeout", "lost-survivor"])(
  "reconciles replacement without replay or cleanup: %s", async fault => {
    const x = await setup(), d = draft("alpha");
    const original = structuredClone(d.files[0]);
    const mock = provider(x, [d], fault);
    const { gate, execute } = await prepare(x, d);
    critical(gate);
    await gate.requireApproval.onResolution("allow-once");
    const result = await execute();
    const deletion = ["removal", "delete-timeout", "lost-survivor"].includes(fault);
    expect(mock.unexpected).toEqual([]);
    if (fault.endsWith("timeout")) {
      expect(mock.aborted()).toBe(true);
      const last = mock.trace.lastIndexOf(deletion ? "delete:old1" : "upload");
      expect(mock.trace.slice(last + 1)).toContain("inventory:alpha");
    }
    if (fault === "delete-timeout" && result.ok) expect(result).toMatchObject({ verified: true, changeKey: "v3" });
    else expect(result.ok).toBe(false);
    if (fault !== "delete-timeout" && fault !== "lost-survivor") expect(d.files).toContainEqual(original);
    if (fault === "digest") expect(mock.trace).toContain("bytes:new1");
    if (fault === "id-conflict") {
      expect(result).toMatchObject({ phase: "partial", safeToRetry: false, error: "attachment_identity_conflict",
        uploadResponseId: "reportedA", inventoryAdditionIds: ["new1"] });
      expect(result.newAttachmentId).toBeUndefined();
      expect(result.nextAction).toContain("reportedA");
      expect(result.nextAction).toContain("new1");
    }
    if (fault === "removal") {
      expect(result).toMatchObject({ phase: "partial", safeToRetry: false });
      expect(result.nextAction).toMatch(/inspect|read|reconcil|review|verify/i);
      for (const id of ["old1", "new1"]) expect(JSON.stringify(result)).toContain(id);
    }
    expect((await execute()).ok).toBe(false);
    expect(mock.writes).toEqual(deletion ? [post("alpha"), remove("alpha", 1)] : [post("alpha")]);
  });

it.each(["deny", "changed-version", "changed-target", "changed-source"])("blocks %s after replacement preview", async mode => {
  const x = await setup(), d = draft("alpha");
  const mock = provider(x, [d]);
  const { gate, execute } = await prepare(x, d);
  critical(gate);
  await gate.requireApproval.onResolution(mode === "deny" ? "deny" : "allow-once");
  if (mode === "changed-version") d.message.changeKey = "v2";
  if (mode === "changed-source") await writeFile(join(x.ctx.workspaceDir, "two.png"), source("alpha", 2));
  const change = mode === "changed-target" ? { attachmentId: "old2" } : mode === "changed-source" ? { sourceWorkspacePath: "two.png" } : {};
  expect((await execute(change)).ok).toBe(false);
  expect(mock.writes).toEqual([]);
});

it.each([...grants, "wildcard", "legacy"])("denies missing explicit grant: %s", async missing => {
  const operations = missing === "legacy" ? ["read", "draft", "update", "delete"]
    : grants.filter(g => g !== (missing === "wildcard" ? "replace_attachment" : missing));
  const x = await setup(operations, missing === "wildcard");
  const { gate } = await prepare(x, draft("alpha"));
  expect(gate).toMatchObject({ block: true });
  expect(gate.blockReason).toContain("access_denied");
  expect(x.network).not.toHaveBeenCalled();
});

it.each(["inline", "stale", "missing-id", "missing-key", "dual-source", "missing-source", "wrong-digest"])("rejects %s before approval", async mode => {
  const x = await setup(), d = draft("alpha");
  const mock = provider(x, [d]);
  const overrides = mode === "inline" ? { attachmentId: "logo" } : mode === "stale" ? { expectedChangeKey: "v0" }
    : mode === "missing-id" ? { attachmentId: undefined } : mode === "missing-key" ? { expectedChangeKey: undefined }
    : mode === "dual-source" ? { attachmentMediaUri: "media://inbound/one.png" }
    : mode === "missing-source" ? { sourceWorkspacePath: undefined }
    : { sourceSha256: "0".repeat(64), sourceByteSize: Buffer.byteLength(source("alpha", 1)) };
  const { gate } = await prepare(x, d, 1, overrides);
  expect(gate).toMatchObject({ block: true });
  expect(gate.requireApproval).toBeUndefined();
  expect(mock.writes).toEqual([]);
});

it.each(["unchanged", "changed-version", "changed-inventory"])("rechecks approved workspace invocation: %s", async mode => {
  const x = await setup(), d = draft("alpha");
  const mock = provider(x, [d]);
  const { gate, repeat, execute } = await prepare(x, d);
  critical(gate);
  await gate.requireApproval.onResolution("allow-once");
  if (mode === "changed-version") d.message.changeKey = "v2";
  if (mode === "changed-inventory") d.files.push(file("extra", "extra.png", "changed"));
  const second = await repeat();
  if (mode === "unchanged") {
    expect(second.block, second.blockReason).not.toBe(true);
    expect(second.requireApproval).toBeUndefined();
    expect(await execute()).toMatchObject({ ok: true, verified: true });
    expect((await execute()).ok).toBe(false);
    expect(mock.writes).toEqual([post("alpha"), remove("alpha", 1)]);
  } else {
    expect(second.block).toBe(true);
    expect((await execute()).ok).toBe(false);
    expect(mock.writes).toEqual([]);
  }
});

it("bounds the final native replacement prompt on a long named connection", async () => {
  const accountId = "a".repeat(63);
  const x = await setup(grants, false, accountId);
  const d = draft("M".repeat(150));
  d.message.changeKey = "V".repeat(64);
  d.files[0].id = "A".repeat(180);
  const mock = provider(x, [d]);
  const { gate, bytes } = await prepare(x, d, 1, { accountId, attachmentId: d.files[0].id,
    attachmentName: "document".repeat(10) + ".docx",
    attachmentContentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });
  critical(gate);
  const display = gate.requireApproval.description;
  expect(display.length).toBeLessThanOrEqual(512);
  expect(display).not.toContain("Connection:");
  expect(display).toContain(createHash("sha256").update(bytes).digest("hex"));
  await gate.requireApproval.onResolution("deny");
  expect(mock.writes).toEqual([]);
});
