import { mkdtemp, mkdir, writeFile, rm } from "node:fs/promises";
import { createHash } from "node:crypto";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, expect, it, vi } from "vitest";
import entry from "./index.js";
import { ATTACHMENT_UPLOAD_CHUNK_BYTES as chunk } from "./graph.js";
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

const grants = ["read", "update", "remove_attachment", "replace_attachment", "sync_attachments"];
async function setup(operations = grants, wildcard = false) {
  vi.spyOn(workspaceStagingStore, "startReconciliation").mockImplementation(() => {});
  const network = vi.spyOn(globalThis, "fetch").mockRejectedValue(Error("unexpected_network"));
  dir = await mkdtemp(join(tmpdir(), "mg-sync-"));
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
    pluginConfig: { enabled: true, warningApprovalsRequired: false, policy, accounts: { first: policy, second: policy } },
    runtime: { state: { resolveStateDir: () => stateDir } },
    logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() },
    on: (name: string, handler: any) => { hooks[name] = handler; },
    registerTool: (factory: any) => tools.push(factory.create ?? factory),
  } as never);
  const mail = (sessionId: string) => tools.map(create => create({ ...ctx, sessionId })).find(t => t.name === "outlook_mail_write");
  return { ctx, hooks, tool: mail(dir), mail, network };
}

it("registers attachment sync on outlook_mail_write", async () => {
  const { tool } = await setup(["read", "draft"]);
  expect(tool.parameters.properties.action.anyOf.map((v: any) => v.const)).toContain("sync_attachments");
});

function file(id: string, name: string, bytes: string, cid?: string) {
  return { id, name, bytes, size: Buffer.byteLength(bytes), "@odata.type": "#microsoft.graph.fileAttachment",
    contentType: name.endsWith(".png") ? "image/png" : "text/plain", isInline: !!cid, ...(cid ? { contentId: cid } : {}) };
}

function draft(id: string) {
  const recipient = (name: string) => [{ emailAddress: { address: name + "@example.org" } }];
  return {
    message: { id, changeKey: "v1", isDraft: true, conversationId: "thread-" + id, replyTo: recipient("reply"), subject: "Subject " + id,
      toRecipients: recipient("to"), ccRecipients: recipient("cc"), bccRecipients: recipient("bcc"),
      body: { contentType: "HTML", content: '<p>' + id + '</p><img src="cid:signature">' } },
    files: [file("old1", "one.png", "old-one"), file("old2", "one.png", "old-two"),
      file("retain", "keep.txt", "keep"), file("logo", "logo.png", "inline", "signature")],
  };
}

const upload = (clientKey: string, replaceId?: string) => ({
  clientKey, ...(replaceId ? { replaceId } : {}), attachmentName: "one.png", attachmentContentType: "image/png",
  attachmentMediaUri: "media://inbound/" + clientKey + ".png",
  sourceSha256: createHash("sha256").update(clientKey).digest("hex"), sourceByteSize: Buffer.byteLength(clientKey),
});
const desired = () => ({ keep: ["retain", "logo"], remove: ["old2"], uploads: [upload("swap", "old1"), upload("plus")] });

async function fixture(fault = "", operations = grants) {
  const x = await setup(operations, operations.length < grants.length);
  const d = draft("alpha");
  const large = fault.startsWith("session-") ? "a".repeat(chunk) + "tail" : undefined;
  const uploadUrl = "https://outlook.office.com/api/v2.0/AttachmentSessions('synthetic')";
  let received = "";
  const inbound = join(dir, "state", "media", "inbound");
  await mkdir(inbound, { recursive: true, mode: 0o700 });
  for (const key of ["swap", "plus"]) await writeFile(join(inbound, key + ".png"), key, { mode: 0o600 });
  const trace: string[] = [], writes: string[] = [], unexpected: string[] = [];
  let version = 1, posts = 0, loseReadback = false;
  const bump = () => { d.message.changeKey = "v" + ++version; };
  const path = "/v1.0/me/messages/alpha", collection = path + "/attachments";
  const metadata = ({ bytes: _, ...rest }: ReturnType<typeof file>) => rest;
  x.network.mockImplementation(async (url, init) => {
    const { origin, pathname, searchParams } = new URL(String(url));
    const method = init?.method ?? "GET";
    const route = method + " " + pathname;
    if (method !== "GET") writes.push(route);
    const reject = () => { unexpected.push(route); return new Response(null, { status: 400 }); };
    if (large && String(url) === uploadUrl) {
      if (method === "DELETE") return new Response(null, { status: 204 }); // session cleanup only
      const headers = new Headers(init?.headers);
      if (method !== "PUT" || headers.has("authorization")) return reject();
      const start = received.length;
      received += Buffer.from(init?.body as Uint8Array).toString();
      if (headers.get("content-range") !== `bytes ${start}-${received.length - 1}/${large.length}`) return reject();
      if (received.length === chunk) {
        trace.push("partial");
        return Response.json({ nextExpectedRanges: [chunk + "-"] }, { status: 202 });
      }
      if (received !== large) return reject();
      d.files.push(file("new-large", "one.png", received));
      bump();
      if (fault === "session-timeout") {
        trace.push("lost-response");
        throw new DOMException("deadline", "TimeoutError");
      }
      trace.push("201");
      return new Response(null, { status: 201 });
    }
    if (origin !== "https://graph.microsoft.com") return reject();
    if (large && method === "POST" && pathname === collection + "/createUploadSession") {
      const item = JSON.parse(String(init?.body)).AttachmentItem;
      if (item.name !== "one.png" || item.size !== large.length || item.attachmentType !== "file") return reject();
      return Response.json({ uploadUrl, nextExpectedRanges: ["0-"] }, { status: 201 });
    }
    if (method === "GET" && pathname === path) {
      if (loseReadback) {
        trace.push("readback:403");
        loseReadback = false;
        return new Response(null, { status: 403 });
      }
      trace.push(searchParams.get("$select")?.includes("subject") ? "draft" : "version");
      return Response.json(d.message);
    }
    if (method === "GET" && pathname === collection) {
      if (searchParams.has("$skiptoken")) {
        trace.push("page2");
        return Response.json({ value: d.files.slice(2).map(metadata) });
      }
      trace.push("page1");
      return Response.json({ value: d.files.slice(0, 2).map(metadata),
        "@odata.nextLink": origin + collection + "?$skiptoken=second" });
    }
    if (method === "POST" && pathname === collection) {
      const body = JSON.parse(String(init?.body));
      const bytes = Buffer.from(body.contentBytes, "base64").toString();
      if (body.name !== "one.png" || body.contentType !== "image/png" || body.isInline || !["plus","swap"].includes(bytes)) return reject();
      const added = file("new-" + bytes, body.name, bytes);
      trace.push("post:" + bytes);
      d.files.push(added);
      bump();
      if (++posts === 2) {
        if (fault === "timeout") throw new DOMException("deadline", "TimeoutError");
        if (fault === "ambiguous") d.files.push({ ...added, id: "another" });
        if (fault === "conflict") return Response.json({ ...metadata(added), id: "reported" }, { status: 201 });
        if (fault === "edit") d.message.subject = "concurrent edit";
      }
      return Response.json(metadata(added), { status: 201 });
    }
    if (!pathname.startsWith(collection + "/")) return reject();
    const [id, raw] = pathname.slice(collection.length + 1).split("/");
    const item = d.files.find(f => f.id === id);
    if (!item) return reject();
    if (method === "GET") {
      if (!raw) {
        trace.push("metadata:" + id);
        return Response.json(metadata(item));
      }
      if (raw !== "$value") return reject();
      trace.push("bytes:" + id);
      if (fault === "session-digest" && id === "new-large") return new Response(item.bytes.slice(0, -1) + "!");
      return new Response(fault === "digest" && posts === 2 ? "xxxx" : item.bytes,
        { headers: { "content-length": String(item.size), "content-type": item.contentType } });
    }
    if (method === "DELETE" && !raw) {
      trace.push("delete:" + id);
      if (fault === "remove") return new Response(null, { status: 403 });
      d.files = d.files.filter(f => f.id !== id);
      bump();
      if (fault.startsWith("delete-timeout") && id === "old2") {
        trace.push("lost-delete-response");
        loseReadback = fault === "delete-timeout-unverified";
        throw new DOMException("deadline", "TimeoutError");
      }
      return new Response(null, { status: 204 });
    }
    return reject();
  });
  let seq = 0;
  const prepare = async (extra: Record<string, unknown> = {}) => {
    const toolCallId = dir + "-" + ++seq;
    const params = { action: "sync_attachments", messageId: "alpha", expectedChangeKey: d.message.changeKey, desired: desired(), ...extra };
    const repeat = async () => (await x.hooks.before_tool_call({ toolName: x.tool.name, toolCallId, params }, x.ctx)) ?? {};
    const gate = await repeat();
    const execute = async (change = {}, tool = x.tool) => (await tool.execute(toolCallId, { ...params, ...gate.params, ...change })).details;
    return { gate, execute, repeat, otherSession: () => execute({}, x.mail(dir + "-other")) };
  };
  const preview = async (extra = {}) => {
    const { gate, execute } = await prepare(extra);
    expect(gate.block, gate.blockReason).not.toBe(true);
    expect(gate.requireApproval).toBeUndefined();
    const result = await execute();
    expect(result).toMatchObject({ ok: true, mutationApplied: false, binding: expect.any(String) });
    return result;
  };
  const apply = async (binding: string, decision = "allow-once") => {
    const call = await prepare({ apply: true, binding });
    expect(call.gate, call.gate.blockReason).toMatchObject({ requireApproval: {
      severity: "critical", allowedDecisions: ["allow-once", "deny"] } });
    expect(call.gate.requireApproval.description.length).toBeLessThanOrEqual(512);
    expect(call.gate.requireApproval.description).toContain(binding);
    await call.gate.requireApproval.onResolution(decision);
    return call;
  };
  return { network: x.network, d, inbound, prepare, preview, apply, trace, writes, unexpected, large };
}

// Expected provider calls for the synthetic two-page draft, independent of the planner.
const inventory = ["draft", "page1", "page2", "version"];
const inspectTarget = (id: string) => [...inventory, "metadata:" + id, "version"];
const review = [...inventory, ...inspectTarget("old2"), ...inspectTarget("old1")];
const verifyUpload = (key: string) => [...inventory, "post:" + key, ...inventory,
  "metadata:new-" + key, "bytes:new-" + key, ...inventory];
const uploads = [...review, ...verifyUpload("plus"), ...verifyUpload("swap")];
const remove = (id: string) => [...inspectTarget(id), "delete:" + id, ...inventory, ...inventory];
const completedUploads = [
  { step: "upload:plus", attachmentId: "new-plus" },
  { step: "upload:swap", attachmentId: "new-swap" },
];
const completedSync = [...completedUploads,
  { step: "remove:old2", attachmentId: "old2" },
  { step: "remove:old1", attachmentId: "old1" },
];

it.each(["session-ok", "session-timeout", "session-digest"])(
  "requires completed upload session and matching downloaded digest before draft deletion: %s", async fault => {
    const f = await fixture(fault);
    const bytes = f.large!;
    await writeFile(join(f.inbound, "large.png"), bytes, { mode: 0o600 });
    const set = { keep: ["retain", "logo", "old2"], remove: [], uploads: [{ ...upload("large", "old1"),
      sourceByteSize: bytes.length, sourceSha256: createHash("sha256").update(bytes).digest("hex") }] };
    const { binding } = await f.preview({ desired: set });
    const call = await f.prepare({ desired: set, apply: true, binding });
    await call.gate.requireApproval.onResolution("allow-once");
    expect(f.writes).toEqual([]);
    const result = await call.execute();
    const success = fault === "session-ok", timeout = fault === "session-timeout";
    const ids = ["logo", "new-large", "old2", "retain", ...(success ? [] : ["old1"])].sort();
    expect(result.inventory).toEqual(ids);
    expect(f.d.files.map(i => i.id).sort()).toEqual(ids);
    if (success) {
      expect(result).toMatchObject({ ok: true, verified: true, pending: [], uncertain: [], changeKey: "v3" });
    } else {
      expect(result).toMatchObject({ ok: false, safeToRetry: false, completed: [], uncertain: ["upload:large"],
        pending: ["remove:old1"], inventoryAdditionIds: ["new-large"], changeKey: "v2" });
    }
    expect((await call.execute()).ok).toBe(false);
    expect(f.trace.filter(t => !inventory.includes(t) && !t.startsWith("metadata:"))).toEqual(timeout ? ["partial", "lost-response"] :
      ["partial", "201", "bytes:new-large", ...(success ? ["delete:old1"] : [])]);
    const session = "/api/v2.0/AttachmentSessions('synthetic')";
    const collection = "/v1.0/me/messages/alpha/attachments";
    expect(f.writes).toEqual(["POST " + collection + "/createUploadSession", "PUT " + session, "PUT " + session,
      ...(timeout ? ["DELETE " + session] : success ? ["DELETE " + collection + "/old1"] : [])]);
    expect(f.unexpected).toEqual([]);
  });

it.each(["account", "session"])("rejects %s substitution after sync approval", async mode => {
  const f = await fixture();
  const { binding } = await f.preview({ accountId: "first" });
  expect((await f.preview({ accountId: "second" })).binding).not.toBe(binding);
  const call = await f.prepare({ accountId: "first", binding, apply: true });
  await call.gate.requireApproval.onResolution("allow-once");
  const result = mode === "account" ? await call.execute({ accountId: "second" }) : await call.otherSession();
  expect(result).toMatchObject({ ok: false, error: "approval_context_invalid_or_changed" });
  expect(f.writes).toEqual([]);
});

it("continues after lost DELETE response only after inventory confirms removal, without replay", async () => {
  const f = await fixture("delete-timeout");
  const call = await f.apply((await f.preview()).binding);
  f.trace.length = 0;
  expect(await call.execute()).toMatchObject({ ok: true, verified: true, changeKey: "v5", completed: completedSync,
    inventory: ["logo", "new-plus", "new-swap", "retain"], pending: [], uncertain: [] });
  expect((await call.execute()).ok).toBe(false);
  expect(f.trace).toEqual([...uploads, ...inspectTarget("old2"), "delete:old2", "lost-delete-response",
    ...inventory, ...inventory, ...remove("old1")]);
  expect(f.writes.map(route => route.split(" ")[0])).toEqual(["POST", "POST", "DELETE", "DELETE"]);
  expect(f.unexpected).toEqual([]);
});

it("stops after lost DELETE response and failed readback without replay or further deletion", async () => {
  const f = await fixture("delete-timeout-unverified");
  const call = await f.apply((await f.preview()).binding);
  f.trace.length = 0;
  const result = await call.execute();
  expect(result).toMatchObject({ ok: false, error: "attachment_sync_unverified", safeToRetry: false,
    outcomeUnknown: true, writeAttempted: true, completed: completedUploads, changeKey: "v4",
    uncertain: ["remove:old2"], pending: ["remove:old1"],
    inventory: ["logo", "new-plus", "new-swap", "old1", "retain"] });
  expect((await call.execute()).ok).toBe(false);
  expect(f.writes.map(route => route.split(" ")[0])).toEqual(["POST", "POST", "DELETE"]);
  expect(f.trace).toEqual([...uploads, ...inspectTarget("old2"), "delete:old2", "lost-delete-response",
    "readback:403", ...inventory]);
  expect(f.unexpected).toEqual([]);
});

it("previews deterministically, verifies both uploads before deleting by ID, and converges without replay", async () => {
  const f = await fixture();
  const original = structuredClone(f.d);
  const preview = await f.preview();
  const { plan, binding } = preview;
  expect(preview).toMatchObject({ action: "sync_attachments", messageId: "alpha", preview: true,
    changeKey: "v1", inventory: ["logo", "old1", "old2", "retain"], binding: expect.stringMatching(/^[a-f0-9]{64}$/) });
  const { attachmentMediaUri: _plus, ...plus } = upload("plus");
  const { attachmentMediaUri: _swap, ...swap } = upload("swap", "old1");
  expect(plan).toEqual({ keep: ["logo", "retain"], remove: ["old2"], add: [plus], replace: [swap] });
  expect(f.trace).toEqual(review);
  expect(f.writes).toEqual([]);
  const reordered = desired();
  reordered.keep.reverse();
  reordered.uploads.reverse();
  expect(await f.preview({ desired: reordered })).toMatchObject({ plan, binding });
  expect(f.trace).toEqual([...review, ...review]);
  f.trace.length = 0;
  const call = await f.apply(binding);
  expect(f.trace).toEqual(review);
  const second = await call.repeat();
  expect(second.block, second.blockReason).not.toBe(true);
  expect(second.requireApproval).toBeUndefined();
  expect(f.writes).toEqual([]);
  f.trace.length = 0;
  const result = await call.execute();
  expect(result).toMatchObject({ ok: true, verified: true, mutationApplied: true, plan, binding,
    completed: completedSync, pending: [], uncertain: [], changeKey: "v5" });
  expect(f.trace).toEqual([...uploads, ...remove("old2"), ...remove("old1")]);
  expect(f.d.message).toEqual({ ...original.message, changeKey: "v5" });
  const expected = [...original.files.slice(2), file("new-plus", "one.png", "plus"), file("new-swap", "one.png", "swap")];
  expect(f.d.files).toHaveLength(expected.length);
  expect(f.d.files).toEqual(expect.arrayContaining(expected));
  const keep = expected.map(item => item.id);
  expect([...result.inventory].sort()).toEqual([...keep].sort());
  expect((await call.execute()).ok).toBe(false);
  expect(await f.preview({ desired: { keep, remove: [], uploads: [] } })).toMatchObject({
    plan: { keep: [...keep].sort(), remove: [], add: [], replace: [] } });
  expect(f.writes).toHaveLength(4);
  expect(f.unexpected).toEqual([]);
});

it.each(["duplicate-key", "duplicate-file", "duplicate-id", "missing", "clear", "conflict", "protected", "unknown", "oversized"])(
  "rejects invalid desired state: %s", async mode => {
    const f = await fixture();
    const set = desired();
    switch (mode) {
      case "duplicate-key": set.uploads[1]!.clientKey = "swap"; break;
      case "duplicate-file": set.uploads.push({ ...upload("plus"), clientKey: "copy" }); break;
      case "duplicate-id": set.keep.push("retain"); break;
      case "missing": set.remove = []; break;
      case "clear": set.keep = []; set.remove = []; set.uploads = []; break;
      case "conflict": set.remove.push("old1"); break;
      case "protected": set.keep = ["retain"]; set.remove.push("logo"); break;
      case "unknown": set.remove.push("missing"); break;
      case "oversized": set.uploads = Array.from({ length: 11 }, (_, i) => upload("file" + i, i ? undefined : "old1")); break;
    }
    const { gate, execute } = await f.prepare({ desired: set });
    expect(gate.requireApproval).toBeUndefined();
    if (!gate.block) expect((await execute()).ok).toBe(false);
    expect(f.writes).toEqual([]);
  });

it.each(grants)("requires explicit %s despite wildcard grants", async missing => {
  const f = await fixture("", grants.filter(g => g !== missing));
  for (const extra of [{}, { apply: true, binding: "0".repeat(64) }]) {
    const { gate } = await f.prepare(extra);
    expect(gate).toMatchObject({ block: true, blockReason: "access_denied" });
    expect(gate.requireApproval).toBeUndefined();
  }
  expect(f.network).not.toHaveBeenCalled();
  expect(f.writes).toEqual([]);
});

it("rejects a stale change key before listing attachments or requesting approval", async () => {
  const f = await fixture();
  const { binding, changeKey } = await f.preview();
  f.d.message.changeKey = "v2";
  f.trace.length = 0;
  const { gate } = await f.prepare({ apply: true, binding, expectedChangeKey: changeKey });
  expect(gate).toMatchObject({ block: true, blockReason: "item_conflict" });
  expect(gate.requireApproval).toBeUndefined();
  expect(f.trace).toEqual(["draft"]);
  expect(f.writes).toEqual([]);
});

it.each(["version", "inventory", "directive", "binding", "deny", "changed-input", "changed-media", "after-approval"])(
  "blocks stale or unauthorized apply: %s", async mode => {
    const f = await fixture();
    const { binding } = await f.preview();
    const altered = desired();
    altered.keep = ["old2", "logo"];
    altered.remove = ["retain"];
    if (["deny", "changed-input", "changed-media", "after-approval"].includes(mode)) {
      const call = await f.apply(binding, mode === "deny" ? "deny" : "allow-once");
      if (mode === "changed-media") await writeFile(join(f.inbound, "swap.png"), "xxxx");
      if (mode === "after-approval") f.d.message.subject = "edit";
      f.trace.length = 0;
      const result = await call.execute(mode === "changed-input" ? { desired: altered } : {});
      const error = mode === "changed-media" ? "invalid_source_fingerprint" :
        mode === "after-approval" ? "item_conflict" : "approval_context_invalid_or_changed";
      expect(result).toMatchObject({ ok: false, error });
      expect(f.trace).toEqual(mode === "changed-media" ? review : mode === "after-approval" ? inventory : []);
    } else {
      if (mode === "version") f.d.message.changeKey = "v2";
      if (mode === "inventory") f.d.files[2]!.name = "renamed.txt";
      const { gate } = await f.prepare({ apply: true, binding: mode === "binding" ? "0".repeat(64) : binding,
        desired: mode === "directive" ? altered : desired() });
      expect(gate).toMatchObject({ block: true, blockReason: "item_conflict" });
      expect(f.trace).toEqual([...review, ...inventory]);
      expect(gate.requireApproval).toBeUndefined();
    }
    expect(f.writes).toEqual([]);
  });

it.each(["timeout", "ambiguous", "conflict", "digest", "edit", "remove"])(
  "stops after partial sync, reconciles and never replays: %s", async fault => {
    const f = await fixture(fault);
    const original = structuredClone(f.d.files);
    const { binding } = await f.preview();
    const call = await f.apply(binding);
    f.trace.length = 0;
    const result = await call.execute();
    const removing = fault === "remove";
    expect(result).toMatchObject({ ok: false, error: "attachment_sync_unverified", safeToRetry: false,
      writeAttempted: true, outcomeUnknown: true, changeKey: "v3",
      completed: removing ? completedUploads : [completedUploads[0]],
      uncertain: [removing ? "remove:old2" : "upload:swap"],
      pending: removing ? ["remove:old1"] : ["remove:old2", "remove:old1"] });
    expect(f.trace).toEqual(removing ?
      [...uploads, ...inspectTarget("old2"), "delete:old2", ...inventory, ...inventory] :
      [...review, ...verifyUpload("plus"), ...inventory, "post:swap",
        ...(fault === "timeout" ? [] : inventory),
        ...(fault === "digest" ? ["metadata:new-swap", "bytes:new-swap"] : []), ...inventory]);
    expect([...result.inventory].sort()).toEqual(f.d.files.map(item => item.id).sort());
    if (fault === "conflict") {
      expect(result.uploadResponseId).toBe("reported");
      expect(result.inventoryAdditionIds).toEqual([f.d.files.at(-1)!.id]);
    }
    if (fault === "ambiguous") expect([...result.inventoryAdditionIds].sort()).toEqual(f.d.files.slice(-2).map(i => i.id).sort());
    expect(f.d.files).toEqual(expect.arrayContaining(original));
    expect((await call.execute()).ok).toBe(false);
    expect(f.writes.map(route => route.split(" ")[0])).toEqual(fault === "remove" ? ["POST", "POST", "DELETE"] : ["POST", "POST"]);
    expect(f.unexpected).toEqual([]);
  });
