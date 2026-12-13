import { DatabaseSync } from "node:sqlite";
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { it, expect, vi } from "vitest";
import { createAssignmentTools } from "./mail-assignment-tools.js";
import { assignmentServicePolicy, type StandingPolicy } from "./mail-assignment-standing.js";
import { createPersistentOutlookAssignmentMcpService } from "./mail-assignment-mcp-service.js";
import { createMailAssignmentLedger } from "./mail-assignment-ledger.js";
import { pauseOutlookAssignmentFromLiveTool, retireOutlookAssignmentFromLiveTool } from "./mail-assignment-activation.js";

const grant = { telegramAccountId: "work", telegramSenderId: "123", agentId: "main",
  connectionKey: "default", folderId: "folder", model: "fixture/test" };
const config = () => ({
  commands: { ownerAllowFrom: ["account:telegram:work:123"] },
  agents: { list: [{ id: "main", model: "fixture/test" }] },
  channels: { telegram: { accounts: { work: { dmPolicy: "allowlist", allowFrom: ["123"] } } } },
  plugins: { entries: { "microsoft-graph": { enabled: true, config: { enabled: true, outlookAssignmentServiceGrants: [grant] } } } },
});
const recipient = { channel: "telegram" as const, senderId: "123", chatId: "123", accountId: "work" };
const scope = { recipient, analysisAgentId: "main", connectionKey: "default", folderId: "folder" };

it("requires a current explicit operator grant, exact owner, unambiguous DM, agent and model", () => {
  const cfg = config();
  const allow = (c: Parameters<typeof assignmentServicePolicy>[0]) =>
    assignmentServicePolicy(c, scope, () => "main", () => grant.model);
  expect(allow(cfg)).toMatchObject({ model: grant.model });
  for (const change of [
    { gateway: { roles: {} } }, { gateway: { auth: { identityScopes: {} } } },
    { commands: { ownerAllowFrom: ["telegram:123"] } }, { agents: { list: [] } },
    { channels: { telegram: { ...cfg.channels.telegram, allowFrom: ["other"] } } },
    { channels: { telegram: { accounts: { work: { dmPolicy: "pairing", allowFrom: ["123"] } } } } },
    { plugins: { entries: { "microsoft-graph": { ...cfg.plugins.entries["microsoft-graph"], subagent: { allowedModels: [] } } } } },
    { agents: { ...cfg.agents, defaults: { model: { fallbacks: ["fixture/other"] } } } },
    { agents: { ...cfg.agents, defaults: { models: { "fixture/other": {} } } } },
  ]) expect(() => allow({ ...cfg, ...change })).toThrow("service_denied");
  for (const change of [{ folderId: "other" }, { connectionKey: "other" }, { recipient: { ...recipient, profileId: "person" } },
    { recipient: { ...recipient, chatId: "456" } }, { recipient: { ...recipient, accountId: "other" } }])
    expect(() => assignmentServicePolicy(cfg, { ...scope, ...change }, () => "main", () => grant.model)).toThrow("service_denied");
  expect(() => assignmentServicePolicy(cfg, scope, () => "other", () => grant.model)).toThrow("service_denied");
  expect(() => assignmentServicePolicy(cfg, scope, () => "main", () => "fixture/other")).toThrow("service_denied");
});

it("one approval survives restart past day seven; replay, lost authority, pause and revoke never authorize effects", async () => {
  const dir = mkdtempSync(join(tmpdir(), "assignment-standing-"));
  const file = join(dir, "db");
  const cfg = config();
  const policy: StandingPolicy = input => assignmentServicePolicy(cfg, input, () => "main", () => grant.model);
  const target = { agentId: "main", sessionId: "session", sessionKey: "owner-dm" };
  const signal = new AbortController().signal;
  const assertCurrent = () => signal.throwIfAborted();
  const start = 1_800_000_000_000;
  const week = 7 * 86_400_000;
  const interval = 300_000;
  let now = start;
  const clock = vi.spyOn(Date, "now").mockImplementation(() => now);
  const host: Parameters<typeof createAssignmentTools>[0]["host"] = {
    async withCurrent(_, run) { return run({ target, signal, assertCurrent }); },
  };
  const context = { senderIsOwner: true, requesterSenderId: "123", nativeChannelId: "123",
    messageChannel: "telegram", deliveryContext: { channel: "telegram", accountId: "work", to: "123" } };
  const call = { ...target, callId: "approve" };
  const sendText = vi.fn(async () => ({ channel: "telegram", messageId: "sent", target: { kind: "chat", id: "123" } }));
  const delivery = { inspectCron: async () => "matching", observe: () => undefined, load: async () => ({ sendText }) };
  let message = "first";
  const fetch = vi.spyOn(globalThis, "fetch").mockImplementation(async input => {
    const url = new URL(String(input));
    if (url.pathname.endsWith("/msgfolderroot")) return Response.json({ id: "root" });
    if (url.pathname.endsWith("/folder")) return Response.json({ id: "folder", displayName: "Inbox", parentFolderId: "root" });
    if (url.pathname.endsWith("/delta")) return Response.json({
      value: url.searchParams.has("$deltatoken") ? [{ id: message }] : [],
      "@odata.deltaLink": url.origin + url.pathname + "?$deltatoken=round" + now,
    });
    return Response.json({ id: message, parentFolderId: "folder", subject: "Example",
      body: { contentType: "text", content: "Library has reopened. No action is needed." } });
  });
  const complete = vi.fn(async () => ({ text: JSON.stringify({ classification: "informational",
    nextStep: "No action required", evidence: "No action is needed", deadline: null, suggestedReply: null }) }));
  let graph = true;
  const tokenForExactBinding = vi.fn(async () => "fixture");
  const loadPolicy = async () => ({ assertCurrent() { if (!graph) throw Error("access_denied"); }, tokenForExactBinding });
  let tick!: Parameters<NonNullable<Parameters<typeof createPersistentOutlookAssignmentMcpService>[1]>>[2];
  const service = createPersistentOutlookAssignmentMcpService(async () => {
    const db = new DatabaseSync(file);
    return { db, port: 0, tls: { cert: "", key: "", ca: "" }, pins: () => [], dispose: () => db.close(),
      loadPolicy, complete, delivery, standingPolicy: policy };
  }, async (_port, _tls, run) => { tick = run; return { port: 0, async stop() {} }; });
  const wake = async () => JSON.parse((await tick("tick", {}, { signal, assertCurrent })).content[0].text);
  try {
    let id: string;
    {
      using db = new DatabaseSync(file);
      const tools = createAssignmentTools({ db, host, delivery, policy: loadPolicy, complete, standingPolicy: policy,
        assertCurrent, cron: { inspect: async () => "matching", stage: vi.fn(), start: vi.fn(), stop: vi.fn(), id: "cron" } });
      const { reviewId } = await tools.review({ connectionKey: "default", folderId: "folder", delivery: "prompt",
        assignment: "Find deadlines", expectedOutput: "Next step" }, call, context, assertCurrent, signal);
      tools.before({ reviewId }, call).requireApproval.onResolution("allow-once");
      id = (await tools.activate({ reviewId }, call, context, assertCurrent, signal)).assignmentId;
    }
    await service.start();
    expect(await wake()).toMatchObject({ ran: 1 });
    now = start + week - interval;
    expect(await wake()).toMatchObject({ ran: 1 });
    expect(sendText).toHaveBeenCalledOnce();
    await service.stop();
    now = start + week + interval;
    message = "second";
    await service.start();
    expect(await wake()).toMatchObject({ ran: 1 });
    now += interval;
    expect(await wake()).toMatchObject({ ran: 1 });
    expect(complete).toHaveBeenCalledTimes(2);
    expect(sendText).toHaveBeenCalledTimes(2);
    using db = new DatabaseSync(file);
    const ledger = createMailAssignmentLedger(db);
    expect(ledger.health(id)).toMatchObject({ delivered: 2, processed: 2 });
    tokenForExactBinding.mockClear();
    fetch.mockClear();
    const denied = async () => {
      now += interval;
      expect(await wake()).toMatchObject({ ran: 0, failed: 1 });
      expect(ledger.health(id)?.checkInterrupted).toBe(true);
    };
    cfg.commands.ownerAllowFrom = [];
    await denied();
    cfg.commands.ownerAllowFrom = config().commands.ownerAllowFrom;
    graph = false;
    await denied();
    graph = true;
    const grants = cfg.plugins.entries["microsoft-graph"].config.outlookAssignmentServiceGrants;
    grants.pop();
    await denied();
    grants.push(grant);
    expect(tokenForExactBinding).not.toHaveBeenCalled();
    expect(fetch).not.toHaveBeenCalled();
    // Revocation during message read must not start inference.
    tokenForExactBinding.mockImplementationOnce(async () => "fixture")
      .mockImplementationOnce(async () => { cfg.commands.ownerAllowFrom = []; return "fixture"; });
    message = "third";
    await denied();
    cfg.commands.ownerAllowFrom = config().commands.ownerAllowFrom;
    expect(complete).toHaveBeenCalledTimes(2);
    // Loss of the service grant while inference is in flight suppresses delivery.
    complete.mockImplementationOnce(async () => { grants.pop(); return { text: "{}" }; });
    message = "fourth";
    await denied();
    expect(complete).toHaveBeenCalledTimes(3);
    expect(sendText).toHaveBeenCalledTimes(2);
    grants.push(grant);
    fetch.mockClear();
    tokenForExactBinding.mockClear();
    const saved = db.prepare("SELECT binding FROM assignment_admission").get()!.binding as string;
    db.exec("UPDATE assignment_admission SET binding=json_remove(binding, '$.standing')");
    await denied();
    db.prepare("UPDATE assignment_admission SET binding=?").run(saved);
    db.exec("UPDATE assignment_activation_draft SET draft=json_set(draft, '$.assignment', 'changed')");
    await denied();
    target.sessionId = "rotated";
    const live = { ...target, recipient, toolName: "outlook_assignment_pause" };
    expect(await pauseOutlookAssignmentFromLiveTool(db, host, { ...live, recipient: { ...recipient, senderId: "999" } }, id)).toBe(false);
    expect(await pauseOutlookAssignmentFromLiveTool(db, host, live, id)).toBe(true);
    now += interval;
    expect(await wake()).toEqual({ ran: 0, skipped: 0, failed: 0 });
    expect(await retireOutlookAssignmentFromLiveTool(db, host, { ...live, toolName: "outlook_assignment_revoke" }, id)).toBe(true);
    now += interval;
    expect(await wake()).toEqual({ ran: 0, skipped: 0, failed: 0 });
    expect(tokenForExactBinding).not.toHaveBeenCalled();
    expect(fetch).not.toHaveBeenCalled();
    expect(complete).toHaveBeenCalledTimes(3);
    expect(sendText).toHaveBeenCalledTimes(2);
  } finally {
    await service.stop();
    clock.mockRestore();
    fetch.mockRestore();
    rmSync(dir, { recursive: true, force: true });
  }
});
