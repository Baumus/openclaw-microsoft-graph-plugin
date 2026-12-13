import { DatabaseSync } from "node:sqlite";
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { beforeAll, afterAll, it, expect, vi } from "vitest";
import { resolveAgentRoute } from "openclaw/plugin-sdk/routing";
import { resolveDefaultModelForAgent } from "openclaw/plugin-sdk/agent-runtime";
import { resolveCommandAuthorizationAsync } from "openclaw/plugin-sdk/command-auth-native";
import { createAssignmentInboundRoutes, originalPrivateRecipient, type Delivery } from "./mail-assignment-delivery.js";
import { createAssignmentUi } from "./mail-assignment-ui.js";
import { createAssignmentTools, retireConflictingProfiles } from "./mail-assignment-tools.js";
import { assignmentServicePolicy, type StandingPolicy } from "./mail-assignment-standing.js";
import { createPersistentOutlookAssignmentMcpService } from "./mail-assignment-mcp-service.js";
import { createMailAssignmentLedger } from "./mail-assignment-ledger.js";
import { pauseOutlookAssignmentFromLiveTool, retireOutlookAssignmentFromLiveTool } from "./mail-assignment-activation.js";

// The SDK routing/model helpers can consult the host state database.
const sdkHome = mkdtempSync(join(tmpdir(), "assignment-sdk-"));
beforeAll(() => {
  vi.stubEnv("OPENCLAW_STATE_DIR", sdkHome);
  vi.stubEnv("OPENCLAW_CONFIG_PATH", join(sdkHome, "openclaw.json"));
});
afterAll(() => {
  vi.unstubAllEnvs();
  rmSync(sdkHome, { recursive: true, force: true });
});

const grant = { telegramAccountId: "work", telegramSenderId: "123", agentId: "main",
  connectionKey: "default", folderId: "folder", model: "fixture/test" };
const config = (profileId?: string) => ({
  commands: { ownerAllowFrom: ["telegram:123"] },
  agents: { entries: { main: { model: "fixture/test" } } },
  channels: { telegram: { accounts: { work: { dmPolicy: "allowlist" as const, allowFrom: ["123"] } } } },
  plugins: { entries: { "microsoft-graph": { enabled: true,
    subagent: { allowModelOverride: true, allowedModels: [grant.model] },
    config: { enabled: true, outlookAssignmentServiceGrants: [{ ...grant, profileId }] } } } },
});
const recipient = { channel: "telegram" as const, senderId: "123", chatId: "123", accountId: "work" };
const scope = { recipient, analysisAgentId: "main", connectionKey: "default", folderId: "folder" };

it("matches the installed SDK owner selector and default Telegram account with explicit sender access", async () => {
  const base = config("person");
  // The headless SDK has no guaranteed loaded Telegram channel registry.
  // Exercise explicit owner admission without relying on prefix discovery.
  // Channel- and account-qualified selectors are checked separately below.
  const cfg = { ...base, commands: { ownerAllowFrom: ["123"] }, channels: { telegram: { allowFrom: ["123", "456"] } } };
  cfg.plugins.entries["microsoft-graph"].config.outlookAssignmentServiceGrants[0].telegramAccountId = "default";
  const authorize = (sender: string) => resolveCommandAuthorizationAsync({ cfg, commandAuthorized: true,
    ctx: { Provider: "telegram", AccountId: "default", From: "telegram:" + sender, SenderId: sender, ChatType: "direct" } });
  expect((await authorize("123")).senderIsOwner).toBe(true);
  expect((await authorize("456")).senderIsOwner).toBe(false);
  const input = { ...scope, recipient: { ...recipient, accountId: "default", profileId: "person" } };
  expect(assignmentServicePolicy(cfg, input, () => "main", () => grant.model)).toMatchObject({ model: grant.model });
  for (const profileId of [undefined, "different", ""]) {
    expect(() => assignmentServicePolicy(cfg, { ...input, recipient: { ...input.recipient, profileId } },
      () => "main", () => grant.model)).toThrow("service_denied");
  }
});

it("requires a current explicit operator grant, exact owner, unambiguous DM, agent and model", () => {
  const cfg = config();
  const allow = (c: Parameters<typeof assignmentServicePolicy>[0]) =>
    assignmentServicePolicy(c, scope, () => "main", () => grant.model);
  expect(allow(cfg)).toMatchObject({ model: grant.model });
  expect(allow({ ...cfg, gateway: { roles: {}, auth: { identityScopes: {} }, openclawId: { enabled: true } },
    commands: { ...cfg.commands, allowFrom: { telegram: ["123"] } } })).toMatchObject({ model: grant.model });
  const qualified = { ...cfg, commands: { ownerAllowFrom: ["account:telegram:work:123"] } };
  expect(() => allow(qualified)).toThrow("service_denied");
  expect(assignmentServicePolicy(qualified, scope, () => "main", () => grant.model, true)).toMatchObject({ model: grant.model });
  for (const change of [
    { plugins: { ...cfg.plugins, allow: ["microsoft-graph"] } },
    { plugins: { ...cfg.plugins, deny: ["telegram"] } },
    { plugins: { entries: { "microsoft-graph": { ...cfg.plugins.entries["microsoft-graph"],
      config: { enabled: true, outlookAssignmentServiceGrants: [grant, grant] } } } } },
    { commands: { ownerAllowFrom: ["*"] } }, { commands: { ownerAllowFrom: ["telegram:999"] } },
    { commands: { ...cfg.commands, allowFrom: { telegram: [], "*": ["123"] } } }, { agents: { entries: {} } },
    { channels: { telegram: { ...cfg.channels.telegram, allowFrom: ["other"] } } },
    { channels: { telegram: { accounts: { work: { dmPolicy: "pairing" } } } } },
    { channels: { telegram: { ...cfg.channels.telegram, direct: { "123": { enabled: false } } } } },
    { plugins: { entries: { "microsoft-graph": { ...cfg.plugins.entries["microsoft-graph"], subagent: { allowedModels: [] } } } } },
    { plugins: { entries: { "microsoft-graph": { ...cfg.plugins.entries["microsoft-graph"], subagent: { allowedModels: [grant.model] } } } } },
    { plugins: { entries: { "microsoft-graph": { ...cfg.plugins.entries["microsoft-graph"], subagent: { allowModelOverride: true, allowedModels: ["*"] } } } } },
    { agents: { ...cfg.agents, defaults: { models: { "fixture/other": {} } } } },
  ]) expect(() => allow({ ...cfg, ...change })).toThrow("service_denied");
  for (const change of [{ folderId: "other" }, { connectionKey: "other" }, { recipient: { ...recipient, profileId: "person" } },
    { recipient: { ...recipient, chatId: "456" } }, { recipient: { ...recipient, accountId: "other" } }])
    expect(() => assignmentServicePolicy(cfg, { ...scope, ...change }, () => "main", () => grant.model)).toThrow("service_denied");
  expect(() => assignmentServicePolicy(cfg, scope, () => "other", () => grant.model)).toThrow("service_denied");
  expect(() => assignmentServicePolicy(cfg, scope, () => "main", () => "fixture/other")).toThrow("service_denied");
});

it("requires explicit delegation without any service grant list and binds the approved scope", () => {
  const cfg = config();
  const plugin = cfg.plugins.entries["microsoft-graph"];
  const evaluate = (settings: Record<string, unknown>, input: Parameters<StandingPolicy>[0] = scope) =>
    assignmentServicePolicy({ ...cfg, plugins: { entries: { "microsoft-graph": {
      ...plugin, config: { enabled: true, ...settings },
    } } } }, input, () => "main", () => grant.model);
  const delegated = { outlookAssignmentOwnerSetup: true };
  for (const settings of [{}, { outlookAssignmentOwnerSetup: false }, { outlookAssignmentOwnerSetup: "true" },
    ...[[], [grant], [{ ...grant, folderId: "other" }], null].map(outlookAssignmentServiceGrants =>
      ({ ...delegated, outlookAssignmentServiceGrants }))])
    expect(() => evaluate(settings)).toThrow("service_denied");
  const legacy = evaluate(plugin.config);
  expect(legacy).toEqual({ model: grant.model, policy: expect.any(String) });
  expect(evaluate({ ...plugin.config, outlookAssignmentOwnerSetup: false })).toEqual(legacy);
  const approved = evaluate(delegated);
  expect(approved).toMatchObject({ model: grant.model, ownerSetup: true });
  expect(approved.policy).not.toBe(legacy.policy);
  for (const change of [{ folderId: "other" }, { connectionKey: "named:work" },
    { recipient: { ...recipient, profileId: "person" } }])
    expect(evaluate(delegated, { ...scope, ...change }).policy).not.toBe(approved.policy);
  for (const change of [{ folderId: "" }, { folderId: ".." }, { connectionKey: "" }, { connectionKey: "work" },
    { recipient: { ...recipient, chatId: "999" } }, { recipient: { ...recipient, profileId: "gateway-owner" } }])
    expect(() => evaluate(delegated, { ...scope, ...change })).toThrow("service_denied");
  cfg.channels.telegram.accounts.work.allowFrom = [];
  expect(() => evaluate(delegated)).toThrow("service_denied");
});

it.each([
  { profileId: undefined, contradiction: undefined, ownerSetup: true },
  { profileId: "person", contradiction: undefined, ownerSetup: true },
  { profileId: "person", contradiction: "inbound" as const, ownerSetup: true },
  { profileId: undefined, contradiction: undefined, ownerSetup: false },
  { profileId: "person", contradiction: undefined, ownerSetup: false },
  { profileId: "person", contradiction: "unlinked" as const, ownerSetup: false },
  { profileId: "person", contradiction: "inbound" as const, ownerSetup: false },
])("one approval ($profileId, owner setup $ownerSetup) survives restart past day seven until withdrawal or contradiction ($contradiction)", async ({ profileId, contradiction, ownerSetup }) => {
  const dir = mkdtempSync(join(tmpdir(), "assignment-standing-"));
  const file = join(dir, "db");
  const cfg = config(profileId);
  const plugin: { config: Record<string, unknown> } = cfg.plugins.entries["microsoft-graph"];
  const exact = plugin.config;
  const delegated = { enabled: true, outlookAssignmentOwnerSetup: true };
  const restore = () => { plugin.config = ownerSetup ? delegated : exact; };
  restore();
  const policy: StandingPolicy = input => assignmentServicePolicy(cfg, input, r =>
    resolveAgentRoute({ cfg, channel: r.channel, accountId: r.accountId, peer: { kind: "direct", id: r.senderId } }).agentId,
    agentId => {
      const model = resolveDefaultModelForAgent({ cfg, agentId });
      return model.provider + "/" + model.model;
    });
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
  // Core builds without a Telegram profile projection can only exercise the unlinked branch.
  function inbound(toolName: string, toolCallId: string, observed = profileId, db?: DatabaseSync) {
    const routes = createAssignmentInboundRoutes(r => { if (db) retireConflictingProfiles(db, r, assertCurrent); });
    const turn = { ...target, runId: "run-" + toolCallId };
    const event = { toolName, toolCallId };
    routes.capture(event, { ...turn, ...event, trigger: "user", channelId: "telegram:123",
      requester: { senderIsOwner: true, channel: "telegram", accountId: "work", senderId: "123" } });
    return routes.take({ ...turn, senderIsOwner: true, requesterSenderId: "123", agentAccountId: "work",
      requesterProfile: observed ? { id: observed } : undefined,
      messageChannel: "telegram", deliveryContext: { channel: "telegram", accountId: "work", to: "telegram:123" } },
      toolName, toolCallId);
  }
  let owner = "person";
  function management(db: DatabaseSync) {
    const ui = createAssignmentUi(() => ({ db, assertCurrent, inspectCron: async () => "matching" }),
      async () => ({ personProfileId: owner, scopes: ["operator.admin"], assertCurrent, async revalidate() {} }));
    return { take: ui.take, async request(params: unknown) {
      const respond = vi.fn();
      await ui.handle({ params, respond });
      return respond.mock.calls[0];
    } };
  }
  const call = { ...target, callId: "approve" };
  const sendText = vi.fn(async () => ({ channel: "telegram", messageId: "sent", target: { kind: "chat", id: "123" } }));
  let evidence: ReturnType<Delivery["observe"]>;
  const delivery = { inspectCron: async () => "matching", observe: () => evidence, load: async () => ({ sendText }) };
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
  const dispatchModel = vi.fn();
  const complete = vi.fn(async (request: { model?: string }) => {
    // Simulate Core copying the request before a lane wait, then selecting a model after it.
    const queued = { ...request };
    await Promise.resolve();
    dispatchModel(queued.model ?? "fixture/changed-default");
    return { text: JSON.stringify({ classification: "informational",
      nextStep: "No action required", evidence: "No action is needed", deadline: null, suggestedReply: null }) };
  });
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
      const stage = vi.fn(async () => "matching" as const);
      const tools = createAssignmentTools({ db, host, delivery, policy: loadPolicy, complete, standingPolicy: policy,
        assertCurrent, cron: { inspect: async () => "not_configured", stage, start: vi.fn(), stop: vi.fn(), id: "cron" } });
      const context = inbound("outlook_assignment_review", "review");
      const ui = management(db);
      const draft = { connectionKey: "default", folderId: "folder", delivery: "prompt" as const, agentId: "main",
        sender: "", subjectContains: "", assignment: "Find deadlines", expectedOutput: "Next step" };
      const [, { draftId }] = await ui.request({ action: "prepare", draft });
      expect(() => ui.take(draftId, "different", "main")).toThrow();
      const take = () => ui.take(draftId, originalPrivateRecipient(context).profileId, "main");
      if (!profileId) expect(take).toThrow();
      const proposal = profileId ? take() : draft;
      if ("assignmentId" in proposal) throw Error("unexpected revision");
      const { reviewId, setup } = await tools.review(proposal, { ...target, callId: "review" }, context, assertCurrent, signal);
      await expect(tools.activate({ reviewId }, call, inbound("outlook_assignment_activate", call.callId), assertCurrent, signal))
        .rejects.toThrow("approval_required");
      expect(complete).not.toHaveBeenCalled();
      expect(sendText).not.toHaveBeenCalled();
      expect(stage).not.toHaveBeenCalled();
      const approval = tools.before({ reviewId }, call).requireApproval;
      expect(setup).toContain(ownerSetup ? "setup and ongoing work" : "existing permissions");
      expect(approval.description).toContain(setup);
      approval.onResolution("allow-once");
      id = (await tools.activate({ reviewId }, call, inbound("outlook_assignment_activate", call.callId), assertCurrent, signal)).assignmentId;
      expect(stage).toHaveBeenCalledOnce();
      expect(complete).not.toHaveBeenCalled();
      expect(sendText).not.toHaveBeenCalled();
    }
    await service.start();
    expect(await wake()).toMatchObject({ ran: 1 });
    now = start + week - interval;
    expect(await wake()).toMatchObject({ ran: 1 });
    expect(sendText).toHaveBeenCalledOnce();
    expect(complete).toHaveBeenCalledWith(expect.objectContaining({ model: grant.model, agentId: "main" }));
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
    expect(dispatchModel.mock.calls).toEqual([[grant.model], [grant.model]]);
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
    // Neither withdrawing authority nor replacing it with the other valid mode
    // may silently transfer the approved assignment.
    plugin.config = { enabled: true };
    await denied();
    plugin.config = ownerSetup ? exact : delegated;
    await denied();
    plugin.config = ownerSetup ? { ...delegated, outlookAssignmentServiceGrants: [] } :
      { enabled: true, outlookAssignmentServiceGrants: [{ ...grant, profileId: "different" }] };
    await denied();
    restore();
    if (contradiction) {
      if (contradiction === "inbound") {
        inbound("outlook_assignment_status", "same", profileId, db);
        expect((await management(db).request({ action: "list" }))[1].assignments).toHaveLength(1);
        inbound("outlook_assignment_status", "changed", "different", db);
        expect((await management(db).request({ action: "list" }))[1].assignments).toHaveLength(0);
      } else {
        evidence = contradiction;
        await denied();
        evidence = undefined;
      }
      now += interval;
      expect(await wake()).toEqual({ ran: 0, skipped: 0, failed: 0 });
      expect(fetch).not.toHaveBeenCalled();
      expect(sendText).toHaveBeenCalledTimes(2);
      return;
    }
    const subagent = cfg.plugins.entries["microsoft-graph"].subagent;
    subagent.allowModelOverride = false;
    await denied();
    subagent.allowModelOverride = true;
    expect(tokenForExactBinding).not.toHaveBeenCalled();
    expect(fetch).not.toHaveBeenCalled();
    // Revocation during message read must not start inference.
    tokenForExactBinding.mockImplementationOnce(async () => "fixture")
      .mockImplementationOnce(async () => { cfg.commands.ownerAllowFrom = []; return "fixture"; });
    message = "third";
    await denied();
    cfg.commands.ownerAllowFrom = config().commands.ownerAllowFrom;
    expect(complete).toHaveBeenCalledTimes(2);
    // Withdrawal during inference suppresses delivery.
    complete.mockImplementationOnce(async () => { plugin.config = { enabled: true }; return { text: "{}" }; });
    message = "fourth";
    await denied();
    expect(complete).toHaveBeenCalledTimes(3);
    expect(sendText).toHaveBeenCalledTimes(2);
    restore();
    fetch.mockClear();
    tokenForExactBinding.mockClear();
    const saved = db.prepare("SELECT binding FROM assignment_admission").get()!.binding as string;
    expect(JSON.parse(saved).standing.ownerSetup).toBe(ownerSetup ? true : undefined);
    db.exec("UPDATE assignment_admission SET binding=json_remove(binding, '$.standing')");
    await denied();
    db.prepare("UPDATE assignment_admission SET binding=?").run(saved);
    db.exec("UPDATE assignment_activation_draft SET draft=json_set(draft, '$.assignment', 'changed')");
    await denied();
    target.sessionId = "rotated";
    const live = { ...target, recipient, toolName: "outlook_assignment_pause" };
    expect(await pauseOutlookAssignmentFromLiveTool(db, host, { ...live, recipient: { ...recipient, senderId: "999" } }, id)).toBe(false);
    const ui = management(db);
    if (profileId) {
      const pause = { action: "pause", assignmentId: id, epoch: 0 };
      owner = "different";
      expect((await ui.request({ action: "list" }))[1].assignments).toEqual([]);
      expect((await ui.request(pause))[0]).toBe(false);
      owner = profileId;
      expect((await ui.request({ action: "list" }))[1].assignments).toMatchObject([{ assignmentId: id }]);
      expect((await ui.request(pause))[0]).toBe(true);
    } else expect(await pauseOutlookAssignmentFromLiveTool(db, host, live, id)).toBe(true);
    now += interval;
    expect(await wake()).toEqual({ ran: 0, skipped: 0, failed: 0 });
    if (profileId) {
      expect((await ui.request({ action: "disable", assignmentId: id, epoch: 1, confirm: id }))[0]).toBe(true);
      expect((await ui.request({ action: "list" }))[1].assignments).toEqual([]);
    } else expect(await retireOutlookAssignmentFromLiveTool(db, host, { ...live, toolName: "outlook_assignment_revoke" }, id)).toBe(true);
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
