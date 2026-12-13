import { DatabaseSync } from "node:sqlite";
import { expect, it, vi } from "vitest";
import { buildChannelInboundEventContext } from "openclaw/plugin-sdk/channel-inbound";
import { checkRecipient, createAssignmentInboundRoutes, originalPrivateRecipient, publishPending, type Delivery } from "./mail-assignment-delivery.js";
import { createMailAssignmentLedger } from "./mail-assignment-ledger.js";

const ctx = { senderIsOwner: true, requesterProfile: { id: "p" }, requesterSenderId: "123", nativeChannelId: "123",
  messageChannel: "telegram", deliveryContext: { channel: "telegram", accountId: "work", to: "telegram:123" } };
const recipient = originalPrivateRecipient(ctx);

it("distinguishes no new information from a denial or mismatch", () => {
  for (const change of [{ nativeChannelId: "-123" }, { senderIsOwner: false }, { requesterSenderId: "456" },
    { requesterProfile: { id: "" } }, { requesterProfile: { id: "gateway-owner" } },
    { deliveryContext: { ...ctx.deliveryContext, threadId: 7 } }])
    expect(() => originalPrivateRecipient({ ...ctx, ...change })).toThrow();
  const delivery: Delivery = { observe: () => undefined, load: vi.fn(), inspectCron: vi.fn() };
  expect(checkRecipient(delivery, recipient)).toEqual(recipient);
  expect(() => checkRecipient(delivery, undefined)).toThrow();
  for (const evidence of ["unlinked", "revoked", { chatId: "456" }, { profileId: "new" }, { accountId: "different" }] as const)
    expect(() => checkRecipient({ ...delivery, observe: () => evidence }, recipient)).toThrow();
  expect(() => checkRecipient({ ...delivery, observe() { throw Error("denied"); } }, recipient)).toThrow("denied");
});

// Telegram bot-message supplies conversation.id and reply.to, not nativeChannelId.
// Use the SDK projection, not a fictional chatType/ChatId field on the tool.
function telegramCall(chat = "123", thread?: number) {
  const to = "telegram:" + chat;
  const msg = buildChannelInboundEventContext({
    channel: "telegram", accountId: "work", from: to, sender: { id: "123" },
    conversation: { kind: chat.startsWith("-") ? "group" : "direct", id: chat },
    route: { agentId: "main", accountId: "work", routeSessionKey: "agent:main:main", mainSessionKey: "agent:main:main" },
    reply: { to, messageThreadId: thread }, message: { rawBody: "Synthetic request" },
  });
  const turn = { agentId: "main", sessionKey: msg.SessionKey, sessionId: "session", runId: "run" };
  const event = { toolName: "outlook_assignment_review", toolCallId: "call", runId: turn.runId };
  const requester = { channel: msg.OriginatingChannel, accountId: msg.AccountId, senderId: msg.SenderId, senderIsOwner: true };
  const hook = { ...turn, ...event, requester, trigger: "user", channelId: msg.OriginatingTo };
  const tool = { ...turn, agentAccountId: msg.AccountId, senderIsOwner: true, messageChannel: msg.OriginatingChannel,
    requesterSenderId: msg.SenderId, nativeChannelId: msg.NativeChannelId,
    deliveryContext: { channel: msg.OriginatingChannel, accountId: msg.AccountId, to: msg.OriginatingTo, threadId: msg.MessageThreadId } };
  return { event, hook, tool };
}

it("binds a Telegram owner DM without a nativeChannelId to exactly one execution", () => {
  const { event, hook, tool } = telegramCall();
  expect(tool.nativeChannelId).toBeUndefined();
  expect(hook.channelId).toBe("telegram:123");
  const routes = createAssignmentInboundRoutes();
  const take = () => routes.take(tool, event.toolName, event.toolCallId);
  expect(() => originalPrivateRecipient(tool)).toThrow("private_dm_required");
  expect(take).toThrow();
  routes.capture(event, hook);
  for (const mismatch of [{ runId: "other" }, { sessionKey: "other" }, { sessionId: "other" }, { agentId: "other" }])
    expect(() => routes.take({ ...tool, ...mismatch }, event.toolName, event.toolCallId)).toThrow();
  expect(() => routes.take(tool, "outlook_assignment_activate", event.toolCallId)).toThrow();
  expect(() => routes.take(tool, event.toolName, "other")).toThrow();
  expect(originalPrivateRecipient(take())).toEqual({ channel: "telegram", accountId: "work", chatId: "123", senderId: "123" });
  expect(take).toThrow();
});

it("refuses group, topic, non-user, unowned and conflicting inbound facts despite an ambient DM", () => {
  const { event, hook, tool } = telegramCall();
  const routes = createAssignmentInboundRoutes();
  const take = () => routes.take(tool, event.toolName, event.toolCallId);
  for (const change of [telegramCall("-100123").hook, { channelId: "telegram:123:topic:7" },
    { sessionKey: "agent:main:main:thread:123:7" }, { channelId: undefined }, { channelId: "123" },
    { channelId: "telegram:456" }, { trigger: "cron" }, { trigger: undefined }, { requester: undefined },
    { requester: { ...hook.requester, senderIsOwner: false } }, { requester: { ...hook.requester, channel: "other" } },
    { requester: { ...hook.requester, senderId: "456" } }]) {
    expect(() => routes.capture(event, { ...hook, ...change })).toThrow();
    expect(take).toThrow();
  }
  for (const change of [telegramCall("123", 7).tool, { senderIsOwner: false }, { nativeChannelId: "-123" },
    { inputProvenance: { kind: "internal_system" } }, { inputProvenance: { kind: "inter_session" } },
    { agentAccountId: "other" }, { deliveryContext: undefined },
    { deliveryContext: { ...tool.deliveryContext, to: "telegram:456" } },
    { deliveryContext: { ...tool.deliveryContext, accountId: "other" } },
    { requesterSenderId: "456", deliveryContext: { ...tool.deliveryContext, to: "telegram:456" } }]) {
    routes.capture(event, hook);
    expect(() => originalPrivateRecipient(routes.take({ ...tool, ...change }, event.toolName, event.toolCallId))).toThrow();
  }
});

it("invalidates cancelled, cleared and superseded hook observations", () => {
  const { event, hook, tool } = telegramCall();
  const routes = createAssignmentInboundRoutes();
  const take = () => routes.take(tool, event.toolName, event.toolCallId);
  const controller = new AbortController();
  routes.capture(event, { ...hook, abortSignal: controller.signal });
  controller.abort();
  expect(take).toThrow();
  routes.capture(event, hook);
  routes.clear(tool.sessionId);
  expect(take).toThrow();
  const clock = vi.spyOn(Date, "now").mockReturnValue(0);
  try {
    routes.capture(event, hook);
    clock.mockReturnValue(600_000);
    expect(take).toThrow();
  } finally { clock.mockRestore(); }
  routes.capture(event, hook);
  expect(() => routes.capture(event, { ...hook, channelId: "telegram:-123" })).toThrow();
  expect(take).toThrow();
});

function seed(db: DatabaseSync, now: () => number) {
  const ledger = createMailAssignmentLedger(db, now);
  ledger.initialize("a");
  ledger.commitRound("a", 0, { source: "created", from: null, next: "base", entries: [] });
  ledger.commitRound("a", 1, { source: "created", from: "base", next: "after",
    entries: ["one", "two"].map(id => ({ kind: "present", id })) });
  for (let i = 0; i < 2; i++) {
    const row = ledger.claimNext("a")!;
    ledger.recordAnalysis("a", row.messageId, row.claim, JSON.stringify({
      version: 1, classification: "action_required", nextStep: "check with office", deadline: null }));
  }
  return ledger;
}

it("groups only due results, refuses a changed route after loading and never retries ambiguous delivery", async () => {
  using db = new DatabaseSync(":memory:");
  let now = 1;
  const ledger = seed(db, () => now);
  const sendText = vi.fn(async () => ({ channel: "telegram", messageId: "1", target: { kind: "chat", id: "456" } }));
  let changed = false;
  const delivery: Delivery = { inspectCron: async () => "matching", observe: () => changed ? "unlinked" : undefined,
    load: async () => ({ sendText }) };
  const publish = () => publishPending(ledger, "a", true, delivery, recipient, new AbortController().signal, () => {});
  await publish();
  expect(sendText).not.toHaveBeenCalled();
  now = 3_600_000;
  changed = true;
  await expect(publish()).rejects.toThrow("assignment_destination_changed");
  expect(sendText).not.toHaveBeenCalled();
  changed = false;
  await publish();
  await publish();
  expect(sendText).toHaveBeenCalledExactlyOnceWith(expect.stringContaining("Action outstanding"), expect.any(AbortSignal));
  expect(ledger.health("a")).toMatchObject({ delivered: 0, deliveryUnconfirmed: 2 });
  now += 86_400_000;
  const reopened = createMailAssignmentLedger(db, () => now);
  expect(reopened.health("a")).toMatchObject({ processed: 2, expired: 2, delivered: 0, deliveryUnconfirmed: 2 });
  expect(db.prepare("SELECT count(*) AS n FROM assignment_result").get()?.n).toBe(0);
  expect(reopened.claimNext("a")).toBeUndefined();
  expect(reopened.reserveDeliveryAttempt("a", "one")).toBeUndefined();
});