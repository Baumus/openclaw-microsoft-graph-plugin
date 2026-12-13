import type { createMailAssignmentLedger } from "./mail-assignment-ledger.js";

/** Only a host-stamped private inbound chat can establish this route. Never
 * derive the destination from an assignment parameter or a later lastRoute. */
export type Recipient = Readonly<{
  channel: "telegram"; accountId: string; senderId: string; chatId: string; profileId?: string;
}>;
const inbound = Symbol("assignment inbound Telegram route");
type Turn = { agentId?: string; sessionKey?: string; sessionId?: string; runId?: string };
type Context = Turn & {
  [inbound]?: { senderId: string; accountId: string };
  agentAccountId?: string; inputProvenance?: { kind: string }; backgroundRun?: unknown;
  senderIsOwner?: boolean; requesterSenderId?: string; requesterProfile?: { id: string };
  messageChannel?: string; nativeChannelId?: string;
  deliveryContext?: { channel?: string; accountId?: string; to?: string; threadId?: unknown };
};
type Hook = Turn & {
  toolName: string; toolCallId?: string; trigger?: string; channelId?: string; abortSignal?: AbortSignal;
  requester?: { channel?: string; accountId?: string; senderId?: string; senderIsOwner?: boolean };
};

// Telegram projects the inbound reply target to before_tool_call.channelId
// (telegram:<positive chat id> for a DM). The tool's ambient deliveryContext
// alone is not evidence. Bind the independent hook observation to one call,
// never to the session's most recent message. Keep no message content.
export function createAssignmentInboundRoutes(onProfile?: (recipient: Recipient) => void) {
  const pending = new Map<string, { senderId: string; accountId: string; sessionId: string;
    expires: number; signal?: AbortSignal }>();
  function key({ agentId, sessionKey, sessionId, runId }: Turn, name: string, callId?: string) {
    if (!agentId || !sessionKey || !sessionId || !runId || !callId) throw Error("assignment_invocation_missing");
    return JSON.stringify([agentId, sessionKey, sessionId, runId, name, callId]);
  }
  return {
    capture(event: { toolName: string; toolCallId?: string; runId?: string }, ctx: Hook) {
      const k = key(ctx, event.toolName, event.toolCallId);
      pending.delete(k);
      const r = ctx.requester;
      if (ctx.toolName !== event.toolName || ctx.toolCallId !== event.toolCallId ||
          (event.runId !== undefined && event.runId !== ctx.runId) || ctx.trigger !== "user" ||
          // Some CLI projections carry currentThreadTs separately from
          // deliveryContext. Session markers can veto, never grant, a DM.
          /:(?:group|channel|thread|topic):/i.test(ctx.sessionKey!) ||
          ctx.abortSignal?.aborted || r?.channel !== "telegram" || r.senderIsOwner !== true ||
          !r.accountId || !r.senderId || !/^[1-9]\d{0,15}$/.test(r.senderId) ||
          ctx.channelId !== "telegram:" + r.senderId) throw Error("assignment_private_dm_required");
      // Denied approvals may never reach execute.
      if (pending.size >= 256) pending.delete(pending.keys().next().value!);
      pending.set(k, { senderId: r.senderId, accountId: r.accountId, sessionId: ctx.sessionId!,
        signal: ctx.abortSignal, expires: Date.now() + 600_000 });
    },
    take(ctx: Context, name: string, callId: string): Context {
      const k = key(ctx, name, callId);
      const saved = pending.get(k);
      pending.delete(k);
      if (!saved || saved.signal?.aborted || saved.expires <= Date.now() ||
          saved.accountId !== ctx.agentAccountId) throw Error("assignment_private_dm_required");
      const context: Context = { senderIsOwner: ctx.senderIsOwner, requesterSenderId: ctx.requesterSenderId,
        requesterProfile: ctx.requesterProfile, messageChannel: ctx.messageChannel, nativeChannelId: ctx.nativeChannelId,
        deliveryContext: ctx.deliveryContext, inputProvenance: ctx.inputProvenance, backgroundRun: ctx.backgroundRun,
        [inbound]: { senderId: saved.senderId, accountId: saved.accountId } };
      // Only a positively attributed, verified DM can contradict an earlier link.
      if (context.requesterProfile !== undefined) onProfile?.(originalPrivateRecipient(context));
      return context;
    },
    clear(sessionId: string) {
      for (const [k, item] of pending) if (item.sessionId === sessionId) pending.delete(k);
    },
  };
}

export function originalPrivateRecipient(ctx: Context): Recipient {
  const route = ctx.deliveryContext;
  const id = ctx.requesterSenderId;
  const source = ctx[inbound];
  if (ctx.senderIsOwner !== true || !id || !/^[1-9]\d{0,15}$/.test(id) ||
      (ctx.requesterProfile !== undefined && (typeof ctx.requesterProfile?.id !== "string" ||
        !ctx.requesterProfile.id.trim() || ctx.requesterProfile.id.length > 128 || ctx.requesterProfile.id === "gateway-owner")) ||
      ctx.backgroundRun || (ctx.inputProvenance && ctx.inputProvenance.kind !== "external_user") ||
      (ctx.nativeChannelId !== undefined && ctx.nativeChannelId !== id) ||
      (source ? source.senderId !== id || source.accountId !== route?.accountId : ctx.nativeChannelId !== id) ||
      ctx.messageChannel !== "telegram" || route?.channel !== "telegram" || route.threadId != null ||
      !route.accountId || !/^[a-z0-9][a-z0-9_-]{0,63}$/.test(route.accountId) ||
      (route.to !== id && route.to !== "telegram:" + id)) throw Error("assignment_private_dm_required");
  return { channel: "telegram", accountId: route.accountId, senderId: id, chatId: id,
    ...(ctx.requesterProfile?.id ? { profileId: ctx.requesterProfile.id } : {}) };
}

export type Delivery = {
  inspectCron(): Promise<string>;
  // No new evidence is not a revocation. A denial, lookup error or contrary
  // observation is never converted to absence.
  observe(recipient: Recipient): Partial<Recipient> | "unlinked" | "revoked" | undefined;
  load(recipient: Recipient): Promise<{
    sendText(text: string, signal: AbortSignal): Promise<{
      outcome?: string; channel: string; messageId: string; target?: { kind: string; id: string };
    }>;
  }>;
};

export function checkRecipient(delivery: Delivery, recipient: Recipient | undefined) {
  if (!recipient || recipient.channel !== "telegram" || !/^[1-9]\d{0,15}$/.test(recipient.senderId) ||
      recipient.senderId !== recipient.chatId || !recipient.accountId) throw Error("assignment_destination_missing");
  const evidence = delivery.observe(recipient);
  if (typeof evidence === "string" || (evidence && Object.entries(evidence).some(([key, value]) =>
    value !== undefined && value !== recipient[key as keyof Recipient]))) throw Error("assignment_destination_changed");
  return recipient;
}

function render(raw: string, limit: number) {
  const a = JSON.parse(raw);
  if (a.version !== 1 || !["action_required", "informational", "unclear"].includes(a.classification) ||
      typeof a.nextStep !== "string") throw Error("invalid_assignment_result");
  const text = [
    a.classification === "action_required" ? "Action outstanding at analysis" :
      a.classification === "unclear" ? "Unclear — review original" : "Informational",
    a.uncertainty, a.nextStep, a.deadline ? "Deadline: " + a.deadline : "No verified deadline",
    a.evidence && "Evidence: " + a.evidence, a.suggestedReply && "Suggested reply: " + a.suggestedReply,
  ].filter(Boolean).join("\n").replace(/[\u0000-\u0009\u000b-\u001f\u202a-\u202e\u2066-\u2069]/g, " ")
    .replace(/([.:/@*_`~\[\]<>])/g, "$1\u200b");
  return text.length > limit ? text.slice(0, limit - 24) + "… (see original)" : text;
}

export function confirmedReceipt(recipient: Recipient, receipt: Awaited<ReturnType<Awaited<ReturnType<Delivery["load"]>>["sendText"]>>) {
  return receipt.channel === recipient.channel && receipt.target?.kind === "chat" &&
    receipt.target.id === recipient.chatId && !!receipt.messageId?.trim() && receipt.outcome === undefined;
}

export async function publishPending(
  ledger: ReturnType<typeof createMailAssignmentLedger>, id: string, digest: boolean,
  delivery: Delivery, recipient: Recipient, signal: AbortSignal, guard: () => void,
) {
  const rows = ledger.pending(id, digest);
  if (!rows.length) return;
  const adapter = await delivery.load(recipient);
  if (await delivery.inspectCron() !== "matching") throw Error("assignment_cron_interrupted");
  signal.throwIfAborted();
  guard();
  checkRecipient(delivery, recipient);
  const items = rows.map(row => {
    const { source } = JSON.parse(row.analysis);
    if (source && (source.immutableId !== row.message_id || !/^[a-zA-Z0-9:_-]{1,72}$/.test(source.connectionKey)))
      throw Error("assignment_reference_changed");
    const reference = "Outlook " + (source?.connectionKey ?? id) + " · immutable ID " + row.message_id + "\n";
    return { ...row, text: reference + render(row.analysis, Math.floor(3800 / rows.length) - reference.length) };
  });
  const reserved = items.map(row => ({ ...row, attempt: ledger.reserveDeliveryAttempt(id, row.message_id) }))
    .filter(row => row.attempt);
  if (!reserved.length) return;
  const text = "Outlook assignment " + id + (digest ? " — digest" : "") + "\n" + reserved.map(r => r.text).join("\n\n");
  guard();
  const receipt = await adapter.sendText(text, signal);
  if (!confirmedReceipt(recipient, receipt)) return;
  for (const row of reserved) ledger.confirmDeliveryAttempt(id, row.message_id, row.attempt!);
}
