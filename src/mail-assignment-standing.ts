import { createHash } from "node:crypto";
import { safeId } from "./graph.js";
import { outlookAssignmentAccountId } from "./mail-assignment-graph-policy.js";
import type { PreviewDraft } from "./mail-assignment-draft.js";
import type { Recipient } from "./mail-assignment-delivery.js";
import type { runMailAssignmentCycle } from "./mail-assignment-wake.js";

export type AssignmentServiceGrant = {
  telegramAccountId: string; telegramSenderId: string; profileId?: string; agentId: string;
  connectionKey: string; folderId: string; model: string;
};

type Binding = Parameters<typeof runMailAssignmentCycle>[1];
type Scope = Pick<Binding, "recipient" | "analysisAgentId" | "connectionKey" | "folderId">;
type Telegram = {
  enabled?: boolean; dmPolicy?: string; allowFrom?: readonly (string | number)[];
  direct?: Record<string, { enabled?: boolean; dmPolicy?: string; requireTopic?: boolean;
    allowFrom?: readonly (string | number)[]; tools?: unknown; toolsBySender?: unknown } | undefined>;
};
type Model = string | { primary?: string; fallbacks?: readonly string[] };
type ServiceConfig = {
  gateway?: { roles?: unknown; auth?: { identityScopes?: unknown }; openclawId?: { enabled?: boolean } };
  commands?: { ownerAllowFrom?: readonly (string | number)[]; allowFrom?: Record<string, readonly (string | number)[] | undefined> };
  channels?: { telegram?: Telegram & { accounts?: Record<string, Telegram | undefined> } };
  agents?: { entries?: Record<string, { model?: Model; tools?: unknown; sandbox?: unknown } | undefined>;
    defaults?: { model?: Model; models?: unknown; sandbox?: unknown } };
  plugins?: { enabled?: boolean; deny?: readonly string[]; allow?: readonly string[]; entries?: Record<string, {
    enabled?: boolean; config?: Record<string, unknown>; subagent?: { allowModelOverride?: boolean; allowedModels?: readonly string[] };
  } | undefined> };
  tools?: unknown;
};

const hash = (value: unknown) => createHash("sha256").update(JSON.stringify(value)).digest("hex");
function deny(): never { throw Error("assignment_service_denied"); }
function allowed(list: Telegram["allowFrom"], id: string) {
  return Array.isArray(list) && list.some(entry => [id, "telegram:" + id].includes(String(entry)));
}

type ServicePolicy = { model: string; policy: string; ownerSetup?: true };

/** Operator-authorized service work, never a recovered tool/session
 * caller. Only explicitly configured Telegram owners are supportable. The SDK
 * exposes neither profile-link nor personal role/grant revalidation to services.
 * Never infer those permissions from a stored ID, pairing or an advisory probe. */
export function assignmentServicePolicy(
  cfg: ServiceConfig, scope: Scope, routeAgent: (recipient: Recipient) => string,
  defaultModel: (agentId: string) => string, accountSelectors = false,
): ServicePolicy {
  const r = scope.recipient;
  const agentId = scope.analysisAgentId;
  if (!r || r.channel !== "telegram" || r.chatId !== r.senderId ||
      (r.profileId !== undefined && (typeof r.profileId !== "string" || !r.profileId.trim() ||
        r.profileId.length > 128 || r.profileId === "gateway-owner")) ||
      !/^[1-9]\d{0,15}$/.test(r.senderId) || !/^[a-z0-9][a-z0-9_-]{0,63}$/.test(r.accountId) ||
      !(allowed(cfg.commands?.ownerAllowFrom, r.senderId) || (accountSelectors &&
        cfg.commands?.ownerAllowFrom?.includes("account:telegram:" + r.accountId + ":" + r.senderId)))) deny();
  const commands = cfg.commands?.allowFrom?.telegram ?? cfg.commands?.allowFrom?.["*"];
  if (commands && !commands.includes("*") && !allowed(commands, r.senderId)) deny();
  const channel = cfg.channels?.telegram;
  const account = channel?.accounts?.[r.accountId];
  if (!channel || channel.enabled === false || account?.enabled === false ||
      (!account && (r.accountId !== "default" || Object.keys(channel.accounts ?? {}).length)) ||
      channel.dmPolicy === "disabled" || !["pairing", "allowlist"].includes(account?.dmPolicy ?? channel.dmPolicy ?? "pairing") ||
      !allowed(account?.allowFrom ?? channel.allowFrom, r.senderId) ||
      (channel.allowFrom?.length && !allowed(channel.allowFrom, r.senderId)) || routeAgent(r) !== agentId) deny();
  // Pairing alone is never sufficient. Check applicable per-DM restrictions too.
  for (const direct of [channel.direct, account?.direct]) {
    const dm = direct?.[r.chatId] ?? direct?.["*"];
    if (dm && (dm.enabled === false || dm.dmPolicy === "disabled" || dm.requireTopic ||
        (dm.allowFrom && !allowed(dm.allowFrom, r.senderId)) || dm.tools || dm.toolsBySender)) deny();
  }

  const plugin = cfg.plugins?.entries?.["microsoft-graph"];
  const entries = cfg.agents?.entries;
  const agent = entries && Object.hasOwn(entries, agentId) ? entries[agentId] : undefined;
  if (cfg.plugins?.enabled === false || cfg.plugins?.deny?.includes("microsoft-graph") ||
      (cfg.plugins?.allow?.length && (!cfg.plugins.allow.includes("microsoft-graph") || !cfg.plugins.allow.includes("telegram"))) ||
      cfg.plugins?.deny?.includes("telegram") || cfg.plugins?.entries?.telegram?.enabled === false ||
      plugin?.enabled !== true || plugin.config?.enabled !== true || !agent) deny();
  const model = defaultModel(agentId);
  if (!model || !/^[a-z0-9._-]+\/[a-zA-Z0-9._/-]+$/.test(model) ||
      plugin.subagent?.allowModelOverride !== true || !Array.isArray(plugin.subagent.allowedModels) ||
      !plugin.subagent.allowedModels.includes(model) || plugin.subagent.allowedModels.includes("*")) deny();
  const catalog = cfg.agents?.defaults?.models;
  if (catalog && Object.keys(catalog).length && !Object.hasOwn(catalog, model)) deny();
  // A policy is only a veto, not consent. Keep exact-grant fingerprints stable.
  const restrictions = [cfg.tools, agent.tools, agent.sandbox, cfg.agents?.defaults?.sandbox,
    cfg.agents?.defaults?.models, agent.model, cfg.agents?.defaults?.model, plugin.subagent];
  if (plugin.config.outlookAssignmentOwnerSetup === true) {
    // Even an empty grant list is an explicit operator restriction.
    if (Object.hasOwn(plugin.config, "outlookAssignmentServiceGrants") ||
        !/^[a-z0-9][a-z0-9_-]{0,63}$/.test(agentId) || model.length > 200 ||
        scope.folderId === "." || scope.folderId === "..") deny();
    try {
      outlookAssignmentAccountId(scope.connectionKey);
      safeId(scope.folderId);
    } catch { deny(); }
    return { model, ownerSetup: true, policy: hash(["owner-setup", restrictions,
      r.accountId, r.senderId, r.profileId, agentId, model, scope.connectionKey, scope.folderId]) };
  }
  const grants = plugin.config.outlookAssignmentServiceGrants as AssignmentServiceGrant[] | undefined;
  if (!Array.isArray(grants) || grants.filter(g =>
    g.profileId === r.profileId && g.telegramAccountId === r.accountId && g.telegramSenderId === r.senderId && g.agentId === agentId &&
    g.connectionKey === scope.connectionKey && g.folderId === scope.folderId && g.model === model).length !== 1) deny();
  return { model, policy: hash(restrictions) };
}

export type StandingPolicy = (scope: Scope) => ReturnType<typeof assignmentServicePolicy>;
export type StandingConsent = ServicePolicy & { version: 1; duration: "until-revoked"; digest: string };

export function standingConsent(binding: Binding, draft: PreviewDraft, current: StandingPolicy): StandingConsent {
  const { standing: _, ...identity } = binding;
  if (!binding.mailboxKey || !/^[a-f0-9]{64}$/.test(binding.mailboxKey) ||
      draft.agentId !== binding.analysisAgentId || binding.target.agentId !== draft.agentId ||
      draft.recipient !== binding.target.sessionId || draft.folderId !== binding.folderId ||
      draft.connectionKey !== binding.connectionKey) deny();
  const scope = current(binding);
  return { version: 1, duration: "until-revoked", ...scope, digest: hash([identity, draft, scope]) };
}

export function assertStandingConsent(binding: Binding, draft: PreviewDraft, current: StandingPolicy) {
  if (!binding.standing || JSON.stringify(binding.standing) !== JSON.stringify(standingConsent(binding, draft, current))) deny();
}
