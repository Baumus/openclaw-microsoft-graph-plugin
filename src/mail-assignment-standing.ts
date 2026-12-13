import { createHash } from "node:crypto";
import type { PreviewDraft } from "./mail-assignment-draft.js";
import type { Recipient } from "./mail-assignment-delivery.js";
import type { runMailAssignmentCycle } from "./mail-assignment-wake.js";

export type AssignmentServiceGrant = {
  telegramAccountId: string; telegramSenderId: string; agentId: string;
  connectionKey: string; folderId: string; model: string;
};

type Binding = Parameters<typeof runMailAssignmentCycle>[1];
type Scope = Pick<Binding, "recipient" | "analysisAgentId" | "connectionKey" | "folderId">;
type Telegram = {
  enabled?: boolean; dmPolicy?: string; allowFrom?: readonly (string | number)[];
  direct?: unknown;
};
type Model = string | { primary?: string; fallbacks?: readonly string[] };
type ServiceConfig = {
  gateway?: { roles?: unknown; auth?: { identityScopes?: unknown }; openclawId?: { enabled?: boolean } };
  commands?: { ownerAllowFrom?: readonly (string | number)[]; allowFrom?: unknown };
  channels?: { telegram?: Telegram & { accounts?: Record<string, Telegram | undefined> } };
  agents?: { list?: readonly { id: string; model?: Model; tools?: unknown; sandbox?: unknown }[];
    defaults?: { model?: Model; models?: unknown; sandbox?: unknown } };
  plugins?: { enabled?: boolean; deny?: readonly string[]; allow?: readonly string[]; entries?: Record<string, {
    enabled?: boolean; config?: Record<string, unknown>; subagent?: { allowedModels?: readonly string[] };
  } | undefined> };
  tools?: unknown;
};

const hash = (value: unknown) => createHash("sha256").update(JSON.stringify(value)).digest("hex");
function deny(): never { throw Error("assignment_service_denied"); }
function allowed(list: Telegram["allowFrom"], id: string) {
  return Array.isArray(list) && list.some(entry => [id, "telegram:" + id].includes(String(entry)));
}

/** A separate operator grant for service work, never a recovered tool/session
 * caller. Only explicitly configured Telegram owners are supportable. The SDK
 * exposes neither profile-link nor personal role/grant revalidation to services.
 * Never infer those permissions from a stored ID, pairing or an advisory probe. */
export function assignmentServicePolicy(
  cfg: ServiceConfig, scope: Scope, routeAgent: (recipient: Recipient) => string,
  defaultModel: (agentId: string) => string,
) {
  const r = scope.recipient;
  const agentId = scope.analysisAgentId;
  if (!r || r.profileId !== undefined || r.channel !== "telegram" || r.chatId !== r.senderId ||
      !/^[1-9]\d{0,15}$/.test(r.senderId) || !/^[a-z0-9][a-z0-9_-]{0,63}$/.test(r.accountId) ||
      cfg.gateway?.roles || cfg.gateway?.auth?.identityScopes || cfg.gateway?.openclawId?.enabled ||
      cfg.commands?.allowFrom || !cfg.commands?.ownerAllowFrom?.includes("account:telegram:" + r.accountId + ":" + r.senderId))
    deny();
  const channel = cfg.channels?.telegram;
  const account = channel?.accounts?.[r.accountId];
  if (!channel || channel.enabled === false || !account || account.enabled === false ||
      channel.direct || account.direct || channel.dmPolicy === "disabled" ||
      (account.dmPolicy ?? channel.dmPolicy) !== "allowlist" ||
      !allowed(account.allowFrom ?? channel.allowFrom, r.senderId) ||
      (channel.allowFrom && !allowed(channel.allowFrom, r.senderId)) || routeAgent(r) !== agentId) deny();

  const plugin = cfg.plugins?.entries?.["microsoft-graph"];
  const agents = cfg.agents?.list?.filter(agent => agent.id === agentId);
  if (cfg.plugins?.enabled === false || cfg.plugins?.deny?.includes("microsoft-graph") ||
      (cfg.plugins?.allow?.length && !cfg.plugins.allow.includes("microsoft-graph")) ||
      plugin?.enabled !== true || plugin.config?.enabled !== true || !agents || agents.length !== 1) deny();
  const agent = agents[0];
  const model = defaultModel(agentId);
  if (!model || !/^[a-z0-9._-]+\/[a-zA-Z0-9._/-]+$/.test(model) ||
      [agent.model, cfg.agents?.defaults?.model].some(m => typeof m === "object" && m.fallbacks?.length) ||
      (plugin.subagent?.allowedModels && !plugin.subagent.allowedModels.includes(model))) deny();
  const catalog = cfg.agents?.defaults?.models;
  if (catalog && Object.keys(catalog).length && !Object.hasOwn(catalog, model)) deny();
  const grants = plugin.config.outlookAssignmentServiceGrants as AssignmentServiceGrant[] | undefined;
  if (!Array.isArray(grants) || !grants.some(g =>
    g.telegramAccountId === r.accountId && g.telegramSenderId === r.senderId && g.agentId === agentId &&
    g.connectionKey === scope.connectionKey && g.folderId === scope.folderId && g.model === model)) deny();
  // Policy changes are a veto only. This fingerprint never supplies authority.
  return { model, policy: hash([cfg.tools, agent.tools, agent.sandbox, cfg.agents?.defaults?.sandbox,
    cfg.agents?.defaults?.models, agent.model, cfg.agents?.defaults?.model, plugin.subagent]) };
}

export type StandingPolicy = (scope: Scope) => ReturnType<typeof assignmentServicePolicy>;
export type StandingConsent = { version: 1; duration: "until-revoked"; model: string; policy: string; digest: string };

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
