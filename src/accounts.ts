import { join } from "node:path";
import { Type } from "typebox";
import { GraphPolicySchema, validatePolicy, type GraphPolicy } from "./policy.js";

const ACCOUNT_ID_PATTERN = "^[a-z][a-z0-9-]{0,62}$";
const accountIdRegex = new RegExp(ACCOUNT_ID_PATTERN);
export const AccountSelector = Type.Optional(Type.String({
  pattern: ACCOUNT_ID_PATTERN,
  description: "Connection ID from microsoft_graph_capabilities. Omit for the legacy connection unless a private session binding selects a named account. Repeat the same ID for follow-up calls.",
}));
export const AccountsSchema = Type.Record(Type.String({ pattern: ACCOUNT_ID_PATTERN }), GraphPolicySchema, { additionalProperties: false });
export const SessionAccountsSchema = Type.Array(Type.Object({
  agentId: Type.String({ minLength: 1, maxLength: 128 }),
  sessionKey: Type.String({ minLength: 1, maxLength: 1024 }),
  accountId: Type.String({ pattern: ACCOUNT_ID_PATTERN }),
}, { additionalProperties: false }), {
  maxItems: 512,
  description: "Optional exclusive routing for private sessions. When set, only listed agent/session pairs may use Graph tools. An empty list denies all.",
});

type SessionAccount = { agentId: string; sessionKey: string; accountId: string };
export type AccountConfig = { sessionAccounts?: SessionAccount[]; policy?: GraphPolicy; accounts?: Record<string, GraphPolicy>; retiredAccountIds?: Record<string, true> };

export function selectAccount<T extends AccountConfig>(config: T, accountId: unknown): T {
  if (accountId === undefined) return config;
  if (typeof accountId !== "string" || !accountIdRegex.test(accountId) || config.retiredAccountIds?.[accountId] === true || !config.accounts || !Object.hasOwn(config.accounts, accountId)) {
    throw new Error("access_denied");
  }
  return { ...config, policy: validatePolicy(config.accounts[accountId]) };
}

export function accountStateDir(stateDir: string, accountId: string | undefined): string {
  return accountId === undefined ? stateDir : join(stateDir, "plugin-data", "microsoft-graph", "accounts", accountId);
}

// Resolve before both approval preflight (which can read Graph) and execution.
// Never use a sender, user-provided session parameter or a fallback account.
export function routedAccountId(config: AccountConfig, context: { agentId?: string; sessionKey?: string }, requested: unknown): unknown {
  const routes = config.sessionAccounts;
  if (routes === undefined) return requested;
  if (!Array.isArray(routes) || !context.agentId || !context.sessionKey) throw new Error("access_denied");
  const matches = routes.filter(route => route?.agentId === context.agentId && route.sessionKey === context.sessionKey);
  const target = matches[0]?.accountId;
  if (matches.length !== 1 || typeof target !== "string" || (requested !== undefined && requested !== target)) {
    throw new Error("access_denied");
  }
  return target;
}
