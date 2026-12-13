import { createHash } from "node:crypto";
import { graphRequest, safeId } from "./graph.js";
import { tokenForAuthorizedOperation } from "./credential.js";
import { accountStateDir, selectAccount, type AccountConfig } from "./accounts.js";
import { authorizeOperation, mailDeltaResource, validatePolicy } from "./policy.js";

type Binding = { accountId?: string; agentId: string; folderId: string };

/** Use a server-resolved account ID (undefined only for an explicitly bound
 * legacy connection). The tick itself cannot supply account or folder IDs. */
export function authorizeOutlookAssignmentGraph<T extends AccountConfig & { enabled?: boolean }>(
  config: T, binding: Binding,
) {
  const selected = selectAccount(config, binding.accountId);
  if (selected.enabled !== true) throw Error("connector_disabled");
  const policy = validatePolicy(selected.policy);
  authorizeOperation(policy, binding.agentId, "mail", "read", "me");
  authorizeOperation(policy, binding.agentId, "mail", "delta_messages", mailDeltaResource(binding.folderId));
  return { config: selected, policy };
}

export function bindOutlookAssignmentGraph<T extends AccountConfig & { enabled?: boolean }>(
  getConfig: () => T,
  binding: Binding,
  acquire: (authorized: ReturnType<typeof authorizeOutlookAssignmentGraph<T>>, signal: AbortSignal) => Promise<string>,
) {
  const snapshot = { ...binding };
  const authorized = () => authorizeOutlookAssignmentGraph(getConfig(), snapshot);
  authorized();
  return {
    assertCurrent() { authorized(); },
    async tokenForExactBinding(signal: AbortSignal) {
      signal.throwIfAborted();
      const token = await acquire(authorized(), signal);
      signal.throwIfAborted();
      authorized();
      return token;
    },
  };
}

/** Decode only the canonical connection keys offered by the review UI. */
export function outlookAssignmentAccountId(connectionKey: string): string | undefined {
  if (connectionKey === "default") return undefined;
  if (!/^named:[a-z][a-z0-9-]{0,62}$/.test(connectionKey)) throw Error("access_denied");
  return connectionKey.slice("named:".length);
}

type RuntimeConfig = AccountConfig & { enabled?: boolean; credentialVaultKey?: unknown; requestTimeoutMs?: number };

/** Adapter for the activated assignment resolver, not an MCP-callable tool.
 * Use the bound account's vault and only the Mail.Read scope. */
export function createOutlookAssignmentGraphPolicyLoader(
  getConfig: () => RuntimeConfig,
  stateDir: () => string,
  acquire = tokenForAuthorizedOperation,
) {
  return async (admission: { connectionKey: string; folderId: string; analysisAgentId: string; mailboxKey?: string }) => {
    const accountId = outlookAssignmentAccountId(admission.connectionKey);
    const bound = bindOutlookAssignmentGraph(getConfig, {
      accountId, folderId: admission.folderId, agentId: admission.analysisAgentId,
    }, ({ config, policy }, signal) => acquire({
      config, policy, signal, allowedScopes: ["Mail.Read"],
      stateDir: accountStateDir(stateDir(), accountId),
      requestTimeoutMs: config.requestTimeoutMs,
    }));
    const expected = admission.mailboxKey;
    if (!expected) return bound;
    return {
      assertCurrent: bound.assertCurrent,
      async tokenForExactBinding(signal: AbortSignal, assertScope?: () => void) {
        const guard = () => { signal.throwIfAborted(); assertScope?.(); bound.assertCurrent(); };
        guard();
        const token = await bound.tokenForExactBinding(signal);
        guard();
        const root = await graphRequest(token, rootPath, {
          signal, maxBytes: 16_384, assertRequestCurrent: guard,
        });
        guard();
        if (mailboxKey(root?.id) !== expected) throw Error("access_denied");
        return token;
      },
    };
  };
}

// Mail.Read can identify the mailbox but does not confer User.Read.
const rootPath = "/me/mailFolders/msgfolderroot?$select=id";
function mailboxKey(id: unknown) {
  if (typeof id !== "string" || !id.trim() || id.length > 1024) throw Error("assignment_folder_unverified");
  return createHash("sha256").update(id).digest("hex");
}

/** Confirm folder identity and a provider-supplied label using the same scoped
 * account as the assignment. A path or friendly name does not authorize work. */
export async function resolveOutlookAssignmentSource(
  load: ReturnType<typeof createOutlookAssignmentGraphPolicyLoader>,
  binding: { connectionKey: string; folderId: string; analysisAgentId: string },
  assertCurrent: () => void,
  signal: AbortSignal,
  request = graphRequest,
) {
  const snapshot = Object.freeze({ ...binding });
  const guard = () => { signal.throwIfAborted(); assertCurrent(); };
  guard();
  const authorized = await load(snapshot);
  guard();
  const token = await authorized.tokenForExactBinding(signal, guard);
  guard();
  authorized.assertCurrent();
  const get = async (path: string) => {
    const data = await request(token, path, {
      signal, maxBytes: 16_384, assertRequestCurrent() { guard(); authorized.assertCurrent(); },
    });
    guard();
    authorized.assertCurrent();
    return data;
  };
  const root = await get(rootPath);
  const key = mailboxKey(root?.id);
  const seen = new Set<string>();
  const names: string[] = [];
  let id = snapshot.folderId;
  while (id !== root.id) {
    if (!id || id === "." || id === ".." || seen.has(id) || seen.size >= 32) throw Error("assignment_folder_unverified");
    seen.add(id);
    const folder = await get(`/me/mailFolders/${safeId(id)}?$select=id,displayName,parentFolderId`);
    if (folder?.id !== id || typeof folder.displayName !== "string" || !folder.displayName.trim() ||
        folder.displayName.length > 200 || /[\u0000-\u001f\u007f\u202a-\u202e\u2066-\u2069]/.test(folder.displayName) ||
        typeof folder.parentFolderId !== "string") throw Error("assignment_folder_unverified");
    names.unshift(folder.displayName.replaceAll("%", "%25").replaceAll("/", "%2F"));
    id = folder.parentFolderId;
  }
  if (!names.length) throw Error("assignment_folder_unverified");
  return { connectionKey: snapshot.connectionKey, folderId: snapshot.folderId, folderLabel: names.join("/"),
    mailboxKey: key, connectionLabel: snapshot.connectionKey + " · Microsoft mailbox " + key.slice(0, 16) };
}
