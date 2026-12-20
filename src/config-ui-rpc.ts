import { previewOneDriveShortcutTree, resolveOneDriveShortcutPath } from "./onedrive-shortcuts.js";
import { accountStateDir, selectAccount } from "./accounts.js";
import { ensureDirectoryWithinRoot } from "@openclaw/fs-safe/advanced";
import { ActivationJournal } from "./config-activation.js";
import { createHash } from "node:crypto";
import { canonicalPolicy } from "./config-policy-identity.js";
import { credentialVaultStatus, requiredPolicyScopes } from "./credential-cli.js";
import { validatePolicy } from "./policy.js";
import { tokenForAuthorizedOperation } from "./credential.js";
import { canonicalGraphContinuation, graphRequest, safeId } from "./graph.js";

type ActivationClient = { authenticatedUserId?: string; connect?: { device?: { id?: string } } };
type HandlerContext = { client?: ActivationClient | null; context?: { configRevisionProjector?: { projectRawHash(rawHash: string): string } }; accountId?: string; params: unknown; respond(ok: boolean, payload?: unknown, error?: unknown): void };
type GatewayApi = { version?: string; registerGatewayMethod(method: string, handler: (context: HandlerContext) => void | Promise<void>, options: { scope: "operator.admin" }): void };

/** Only host-authenticated handshake fields, never RPC parameters or a client class name.
 * Gateway verifies the device public-key digest and nonce-bound signature before dispatch.
 */
export function activationOwner(client?: ActivationClient | null): string {
  if (typeof client?.authenticatedUserId === "string" && client.authenticatedUserId.trim()) return `user:${client.authenticatedUserId}`;
  const deviceId = client?.connect?.device?.id;
  return typeof deviceId === "string" && /^[a-f0-9]{64}$/.test(deviceId) ? `device:${deviceId}` : "";
}

/** Admin-only validation and bounded activation intent. Never returns credential material. */
export function registerConfigurationUiMethods(api: GatewayApi, config?: { policy?: unknown; accounts?: import("./accounts.js").AccountConfig["accounts"]; credentialVaultKey?: unknown; requestTimeoutMs?: number }, stateDir?: () => string): void {
  const named = new Map<string, Map<string, Parameters<GatewayApi["registerGatewayMethod"]>[1]>>();
  for (const accountId of Object.keys(config?.accounts ?? {})) {
    const selected = selectAccount({ ...config!, policy: undefined }, accountId);
    const methods = new Map<string, Parameters<GatewayApi["registerGatewayMethod"]>[1]>();
    registerConfigurationHandlers({ version: api.version, registerGatewayMethod(method, handler) { methods.set(method, handler); } }, selected, stateDir);
    named.set(accountId, methods);
  }
  registerConfigurationHandlers({
    version: api.version,
    registerGatewayMethod(method, handler, options) {
      api.registerGatewayMethod(method, context => {
        const params = context.params;
        if (!params || typeof params !== "object" || Array.isArray(params) || !Object.hasOwn(params, "accountId")) return handler(context);
        const { accountId, ...rest } = params as Record<string, unknown>;
        const selected = typeof accountId === "string" ? named.get(accountId)?.get(method) : undefined;
        if (!selected) return context.respond(false, undefined, { code: "INVALID_REQUEST", message: "Microsoft Graph connection is not active" });
        return selected({ ...context, accountId: accountId as string, params: rest });
      }, options);
    },
  }, config, stateDir);
}

function registerConfigurationHandlers(api: GatewayApi, config?: { policy?: unknown; credentialVaultKey?: unknown; requestTimeoutMs?: number }, stateDir?: () => string): void {
  // Capture this generation, not a later mutated config object. No policy or
  // credential values leave this method, and no provider access is performed.
  const activeVersion = api.version ?? null;
  const digest = (value: unknown) => createHash("sha256").update(canonicalPolicy(validatePolicy(value))).digest("hex");
  let activePolicyHash: string | undefined;
  try { if (config?.policy) activePolicyHash = digest(config.policy); } catch { /* Invalid/missing active policy stays unconfirmed. */ }
  api.registerGatewayMethod("microsoft-graph.configuration.activation", async ({ params, respond, client, context, accountId }) => {
    try {
      if (!stateDir || !params || typeof params !== "object" || Array.isArray(params) || JSON.stringify(params).length > 512_000) throw Error("invalid_activation_parameters");
      const p = params as Record<string, unknown>;
      const owner = activationOwner(client);
      // 2026.10.8 projects public CAS revisions; older hosts use raw hashes.
      const projector = context?.configRevisionProjector;
      const journal = new ActivationJournal(stateDir(), undefined, owner, projector ? hash => projector.projectRawHash(hash) : undefined, accountId);
      let result: unknown;
      if (p.action === "status" && Object.keys(p).length === 1) result = await journal.status();
      else if (p.action === "reconcile" && Object.keys(p).length === 2 && typeof p.baseHash === "string") result = await journal.reconcile(p.baseHash, activePolicyHash);
      else if (p.action === "prepare" && Object.keys(p).length === 4 && typeof p.baseHash === "string" && "baseline" in p && "target" in p) result = await journal.prepare(p.baseHash, p.baseline, p.target);
      else if (p.action === "claim" && Object.keys(p).length === 2 && typeof p.id === "string") result = await journal.claim(p.id, activePolicyHash);
      else if (p.action === "cancel" && Object.keys(p).length === 2 && typeof p.id === "string") result = await journal.cancel(p.id);
      else if (p.action === "complete" && Object.keys(p).length === 2 && typeof p.id === "string") result = await journal.complete(p.id, activePolicyHash);
      else throw Error("invalid_activation_parameters");
      respond(true, result);
    } catch { respond(false, undefined, { code: "INVALID_REQUEST", message: "Activation intent unavailable or changed; reload and review the saved access before continuing" }); }
  }, { scope: "operator.admin" });
  api.registerGatewayMethod("microsoft-graph.configuration.applicationStatus", ({ params, respond }) => {
    if (!params || typeof params !== "object" || Array.isArray(params) || Object.keys(params).length) {
      respond(false, undefined, { code: "INVALID_REQUEST", message: "Invalid application status parameters" }); return;
    }
    respond(true, { activePolicyHash: activePolicyHash ?? null, toolReconciliation: "control-ui-cas-v1", activeVersion });
  }, { scope: "operator.admin" });
  api.registerGatewayMethod("microsoft-graph.configuration.validate", ({ params, respond }) => {
    try {
      if (!params || typeof params !== "object" || Array.isArray(params)
        || Object.keys(params).length !== 1 || !("policy" in params)) throw new Error("invalid_rpc_parameters");
      const serialized = JSON.stringify((params as { policy: unknown }).policy);
      if (serialized.length > 256_000) throw new Error("invalid_rpc_parameters");
      const policy = validatePolicy((params as { policy: unknown }).policy);
      respond(true, { valid: true, requiredScopes: requiredPolicyScopes(policy), policyHash: digest(policy) });
    } catch {
      respond(false, undefined, { code: "INVALID_REQUEST", message: "Invalid Microsoft Graph policy" });
    }
  }, { scope: "operator.admin" });
  api.registerGatewayMethod("microsoft-graph.configuration.resolveFolder", async ({ params, respond, accountId }) => {
    try {
      if (!config?.policy || !stateDir || !params || typeof params !== "object" || Array.isArray(params) || Object.keys(params).some(key => !["path", "shortcut", "shortcutTree"].includes(key))) throw new Error("invalid_rpc_parameters");
      const { path: raw, shortcut, shortcutTree } = params as { path?: unknown; shortcut?: unknown; shortcutTree?: unknown };
      if (shortcutTree !== undefined && (shortcutTree !== true || shortcut !== undefined)) throw new Error("invalid_rpc_parameters");
      if (typeof raw !== "string" || raw.length > 1024 || !raw.startsWith("/") || raw.includes("\\") || /[\u0000-\u001f\u007f]/.test(raw)) throw new Error("invalid_path");
      const segments = raw.split("/").filter(Boolean);
      if (segments.some(segment => segment === "." || segment === ".." || segment.length > 255)) throw new Error("invalid_path");
      const path = "/" + segments.join("/");
      const policy = validatePolicy(config.policy);
      const controller = new AbortController();
      const timer = setTimeout(() => controller.abort(), 15000);
      try {
        const rootDir = stateDir();
        const connectionDir = accountStateDir(rootDir, accountId);
        if (accountId && !(await ensureDirectoryWithinRoot({ rootDir, requestedPath: connectionDir, scopeLabel: "Microsoft Graph connection storage", mode: 0o700 })).ok) throw Error("connection_storage_unavailable");
        const status = await credentialVaultStatus({ ...config, policy }, connectionDir);
        if (status.credential.result !== "valid") throw new Error("credential_reauthorization_required");
        if (!("oneDriveRead" in status.credential) || !status.credential.oneDriveRead) throw new Error("credential_scope_missing");
        const token = await tokenForAuthorizedOperation({ config, policy, allowedScopes: ["Files.Read"], stateDir: connectionDir, signal: controller.signal, requestTimeoutMs: config.requestTimeoutMs ?? 5000 });
        const selector = segments.length ? `/me/drive/root:/${segments.map(encodeURIComponent).join("/")}:` : "/me/drive/root";
        const item = await graphRequest(token, `${selector}?$select=id,name,folder,parentReference,remoteItem`, { signal: controller.signal, maxBytes: 16_384 });
        if (typeof item?.id !== "string" || !item.id || !item.folder || typeof item?.parentReference?.driveId !== "string" || !item.parentReference.driveId) throw new Error("not_folder");
        if (shortcutTree === true) {
          if (item.remoteItem != null) throw Error("not_folder");
          const root = { label: "preview", path, drive_id: item.parentReference.driveId as string, item_id: item.id as string,
            include_descendants: true as const, permissions: { read: false, write: false, delete: false }, agents: {} };
          const bindings = await previewOneDriveShortcutTree(root, token, controller.signal);
          validatePolicy({ ...policy, services: { ...policy.services, onedrive: { allowed_roots: [{ ...root, shortcut_bindings: bindings }] } } });
          controller.signal.throwIfAborted();
          respond(true, { root_drive_id: root.drive_id, root_item_id: root.item_id, bindings });
          return;
        }
        if (shortcut !== undefined) {
          if (item.remoteItem != null || !shortcut || typeof shortcut !== "object" || Array.isArray(shortcut)) throw Error("not_folder");
          const { relativePath, bindings } = shortcut as { relativePath?: unknown; bindings?: unknown };
          if (typeof relativePath !== "string" || !relativePath || relativePath.length > 1024) throw Error("invalid_relative_path");
          const root = validatePolicy({ ...policy, services: { ...policy.services, onedrive: { allowed_roots: [{
            label: "preview", path, drive_id: item.parentReference.driveId, item_id: item.id, include_descendants: true,
            permissions: { read: false, write: false, delete: false }, agents: {}, shortcut_bindings: bindings,
          }] } } }).services.onedrive.allowed_roots[0]!;
          if (root.shortcut_bindings === undefined) throw Error("invalid_policy");
          let observed;
          let targetName;
          await resolveOneDriveShortcutPath(root, relativePath, token, controller.signal, fetch, undefined, undefined, (pin, metadata) => {
            observed = pin;
            targetName = typeof metadata.name === "string" ? metadata.name.slice(0, 255) : undefined;
          });
          if (!observed) throw Error("not_folder");
          respond(true, { root_drive_id: root.drive_id, root_item_id: root.item_id, binding: observed, targetName });
          return;
        }
        respond(true, { path, drive_id: item.parentReference.driveId, item_id: item.id,
          ...(item.remoteItem != null ? { linked: true } : {}) });
      } finally { clearTimeout(timer); }
    } catch (error) {
      const reason = error instanceof Error ? error.message : "";
      const message = ["credential_scope_missing", "credential_reauthorization_required"].includes(reason) ? reason : "OneDrive folder could not be verified";
      respond(false, undefined, { code: "INVALID_REQUEST", message });
    }
  }, { scope: "operator.admin" });
  api.registerGatewayMethod("microsoft-graph.configuration.calendars", async ({ params, respond, accountId }) => {
    try {
      if (!config?.policy || !stateDir || !params || typeof params !== "object" || Array.isArray(params) || Object.keys(params).length) throw new Error("invalid_rpc_parameters");
      const policy = validatePolicy(config.policy);
      const controller = new AbortController();
      const timer = setTimeout(() => controller.abort(), 15000);
      try {
        const rootDir = stateDir();
        const connectionDir = accountStateDir(rootDir, accountId);
        if (accountId && !(await ensureDirectoryWithinRoot({ rootDir, requestedPath: connectionDir, scopeLabel: "Microsoft Graph connection storage", mode: 0o700 })).ok) throw Error("connection_storage_unavailable");
        const token = await tokenForAuthorizedOperation({ config, policy, allowedScopes: ["Calendars.Read"], stateDir: connectionDir, signal: controller.signal, requestTimeoutMs: config.requestTimeoutMs ?? 5000 });
        const primary = await graphRequest(token, "/me/calendar?$select=id,name", { signal: controller.signal, maxBytes: 16_384 });
        if (typeof primary?.id !== "string" || !primary.id || typeof primary?.name !== "string") throw new Error("invalid_provider_response");
        const calendars: Array<{ id: string; name: string }> = [];
        const seen = new Set<string>();
        let path: string | undefined = "/me/calendars?$select=id,name&$top=100";
        for (let page = 0; path && page < 10; page++) {
          const data = await graphRequest(token, path, { signal: controller.signal, maxBytes: 128_000 });
          if (!Array.isArray(data?.value)) throw new Error("invalid_provider_response");
          for (const item of data.value) {
            if (typeof item?.id !== "string" || typeof item?.name !== "string" || item.name.length > 512) throw new Error("invalid_provider_response");
            try { safeId(item.id); } catch { throw new Error("invalid_provider_response"); }
            if (!seen.has(item.id)) { seen.add(item.id); calendars.push({ id: item.id, name: item.name }); }
            if (calendars.length > 500) throw new Error("calendar_list_too_large");
          }
          const next = data["@odata.nextLink"];
          path = next === undefined ? undefined : canonicalGraphContinuation(next, "/v1.0/me/calendars", "invalid_provider_response").slice("/v1.0".length);
          if (page === 9 && path) throw new Error("calendar_list_too_large");
        }
        respond(true, { defaultCalendarId: primary.id, calendars });
      } finally { clearTimeout(timer); }
    } catch { respond(false, undefined, { code: "INVALID_REQUEST", message: "Calendar list could not be loaded" }); }
  }, { scope: "operator.admin" });
}
