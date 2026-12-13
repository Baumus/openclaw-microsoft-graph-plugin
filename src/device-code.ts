import { randomUUID } from "node:crypto";
import { microsoftErrorCodes } from "./device-error-codes.js";
import { acquireVaultLock, createVaultCredential, decodeVaultKey, inspectVaultCredential, readVaultCredential, readVaultRecoveryBasis, replaceVaultCredentialAfterReauthorization, vaultRecordBinding } from "./credential-vault.js";
import { requiredPolicyScopes } from "./credential-cli.js";
import { selectScope } from "./credential.js";
import { isMicrosoftDeviceVerificationUri } from "./device-verification.js";
import { validClientId, validTenant } from "./app-identifiers.js";
import { validatePolicy, type GraphPolicy } from "./policy.js";

const MAX_LIFETIME_MS = 15 * 60_000;
const MAX_RESPONSE_BYTES = 64 * 1024;
const SAFE_SESSION = /^[0-9a-fA-F-]{36}$/;
const sleep = (ms: number) => new Promise<void>((resolve) => setTimeout(resolve, ms));

type DeviceSession = { id: string; grantedScopes?: string[]; state: "pending" | "created" | "failed"; committing?: boolean; expiresAt: number; error?: string; microsoftErrorCodes?: number[]; interval: number; deviceCode: string; userCode: string; verificationUri: string; clientId: string; tenant: string; scopes: string[]; mode: "create" | "reauthorize" | "recover"; oneDriveSetup: boolean; expectedBinding?: string; recoveryMarkerMac?: string };
type StartResult = { sessionId: string; userCode: string; verificationUri: string; expiresAt: string; scopes: string[] };
type StatusResult = { state: "pending" | "created" | "failed"; error?: string; microsoftErrorCodes?: number[]; scopes?: string[] };

async function oauthPost(url: string, body: URLSearchParams, fetchFn: typeof fetch, timeoutMs = 10_000): Promise<{ status: number; value: Record<string, unknown> }> {
  let response: Response;
  let raw: string;
  try {
    response = await fetchFn(url, { method: "POST", headers: { "Content-Type": "application/x-www-form-urlencoded" }, body, signal: AbortSignal.timeout(timeoutMs), redirect: "error" });
    raw = await response.text();
  } catch {
    throw new Error("device_authorization_transport_failed");
  }
  if (Buffer.byteLength(raw) > MAX_RESPONSE_BYTES) throw new Error("device_authorization_invalid_response");
  let value: unknown;
  try { value = JSON.parse(raw); } catch { throw new Error("device_authorization_invalid_response"); }
  if (!value || typeof value !== "object" || Array.isArray(value)) throw new Error("device_authorization_invalid_response");
  return { status: response.status, value: value as Record<string, unknown> };
}
function checkedScopes(policy: GraphPolicy, allowFolderSetup: boolean, oneDriveSetup = false): string[] {
  const required = requiredPolicyScopes(validatePolicy(policy));
  if ((oneDriveSetup || (allowFolderSetup && required.length === 0)) && !required.includes("Files.ReadWrite")) required.push("Files.Read");
  return [...new Set([...required, "offline_access"])].sort();
}
function endpoint(tenant: string, suffix: string): string { return `https://login.microsoftonline.com/${encodeURIComponent(tenant)}/oauth2/v2.0/${suffix}`; }

export class DeviceCodeSignIn {
  private session?: DeviceSession;
  private starting = false;
  constructor(private readonly config: { policy?: GraphPolicy; credentialVaultKey?: unknown }, private readonly stateDir: () => string, private readonly fetchFn: typeof fetch = fetch, private readonly wait: (ms: number) => Promise<void> = sleep, private readonly allowFolderSetup = false) {}

  async start(clientId: string, tenant: string): Promise<StartResult> {
    return this.startMode(clientId, tenant, "create");
  }

  async reauthorize(clientId?: string, tenant?: string): Promise<StartResult> {
    return this.startMode(clientId, tenant, "reauthorize");
  }

  async authorizeOneDrive(): Promise<StartResult> {
    if (!this.allowFolderSetup) throw new Error("invalid_rpc_parameters");
    return this.startMode(undefined, undefined, "reauthorize", true);
  }

  async recover(): Promise<StartResult> {
    return this.startMode(undefined, undefined, "recover");
  }

  private async startMode(clientId: string | undefined, tenant: string | undefined, mode: "create" | "reauthorize" | "recover", oneDriveSetup = false): Promise<StartResult> {
    if ((mode === "create" || clientId !== undefined || tenant !== undefined)
      && (typeof clientId !== "string" || typeof tenant !== "string" || !validClientId(clientId) || !validTenant(tenant))) throw new Error("invalid_rpc_parameters");
    if (this.starting) throw new Error("device_authorization_in_progress");
    this.starting = true;
    try {
      const key = this.config.credentialVaultKey;
      if (typeof key !== "string") {
        if (mode !== "create") throw new Error("credential_vault_unavailable");
        if (key === undefined) throw new Error("credential_vault_key_missing");
        if (key !== null && typeof key === "object") throw new Error("credential_vault_key_unresolved");
        throw new Error("credential_vault_key_invalid");
      }
      try { decodeVaultKey(key); }
      catch { throw new Error(mode === "create" ? "credential_vault_key_invalid" : "credential_vault_unavailable"); }
      const policy = validatePolicy(this.config.policy);
      const scopes = checkedScopes(policy, mode !== "reauthorize" && this.allowFolderSetup, oneDriveSetup);
      if (scopes.length < 2) throw new Error("invalid_policy");
      let expectedBinding: string | undefined;
      let recoveryMarkerMac: string | undefined;
      if (mode === "create") {
        const inspected = await inspectVaultCredential(this.stateDir(), key);
        if (inspected.result === "quarantined") throw new Error("credential_vault_conflict_quarantined");
        if (inspected.result === "unavailable") throw new Error("credential_vault_unavailable");
        if (inspected.result !== "missing") throw new Error("credential_vault_conflict_exists");
      } else {
        const inspected = await inspectVaultCredential(this.stateDir(), key);
        if (mode !== "recover" && inspected.result === "quarantined") throw new Error("credential_vault_conflict_quarantined");
        if (inspected.result !== (mode === "recover" ? "quarantined" : "valid")) throw new Error("credential_vault_unavailable");
        const recovery = mode === "recover" ? await readVaultRecoveryBasis(this.stateDir(), key) : undefined;
        const current = recovery?.current ?? await readVaultCredential(this.stateDir(), key);
        recoveryMarkerMac = recovery?.markerMac;
        // Reuse the authoritative vault identity, never browser storage.
        if (clientId === undefined && tenant === undefined) {
          clientId = current.credential.clientId; tenant = current.credential.tenant;
        }
        if (typeof clientId !== "string" || typeof tenant !== "string") throw new Error("invalid_rpc_parameters");
        if (current.credential.clientId.toLowerCase() !== clientId.toLowerCase()
          || current.credential.tenant.toLowerCase() !== tenant.toLowerCase()) throw new Error("credential_vault_conflict_identity");
        expectedBinding = vaultRecordBinding(current).binding;
      }
      if (typeof clientId !== "string" || typeof tenant !== "string" || !validClientId(clientId) || !validTenant(tenant)) throw new Error("invalid_rpc_parameters");
      if (this.session?.state === "pending" && this.session.expiresAt > Date.now()) {
        if (this.session.clientId !== clientId || this.session.tenant !== tenant || this.session.mode !== mode || this.session.oneDriveSetup !== oneDriveSetup || this.session.expectedBinding !== expectedBinding || this.session.recoveryMarkerMac !== recoveryMarkerMac || JSON.stringify(this.session.scopes) !== JSON.stringify(scopes)) throw new Error("device_authorization_in_progress");
        return { sessionId: this.session.id, userCode: this.session.userCode, verificationUri: this.session.verificationUri, expiresAt: new Date(this.session.expiresAt).toISOString(), scopes: this.session.scopes };
      }
      const result = await oauthPost(endpoint(tenant, "devicecode"), new URLSearchParams({ client_id: clientId, scope: scopes.join(" ") }), this.fetchFn);
      const value = result.value;
      if (result.status !== 200) {
        throw new Error(typeof value.error === "string" && value.error
          ? "device_authorization_start_rejected" : "device_authorization_invalid_response");
      }
      if (typeof value.device_code !== "string" || !value.device_code || value.device_code.length > 4096
        || typeof value.user_code !== "string" || !/^[A-Za-z0-9-]{4,32}$/.test(value.user_code)
        || !isMicrosoftDeviceVerificationUri(value.verification_uri)
        || !Number.isSafeInteger(value.expires_in) || Number(value.expires_in) < 30 || Number(value.expires_in) > 3600
        || !Number.isSafeInteger(value.interval) || Number(value.interval) < 1 || Number(value.interval) > 60) throw new Error("device_authorization_invalid_response");
      const now = Date.now();
      const session: DeviceSession = { id: randomUUID(), state: "pending", expiresAt: now + Math.min(Number(value.expires_in) * 1000, MAX_LIFETIME_MS), interval: Number(value.interval) * 1000, deviceCode: value.device_code, userCode: value.user_code, verificationUri: value.verification_uri, clientId, tenant, scopes, mode, oneDriveSetup, expectedBinding, recoveryMarkerMac };
      this.session = session;
      void this.poll(session, key).catch(() => { if (this.session === session && session.state === "pending") { session.state = "failed"; session.error = "device_authorization_failed"; session.deviceCode = ""; session.userCode = ""; } });
      return { sessionId: session.id, userCode: value.user_code, verificationUri: value.verification_uri, expiresAt: new Date(session.expiresAt).toISOString(), scopes };
    } finally { this.starting = false; }
  }

  cancel(sessionId: string): StatusResult {
    if (!SAFE_SESSION.test(sessionId) || !this.session || this.session.id !== sessionId) throw new Error("device_session_unavailable");
    if (this.session.committing) throw new Error("device_authorization_in_progress");
    if (this.session.state === "pending") { this.session.state = "failed"; this.session.error = "device_authorization_cancelled"; this.session.deviceCode = ""; this.session.userCode = ""; }
    return this.status(sessionId);
  }

  status(sessionId: string): StatusResult {
    if (!SAFE_SESSION.test(sessionId) || !this.session || this.session.id !== sessionId) throw new Error("device_session_unavailable");
    if (this.session.state === "pending" && Date.now() >= this.session.expiresAt) { this.session.state = "failed"; this.session.error = "device_authorization_expired"; this.session.deviceCode = ""; this.session.userCode = ""; }
    return { state: this.session.state, ...(this.session.error ? { error: this.session.error } : {}), ...(this.session.microsoftErrorCodes ? { microsoftErrorCodes: [...this.session.microsoftErrorCodes] } : {}), ...(this.session.grantedScopes ? { scopes: this.session.grantedScopes } : {}) };
  }

  private async poll(session: DeviceSession, key: string): Promise<void> {
    while (this.session === session && session.state === "pending" && Date.now() < session.expiresAt) {
      await this.wait(session.interval);
      if (this.session !== session || session.state !== "pending" || Date.now() >= session.expiresAt) break;
      let response: { status: number; value: Record<string, unknown> };
      try { response = await oauthPost(endpoint(session.tenant, "token"), new URLSearchParams({ grant_type: "urn:ietf:params:oauth:grant-type:device_code", client_id: session.clientId, device_code: session.deviceCode }), this.fetchFn); }
      catch (error) {
        if (this.session === session && session.state === "pending" && Date.now() < session.expiresAt) {
          session.state = "failed";
          session.error = error instanceof Error && error.message === "device_authorization_transport_failed"
            ? "device_authorization_transport_failed" : "device_authorization_invalid_response";
        }
        break;
      }
      if (this.session !== session || session.state !== "pending" || Date.now() >= session.expiresAt) break;
      const value = response.value;
      if (response.status !== 200) {
        if (value.error === "authorization_pending") continue;
        if (value.error === "slow_down") { session.interval = Math.min(session.interval + 5000, 60_000); continue; }
        session.state = "failed";
        session.error = value.error === "authorization_declined" ? "device_authorization_declined"
          : typeof value.error === "string" && value.error ? "device_authorization_token_rejected" : "device_authorization_invalid_response";
        if (session.error === "device_authorization_token_rejected") session.microsoftErrorCodes = microsoftErrorCodes(value.error_codes);
        break;
      }
      if (typeof value.refresh_token !== "string" || !value.refresh_token.trim() || value.refresh_token.length > 32 * 1024
        || typeof value.scope !== "string" || !value.scope.trim() || value.scope.length > 8192) {
        session.state = "failed";
        session.error = "device_authorization_invalid_token_fields";
        break;
      }
      try {
        const granted = [...new Set(value.scope.split(/\s+/).filter(Boolean))];
        const credential = { clientId: session.clientId, tenant: session.tenant, refreshToken: value.refresh_token, scopes: granted.some((scope) => scope.toLowerCase() === "offline_access") ? granted : [...granted, "offline_access"] };
        for (const scope of session.scopes.filter((scope) => scope !== "offline_access")) selectScope(credential, [scope]);
        if (JSON.stringify(checkedScopes(validatePolicy(this.config.policy), session.mode !== "reauthorize" && this.allowFolderSetup, session.oneDriveSetup)) !== JSON.stringify(session.scopes)) throw new Error("credential_vault_conflict_policy_changed");
        session.committing = true;
        if (session.mode !== "create") {
          await replaceVaultCredentialAfterReauthorization(this.stateDir(), key, session.expectedBinding!, credential, session.recoveryMarkerMac);
        } else {
          const lock = await acquireVaultLock(this.stateDir(), "device-code-sign-in");
          try {
            if ((await inspectVaultCredential(this.stateDir(), key)).result !== "missing") throw new Error("credential_vault_conflict_exists");
            if (!await lock.verifyStillHeld()) throw new Error("credential_vault_locked");
            await createVaultCredential(this.stateDir(), credential, key);
          } finally { await lock.release().catch(() => undefined); }
        }
        session.grantedScopes = credential.scopes;
        session.state = "created";
      } catch (error) {
        session.state = "failed";
        session.error = error instanceof Error && ["credential_scope_missing", "credential_vault_conflict", "credential_vault_conflict_changed", "credential_vault_conflict_quarantined", "credential_vault_conflict_identity", "credential_vault_conflict_exists", "credential_vault_conflict_policy_changed", "credential_vault_locked", "credential_vault_permissions_insecure", "credential_vault_permissions_unverified"].includes(error.message) ? error.message
          : session.committing ? "credential_vault_write_failed" : "device_authorization_failed";
      }
      break;
    }
    if (session.state === "pending") { session.state = "failed"; session.error = "device_authorization_expired"; }
    session.deviceCode = ""; session.userCode = "";
  }
}
