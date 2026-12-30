import type { ShortcutBinding } from "./policy.js";
import { microsoftErrorCodes } from "./device-error-codes.js";
import { defineControlUiPlugin, type ControlUiHost } from "openclaw/plugin-sdk/control-ui";
import type { ActivationIntent } from "./config-activation.js";
import styles from "./control-ui.css" with { type: "text" };
import { localize, format, setLocale, currentLocale, isRtl } from "./control-ui-i18n.js";
import { isMicrosoftDeviceVerificationUri } from "./device-verification.js";
import { canonicalPolicy } from "./config-policy-identity.js";
import { isConnectionEstablished } from "./control-ui-status.js";
import { planToolExposure, oneDriveToolExposureSaved, planChangedToolExposure, planSelectedServiceToolExposure, planPolicyToolReconciliation } from "./control-ui-tool-exposure.js";
import { validClientId, validTenant } from "./app-identifiers.js";

type Grant = { operations: string[]; resources?: string[] };
type Root = { label: string; path: string; drive_id: string; item_id: string; include_descendants: true; shortcut_bindings?: ShortcutBinding[]; agents_instructions?: "trusted"; permissions: Record<"read" | "write" | "delete", boolean>; agents: Record<string, { permissions: Partial<Record<"read" | "write" | "delete", boolean>> }> };
type Policy = { version: 2; rules: { default: "deny"; warningApprovalsByService?: Partial<Record<"onedrive" | "calendar" | "mail" | "contacts" | "todo", boolean>>; criticalApprovalsByService?: Partial<Record<"onedrive" | "calendar" | "mail" | "contacts" | "todo", boolean>> }; services: { onedrive: { allowed_roots: Root[] }; calendar: { agents: Record<string, Grant> }; mail: { agents: Record<string, Grant> }; contacts?: { agents: Record<string, Grant> }; todo: { agents: Record<string, Grant> } } };
type CredentialStatus = { policyVersion: 2; credential: { result: "missing" | "valid" | "quarantined" | "unavailable"; missingScopes?: string[]; oneDriveRead?: boolean } };
type DeviceStart = { sessionId: string; userCode: string; verificationUri: string; expiresAt: string; scopes: string[] };
type UpdateStatus = { updateAvailable: boolean; latestVersion?: string };
type CalendarCatalog = { defaultCalendarId: string; calendars: Array<{ id: string; name: string }> };
type DeviceStatus = { state: "pending" | "created" | "failed"; error?: string; microsoftErrorCodes?: unknown; scopes?: string[] };
type CredentialReply<T> = { ok: true; value: T } | { ok: false; error: string };
type ConfigSnapshot = { hash: string; config: { tools?: { deny?: string[] }; agents?: { entries?: Record<string, { skills?: string[]; tools?: { allow?: string[]; alsoAllow?: string[]; deny?: string[] } }> }; plugins?: { entries?: Record<string, { enabled?: boolean; config?: Record<string, unknown> }> } }; parsed?: { plugins?: { $include?: unknown; entries?: Record<string, { enabled?: boolean; config?: Record<string, unknown> }> } }; configRevisionHash?: string; appliedConfigHash?: string };
type SavePhase = "idle" | "validating" | "saving" | "applying" | "pending" | "unknown" | "failed" | "conflict" | "applied";
type SaveOperation = { accountActivation?: boolean; intent?: ActivationIntent; target: Policy; baseline: Policy; toolExposure?: ReturnType<typeof planChangedToolExposure>["expected"]; targetHash?: string; phase: SavePhase; issued: boolean; settled: boolean; epoch: number; reloadAttempted?: boolean; reloadPending?: boolean; applicationFailed?: boolean; rejectedBeforeWrite?: boolean; persistenceConfirmed?: boolean; stage?: "tools" | "policy"; splitWrite?: boolean; policyPrepared?: boolean; toolApplicationConfirmed?: boolean };
// Private drafts live only in authenticated host memory, never browser storage.
const operationsByHost = new WeakMap<ControlUiHost, SaveOperation>();
const contextByHost = new WeakMap<ControlUiHost, { step: number; accountId?: string; selectedAgent: string; credential?: CredentialStatus["credential"] }>();
// Core INVALID_REQUEST is a pre-commit validation/conflict rejection. A timeout,
// disconnect or UNAVAILABLE may follow a persisted write and is never retry proof.
function isPreCommitRejection(error: unknown): boolean {
  if (!error || typeof error !== "object") return false;
  const detail = error as { code?: unknown; message?: unknown };
  return detail.code === "INVALID_REQUEST" || detail.code === "CONFIG_INCLUDE_OWNERSHIP"
    || typeof detail.message === "string" && /\bCONFIG_INCLUDE_OWNERSHIP\b/.test(detail.message);
}
const id = "microsoft-graph";
type SearchSetup = {
  activity?: { observedAt: number; liveness: import("./onedrive-search-setup.js").Liveness };
  catalog?: import("./onedrive-search-setup.js").CatalogHealth;
  reason?: string;
  status: "disabled" | "preparing" | "ready" | "degraded";
  protection?: "private-key" | "system-bound";
};
type SearchSwitch = { eligible: () => boolean; loading: boolean; enabled?: boolean; update?: () => void };
type SearchPanel = {
  root: Root; agentId: string; eligible: () => boolean; busy: boolean; result?: SearchSetup;
  enabled?: boolean; timer?: ReturnType<typeof setTimeout>; catalogPending?: boolean; purgeUnconfirmed?: boolean;
};
type DocumentRuntime = { trustedDedicatedHost: true; image: string; agents: string[]; launcher?: "packaged" | "hardened" };
const documentProblems: Record<string, string> = {
  linux_amd64_nonroot: "documents.linux", runtime_directory: "documents.directory",
  podman: "documents.podman", node: "documents.node", package: "documents.package",
  image_missing: "documents.missing", self_test: "documents.testFailed",
  rootless_cgroup_v2: "documents.cgroup", base_build: "documents.buildFailed", office_build: "documents.buildFailed",
};
type DocumentSetup = {
  storage?: { usedBytes: number | null; reclaimedBytes: number | null; lastSuccessAt: number | null };
  state: "idle" | "running" | "ready" | "error";
  reason?: string; image?: string; version: string; supported: boolean; hardenedAvailable: boolean;
};
type DocumentDraft = {
  stage: 0 | 1 | 2 | 3;
  focusHeading?: boolean;
  query?: string;
  baseHash: string; sameAccount: boolean; image: string; agents: Set<string>; launcher: "packaged" | "hardened";
  status?: DocumentSetup; checking?: boolean; timer?: ReturnType<typeof setTimeout>;
  requested?: "install" | "verify"; error?: string; notice?: string;
};
const sameAccountKey = (basePath: string) => "microsoft-graph.documents.same-account.v1:" + (basePath || "/");
function agentLabels(rows: ControlUiHost["agents"]["rows"], additional: string[] = []) {
  const names = new Map(rows.map(row => [row.id, row.name?.trim() || row.id]));
  for (const id of additional) if (!names.has(id)) names.set(id, id);
  const groups = new Map<string, string[]>();
  for (const id of [...names.keys()].sort()) {
    const key = names.get(id)!.toLowerCase();
    const group = groups.get(key) ?? [];
    group.push(id);
    groups.set(key, group);
  }
  const used = new Set(groups.keys());
  for (const group of groups.values()) {
    if (group.length < 2) continue;
    let number = 1;
    for (const id of group) {
      let label: string;
      do { label = names.get(id) + " · " + number++; } while (used.has(label.toLowerCase()));
      names.set(id, label);
      used.add(label.toLowerCase());
    }
  }
  return (id: string) => names.get(id) ?? id;
}
const setupMethod = "microsoft-graph.documents.setup";
const documentTool = "microsoft_graph_document_process";
const imageId = /^[a-f0-9]{64}$/;
const documentAgent = /^[a-z0-9][a-z0-9_-]{0,62}$/;
function savedDocuments(snapshot: ConfigSnapshot) {
  return snapshot.config.plugins?.entries?.[id]?.config?.documentRuntime as DocumentRuntime | undefined;
}
function readyForDocuments(status: DocumentSetup | undefined, draft: DocumentDraft) {
  return draft.agents.size > 0 && workspaceReady(status, draft);
}
function workspaceReady(status: DocumentSetup | undefined, draft: DocumentDraft) {
  return draft.sameAccount && imageId.test(draft.image)
    && status?.supported === true && status.state === "ready" && status.image === draft.image
    && (draft.launcher === "packaged" || status.hardenedAvailable === true);
}
function matchesDocuments(snapshot: ConfigSnapshot, runtime: DocumentRuntime | null) {
  const saved = savedDocuments(snapshot);
  return runtime ? saved?.trustedDedicatedHost === true && saved.image === runtime.image
    && saved.launcher === runtime.launcher && JSON.stringify(saved.agents) === JSON.stringify(runtime.agents)
    : saved === undefined;
}
function documentExposure(snapshot: ConfigSnapshot, agents: string[]) {
  const entries = snapshot.config.agents?.entries ?? {};
  const plan = planToolExposure(Object.fromEntries(agents.map(agent => [agent, [documentTool]])), entries, snapshot.config.tools?.deny);
  // A previous runtime write may have committed without the tools write.
  // Reconcile exact opt-ins even after a reload loses the old agent list.
  for (const agent of Object.keys(entries)) {
    if (agents.includes(agent) || !documentAgent.test(agent)) continue;
    const tools = entries[agent]?.tools;
    if (!tools || (tools.allow && tools.alsoAllow)) continue;
    const key = tools.allow ? "allow" : "alsoAllow";
    const before = tools[key] ?? [];
    const value = before.filter(name => name.toLowerCase() !== documentTool);
    // An empty allow would permit unrelated tools. Leave the restrictive list
    // intact; the plugin checks runtime membership independently at call time.
    if (before.length === value.length || (key === "allow" && !value.length)) continue;
    plan.patch[agent] = { tools: { [key]: value } };
    plan.expected[agent] = { key, value };
  }
  return plan;
}

let configurationPageSequence = 0;
function policyAt(entry: Record<string, unknown> | undefined, accountId?: string): Policy | undefined {
  if (accountId === undefined) return entry?.policy as Policy | undefined;
  const accounts = entry?.accounts as Record<string, Policy> | undefined;
  return accounts && Object.hasOwn(accounts, accountId) ? accounts[accountId] : undefined;
}
function authoredPolicySource(snapshot: ConfigSnapshot, accountId?: string): string {
  const entry = snapshot.parsed?.plugins?.entries?.[id]?.config;
  const policy = policyAt(entry, accountId);
  const accounts = entry?.accounts;
  if (accountId !== undefined && accounts && typeof accounts === "object" && "$include" in accounts) return `accounts:${String(accounts.$include)}`;
  if (policy && typeof policy === "object" && "$include" in policy) return `policy:${String((policy as { $include: unknown }).$include)}`;
  const plugins = snapshot.parsed?.plugins;
  if (plugins && "$include" in plugins) return `plugins:${String(plugins.$include)}`;
  return "";
}
const appIdsStorageKey = "microsoft-graph.app-ids.v1";
function savedAppIds(): { clientId: string; tenant: string } | undefined {
  try {
    const value = JSON.parse(localStorage.getItem(appIdsStorageKey) ?? "null") as unknown;
    if (value && typeof value === "object" && !Array.isArray(value)) {
      const ids = value as Record<string, unknown>;
      if (typeof ids.clientId === "string" && validClientId(ids.clientId) && typeof ids.tenant === "string" && validTenant(ids.tenant)) return { clientId: ids.clientId, tenant: ids.tenant };
    }
  } catch { /* Browser storage may be unavailable. The form remains usable. */ }
  return undefined;
}
function saveAppIds(clientId: string, tenant: string): void {
  try { localStorage.setItem(appIdsStorageKey, JSON.stringify({ clientId, tenant })); } catch { /* Non-secret convenience state is optional. */ }
}
const operations = { calendar: ["read", "create", "update", "respond", "attach", "delete"], mail: ["read", "draft", "update", "move", "mark", "send", "delete"], contacts: ["read", "create", "update", "delete"], todo: ["read", "create", "update", "delete"] } as const;
const serviceNames = { onedrive: "OneDrive", calendar: "Kalender", mail: "E-Mail", contacts: "Kontakte", todo: "To Do" } as const;
const clone = <T>(v: T): T => JSON.parse(JSON.stringify(v)) as T;
const blankPolicy = (): Policy => ({ version: 2, rules: { default: "deny" }, services: { onedrive: { allowed_roots: [] }, calendar: { agents: {} }, mail: { agents: {} }, todo: { agents: {} } } });
function el<K extends keyof HTMLElementTagNameMap>(tag: K, className = "", value?: string): HTMLElementTagNameMap[K] { const node = document.createElement(tag); if (className) node.className = className; if (value !== undefined) node.textContent = localize(value); return node; }
function append(parent: HTMLElement, ...children: HTMLElement[]) { parent.append(...children); }
function field(parent: HTMLElement, label: string, value: string, set: (value: string) => void, hint?: string) {
  const wrap = el("label", "mg-field"); const title = el("span", "mg-label", label); const input = el("input"); input.value = value; input.autocomplete = "off"; input.addEventListener("input", () => set(input.value)); input.addEventListener("change", () => set(input.value.trim())); append(wrap, title, input); if (hint) append(wrap, el("small", "mg-hint", hint)); append(parent, wrap); return input;
}
function checkbox(parent: HTMLElement, label: string, checked: boolean, set: (value: boolean) => void) {
  const wrap = el("label", "mg-check"); const input = el("input"); input.type = "checkbox"; input.checked = checked; input.addEventListener("change", () => set(input.checked)); append(wrap, input, el("span", "", label)); append(parent, wrap); return input;
}
function button(label: string, onClick: () => void, variant = "secondary") { const node = el("button", `mg-button ${variant}`, label); node.type = "button"; node.addEventListener("click", onClick); return node; }
function nestedArrayPaths(value: unknown, path: string, paths: string[]): void {
  if (Array.isArray(value)) { paths.push(path); return; }
  if (!value || typeof value !== "object") return;
  for (const [key, child] of Object.entries(value)) {
    if (key.includes(".")) throw new Error("Agent IDs containing dots cannot be saved with this editor");
    nestedArrayPaths(child, `${path}.${key}`, paths);
  }
}
function collectDiff(before: unknown, after: unknown, path = "", replacements: string[] = []): unknown {
  if (JSON.stringify(before) === JSON.stringify(after)) return undefined;
  if (Array.isArray(before) || Array.isArray(after)) { if (Array.isArray(before) && path) replacements.push(path); return after ?? null; }
  if (before && after && typeof before === "object" && typeof after === "object") {
    const out: Record<string, unknown> = {};
    for (const key of new Set([...Object.keys(before), ...Object.keys(after)])) {
      if (key.includes(".")) throw new Error("Agent IDs containing dots cannot be saved with this editor");
      const next = collectDiff((before as Record<string, unknown>)[key], (after as Record<string, unknown>)[key], path ? `${path}.${key}` : key, replacements);
      if (next !== undefined) out[key] = next;
    }
    return Object.keys(out).length ? out : undefined;
  }
  if (after === undefined && before !== undefined) nestedArrayPaths(before, path, replacements);
  return after === undefined ? null : after;
}
function policySummary(policy: Policy): string[] {
  return [
    format("{count} OneDrive-Ordner", { count: policy.services.onedrive.allowed_roots.length }),
    ...(["calendar", "mail", "contacts", "todo"] as const).map(s => format("{count} Agenten für {service}", { count: Object.keys(policy.services[s]?.agents ?? {}).length, service: localize(serviceNames[s]) })),
  ];
}
const SIGN_IN_ERRORS: Record<string, string> = {
  credential_scope_missing: "Die Microsoft-Freigabe enthält nicht alle benötigten Berechtigungen. Prüfe die Einwilligung und starte erneut.",
  credential_vault_conflict: "Der Zugang hat sich geändert. Prüfe den Status und starte die Erneuerung erneut. Der Assistent überschreibt keinen ungeprüften Zugang.",
  credential_vault_conflict_exists: "Es gibt bereits einen Zugang. Prüfe den Status und nutze Microsoft-Berechtigungen erneuern statt einer neuen Verbindung.",
  credential_vault_conflict_identity: "App oder Mandant stimmen nicht mit dem bestehenden Zugang überein. Erneuere mit den vorhandenen Kennungen; lege keine neue App an.",
  credential_vault_conflict_changed: "Der Zugang wurde während der Anmeldung geändert, etwa durch eine Token-Erneuerung. Prüfe den Status und starte die Erneuerung erneut. Der aktuelle Zugang bleibt erhalten.",
  credential_vault_conflict_policy_changed: "Die benötigten Berechtigungen wurden während der Anmeldung geändert. Prüfe die angewendeten Regeln und starte die Erneuerung erneut.",
  credential_vault_conflict_quarantined: "Ein früherer Token-Austausch hat einen unklaren Ausgang. Der Zugang bleibt gesperrt; ein Admin muss die Wiederherstellung prüfen. Nicht löschen oder erneut verbinden.",
  credential_vault_permissions_insecure: "Die Dateiberechtigungen des Vaults sind zu weit gefasst. Lass sie für diese Verbindung prüfen.",
  credential_vault_permissions_unverified: "Die Dateiberechtigungen oder der Eigentümer des Vaults konnten nicht bestätigt werden. Lass sie für diese Verbindung prüfen.",
  credential_vault_locked: "Der Zugang wird gerade geändert. Bitte später erneut versuchen.",
  credential_vault_key_missing: "Der Vault-Schlüssel fehlt in der aktiven Gateway-Konfiguration. Prüfe den vorhandenen SecretRef.",
  credential_vault_key_unresolved: "Das Gateway hat den SecretRef nicht aufgelöst. Prüfe Profil und Speicherort. Behalte den vorhandenen Schlüssel.",
  credential_vault_key_invalid: "Prüfe das Format des vorhandenen Vault-Schlüssels: 43 Base64url-Zeichen ohne Füllzeichen.",
  credential_vault_unavailable: "Der verschlüsselte Zugang ist nicht bereit. Prüfe den Vault-Schlüssel in der Plugin-Konfiguration.",
  device_authorization_failed: "Die Anmeldung konnte nicht abgeschlossen werden. Die genaue Ursache ist nicht bekannt.",
  device_authorization_transport_failed: "Die Verbindung zum Microsoft-Anmeldedienst wurde unterbrochen. Prüfe die Erreichbarkeit vom Gateway aus.",
  device_authorization_invalid_response: "Die Antwort des Microsoft-Anmeldedienstes war nicht auswertbar.",
  device_authorization_start_rejected: "Microsoft hat die Anfrage für einen Anmeldecode abgelehnt.",
  device_authorization_token_rejected: "Microsoft hat den Token-Abruf abgelehnt. Prüfe die Anmeldeprotokolle in Microsoft Entra.",
  device_authorization_invalid_token_fields: "Für den Abschluss der Anmeldung fehlen gültige Felder in der Token-Antwort.",
  credential_vault_write_failed: "Die Zugangsdaten konnten nicht im lokalen verschlüsselten Speicher gesichert werden. Prüfe den lokalen Vault.",
  device_authorization_declined: "Die Anmeldung wurde bei Microsoft abgelehnt. Du kannst erneut starten.",
  device_authorization_expired: "Der Anmeldecode ist abgelaufen. Starte die Anmeldung erneut.",
  device_authorization_cancelled: "Die Anmeldung wurde abgebrochen.",
  device_authorization_in_progress: "Eine Anmeldung läuft bereits. Warte auf ihren Abschluss oder brich sie ab.",
  invalid_policy: "Lege zuerst mindestens einen Agentenzugriff fest und speichere die Regeln.",
};

class ConfigurationPage {
  private readonly helpIdPrefix = `mg-instructions-${++configurationPageSequence}`;
  private instructionsHelpRoot?: string;
  private readonly positionInstructionsHelp = () => {
    const panel = this.container.querySelector<HTMLElement>(".mg-instructions-help[data-open=true]");
    const trigger = panel && this.container.querySelector<HTMLElement>(`[aria-controls="${panel.id}"]`);
    if (!panel || !trigger) return;
    const anchor = trigger.getBoundingClientRect();
    const bounds = panel.getBoundingClientRect();
    const gap = 8, edge = 16;
    panel.style.left = `${Math.max(edge, Math.min(anchor.right - bounds.width, window.innerWidth - bounds.width - edge))}px`;
    const top = anchor.bottom + gap + bounds.height <= window.innerHeight - edge ? anchor.bottom + gap : anchor.top - bounds.height - gap;
    panel.style.top = `${Math.max(edge, Math.min(top, window.innerHeight - bounds.height - edge))}px`;
  };
  private snapshot?: ConfigSnapshot;
  private initial?: Policy;
  private policy = blankPolicy();
  private included = false;
  private includeName = "";
  private step = 4;
  private accountId?: string;
  private newAccountName = "";
  private accountWriteError = "";
  private accountWriteUnconfirmed = false;
  private accountCreationPending = false;
  private accountRemovalPending = false;
  private accountLabel(accountId?: string): string {
    if (accountId === undefined) return localize("Standardverbindung");
    const labels = this.snapshot?.config.plugins?.entries?.[id]?.config?.accountLabels as Record<string, string> | undefined;
    return labels && Object.hasOwn(labels, accountId) ? labels[accountId]! : accountId;
  }
  private get accountName() { return this.accountLabel(this.accountId); }
  private get accountOptions() {
    const entry = this.snapshot?.config.plugins?.entries?.[id]?.config;
    const named = Object.keys(entry?.accounts ?? {}).sort();
    return [...(entry?.policy || !named.length ? [undefined] : []), ...named];
  }
  private scoped(params: Record<string, unknown>) {
    return this.accountId === undefined ? params : { ...params, accountId: this.accountId };
  }
  private async switchAccount(accountId?: string, saved?: ConfigSnapshot, notice = "Verbindung gespeichert.") {
    if (this.locked || this.authBusy || this.authState === "pending" || this.statusInFlight || accountId === this.accountId) return;
    if (this.dirty && !window.confirm(localize("Alle ungespeicherten Änderungen verwerfen?"))) { this.render(); return; }
    this.stopStatusChecks();
    this.statusEpoch++; this.authEpoch++; this.validationEpoch++;
    operationsByHost.delete(this.host);
    this.operation = undefined;
    this.intentDiscoveryPending = false;
    this.reconciliationAttempt = undefined;
    this.reconciliationPaused = false;
    this.activePolicyHash = this.savedPolicyHash = undefined;
    this.activeProofAvailable = false;
    this.statusError = this.success = "";
    this.credential = undefined;
    this.device = undefined;
    this.authState = "idle";
    this.authError = this.authFailureCode = this.authFailureAt = "";
    this.authMicrosoftErrorCodes = undefined;
    this.authClientId = this.authTenant = "";
    this.editAppIds = false;
    this.calendarCatalog = undefined;
    this.calendarCatalogState = "idle";
    this.folderPreview = undefined;
    this.instructionsHelpRoot = undefined;
    this.disclosureState.clear();
    this.container.replaceChildren();
    this.newFolderPath = "";
    this.editingAccess = undefined;
    this.confirmedRemoval = false;
    this.accountId = accountId;
    this.step = this.step === 5 ? 5 : 4;
    this.snapshot = saved;
    this.initial = undefined;
    if (saved) this.success = notice;
    await this.load(saved);
    this.container.querySelector<HTMLSelectElement>(".mg-account-select")?.focus({ preventScroll: true });
  }
  private selectedAgent = "";
  private scopes: string[] = [];
  private initialScopes: string[] = [];
  private pluginEnabled = false;
  private newFolderPath = "";
  private editingAccess?: { rootLabel: string; agentId: string; permissions: Record<"read" | "write" | "delete", boolean> };
  private removedServiceGrants: Record<string, Grant> = {};
  private calendarCatalog?: CalendarCatalog;
  private calendarCatalogState: "idle" | "loading" | "ready" | "error" = "idle";
  private calendarLoadScheduled = false;
  private busy = false;
  private operation?: SaveOperation;
  private activePolicyHash?: string;
  private savedPolicyHash?: string;
  private activeProofAvailable = false;
  private statusInFlight = false;
  private statusEpoch = 0;
  private subscriptionStatusTimer?: ReturnType<typeof setTimeout>;
  private wasConnected = false;
  private validationEpoch = 0;
  private readonly guardEvent = (event: Event) => {
    if (!this.locked) return;
    const target = event.target as HTMLElement | null;
    if (target?.closest("[data-safe-status], summary")) return;
    if (target?.closest("button, input, select, textarea, a")) { event.preventDefault(); event.stopImmediatePropagation(); }
  };
  private readonly warnBeforeUnload = (event: BeforeUnloadEvent) => {
    if (this.operation && ["validating", "saving", "unknown"].includes(this.operation.phase)) { event.preventDefault(); event.returnValue = ""; }
  };
  private action(label: string, onClick: () => void, variant = "secondary") { return button(label, () => { if (!this.locked) onClick(); }, variant); }
  private field(parent: HTMLElement, label: string, value: string, set: (value: string) => void, hint?: string) { return field(parent, label, value, next => { if (!this.locked) set(next); }, hint); }
  private checkbox(parent: HTMLElement, label: string, checked: boolean, set: (value: boolean) => void) { return checkbox(parent, label, checked, next => { if (!this.locked) set(next); }); }
  private async read<T>(method: string, params: Record<string, unknown> = {}): Promise<T> {
    let timer: ReturnType<typeof setTimeout> | undefined;
    try { return await Promise.race([this.host.request<T>(method, method.startsWith("microsoft-graph.configuration.") && !method.endsWith(".validate") ? this.scoped(params) : params), new Promise<never>((_, reject) => { timer = setTimeout(() => reject(new Error("status_timeout")), 15000); })]); }
    finally { if (timer) clearTimeout(timer); }
  }
  private async loadCalendars() {
    if (!this.authorized || this.credential?.result === "quarantined" || this.calendarCatalogState === "loading" || this.disposed) return;
    const accountId = this.accountId;
    this.calendarCatalogState = "loading"; this.render();
    try {
      const result = await this.read<CalendarCatalog>("microsoft-graph.configuration.calendars");
      if (this.disposed || this.signal.aborted || accountId !== this.accountId) return;
      if (!result || typeof result.defaultCalendarId !== "string" || !Array.isArray(result.calendars)) throw new Error("invalid_calendar_catalog");
      this.calendarCatalog = result; this.calendarCatalogState = "ready";
    } catch { if (!this.disposed && accountId === this.accountId) { this.calendarCatalog = undefined; this.calendarCatalogState = "error"; } }
    finally { if (!this.disposed) this.render(); }
  }
  private get locked() { return this.busy || !!this.operation && !["idle", "failed", "applied"].includes(this.operation.phase); }
  private reconciliationAttempt?: string;
  private reconciliationSupported = false;
  private reconciliationPaused = false;
  private error = "";
  private success = "";
  private statusError = "";
  private confirmedRemoval = false;
  private disposed = false;
  private statusTimer?: ReturnType<typeof setTimeout>;
  private statusChecksRemaining = 0;
  private intentDiscoveryPending = false;
  private authTimer?: ReturnType<typeof setTimeout>;
  private credential?: CredentialStatus["credential"];
  private updateStatus?: UpdateStatus;
  private updateCheckStarted = false;
  private authClientId = "";
  private authTenant = "";
  private editAppIds = false;
  private authFailureCode = "";
  private authFailureAt = "";
  private authMicrosoftErrorCodes?: number[];
  private device?: DeviceStart;
  private authState: "idle" | "pending" | "created" | "failed" = "idle";
  private authError = "";
  private authBusy = false;
  private authEpoch = 0;
  private authRenewal = false;
  private readonly disclosureState = new Map<string, boolean>();
  private readonly unsubscribe: () => void;
  constructor(private container: HTMLElement, private host: ControlUiHost, private signal: AbortSignal) {
    this.operation = operationsByHost.get(host);
    const context = contextByHost.get(host);
    if (context) { this.step = context.step === 0 ? 1 : context.step; this.accountId = context.accountId; this.selectedAgent = context.selectedAgent; this.credential = context.credential; }
    this.container.addEventListener("click", this.guardEvent, true);
    this.container.addEventListener("change", this.guardEvent, true);
    this.container.addEventListener("input", this.guardEvent, true);
    window.addEventListener("beforeunload", this.warnBeforeUnload);
    window.addEventListener("resize", this.positionInstructionsHelp);
    window.addEventListener("scroll", this.positionInstructionsHelp, true);
    const stored = this.accountId === undefined ? savedAppIds() : undefined;
    if (stored) { this.authClientId = stored.clientId; this.authTenant = stored.tenant; }
    this.signal.addEventListener("abort", this.closeSearchPanel, { once: true });
    this.unsubscribe = host.subscribe(() => {
      if (!this.authorized) {
        this.closeSearchPanel();
        this.closeDocuments();
        if (this.step === 7) this.step = 4;
        this.authEpoch++; this.authBusy = false;
        if (this.authTimer) clearTimeout(this.authTimer);
        this.authTimer = undefined;
      } else this.scheduleAuthCheck();
      setLocale(host.locale); if (this.authorized) void this.checkForUpdate(); if (!this.snapshot && !this.busy && this.authorized) void this.load();
      else {
        this.render();
        // The host publishes many unrelated session/agent updates. Coalesce
        // those notifications rather than reading the entire config per event.
        if (this.authorized && this.snapshot && !this.busy && !this.subscriptionStatusTimer
          && (!this.wasConnected || this.operation && !["applied", "failed", "conflict"].includes(this.operation.phase))) {
          this.subscriptionStatusTimer = setTimeout(() => { this.subscriptionStatusTimer = undefined; void this.checkApplication(); }, 250);
        }
      }
      this.wasConnected = this.authorized;
    });
    void this.load();
    void this.checkForUpdate();
    this.render();
  }
  dispose() { this.signal.removeEventListener("abort", this.closeSearchPanel); this.closeSearchPanel(); this.closeDocuments(); contextByHost.set(this.host, { step: this.step, accountId: this.accountId, selectedAgent: this.selectedAgent, credential: this.credential }); this.disposed = true; this.statusEpoch++; if (this.subscriptionStatusTimer) clearTimeout(this.subscriptionStatusTimer); this.container.removeEventListener("click", this.guardEvent, true); this.container.removeEventListener("change", this.guardEvent, true); this.container.removeEventListener("input", this.guardEvent, true); window.removeEventListener("beforeunload", this.warnBeforeUnload); window.removeEventListener("resize", this.positionInstructionsHelp); window.removeEventListener("scroll", this.positionInstructionsHelp, true); if (this.authTimer) clearTimeout(this.authTimer); this.stopStatusChecks(); this.unsubscribe(); this.container.replaceChildren(); }
  private async checkForUpdate() {
    if (!this.authorized || this.updateCheckStarted || this.disposed) return;
    this.updateCheckStarted = true;
    try {
      if (this.disposed || !this.authorized) return;
      const result = await this.host.request<UpdateStatus>("microsoft-graph.updateStatus", {});
      if (!this.disposed && !this.signal.aborted && result.updateAvailable === true && typeof result.latestVersion === "string") { this.updateStatus = result; this.render(); }
    } catch { /* Version information is optional; never block configuration. */ }
  }
  private get dirty() { return !!this.initial && canonicalPolicy(this.initial) !== canonicalPolicy(this.policy); }
  private get authorized() { return this.host.connection.connected && this.host.connection.canAdmin; }
  private get hasSavedGrants() {
    const policy = this.initial;
    return !!policy && (policy.services.onedrive.allowed_roots.some(root => Object.values(root.agents).some(agent => Object.values(agent.permissions).some(Boolean)))
      || (["calendar", "mail", "contacts", "todo"] as const).some(service => Object.keys(policy.services[service]?.agents ?? {}).length > 0));
  }
  private get folderSetup() { return this.accountId !== undefined && this.credential?.result === "missing" && !this.hasSavedGrants; }
  private get signInReady() {
    const entry = this.snapshot?.config?.plugins?.entries?.[id]?.config;
    return !!entry?.credentialVaultKey && (this.hasSavedGrants || this.folderSetup) && !this.dirty && !this.statusError && this.applicationStatus === "applied";
  }
  private get applicationStatus(): "applied" | "pending" | "unknown" {
    if (this.savedPolicyHash && this.activePolicyHash) return this.savedPolicyHash === this.activePolicyHash ? "applied" : "pending";
    if (this.activeProofAvailable || this.accountId !== undefined) return "unknown";
    // Older backends can only prove the whole saved revision is active.
    const { configRevisionHash, appliedConfigHash } = this.snapshot ?? {};
    return configRevisionHash && appliedConfigHash && configRevisionHash === appliedConfigHash ? "applied" : "unknown";
  }
  private stopStatusChecks() { if (this.statusTimer) clearTimeout(this.statusTimer); this.statusTimer = undefined; this.statusChecksRemaining = 0; }
  private scheduleStatusCheck() {
    if (this.disposed || this.signal.aborted || this.statusChecksRemaining <= 0 && !this.intentDiscoveryPending && (!this.operation?.intent || ["applied", "failed", "conflict"].includes(this.operation.phase)) || this.statusTimer) return;
    // The first read can confirm a committed write while config.patch is still
    // waiting for runtime drain. Later reads stay paced to avoid RPC churn.
    const delay = this.statusChecksRemaining === 12 ? 1000 : this.statusChecksRemaining > 0 ? 5000 : 15000;
    this.statusTimer = setTimeout(() => { this.statusTimer = undefined; void this.checkApplication(); }, delay);
  }
  private async readActivePolicy() {
    try {
      const reply = await this.read<{ activePolicyHash: string | null; toolReconciliation?: string }>("microsoft-graph.configuration.applicationStatus");
      this.reconciliationSupported = reply.toolReconciliation === "control-ui-cas-v1";
      return { hash: typeof reply.activePolicyHash === "string" && /^[a-f0-9]{64}$/.test(reply.activePolicyHash) ? reply.activePolicyHash : undefined, available: true };
    }
    catch { this.reconciliationSupported = false; return { hash: undefined, available: false }; }
  }
  private async checkApplication() {
    if (!this.authorized || !this.snapshot || !this.initial || this.disposed || this.signal.aborted || this.statusInFlight) return;
    const epoch = this.statusEpoch;
    this.statusInFlight = true; this.render();
    const previouslyApplied = this.operation?.phase === "applied" || !this.operation && this.applicationStatus === "applied";
    try {
      const [snap, active] = await Promise.all([
        this.read<ConfigSnapshot>("config.get"),
        this.readActivePolicy(),
      ]);
      if (this.disposed || this.signal.aborted || epoch !== this.statusEpoch) return;
      if (this.intentDiscoveryPending && active.available && !this.dirty) await this.discoverIntent();
      if (this.disposed || this.signal.aborted || epoch !== this.statusEpoch) return;
      if (this.operation?.splitWrite && this.operation.stage === "policy" && this.operation.issued) {
        const operation = this.operation;
        if (canonicalPolicy(policyAt(snap.config?.plugins?.entries?.[id]?.config, this.accountId)) === canonicalPolicy(operation.target)) {
          if (!this.authorized) return;
          if (authoredPolicySource(snap, this.accountId) !== this.includeName) { operation.phase = "conflict"; this.stopStatusChecks(); return; }
          operation.policyPrepared = true;
          if (!active.available || active.hash !== operation.targetHash) {
            operation.phase = this.statusChecksRemaining > 0 ? "applying" : "pending";
            this.snapshot = snap;
            return;
          }
          try {
            // Publish the intended (possibly narrower) policy before exposing
            // tools. Replan against the current roster without changing others.
            const claimed = operation.intent ? await this.read<{ record: ActivationIntent; patch: ReturnType<typeof planChangedToolExposure>["patch"]; expected: NonNullable<SaveOperation["toolExposure"]>; baseHash: string }>("microsoft-graph.configuration.activation", { action: "claim", id: operation.intent.id }) : undefined;
            if (this.disposed || this.signal.aborted || !this.authorized) return;
            const exposure = claimed ?? planChangedToolExposure(operation.baseline, operation.target, snap.config.agents?.entries, snap.config.tools?.deny);
            if (claimed) operation.intent = claimed.record;
            operation.toolExposure = exposure.expected;
            if (Object.keys(exposure.patch).length) {
              const replacements = Object.entries(exposure.expected).filter(([agent, entry]) => Array.isArray(snap.config.agents?.entries?.[agent]?.tools?.[entry.key])).map(([agent, entry]) => `agents.entries.${agent}.tools.${entry.key}`);
              operation.stage = "tools";
              this.dispatchWrite(operation, claimed?.baseHash ?? snap.hash, { agents: { entries: exposure.patch } }, replacements);
              return;
            }
          } catch { operation.phase = "failed"; this.error = "Microsoft-Graph-Tool-Freigabe ist mit der aktuellen Agent-Policy nicht vereinbar. Speichern wird verhindert."; this.stopStatusChecks(); return; }
        }
      }
      const expected = this.operation?.target ?? this.initial;
      const saved = policyAt(snap.config?.plugins?.entries?.[id]?.config, this.accountId);
      if ((this.operation?.accountActivation && !saved) || canonicalPolicy(saved) !== canonicalPolicy(expected) || !oneDriveToolExposureSaved(snap.config?.agents?.entries, this.operation?.phase === "applied" ? {} : this.operation?.toolExposure ?? {})) {
        if (this.operation?.issued && !this.operation.rejectedBeforeWrite && !this.operation.persistenceConfirmed && (this.operation.stage === "tools" || !this.operation.policyPrepared) && canonicalPolicy(saved) === canonicalPolicy(this.operation.stage === "tools" ? this.operation.target : this.operation.baseline)) {
          // A transport failure is not an external edit or proof of rollback.
          // Keep observing the exact target for the bounded reconciliation window.
          this.statusError = "";
          this.operation.phase = this.operation.settled ? "unknown" : "saving";
        } else {
          this.stopStatusChecks();
          if (this.operation?.rejectedBeforeWrite && canonicalPolicy(saved) === canonicalPolicy(this.operation.stage === "tools" ? this.operation.target : this.operation.baseline)) {
            this.snapshot = snap; this.operation.phase = "failed"; this.statusError = "";
          } else {
            this.statusError = "Die Regeln wurden außerhalb dieser Seite geändert. Der Entwurf bleibt erhalten.";
            if (this.operation) this.operation.phase = "conflict";
          }
        }
      } else {
        this.snapshot = snap; this.activePolicyHash = active.hash; this.activeProofAvailable = active.available; this.statusError = "";
        const toolsApplied = !this.operation?.splitWrite || this.operation.stage !== "tools" || this.operation.toolApplicationConfirmed
          || !!snap.configRevisionHash && snap.configRevisionHash === snap.appliedConfigHash;
        if (this.operation) { this.operation.persistenceConfirmed = true; this.initial = clone(expected); this.savedPolicyHash = this.operation.targetHash; this.operation.phase = this.applicationStatus === "applied" && toolsApplied ? "applied" : this.operation.reloadPending || this.statusChecksRemaining > 0 ? "applying" : "pending"; }
        if (this.applicationStatus === "applied" && toolsApplied && !this.intentDiscoveryPending) { this.stopStatusChecks();
          if (this.operation?.intent?.state === "issued") {
            try { await this.read("microsoft-graph.configuration.activation", { action: "complete", id: this.operation.intent.id }); this.operation.intent.state = "complete"; }
            catch { /* Issued journals never replay; completion is safe to reconcile later. */ }
          } if (!previouslyApplied) await this.refreshCredential();
          await this.reconcileSavedTools(); }
      }
    } catch {
      if (epoch === this.statusEpoch && !this.disposed) { this.statusError = "Verbindung unterbrochen. Der Status wird nach Wiederverbindung geprüft."; if (this.operation && !["applied", "applying", "pending"].includes(this.operation.phase)) this.operation.phase = "unknown"; }
    } finally {
      this.statusInFlight = false;
      if (epoch !== this.statusEpoch && !this.disposed && this.operation) this.scheduleStatusCheck();
      if (epoch === this.statusEpoch && !this.disposed) {
        if (this.statusChecksRemaining > 0) { this.statusChecksRemaining--; this.scheduleStatusCheck(); }
        if (this.operation && this.statusChecksRemaining === 0 && this.operation.phase === "applying") this.operation.phase = "pending";
        if (this.operation && this.statusChecksRemaining === 0 && this.operation.phase === "saving") this.operation.phase = "unknown";
        if (this.intentDiscoveryPending || this.operation?.intent && ["pending", "applying", "unknown"].includes(this.operation.phase)) this.scheduleStatusCheck();
        this.render();
      }
    }
  }
  private watchApplication() { this.stopStatusChecks(); if (this.applicationStatus !== "applied" || this.operation?.issued && !["applied", "failed", "conflict"].includes(this.operation.phase)) { this.statusChecksRemaining = 12; this.scheduleStatusCheck(); } }
  private async discoverIntent() {
    const epoch = this.statusEpoch;
    this.intentDiscoveryPending = true;
    try {
      const [intent, baseline] = await Promise.all([
        this.read<ActivationIntent | null>("microsoft-graph.configuration.activation", { action: "status" }),
        this.read<{ policyHash?: string }>("microsoft-graph.configuration.validate", { policy: this.initial }),
      ]);
      if (this.disposed || this.signal.aborted || !this.authorized || this.dirty || epoch !== this.statusEpoch) return;
      this.intentDiscoveryPending = false;
      this.savedPolicyHash = baseline.policyHash;
      if (intent && intent.targetHash === this.savedPolicyHash && ["prepared", "issued"].includes(intent.state)) {
        this.operation = { intent, target: clone(this.initial!), baseline: clone(this.initial!), targetHash: intent.targetHash,
          toolExposure: intent.expected, phase: "pending", issued: true, settled: true, epoch: this.statusEpoch,
          splitWrite: true, policyPrepared: true, stage: intent.state === "prepared" ? "policy" : "tools" };
        operationsByHost.set(this.host, this.operation);
      }
    } catch { /* Runtime may be draining: null is not proof that no intent exists. */ }
  }
  private async load(saved?: ConfigSnapshot) {
    if (!this.authorized || this.busy) return;
    this.closeSearchPanel();
    this.busy = true; this.error = ""; this.render();
    try {
      const snap = saved ?? await this.read<ConfigSnapshot>("config.get");
      if (this.disposed || this.signal.aborted) return;
      const pluginEntry = snap.config?.plugins?.entries?.[id];
      const entry = pluginEntry?.config ?? {};
      this.pluginEnabled = pluginEntry?.enabled === true && entry.enabled !== false;
      this.snapshot = snap;
      if (!this.operation && !this.accountOptions.includes(this.accountId)) {
        this.accountId = this.accountOptions[0];
        this.credential = undefined;
        this.authClientId = this.authTenant = "";
      }
      this.includeName = authoredPolicySource(snap, this.accountId);
      this.included = !!this.includeName;
      const policy = policyAt(entry, this.accountId);
      this.initial = policy ? clone(policy) : blankPolicy();
      this.policy = this.operation && this.operation.phase !== "applied" ? clone(this.operation.target) : clone(this.initial);
      this.snapshot = snap;
      this.watchApplication();
      if (this.step === 7) this.openDocuments();
      this.selectedAgent ||= this.host.agents.rows[0]?.id ?? ""; this.removedServiceGrants = {};
      const [, baseline, active] = await Promise.all([
        this.refreshCredential(),
        this.read<{ requiredScopes: string[]; policyHash?: string }>("microsoft-graph.configuration.validate", { policy: this.initial }).catch(() => undefined),
        this.readActivePolicy(),
      ]);
      if (this.disposed || this.signal.aborted) return;
      this.initialScopes = baseline?.requiredScopes ?? []; this.scopes = this.initialScopes; this.savedPolicyHash = baseline?.policyHash;
      this.activePolicyHash = active.hash; this.activeProofAvailable = active.available;
      this.wasConnected = this.authorized;
      if (!this.operation && (this.accountId === undefined || active.available)) await this.discoverIntent();
      const accountActivation = this.accountId !== undefined && !!policy && !!this.savedPolicyHash && this.applicationStatus !== "applied";
      if (!this.operation && (this.applicationStatus === "pending" || accountActivation)) {
        this.operation = { accountActivation, target: clone(this.initial), baseline: clone(this.initial), targetHash: this.savedPolicyHash,
          phase: accountActivation ? "applying" : "pending", issued: true, settled: true, epoch: this.statusEpoch };
        operationsByHost.set(this.host, this.operation);
      }
      if (!this.operation) await this.reconcileSavedTools();
      if (this.operation) { this.statusChecksRemaining = 12; void this.checkApplication(); }
      else { this.watchApplication(); if (this.intentDiscoveryPending) this.scheduleStatusCheck(); }
    } catch { this.error = "Configuration could not be loaded. Check administrator access and Gateway connection."; }
    finally { this.busy = false; this.render(); }
  }
  private documents?: DocumentDraft;
  private closeDocuments() {
    clearTimeout(this.documents?.timer);
    this.documents = undefined;
  }
  private openDocuments() {
    this.closeDocuments();
    if (!this.authorized || !this.snapshot || this.disposed || this.signal.aborted) return;
    const saved = savedDocuments(this.snapshot);
    let sameAccount = true;
    try { sameAccount = localStorage.getItem(sameAccountKey(this.host.basePath)) !== "false"; }
    catch { /* Optional host storage. A preference never authorizes an action. */ }
    this.documents = {
      stage: 0, baseHash: this.snapshot.hash, sameAccount, image: saved?.image ?? "",
      agents: new Set(saved?.agents), launcher: saved ? saved.launcher ?? "hardened" : "packaged",
    };
    if (saved) void this.checkDocuments(this.documents);
  }
  private viewingDocuments(draft: DocumentDraft) {
    return this.documents === draft && this.authorized && !this.disposed && !this.signal.aborted;
  }
  private async checkDocuments(draft: DocumentDraft, action: "status" | "install" | "verify" = "status") {
    if (!this.viewingDocuments(draft) || draft.checking) return;
    if (action !== "status") {
      if (this.dirty || this.statusInFlight || this.authBusy || this.authState === "pending") return;
      if (!draft.sameAccount || !draft.status?.supported || draft.status.state === "running" || this.locked) return;
      if (action === "verify" && !imageId.test(draft.image)) return;
      if (!this.confirmDocuments(action === "install" ? "documents.confirmBuild" : "documents.confirmVerify")) return;
      draft.requested = action;
    }
    clearTimeout(draft.timer);
    draft.checking = true; draft.error = draft.notice = undefined;
    this.render();
    try {
      const status = await this.read<DocumentSetup>(setupMethod, action === "status" ? { action }
        : action === "install" ? { action, confirm: true } : { action, confirm: true, image: draft.image });
      if (!this.viewingDocuments(draft)) return;
      draft.status = status;
      if (status.state === "running") {
        draft.timer = setTimeout(() => void this.checkDocuments(draft), 2000);
      } else {
        if (status.state === "ready" && status.image && imageId.test(status.image)) {
          if (draft.requested === "install" || !draft.image) draft.image = status.image;
          else if (draft.requested === "verify" && draft.image !== status.image) draft.error = "documents.verifyAgain";
        }
        // A failed previous image job does not invalidate the current host check.
        if (draft.stage === 1 && status.supported) {
          draft.stage = 2;
          draft.focusHeading = true;
        }
        if (draft.stage === 2 && draft.requested && workspaceReady(status, draft)) {
          draft.stage = 3;
          draft.focusHeading = true;
        }
        draft.requested = undefined;
      }
    } catch {
      draft.requested = undefined;
      draft.status = undefined;
    } finally {
      draft.checking = false;
      if (this.viewingDocuments(draft)) this.render();
    }
  }
  private async patchDocuments(draft: DocumentDraft, baseHash: string, payload: unknown, replacePaths: string[]) {
    try {
      await this.read("config.patch", { raw: JSON.stringify(payload), baseHash, replacePaths, response: "summary", note: "Microsoft Graph document runtime" });
    } catch (error) {
      if (isPreCommitRejection(error)) throw error;
      // A disconnect can follow a commit. Observe once; never replay the patch.
    }
    if (!this.viewingDocuments(draft)) return;
    return this.read<ConfigSnapshot>("config.get");
  }
  private confirmDocuments(action: string) {
    return window.confirm(localize(action) + "\n\n" + localize("documents.attest"));
  }
  private async saveDocuments(draft: DocumentDraft, disable: boolean) {
    if (!this.viewingDocuments(draft) || !this.snapshot || this.locked || this.dirty || this.statusInFlight
      || this.authBusy || this.authState === "pending" || draft.checking) return;
    if (!disable && !readyForDocuments(draft.status, draft)) return;
    if (disable ? !window.confirm(localize("documents.confirmDisable")) : !this.confirmDocuments("documents.confirmSave")) return;
    const agents = disable ? [] : [...draft.agents];
    const runtime: DocumentRuntime | null = disable ? null : {
      trustedDedicatedHost: true, agents, launcher: draft.launcher, image: draft.image,
    };
    let runtimeSaved = false;
    const accept = (snapshot: ConfigSnapshot) => {
      this.snapshot = snapshot;
      draft.baseHash = snapshot.hash;
      draft.agents = new Set(agents);
      draft.stage = 0;
      draft.focusHeading = true;
      if (disable) {
        draft.launcher = "packaged";
        draft.query = "";
      }
    };
    this.busy = true; draft.error = draft.notice = undefined; this.render();
    try {
      const fresh = await this.read<ConfigSnapshot>("config.get");
      if (!this.viewingDocuments(draft)) return;
      if (!fresh.hash || fresh.hash !== draft.baseHash) {
        draft.error = "Configuration changed since this draft loaded. Reload and reapply your changes."; return;
      }
      if (agents.some(agent => !documentAgent.test(agent) || !this.host.agents.rows.some(row => row.id === agent))) {
        draft.error = "documents.toolsBlocked"; return;
      }
      let plan: ReturnType<typeof documentExposure>;
      try { plan = documentExposure(fresh, agents); }
      catch { draft.error = "documents.toolsBlocked"; return; }
      if (runtime) {
        try { draft.status = await this.read<DocumentSetup>(setupMethod, { action: "status" }); }
        catch { draft.status = undefined; draft.error = "documents.unavailable"; return; }
        if (!this.viewingDocuments(draft)) return;
        if (draft.status.state === "running") {
          draft.timer = setTimeout(() => void this.checkDocuments(draft), 2000);
          return;
        }
        if (!readyForDocuments(draft.status, draft)) { draft.error = "documents.verifyAgain"; return; }
      }
      // config.get may omit the authored $include. Never combine plugins
      // and agents: persist the runtime gate before exposing any new tool.
      let after = fresh;
      if (!matchesDocuments(fresh, runtime)) {
        const updated = await this.patchDocuments(draft, fresh.hash,
          { plugins: { entries: { [id]: { config: { documentRuntime: runtime } } } } },
          savedDocuments(fresh) ? [`plugins.entries.${id}.config.documentRuntime.agents`] : []);
        if (!updated || !this.viewingDocuments(draft)) return;
        if (!updated.hash || !matchesDocuments(updated, runtime)) { draft.error = "documents.unconfirmed"; return; }
        after = updated;
        accept(updated);
        runtimeSaved = true;
        // Replan from the verified revision, including concurrent edits and denies.
        plan = documentExposure(updated, agents);
      }
      if (Object.keys(plan.patch).length) {
        const replacePaths = Object.entries(plan.expected)
          .filter(([agent, entry]) => Array.isArray(after.config.agents?.entries?.[agent]?.tools?.[entry.key]))
          .map(([agent, entry]) => `agents.entries.${agent}.tools.${entry.key}`);
        const updated = await this.patchDocuments(draft, after.hash, { agents: { entries: plan.patch } }, replacePaths);
        if (!updated || !this.viewingDocuments(draft)) return;
        if (!updated.hash || !matchesDocuments(updated, runtime)
          || !oneDriveToolExposureSaved(updated.config.agents?.entries, plan.expected)
          || Object.keys(documentExposure(updated, agents).patch).length) {
          draft.error = "documents.unconfirmed"; return;
        }
        accept(updated);
      }
      draft.query = "";
      draft.notice = "documents.saved";
    } catch (error) {
      draft.error = runtimeSaved ? "documents.partial" : isPreCommitRejection(error) ? "documents.rejected" : "documents.unconfirmed";
    }
    finally { this.busy = false; this.render(); }
  }
  private documentStorage(storage: DocumentSetup["storage"]) {
    const section = el("section", "mg-section mg-doc-block");
    const metrics = el("dl", "mg-doc-grid");
    const locale = currentLocale();
    const unknown = localize("documents.unknown");
    const bytes = (value?: number | null) => {
      if (value == null || !Number.isFinite(value) || value < 0) return unknown;
      const units = ["B", "KiB", "MiB", "GiB", "TiB"];
      let index = 0;
      while (value >= 1024 && index < units.length - 1) { value /= 1024; index++; }
      return new Intl.NumberFormat(locale, { maximumFractionDigits: 1 }).format(value) + " " + units[index];
    };
    const last = storage?.lastSuccessAt;
    const date = last != null && last >= 0 ? new Date(last) : undefined;
    const metric = (key: string, value: string) => {
      const row = el("div", "mg-doc-tile");
      append(row, el("dt", "mg-hint", key), el("dd", "", value));
      append(metrics, row);
    };
    const usage = el("dl", "mg-doc-row mg-doc-usage");
    append(usage, el("dt", "", "documents.storage"), el("dd", "", bytes(storage?.usedBytes)));
    const history = el("details");
    append(history, el("summary", "", "documents.cleanup"), metrics);
    metric("documents.reclaimed", bytes(storage?.reclaimedBytes));
    metric("documents.last", date && Number.isFinite(date.getTime())
      ? new Intl.DateTimeFormat(locale, { dateStyle: "medium", timeStyle: "short" }).format(date)
      : localize("documents.noRecord"));
    append(section, usage, el("small", "mg-hint", "documents.retention"), history);
    return section;
  }
  private renderDocuments(body: HTMLElement) {
    const draft = this.documents;
    if (!draft || !this.snapshot) return;
    const saved = savedDocuments(this.snapshot);
    const status = draft.status;
    const running = status?.state === "running" || !!draft.checking;
    const applied = this.snapshot.configRevisionHash && this.snapshot.configRevisionHash === this.snapshot.appliedConfigHash;
    const blocked = this.dirty || this.statusInFlight || this.authBusy || this.authState === "pending";
    const display = agentLabels(this.host.agents.rows, saved?.agents);
    const roster = (ids: string[]) => {
      const list = el("ul", "mg-doc-roster");
      for (const id of ids) {
        const item = el("li", "mg-doc-badge");
        item.textContent = display(id);
        append(list, item);
      }
      return list;
    };
    const stage = draft.stage;
    const root = el("div", "mg-documents");
    append(body, root);
    const heading = el("h1", "mg-page-title", saved ? "documents.title"
      : ["documents.welcome", "documents.prerequisites", "documents.start", "documents.choose"][stage]);
    heading.tabIndex = -1;
    const go = (step: DocumentDraft["stage"]) => {
      draft.stage = step;
      draft.focusHeading = true;
      if (step === 1) void this.checkDocuments(draft);
      else this.render();
    };
    const back = this.action("documents.back", () => {
      go(stage === 3 ? 2 : 0);
    }, "ghost");
    back.disabled = running;
    const disable = this.action("documents.disable", () => void this.saveDocuments(draft, true), "danger");
    disable.disabled = blocked || running;
    if (blocked || (this.locked && !this.busy)) append(root, el("p", "mg-warning", "documents.finish"));

    if (!saved && !stage) {
      const hero = el("section", "mg-doc-hero");
      const examples = el("div", "mg-doc-examples");
      for (const [kind, mark] of [["Excel", "X"], ["Word", "W"], ["PDF", "PDF"], ["PowerPoint", "P"]]) {
        const card = el("div", "mg-doc-card");
        const icon = el("span", "mg-doc-icon mg-doc-" + kind, mark);
        icon.setAttribute("aria-hidden", "true");
        const copy = el("div");
        append(copy, el("strong", "", kind), el("p", "mg-hint", "documents." + kind));
        append(card, icon, copy);
        append(examples, card);
      }
      append(hero, heading, el("p", "mg-doc-subtitle", "documents.subtitle"), examples,
        this.action("documents.begin", () => go(1), "primary"), el("small", "mg-hint", "documents.steps"));
      append(root, hero);
      if (Object.keys(documentExposure(this.snapshot, []).patch).length) append(root, disable);
      if (draft.notice || draft.error) append(root, el("p", "mg-hint", "documents.off"));
      if (!applied) append(root, el("p", "mg-hint", "documents.pending"));
    } else if (!saved) {
      if (stage > 1) {
        const progress = el("div", "mg-doc-progress");
        for (let i = 1; i <= 2; i++) append(progress, el("span", i < stage ? "filled" : ""));
        append(root, progress, el("small", "mg-hint", format("documents.step", { step: String(stage - 1) })));
      }
      append(root, heading);
    } else append(root, heading);

    const verified = status?.supported && status.state === "ready" && !!status.image && imageId.test(status.image);
    const matches = verified && status.image === draft.image;
    const problem = status?.reason && Object.hasOwn(documentProblems, status.reason) ? documentProblems[status.reason] : undefined;
    const failed = !running && (!status?.supported || status.state === "error");
    const result = el("p", failed ? "mg-warning" : "");
    result.setAttribute("role", "status");
    result.textContent = localize(running ? (draft.requested === "install" ? "documents.building" : "documents.running")
      : !status ? "documents.unavailable" : !status.supported ? problem ?? "documents.unsupported"
      : status.state === "error" ? problem ?? "documents.failed"
      : stage === 1 ? "documents.supported" : matches ? "documents.ready" : saved || verified ? "documents.notVerified" : "documents.idle");
    const retry = this.action("documents.retry", () => void this.checkDocuments(draft));
    retry.disabled = running;
    const instructions = el("details");
    append(instructions, el("summary", "", "documents.instructions"), el("p", "mg-hint", "documents.guide"));
    const technical = el("details");
    append(technical, el("summary", "", "documents.technical"));
    if (status?.reason && /^[a-zA-Z0-9_.:-]{1,100}$/.test(status.reason))
      append(technical, el("code", "", format("Fehlercode: {code}", { code: status.reason })));
    if (status?.version) append(technical, el("small", "mg-hint", format("documents.version", { version: status.version })));

    if (!saved && stage === 1) {
      const system = el("section", "mg-section mg-doc-block");
      append(system, result);
      const nav = el("div", "mg-doc-actions");
      append(nav, back);
      if (failed) {
        append(system, instructions);
        if (technical.childElementCount > 1) append(system, technical);
        append(nav, retry);
      }
      append(root, system, nav);
    }
    const advanced = el("details", saved ? "mg-section mg-doc-editor" : "mg-doc-editor");
    const editing = stage === 3;
    const runtimeChanged = saved && (saved.image !== draft.image || (saved.launcher ?? "hardened") !== draft.launcher);
    let repair = false;
    if (saved) {
      try { repair = !!Object.keys(documentExposure(this.snapshot, saved.agents).patch).length; }
      catch { append(root, el("p", "mg-warning", "documents.toolsBlocked")); }
    }
    const changed = !saved || runtimeChanged || repair || saved.agents.length !== draft.agents.size
      || saved.agents.some(agent => !draft.agents.has(agent));
    const preferencePanel = () => {
      const panel = el("div", "mg-doc-block");
      const preference = this.checkbox(panel, "documents.trust", draft.sameAccount, value => {
        draft.sameAccount = value;
        try { localStorage.setItem(sameAccountKey(this.host.basePath), String(value)); }
        catch { /* Keep the choice in this view if host storage is unavailable. */ }
        this.render();
      });
      preference.disabled = running;
      append(panel, el("small", "mg-hint", "documents.recommended"));
      if (!draft.sameAccount) append(panel, el("small", "mg-warning", "documents.paused"));
      const why = el("details");
      append(why, el("summary", "", "documents.why"), el("p", "mg-hint", "documents.unsure"), el("small", "mg-hint", "documents.exec"));
      append(panel, why);
      return panel;
    };
    if (saved || stage === 2) {
      const workspace = el("section", "mg-section mg-doc-block");
      if (saved) {
        const active = applied && this.pluginEnabled;
        const row = el("div", "mg-doc-row");
        append(row, el("h3", "", "documents.runtime"),
          el("span", "mg-doc-badge" + (active ? " applied" : ""), active ? "documents.active" : "documents.waiting"));
        append(workspace, row);
        if (!active) append(workspace, el("small", "mg-hint", "documents.pending"));
        append(workspace, el("small", "mg-hint", "documents.untested"));
        if (!editing) {
          const agents = el("div", "mg-doc-row");
          const edit = this.action("documents.edit", () => {
            draft.notice = undefined;
            go(3);
          }, "primary");
          edit.disabled = running;
          append(agents, el("h3", "", "documents.configured"),
            el("span", "mg-doc-badge", format("documents.count", { count: String(saved.agents.length) })));
          append(workspace, agents, roster(saved.agents));
          if (repair) append(workspace, el("p", "mg-warning", "documents.repair"));
          if (runtimeChanged) append(workspace, el("p", "mg-warning", "documents.changed"));
          append(workspace, edit);
        }
      } else append(workspace, el("strong", "", "documents.prepare"));
      if (failed || running || (!saved && status?.state !== "idle")) append(workspace, result);
      if (failed) {
        append(workspace, instructions);
        if (technical.childElementCount > 1) append(workspace, technical);
      }
      if (failed) append(workspace, retry);
      if (saved && editing && draft.image !== saved.image && matches) append(workspace, el("p", "mg-hint", "documents.newImage"));
      if (draft.launcher === "hardened" && !status?.hardenedAvailable) append(workspace, el("p", "mg-warning", "documents.hardenedMissing"));
      if (!saved && status?.supported) append(workspace, preferencePanel());
      const install = this.action("documents.build", () => void this.checkDocuments(draft, "install"), saved ? "secondary" : "primary");
      install.disabled = blocked || running || !draft.sameAccount || !status?.supported;
      const verify = this.action(saved ? "documents.test" : "documents.verify", () => void this.checkDocuments(draft, "verify"));
      verify.disabled = install.disabled || !imageId.test(draft.image);
      append(advanced, el("summary", "", saved ? "documents.details" : "documents.manual"));
      const settings = el("details", "mg-doc-group");
      append(settings, el("summary", "", "documents.overrides"));
      if (saved && saved.image !== draft.image) append(settings, el("small", "mg-hint", "documents.savedImage"), el("code", "", saved.image));
      if (verified && status.image !== saved?.image && status.image !== draft.image)
        append(settings, el("small", "mg-hint", "documents.checkedImage"), el("code", "", status.image));
      const image = this.field(settings, "documents.image", draft.image, value => {
        draft.image = value; this.render();
      }, "documents.idHint");
      image.disabled = running;
      const label = el("label", "mg-field", "documents.launcher");
      const launcher = el("select");
      launcher.disabled = running;
      for (const kind of ["packaged", "hardened"] as const) {
        const option = el("option", "", "documents." + kind);
        option.value = kind; option.selected = kind === draft.launcher; append(launcher, option);
      }
      launcher.addEventListener("change", () => { draft.launcher = launcher.value === "packaged" ? "packaged" : "hardened"; this.render(); });
      append(label, launcher); append(settings, label);
      if (saved) {
        const diagnosis = el("section", "mg-doc-group mg-doc-block");
        append(diagnosis, el("h3", "", "documents.diagnosis"));
        if (!running && !failed) append(diagnosis, result);
        if (!failed && status?.version) append(diagnosis, el("small", "mg-hint", format("documents.version", { version: status.version })));
        append(diagnosis, el("small", "mg-hint", "documents.testHint"), verify);
        const maintenance = el("section", "mg-doc-group mg-doc-block");
        append(maintenance, el("h3", "", "documents.maintenance"));
        if (status?.supported && (!editing || !changed)) append(maintenance, preferencePanel());
        append(maintenance, install);
        const danger = el("section", "mg-doc-group mg-doc-danger mg-doc-block");
        append(danger, el("h3", "", "documents.danger"), el("small", "mg-hint", "documents.disableHint"), disable);
        append(advanced, diagnosis, maintenance, settings, danger);
      } else {
        append(advanced, settings, verify, el("small", "mg-hint", "documents.testHint"));
        append(workspace, advanced);
        const nav = el("div", "mg-doc-actions");
        append(nav, back, install);
        if (matches) {
          const next = this.action("documents.next", () => go(3), "primary");
          next.disabled = blocked || running || !workspaceReady(status, draft);
          append(nav, next);
        }
        append(workspace, nav);
      }
      append(root, workspace);
    }
    if (editing) {
      const access = el("section", "mg-section mg-doc-block");
      const row = el("div", "mg-doc-row");
      append(row, el("h3", "", saved ? "documents.agents" : "documents.available"),
        el("span", "mg-doc-badge", format("documents.count", { count: String(draft.agents.size) })));
      if (!saved) append(access, result, el("small", "mg-hint", "documents.off"));
      append(access, row, el("small", "mg-hint", "documents.policy"));
      const list = el("div", "mg-doc-list");
      const configured = this.host.agents.rows.map(row => row.id).filter(agent => documentAgent.test(agent)
        && Object.hasOwn(this.snapshot!.config.agents?.entries ?? {}, agent));
      const search = this.field(access, "documents.search", draft.query ?? "", value => {
        draft.query = value; this.render();
      });
      search.type = "search";
      for (const agent of new Set([...configured, ...draft.agents])) {
        if (![display(agent), agent].some(value => value.toLowerCase().includes(search.value.trim().toLowerCase()))) continue;
        const input = this.checkbox(list, "", draft.agents.has(agent), checked => {
          if (checked) draft.agents.add(agent); else draft.agents.delete(agent);
          this.render();
        });
        const identity = input.nextElementSibling!;
        identity.textContent = display(agent);
        const avatar = el("b", "mg-doc-avatar");
        avatar.setAttribute("aria-hidden", "true");
        avatar.textContent = display(agent).split(/[\s_-]+/).slice(0, 2).map(word => word[0]).join("").toUpperCase();
        identity.before(avatar);
        input.dataset.focusKey = "document-" + agent;
      }
      if (!list.childElementCount) append(list, el("p", "mg-hint", configured.length ? "documents.noMatch" : "Keine Agenten gefunden."));
      const review = el("div", "mg-doc-tile");
      review.setAttribute("role", "status");
      append(review, el("span", "mg-hint", "documents.after"), draft.agents.size ? roster([...draft.agents]) : el("span", "", "documents.select"));
      const added = [...draft.agents].filter(agent => !saved?.agents.includes(agent));
      const removed = saved?.agents.filter(agent => !draft.agents.has(agent));
      if (saved && added.length) append(review, el("span", "mg-hint", "documents.added"), roster(added));
      if (removed?.length) append(review, el("span", "mg-hint", "documents.removed"), roster(removed));
      if (runtimeChanged)
        append(review, el("p", "mg-warning", "documents.changed"));
      if (saved && repair) append(review, el("p", "mg-warning", "documents.repair"));
      if (saved && changed && status?.supported) append(review, preferencePanel());
      if (changed && (!matches || (draft.launcher === "hardened" && !status?.hardenedAvailable)))
        append(review, el("small", "mg-hint", saved ? "documents.reviewHint" : "documents.verifyAgain"));
      const save = this.action(saved ? "documents.enable" : "documents.complete", () => void this.saveDocuments(draft, false), "primary");
      save.disabled = !changed || blocked || running || !readyForDocuments(status, draft);
      const actions = el("div", "mg-doc-actions");
      if (saved) {
        const discard = this.action("documents.discard", () => {
          draft.agents = new Set(saved.agents);
          draft.image = saved.image;
          draft.launcher = saved.launcher ?? "hardened";
          draft.query = "";
          draft.error = draft.notice = undefined;
          go(0);
        });
        discard.disabled = running;
        append(actions, discard);
      } else append(actions, back);
      if (changed) append(actions, save);
      append(access, list, review, actions);
      append(root, access);
    }
    if (saved) append(root, this.documentStorage(status?.storage), advanced);
    if (draft.error || draft.notice) {
      const message = el("p", draft.error ? "mg-error" : "mg-success", draft.error ?? draft.notice);
      message.setAttribute("role", draft.error ? "alert" : "status");
      heading.after(message);
    }
  }
  private render() {
    for (const [key, state] of this.searchSwitches) {
      if (!state.eligible()) this.searchSwitches.delete(key);
    }
    if (this.searchPanel && !this.searchPanel.eligible()) this.closeSearchPanel();
    if (this.disposed || this.signal.aborted) return;
    setLocale(this.host.locale);
    if (this.dirty && this.operation?.phase === "applied") { operationsByHost.delete(this.host); this.operation = undefined; }
    const main = el("main", "mg-ui"); main.dir = isRtl() ? "rtl" : "ltr"; const header = el("header", "mg-header");
    append(header, el("strong", "", "Microsoft Graph"));
    append(main, header);
    if (!this.host.connection.connected) { append(main, el("p", "mg-message", this.operation ? "Verbindung unterbrochen. Der Status wird nach Wiederverbindung geprüft." : "Verbinde dich mit dem Gateway, um die Regeln zu bearbeiten.")); this.container.replaceChildren(main); return; }
    if (!this.host.connection.canAdmin) { append(main, el("p", "mg-message", "Zum Anzeigen und Ändern dieser Regeln brauchst du Administratorrechte.")); this.container.replaceChildren(main); return; }
    if (!this.snapshot) { append(main, el("p", "mg-message", this.error || "Regeln werden geladen…")); this.container.replaceChildren(main); return; }
    const shell = el("div", "mg-shell");
    const content = el("div", "mg-content");
    const rail = el("nav", "mg-steps"); rail.setAttribute("aria-label", "Microsoft Graph");
    const pages = [
      ["Übersicht", 4, "Verbindung und freigegebene Dienste auf einen Blick."],
      ["Konten", 5, "Microsoft-Konten verbinden und verwalten."],
      ["Agent-Zugriff", 1, "Festlegen, welche Dienste und Ordner der ausgewählte Agent nutzen darf."],
      ["OneDrive-Ordner", 6, "Ordner freigeben und die Rechte je Agent verwalten."],
      ["documents.title", 7, "documents.intro"],
      ["Freigaberegeln", 2, "Festlegen, wann OpenClaw vor einer Aktion nachfragen soll."],
    ] as const;
    for (const [name, index] of pages) {
      const tab = this.action(name, () => {
        if (index !== this.step) this.closeDocuments();
        this.step = index;
        if (index === 7 && !this.documents) this.openDocuments();
        this.render();
      }, index === this.step ? "active" : "ghost");
      if (index === 7) tab.classList.add("mg-doc-tab");
      tab.disabled = this.locked;
      if (index === this.step) tab.setAttribute("aria-current", "page");
      append(rail, tab);
    }
    append(shell, rail, content); append(main, shell);
    const account = el("div", "mg-account-context");
    const accountLabel = el("label", "mg-account-label", "Microsoft-Konto");
    const accountStatus = this.credential?.result === "valid" && !this.credential.missingScopes?.length ? "Microsoft-Konto verbunden"
      : this.credential?.result === "missing" ? "Kein Microsoft-Konto verbunden" : "Microsoft-Kontostatus nicht bestätigt";
    const selector = el("select", "mg-account-select");
    selector.setAttribute("aria-label", localize("Microsoft-Konto"));
    accountLabel.append(selector);
    for (const [index, optionId] of this.accountOptions.entries()) {
      const option = el("option"); option.textContent = this.accountLabel(optionId);
      option.value = String(index); option.selected = optionId === this.accountId;
      append(selector, option);
    }
    selector.disabled = this.locked || this.authBusy || this.authState === "pending" || this.statusInFlight;
    selector.addEventListener("change", () => void this.switchAccount(this.accountOptions[Number(selector.value)]));
    append(account, accountLabel, el("span", "mg-hint", accountStatus));
    const pageHeader = el("header", "mg-page-header");
    const [pageTitle, , pageIntro] = pages.find(([, index]) => index === this.step)
      ?? ["Änderungen prüfen", 3, "Änderungen für das ausgewählte Konto vor dem Speichern kontrollieren."];
    append(pageHeader, el("h1", "mg-page-title", pageTitle), el("p", "mg-page-intro", pageIntro));
    if (this.step !== 7) { append(pageHeader, account); append(content, pageHeader); }
    if (this.included && (this.dirty || !!this.error)) append(content, el("p", "mg-banner", format("Konfigurationsquelle: {name}. Änderungen werden beim Speichern in diese Datei geschrieben.", { name: this.includeName.slice(this.includeName.indexOf(":") + 1) })));
    if (this.step !== 7) this.renderSaveStatus(content);
    const body = el("section", "mg-body");
    if (this.step === 7) this.renderDocuments(body);
    else if (this.step === 4) this.renderOverview(body);
    else if (this.step === 1) this.renderServices(body);
    else if (this.step === 6) this.renderOneDrive(body);
    else if (this.step === 2) this.renderApprovals(body);
    else if (this.step === 3) this.renderReview(body);
    else this.renderAccounts(body);
    append(content, body);
    if (this.step !== 7 && this.error) append(content, el("p", "mg-error", this.error)); if (this.step !== 7 && this.success && !this.operation?.accountActivation) append(content, el("p", "mg-success", this.success));
    const footer = el("footer", "mg-footer"); append(footer, el("span", "mg-dirty", this.dirty ? "Ungespeicherte Änderungen" : "Keine ungespeicherten Änderungen"));
    if (this.dirty) append(footer, this.action("Änderungen verwerfen", () => { if (window.confirm(localize("Alle ungespeicherten Änderungen verwerfen?"))) { this.policy = clone(this.initial!); this.error = ""; this.success = ""; this.render(); } }, "ghost"));
    if (this.step !== 3 && (this.step !== 5 || this.dirty)) append(footer, this.action("Änderungen prüfen", () => { this.step = 3; this.render(); void this.validate(); }, "primary"));
    if (this.step === 3) {
      append(footer, this.action("Zurück zum Zugriff", () => { this.step = 1; this.render(); }));
      if (!this.dirty && this.accountId !== undefined) append(footer, this.action("Zu den Konten", () => { this.step = 5; this.render(); }, "primary"));
    }
    if (this.step === 3 && this.dirty) { const save = this.action(this.operation?.phase === "validating" || this.operation?.phase === "saving" ? "Speichert …" : "Speichern und anwenden", () => { void this.save(); }, "primary"); save.disabled = this.authBusy || this.authState === "pending"; append(footer, save); }
    if (this.step === 3 && this.dirty && !this.operation) append(footer, el("p", "mg-save-hint", "Wir speichern die Regeln und wenden sie automatisch an. Die Verbindung kann dabei kurz unterbrochen werden."));
    if (this.operation && !["failed", "applied"].includes(this.operation.phase)) {
      const saving = ["validating", "saving"].includes(this.operation.phase);
      append(footer, el("span", "mg-footer-status", saving ? "Speichert …" : this.operation.phase === "applying" ? "Wendet an …" : "Status noch nicht bestätigt"));
      if (["pending", "unknown", "conflict"].includes(this.operation.phase)) this.appendStatusButton(footer);
    }
    if (this.step !== 7 && (this.step !== 5 || this.dirty || this.operation)) append(content, footer);
    main.setAttribute("aria-busy", String(this.busy || this.operation?.phase === "saving" || this.operation?.phase === "applying"));
    if (this.locked) for (const control of main.querySelectorAll<HTMLButtonElement | HTMLInputElement | HTMLSelectElement>("button:not([data-safe-status]), input, select, textarea")) control.disabled = true;
    const focused = this.container.contains(document.activeElement) ? (document.activeElement as HTMLElement) : undefined;
    const controls = [...this.container.querySelectorAll<HTMLElement>("button, input, select, textarea, summary, [tabindex]")];
    const focusIndex = focused ? controls.indexOf(focused) : -1;
    const focusText = focused?.textContent;
    const focusLabel = focused?.closest("label")?.textContent;
    const selection = focused instanceof HTMLInputElement ? [focused.selectionStart, focused.selectionEnd] : undefined;
    // Background status/update renders must not collapse reading context.
    const disclosureKey = (node: HTMLDetailsElement) => node.querySelector("summary")?.textContent ?? "";
    for (const details of this.container.querySelectorAll("details")) this.disclosureState.set(disclosureKey(details), details.open);
    for (const details of main.querySelectorAll("details")) details.open = this.disclosureState.get(disclosureKey(details)) ?? details.open;
    const scrollTop = this.container.scrollTop;
    this.container.replaceChildren(main);
    this.container.scrollTop = scrollTop;
    if (!this.locked && this.instructionsHelpRoot) {
      const panel = [...main.querySelectorAll<HTMLElement>(".mg-instructions-help")].find(node => node.dataset.root === this.instructionsHelpRoot);
      if (panel) { panel.showPopover({ source: main.querySelector<HTMLElement>(`[aria-controls="${panel.id}"]`) ?? undefined }); this.positionInstructionsHelp(); }
      else this.instructionsHelpRoot = undefined;
    }
    if (this.step === 1 && this.credential?.result !== "quarantined" && this.calendarCatalogState === "idle" && !this.calendarLoadScheduled) {
      this.calendarLoadScheduled = true;
      queueMicrotask(() => { this.calendarLoadScheduled = false; if (this.step === 1 && this.credential?.result !== "quarantined" && this.calendarCatalogState === "idle" && !this.disposed) void this.loadCalendars(); });
    }
    if (this.step === 7 && this.documents?.focusHeading && !this.busy) {
      this.documents.focusHeading = false;
      main.querySelector<HTMLElement>(".mg-documents h1")?.focus();
    } else if (focused) {
      const candidates = [...main.querySelectorAll<HTMLElement>("button, input, select, textarea, summary, [tabindex]")];
      const replacement = (focused.dataset.focusKey ? candidates.find(node => node.dataset.focusKey === focused.dataset.focusKey) : undefined) ?? candidates.find(node => node.tagName === focused.tagName && (focusLabel ? node.closest("label")?.textContent === focusLabel : node.textContent === focusText)) ?? candidates[focusIndex];
      if (replacement && !(replacement as HTMLButtonElement).disabled) { replacement.focus({ preventScroll: true }); if (selection && replacement instanceof HTMLInputElement && selection[0] !== null && selection[1] !== null) try { replacement.setSelectionRange(selection[0]!, selection[1]!); } catch { /* Checkbox inputs have no selection. */ } }
      else if (this.operation) main.querySelector<HTMLElement>(".mg-save-status")?.focus({ preventScroll: true });
    }

  }
  private async applySavedPolicy() {
    const operation = this.operation;
    if (!operation || !operation.issued || !operation.settled || operation.reloadPending || !["applying", "pending"].includes(operation.phase) || !this.authorized || this.disposed) return;
    if (operation.accountActivation && operation.phase !== "pending") return;
    operation.reloadPending = true; operation.reloadAttempted = true; operation.applicationFailed = false; operation.phase = "applying"; this.render();
    try {
      // Recheck the exact target. Do not rewrite config (including SecretRefs),
      // force a restart, or interrupt admitted work to make the badge green.
      const [fresh, active] = await Promise.all([
        this.read<ConfigSnapshot>("config.get"),
        operation.accountActivation ? this.readActivePolicy() : undefined,
      ]);
      if (this.disposed || this.signal.aborted || !this.authorized || this.operation !== operation) return;
      const savedPolicy = policyAt(fresh.config?.plugins?.entries?.[id]?.config, this.accountId);
      if ((operation.accountActivation && !savedPolicy) || canonicalPolicy(savedPolicy) !== canonicalPolicy(operation.target)) { operation.phase = "conflict"; return; }
      if (operation.accountActivation && (active?.hash === operation.targetHash || this.applicationStatus === "applied")) return;
      const result = await this.host.request<{ ok?: boolean; restartRequired?: boolean }>("plugins.reload", { plugins: [{ pluginId: id }], waitForDrain: true });
      if (!result.ok || result.restartRequired) { operation.applicationFailed = true; operation.phase = "pending"; }
    } catch { operation.applicationFailed = true; operation.phase = "pending"; }
    finally {
      operation.reloadPending = false;
      if (operation.phase === "applying") operation.phase = "pending";
      if (!this.disposed && this.operation === operation) { this.watchApplication(); await this.checkApplication(); this.render(); }
    }
  }
  private appendStatusButton(parent: HTMLElement) {
    const check = button(this.operation?.phase === "unknown" ? "Speicherstatus prüfen" : "Status prüfen", () => { void this.checkApplication(); });
    check.dataset.safeStatus = "true"; check.disabled = this.statusInFlight || !this.authorized; append(parent, check);
  }
  private get toolDrift() {
    return this.initial && this.snapshot ? planPolicyToolReconciliation(this.initial, this.snapshot.config.agents?.entries, this.snapshot.config.tools?.deny, this.accountOptions.some(account => account !== undefined)).drift : {};
  }
  private get selectedServiceToolsMissing() { return Object.keys(this.toolDrift).length > 0; }
  private async reconcileSavedTools() {
    if (!this.reconciliationSupported || !this.authorized || this.disposed || this.signal.aborted || this.dirty || !this.initial || !this.snapshot || this.intentDiscoveryPending
      || this.applicationStatus !== "applied" || !this.activeProofAvailable || this.activePolicyHash !== this.savedPolicyHash
      || this.operation && this.operation.phase !== "applied") return;
    const plan = planPolicyToolReconciliation(this.initial, this.snapshot.config.agents?.entries, this.snapshot.config.tools?.deny, this.accountOptions.some(account => account !== undefined));
    const explicitSkills = Object.values(this.snapshot.config.agents?.entries ?? {}).some(entry => entry.skills?.length);
    if (!Object.keys(plan.patch).length && !explicitSkills) return;
    // Bind a single attempt to the complete observed config revision. A lost
    // reply is observed, never retried, and another tab must win the same CAS.
    const attempt = this.snapshot.hash;
    if (this.reconciliationAttempt === attempt) return;
    this.reconciliationAttempt = attempt; this.reconciliationPaused = false;
    const epoch = this.statusEpoch;
    let claimed: { record: ActivationIntent; patch: typeof plan.patch; expected: typeof plan.expected; baseHash: string } | null;
    try { claimed = await this.read("microsoft-graph.configuration.activation", { action: "reconcile", baseHash: attempt }); }
    catch { this.reconciliationPaused = true; this.intentDiscoveryPending = true; this.scheduleStatusCheck(); return; } // A lost claim may already be durable. Discover, never replay.
    if (!claimed || epoch !== this.statusEpoch || !this.authorized || this.disposed || this.signal.aborted || this.dirty) return;
    this.stopStatusChecks(); this.statusEpoch++;
    const target = clone(this.initial);
    const operation: SaveOperation = { intent: claimed.record, target, baseline: clone(target), targetHash: this.savedPolicyHash, toolExposure: claimed.expected,
      phase: "saving", issued: false, settled: false, epoch: this.statusEpoch, splitWrite: true, policyPrepared: true, stage: "tools" };
    this.operation = operation; operationsByHost.set(this.host, operation);
    const replacements = Object.entries(claimed.expected).filter(([agent, entry]) => Array.isArray(this.snapshot!.config.agents?.entries?.[agent]?.tools?.[entry.key])).map(([agent, entry]) => `agents.entries.${agent}.tools.${entry.key}`);
    for (const [agent, patch] of Object.entries(claimed.patch)) if (patch.skills) replacements.push(`agents.entries.${agent}.skills`);
    this.dispatchWrite(operation, claimed.baseHash, { agents: { entries: claimed.patch } }, replacements);
  }
  private renderSaveStatus(main: HTMLElement) {
    const phase = this.operation?.phase;
    const missingTools = this.selectedServiceToolsMissing;
    if (!phase && this.applicationStatus === "applied" && !this.statusError && !missingTools) return;
    const status = el("section", phase === "applied" && !missingTools ? "mg-save-status mg-success" : phase === "failed" ? "mg-save-status mg-error" : "mg-save-status mg-warning");
    status.setAttribute("role", "status"); status.setAttribute("aria-live", "polite"); status.tabIndex = -1;
    let title = "Gespeichert. Aktivierung noch nicht bestätigt.";
    let detail = "Die bisherigen Regeln können noch gelten. Beim Wiederöffnen wird der Stand geprüft. Wenn die Verbindung während der Anwendung abbricht, kann ein neuer Anwendungsversuch nötig sein.";
    if (phase === "validating" || phase === "saving") { title = "Deine Änderungen werden gespeichert …"; detail = phase === "validating" ? "Zugriffe werden geprüft. Bitte warte; weitere Änderungen sind vorübergehend gesperrt." : "Bitte warte. Wir bestätigen zuerst, dass deine Änderungen gespeichert sind."; }
    else if (phase === "applying") { title = "Gespeichert. Änderungen werden jetzt angewendet …"; detail = "Die Aktivierung wird automatisch geprüft. Die bisherigen Regeln können noch gelten."; }
    else if (phase === "applied") { title = "Gespeichert und aktiv"; detail = "Die gespeicherten Microsoft-Regeln gelten jetzt. Du kannst wieder Änderungen bearbeiten."; }
    else if (phase === "unknown") { title = "Speichern noch nicht bestätigt"; detail = this.statusChecksRemaining > 0 ? "Bitte warte. Wir bestätigen zuerst, dass deine Änderungen gespeichert sind." : "Prüfung pausiert. Prüfe zuerst den Speicherstatus; wir speichern nicht erneut. Dein Entwurf bleibt in dieser Ansicht erhalten."; }
    else if (phase === "failed") { title = "Nicht gespeichert. Dein Entwurf ist noch da."; detail = "Korrigiere die Ursache und versuche es erneut."; }
    else if (phase === "conflict") { title = "Die Regeln wurden inzwischen anderswo geändert."; detail = "Dein Entwurf bleibt erhalten. Lade den aktuellen Stand neu, bevor du weitere Änderungen speicherst."; }
    if (this.operation?.intent?.state === "prepared" && ["applying", "pending"].includes(phase ?? "")) detail = "Die Regeln sind gespeichert. Wir warten auf laufende Arbeit und prüfen die Aktivierung weiter. Danach werden nur die bestätigten Agent-Tools freigeschaltet – auch nach erneutem Öffnen dieser Seite.";
    if (this.operation?.stage === "tools" && ["saving", "unknown"].includes(phase ?? "")) detail = "Die Microsoft-Regeln sind gespeichert. Die benötigten Agent-Tools werden noch angewendet; der Zugang ist noch nicht bestätigt.";
    if (phase === "unknown" && this.operation?.intent?.state === "issued") detail = "Die Regeln sind gespeichert. Der Tool-Schritt ist noch unbestätigt und wird nicht blind wiederholt. Lade bei Bedarf den aktuellen Stand und prüfe den gewünschten Zugang erneut.";
    if (this.operation?.policyPrepared && ["failed", "conflict"].includes(phase ?? "")) { title = "Regeln gespeichert. Zugang noch nicht vollständig aktiv."; detail = "Die Microsoft-Regeln sind gespeichert, aber die Agent-Tools konnten nicht freigeschaltet werden. Der Zugang ist noch nicht vollständig aktiv."; }
    if (missingTools && (!phase || phase === "applied")) {
      title = this.applicationStatus === "applied" ? "Microsoft-Regeln aktiv. Agent-Tools weichen ab." : "Regeln gespeichert. Agent-Tools weichen ab; Aktivierung nicht bestätigt.";
      detail = this.reconciliationSupported && this.applicationStatus === "applied"
        ? "Kein Speichervorgang läuft. Fehlende und überzählige Microsoft-Graph-Tools werden automatisch mit den gespeicherten Regeln abgeglichen. Explizite Sperren bleiben bestehen."
        : "Kein Speichervorgang läuft. Der automatische Tool-Abgleich ist noch nicht verfügbar oder die gespeicherten Regeln sind noch nicht nachweisbar aktiv. Prüfe den Status; explizite Sperren bleiben bestehen.";
    }
    const accountActivation = this.operation?.accountActivation && !missingTools;
    if (accountActivation && (phase === "applying" || phase === "pending")) {
      title = "Verbindung gespeichert · Aktivierung ausstehend";
      detail = phase === "applying"
        ? "Die Verbindung wird nutzbar, sobald OpenClaw das Microsoft-Graph-Plugin neu geladen hat. Laufende Aufgaben können das verzögern. Der Status wird automatisch geprüft."
        : "Die Verbindung bleibt gespeichert. Prüfe den Status oder stoße das Neuladen des Plugins erneut an. Du musst die Verbindung nicht noch einmal anlegen.";
    } else if (accountActivation && phase === "applied") {
      title = "Verbindung aktiv";
      detail = "Die Aktivierung ist bestätigt. Die Microsoft-Anmeldung ist ein separater Schritt.";
    }
    append(status, el("strong", "", title), el("p", "mg-status-detail", detail));
    if (missingTools) {
      if (this.reconciliationPaused) append(status, el("p", "mg-warning", "Automatischer Tool-Abgleich pausiert. Prüfe den Status, laufende Einrichtungsvorgänge und die Agent-Konfiguration. Ein unbestätigter Tool-Schritt wird nicht wiederholt."));
      append(status, el("p", "mg-hint", format("Ausgewählter Agent: {agent}", { agent: this.agentLabel(this.selectedAgent) })));
      for (const [agent, issue] of Object.entries(this.toolDrift)) {
        const label = this.agentLabel(agent);
        if (issue.missing.length) append(status, el("p", "mg-status-detail", format("{agent}: fehlende Tools: {tools}", { agent: label, tools: issue.missing.join(", ") })));
        if (issue.stale.length) append(status, el("p", "mg-status-detail", format("{agent}: überzählige Tools: {tools}", { agent: label, tools: issue.stale.join(", ") })));
        if (issue.blocked.length) append(status, el("p", "mg-status-detail", format("{agent}: durch Deny-Regeln gesperrt: {tools}", { agent: label, tools: issue.blocked.join(", ") })));
        if (issue.reason === "empty_allow_would_broaden_access") append(status, el("p", "mg-warning", format("{agent}: Die letzte restriktive Tool-Freigabe bleibt erhalten. Eine leere Allow-Liste würde andere Tools freigeben. Lege zuerst die gewünschte Agent-Tool-Policy fest; die Microsoft-Zugriffsregeln bleiben unverändert.", { agent: label })));
        else if (issue.reason) append(status, el("p", "mg-status-detail", format("{agent}: automatische Reparatur nicht möglich ({reason}). Agent-Konfiguration prüfen.", { agent: label, reason: issue.reason })));
      }
    }
    if (!accountActivation && this.operation?.applicationFailed && ["pending", "applying"].includes(phase ?? "")) append(status, el("p", "mg-status-detail", "Die automatische Anwendung konnte nicht abgeschlossen werden. Deine Regeln sind gespeichert; laufende Arbeit wird nicht abgebrochen."));
    if (this.operation?.reloadPending) append(status, el("p", "mg-status-detail", accountActivation
      ? "Microsoft-Graph-Plugin wird neu geladen …"
      : "Anwendung wurde angefordert. Wir prüfen, wann die gespeicherten Regeln aktiv sind."));
    if (this.statusError) append(status, el("p", "mg-status-detail", this.statusError));
    if (!phase || ["applied", "pending", "unknown", "conflict"].includes(phase) || accountActivation && phase === "applying") this.appendStatusButton(status);
    if ((phase === "pending" || phase === "applying" && !this.operation?.accountActivation) && this.operation?.settled && !this.operation.reloadPending) {
      const apply = button(this.operation.accountActivation ? "Plugin erneut laden" : "Gespeicherte Regeln anwenden", () => { void this.applySavedPolicy(); }); apply.dataset.safeStatus = "true"; apply.disabled = this.statusInFlight || this.busy; append(status, apply);
      if (!accountActivation) append(status, el("p", "mg-hint", "Dabei werden nur die gespeicherten Regeln übernommen, nicht erneut gespeichert. Laufende Arbeit wird nicht abgebrochen."));
    }
    if (phase === "pending" && !this.operation?.accountActivation) {
      const overview = button("Übersicht anzeigen", () => { this.step = 4; this.render(); }); overview.dataset.safeStatus = "true"; append(status, overview);
    }
    if (phase === "conflict" || phase === "failed" && this.operation?.policyPrepared || phase === "unknown" && this.operation?.intent?.state === "issued") {
      const reload = button("Aktuellen Stand laden", () => { if (window.confirm(localize("Alle ungespeicherten Änderungen verwerfen?"))) void this.abandonOperation(); });
      reload.dataset.safeStatus = "true"; reload.disabled = this.busy || this.statusInFlight; append(status, reload);
    }
    append(main, status);
  }
  private async abandonOperation() {
    const operation = this.operation;
    if (!this.authorized || !operation) return;
    this.busy = true;
    try {
      if (operation.intent) await this.read("microsoft-graph.configuration.activation", { action: "cancel", id: operation.intent.id });
      if (this.disposed || !this.authorized || this.operation !== operation) return;
      operationsByHost.delete(this.host); this.operation = undefined; this.statusEpoch++; this.stopStatusChecks();
      this.busy = false; await this.load();
    } catch { this.error = "Der Vorgang konnte nicht beendet werden. Prüfe Verbindung und aktuellen Stand."; }
    finally { this.busy = false; this.render(); }
  }
  private renderOutlookExamples(body: HTMLElement) {
    const panel = el("details", "mg-section mg-outlook-examples");
    append(panel, el("summary", "mg-label", "outlook.title"), el("p", "mg-hint", "outlook.hint"));
    const status = el("p", "mg-hint");
    status.setAttribute("role", "status");
    for (const index of [0, 1, 2]) {
      const example = el("p", "", `outlook.${index}`);
      const copy = button(`outlook.copy${index}`, async () => {
        try {
          await navigator.clipboard.writeText(example.textContent!);
          status.textContent = localize("outlook.done");
        } catch {
          status.textContent = localize("outlook.failed");
        }
      });
      append(panel, example, copy);
    }
    const link = el("a", "mg-button secondary", "outlook.guide");
    link.href = "https://github.com/Baumus/openclaw-microsoft-graph-plugin#outlook-chat";
    link.target = "_blank";
    link.rel = "noopener noreferrer";
    append(panel, status, link);
    append(body, panel);
  }

  private renderAccounts(body: HTMLElement) {
    append(body, el("p", "mg-hint", "Microsoft-Verbindungen und Anmeldestatus verwalten."));
    if (this.accountRemovalPending) {
      const status = el("p", "mg-banner", "Verbindung wird entfernt …");
      status.setAttribute("role", "status");
      append(body, status);
    }
    const list = el("section", "mg-section mg-service-summary");
    for (const accountId of this.accountOptions) {
      const row = el("div", "mg-summary-row");
      const label = el("strong"); label.textContent = this.accountLabel(accountId);
      append(row, label, accountId === this.accountId
        ? el("span", "mg-count", "Ausgewählt")
        : this.action("Konto öffnen", () => void this.switchAccount(accountId)));
      append(list, row);
    }
    append(body, list);
    const awaitingActivation = this.operation?.accountActivation && this.operation.phase !== "applied";
    if (!awaitingActivation && this.accountId !== undefined && !this.activeProofAvailable && this.credential?.result === "unavailable") {
      append(body, el("p", "mg-banner", "Verbindung gespeichert. Das Gateway hat die Aktivierung noch nicht bestätigt."),
        this.action("Kontostatus erneut prüfen", () => void this.load()));
    } else if (!awaitingActivation) {
      this.renderSetup(body);
      this.renderSignIn(body);
    }
    this.renderOutlookExamples(body);
    if (this.accountId !== undefined) {
      const remove = this.action("Verbindung entfernen", () => void this.removeAccount(), "danger");
      remove.disabled = this.dirty || this.authBusy || this.authState === "pending" || this.statusInFlight || this.accountWriteUnconfirmed;
      append(body, remove);
    }
    const add = el("form", "mg-section");
    append(add, el("h2", "", "Weiteres Konto"));
    const name = this.field(add, "Anzeigename", this.newAccountName, value => { this.newAccountName = value; },
      "Zum Beispiel Büro oder Privat. Dieser Name erscheint in der Kontenliste und im Kontowähler.");
    name.required = true;
    name.maxLength = 80;
    name.disabled = this.authBusy || this.authState === "pending" || this.statusInFlight;
    const create = this.action(this.accountCreationPending ? "Verbindung wird gespeichert …" : "Verbindung anlegen", () => {}, "primary");
    if (this.accountCreationPending) create.setAttribute("aria-busy", "true");
    create.type = "submit";
    create.disabled = name.disabled || this.accountWriteUnconfirmed;
    add.addEventListener("submit", event => { event.preventDefault(); void this.createAccount(); });
    append(add, el("p", "mg-hint", "Legt die Verbindung ohne Zugriffsrechte an. Danach legst du den Agentenzugriff fest und meldest dich bei Microsoft an."), create);
    if (this.accountWriteError) {
      const error = el("p", "mg-error", this.accountWriteError);
      error.setAttribute("role", "alert");
      append(add, error);
      if (this.accountWriteUnconfirmed) append(add, this.action("Kontenliste neu laden", () => {
        void this.load().then(() => {
          if (this.error || !this.authorized) return;
          this.accountWriteUnconfirmed = false;
          this.accountWriteError = "";
          this.render();
        });
      }));
    }
    append(body, add);
  }

  private async observeAccountWrite(baseHash: string, config: Record<string, unknown>, note: string,
    matches: (entry: Record<string, unknown> | undefined) => boolean, replacePaths?: string[]): Promise<{ snapshot: ConfigSnapshot; applied: boolean } | "rejected"> {
    let settlement: "rejected" | "unknown" | "applied" | undefined;
    const patch = this.host.request("config.patch", {
      baseHash, raw: JSON.stringify({ plugins: { entries: { [id]: { config } } } }), note, response: "summary", ...(replacePaths && { replacePaths }),
    }).then(
      () => { settlement = "applied"; },
      error => { settlement = isPreCommitRejection(error) ? "rejected" : "unknown"; },
    );
    // A write can persist while the Gateway is still waiting for plugin reload.
    for (let attempt = 0; attempt < 12; attempt++) {
      if (!settlement) {
        let timer: ReturnType<typeof setTimeout> | undefined;
        await Promise.race([patch, new Promise<void>(resolve => { timer = setTimeout(resolve, attempt === 0 ? 1000 : 5000); })]);
        clearTimeout(timer);
      }
      if (!this.authorized || this.disposed || this.signal.aborted) break;
      if (settlement === "rejected") return "rejected";
      const settledBeforeRead = settlement !== undefined;
      const snapshot = await this.read<ConfigSnapshot>("config.get");
      if (!this.authorized || this.disposed || this.signal.aborted) break;
      if (matches(snapshot.config.plugins?.entries?.[id]?.config)) {
        return { snapshot, applied: settlement === "applied" || !!snapshot.configRevisionHash && snapshot.configRevisionHash === snapshot.appliedConfigHash };
      }
      if (settledBeforeRead) break;
    }
    throw Error("account_write_unconfirmed");
  }

  private async removeAccount() {
    const accountId = this.accountId;
    if (accountId === undefined || !this.authorized || this.locked || this.dirty || !this.initial || !this.snapshot
      || this.authBusy || this.authState === "pending" || this.statusInFlight || this.accountWriteUnconfirmed) return;
    const label = this.accountLabel(accountId);
    if (!window.confirm(format("„{name}“ aus OpenClaw entfernen? Die Agent-Freigaben für diese Verbindung entfallen nach dem Plugin-Reload. Das Microsoft-Konto und seine Daten bleiben unverändert. Verschlüsselte Anmeldedaten bleiben lokal gespeichert, werden aber bei einer neuen Verbindung nicht wiederverwendet.", { name: label }))) return;
    const before = this.initial;
    this.busy = this.accountRemovalPending = true;
    this.success = this.accountWriteError = ""; this.render();
    let removed: { snapshot: ConfigSnapshot; applied: boolean } | undefined;
    try {
      const fresh = await this.read<ConfigSnapshot>("config.get");
      if (!this.authorized || this.disposed || this.signal.aborted) return;
      const entry = fresh.config.plugins?.entries?.[id]?.config;
      const current = policyAt(entry, accountId);
      const labels = entry?.accountLabels as Record<string, string> | undefined;
      if (!current || canonicalPolicy(current) !== canonicalPolicy(before) || (labels?.[accountId] ?? accountId) !== label) {
        this.accountWriteUnconfirmed = true;
        this.accountWriteError = "Die Verbindung wurde inzwischen geändert. Lade die Kontenliste neu und prüfe sie erneut.";
        return;
      }
      const replacePaths: string[] = [];
      nestedArrayPaths(current, `plugins.entries.${id}.config.accounts.${accountId}`, replacePaths);
      const result = await this.observeAccountWrite(fresh.hash, {
        accounts: { [accountId]: null }, accountLabels: { [accountId]: null }, retiredAccountIds: { [accountId]: true },
      }, "Microsoft Graph: remove named connection", entry => {
        const labels = entry?.accountLabels as Record<string, string> | undefined;
        const retired = entry?.retiredAccountIds as Record<string, true> | undefined;
        return !policyAt(entry, accountId) && !Object.hasOwn(labels ?? {}, accountId) && retired?.[accountId] === true;
      }, replacePaths);
      if (result === "rejected") {
        this.accountWriteError = "Die Entfernung wurde abgelehnt. Die Verbindung wurde nicht entfernt.";
        return;
      }
      removed = result;
    } catch {
      this.accountWriteUnconfirmed = true;
      this.accountWriteError = "Entfernung nicht bestätigt. Lade zuerst die Kontenliste neu.";
    } finally {
      this.busy = this.accountRemovalPending = false;
      if (!removed) this.render();
    }
    if (removed) {
      this.snapshot = removed.snapshot;
      await this.switchAccount(this.accountOptions[0], removed.snapshot, removed.applied ? "Verbindung entfernt." : "Entfernung gespeichert. Sie greift nach dem Neuladen des Microsoft-Graph-Plugins.");
    }
  }

  private async createAccount() {
    if (!this.authorized || this.locked || this.authBusy || this.authState === "pending" || this.statusInFlight || this.accountWriteUnconfirmed || !this.snapshot) return;
    const label = this.newAccountName.trim();
    if (!label || label.length > 80 || /[\u0000-\u001f\u007f]/.test(label)) {
      this.accountWriteError = "Gib einen Anzeigenamen mit 1 bis 80 Zeichen ein."; this.render(); return;
    }
    if (this.dirty) { this.accountWriteError = "Speichere oder verwirf zuerst die aktuellen Änderungen."; this.render(); return; }
    this.busy = true; this.accountCreationPending = true;
    this.success = this.accountWriteError = ""; this.render();
    let created: { accountId: string; snapshot: ConfigSnapshot } | undefined;
    try {
      const fresh = await this.read<ConfigSnapshot>("config.get");
      if (!this.authorized || this.disposed || this.signal.aborted) return;
      const entry = fresh.config.plugins?.entries?.[id]?.config;
      this.snapshot = fresh;
      if (this.accountOptions.some(option => this.accountLabel(option).toLowerCase() === label.toLowerCase())) {
        this.accountWriteError = "Dieser Anzeigename wird bereits verwendet. Öffne die vorhandene Verbindung oder wähle einen anderen Namen.";
        return;
      }
      const stem = label.normalize("NFKD").replace(/\p{Mark}/gu, "").toLowerCase().replace(/[^a-z0-9]+/g, "-")
        .replace(/^[^a-z]+|-+$/g, "").slice(0, 56) || "konto";
      let accountId = stem;
      const retired = entry?.retiredAccountIds as Record<string, true> | undefined;
      for (let suffix = 2; accountId === "constructor" || policyAt(entry, accountId) || retired?.[accountId] === true; suffix++) accountId = stem + "-" + suffix;
      const target = blankPolicy();
      const result = await this.observeAccountWrite(fresh.hash, {
        accounts: { [accountId]: target }, accountLabels: { [accountId]: label },
      }, "Microsoft Graph: add named connection", entry => {
        const labels = entry?.accountLabels as Record<string, string> | undefined;
        const saved = policyAt(entry, accountId);
        return labels?.[accountId] === label && !!saved && canonicalPolicy(saved) === canonicalPolicy(target);
      });
      if (result === "rejected") {
        this.accountWriteError = "Die Verbindung wurde nicht gespeichert. Lade den aktuellen Stand und prüfe die Gateway-Konfiguration.";
        return;
      }
      created = { accountId, snapshot: result.snapshot };
      this.newAccountName = "";
    } catch {
      this.accountWriteUnconfirmed = true;
      this.accountWriteError = "Speichern nicht bestätigt. Lade die Kontenliste neu, bevor du es erneut versuchst.";
    } finally {
      this.busy = false; this.accountCreationPending = false;
      if (!created) this.render();
    }
    if (created) await this.switchAccount(created.accountId, created.snapshot);
  }

  private renderOverview(body: HTMLElement) {
    const section = el("section", "mg-section mg-overview");
    const status = el("div", this.credential?.result === "valid" ? "mg-success mg-account-notice" : "mg-banner mg-account-notice");
    if (this.credential?.result === "valid" && !this.credential.missingScopes?.length) {
      append(status, el("strong", "", "Verbindung hergestellt"), el("p", "mg-hint", "Ein Lesezugriff durch einen berechtigten Agenten wurde nicht geprüft."));
    } else {
      append(status, el("strong", "", "Microsoft-Anmeldung prüfen"), this.action("Zu den Konten", () => { this.step = 5; this.render(); }));
    }
    append(body, status);
    append(section, el("h2", "", "Dienste und Zugriff"));
    const policy = this.initial ?? blankPolicy();
    const rows = el("dl", "mg-service-summary");
    const roots = policy.services.onedrive.allowed_roots.filter(root =>
      Object.values(root.agents).some(grant => Object.values(grant.permissions).some(Boolean)));
    for (const service of ["onedrive", "mail", "calendar", "todo", "contacts"] as const) {
      const count = service === "onedrive" ? roots.length : Object.keys(policy.services[service]?.agents ?? {}).length;
      const row = el("div", "mg-summary-row");
      const description = count === 0 ? "Nicht freigegeben" : service === "onedrive"
        ? format("{count} Ordner mit Freigabe", { count }) : format("{count} Agenten mit Freigabe", { count });
      append(row, el("dt", "", serviceNames[service]), el("dd", "mg-count", description));
      append(rows, row);
    }
    append(section, rows, el("p", "mg-hint", "Gezeigt werden gespeicherte Regeln. Ein Zugriffstest ist damit nicht bestätigt."));
    append(body, section);
  }

  private renderSetup(main: HTMLElement) {
    const configured = this.snapshot?.config?.plugins?.entries?.[id]?.config?.credentialVaultKey !== undefined;
    const savedPolicy = this.initial ?? blankPolicy();
    const grants = savedPolicy.services.onedrive.allowed_roots.some(root => Object.values(root.agents).some(agent => Object.values(agent.permissions).some(Boolean)))
      || (["calendar", "mail", "contacts", "todo"] as const).some(service => Object.keys(savedPolicy.services[service]?.agents ?? {}).length > 0);
    const connected = this.credential?.result === "valid" && (this.credential.missingScopes?.length ?? 0) === 0;
    if (isConnectionEstablished({ secretRefConfigured: configured, savedGrantPresent: grants, applicationStatus: this.applicationStatus, credentialResult: this.credential?.result, missingScopes: this.credential?.missingScopes, statusError: !!this.statusError })) {
      const status = el("p", "mg-success mg-connected", "Verbindung hergestellt");
      status.setAttribute("role", "status");
      status.setAttribute("aria-label", localize("Verbindung hergestellt. Ein Lesezugriff durch einen berechtigten Agenten wurde nicht geprüft."));
      const row = el("div", "mg-top-status");
      append(row, status);
      if (this.updateStatus?.updateAvailable) {
        const badge = el("span", "mg-update-badge", "Update verfügbar");
        badge.setAttribute("role", "status");
        badge.setAttribute("aria-label", format("Update verfügbar: Version {version}", { version: this.updateStatus.latestVersion ?? "" }));
        append(row, badge);
      }
      append(main, row);
      return;
    }
    if (configured && grants && this.credential?.result === "missing") return;
    const card = el("section", "mg-section mg-setup");
    append(card, el("h2", "", "Einrichtung"));
    const steps = [
      ["Vault-SecretRef vorhanden", configured],
      ["Mindestens ein Agentenzugriff gespeichert", grants],
      ["Regeln im Gateway angewendet", grants && this.applicationStatus === "applied" && !this.statusError],
      ["Microsoft-Konto verbunden", connected],
    ] as const;
    const list = el("ol", "mg-setup-list");
    for (const [label, done] of steps) append(list, el("li", done ? "mg-setup-done" : "", `${done ? "✓" : "○"} ${localize(label)}`));
    append(card, list);
    let next: string;
    if (!configured) next = "Nächster Schritt: Vault-Schlüssel als SecretRef hinterlegen. Die Anleitung zeigt den Befehl.";
    else if (!grants && !this.dirty) next = "Nächster Schritt: Einen Agentenzugriff auswählen und die Regeln speichern.";
    else if (this.dirty) next = "Nächster Schritt: Änderungen unter Prüfen speichern.";
    else if (this.applicationStatus !== "applied") next = "Nächster Schritt: Warten, bis das Gateway die gespeicherten Regeln angewendet hat.";
    else if (this.credential?.result === "quarantined") next = "Der Zugang ist gesperrt. Starte die Wiederherstellung unter „Konten“.";
    else if (this.credential?.result === "unavailable") next = "Der Zugangsstatus ist nicht verfügbar. Prüfe SecretRef und Gateway-Verbindung.";
    else if (this.credential?.result === "valid" && this.credential.missingScopes?.length) next = "Neue Microsoft-Berechtigungen fehlen. Folge unten der Reautorisierung; der bestehende Zugang bleibt bis zum erfolgreichen Abschluss erhalten.";
    else if (!connected) next = "Nächster Schritt: Unten mit Microsoft verbinden.";
    else next = "Konto verbunden. Prüfe mit einem berechtigten Agenten einen Lesezugriff; erst dann ist der Ablauf einsatzbereit.";
    append(card, el("p", connected ? "mg-status" : "mg-hint", next));
    if (!configured) { const link = el("a", "mg-button secondary", "Vault-Anleitung öffnen"); link.href = "https://clawhub.ai/packages/@baumus/openclaw-microsoft-graph"; link.target = "_blank"; link.rel = "noopener noreferrer"; append(card, link); }
    else if (!grants && !this.dirty) append(card, this.action("Zugriff festlegen", () => { this.step = 1; this.render(); }, "primary"));
    else if (this.dirty) append(card, this.action("Zum Prüfen", () => { this.step = 3; this.render(); void this.validate(); }, "primary"));
    else if (grants && this.applicationStatus === "applied" && !connected && this.credential?.result === "missing") append(card, this.action("Mit Microsoft verbinden", () => { this.step = 5; this.render(); }, "primary"));
    else if (this.credential?.result === "quarantined" && this.step !== 5) append(card, this.action("Zur Wiederherstellung", () => { this.step = 5; this.render(); }, "primary"));
    else if (this.credential?.result === "unavailable") append(card, this.action("Berechtigungen erneut prüfen", () => { void this.refreshCredential().then(() => this.render()); }, "secondary"));
    append(main, card);
  }
  private async credentialCall<T>(method: string, params: Record<string, unknown>): Promise<T> {
    const reply = await this.host.request<CredentialReply<T>>(method, this.scoped(params));
    if (!reply || typeof reply !== "object" || typeof reply.ok !== "boolean") throw new Error("internal_error");
    if (!reply.ok) throw new Error(reply.error);
    return reply.value;
  }
  private async refreshCredential(isCurrent: () => boolean = () => true) {
    const accountId = this.accountId;
    try {
      const status = await this.credentialCall<CredentialStatus>("microsoft-graph.credentials.status", {});
      if (!this.disposed && !this.signal.aborted && this.authorized && this.accountId === accountId && isCurrent()) this.credential = status.credential;
    } catch { if (!this.disposed && !this.signal.aborted && this.authorized && this.accountId === accountId && isCurrent()) this.credential = { result: "unavailable" }; }
  }
  private signInError(code: string): string {
    return Object.hasOwn(SIGN_IN_ERRORS, code) ? SIGN_IN_ERRORS[code] : SIGN_IN_ERRORS.device_authorization_failed;
  }
  private setAuthFailure(code: string, codes?: unknown) {
    this.authState = "failed";
    this.authFailureCode = code;
    this.authFailureAt = new Date().toISOString();
    this.authError = this.signInError(code);
    this.authMicrosoftErrorCodes = code === "device_authorization_token_rejected" ? microsoftErrorCodes(codes) : undefined;
  }
  private authCurrent(epoch: number, sessionId?: string): boolean {
    return !this.disposed && !this.signal.aborted && this.authorized && epoch === this.authEpoch
      && (sessionId === undefined || this.device?.sessionId === sessionId);
  }
  private scheduleAuthCheck() {
    if (!this.authCurrent(this.authEpoch) || this.authBusy || this.authState !== "pending" || !this.device || this.authTimer) return;
    this.authTimer = setTimeout(() => { this.authTimer = undefined; void this.checkAuth(); }, 4000);
  }
  private async checkAuth() {
    if (!this.device || this.authState !== "pending" || this.authBusy || !this.authCurrent(this.authEpoch)) return;
    const epoch = this.authEpoch, device = this.device;
    const current = () => this.authCurrent(epoch, device.sessionId);
    try {
      const result = await this.credentialCall<DeviceStatus>("microsoft-graph.credentials.device-status", { sessionId: device.sessionId });
      if (!current() || this.authState !== "pending") return;
      this.authError = "";
      if (result.state === "created") { this.authState = "created"; this.authError = ""; await this.refreshCredential(current); }
      else if (result.state === "failed") { this.setAuthFailure(result.error ?? "", result.microsoftErrorCodes); }
      else if (Date.now() >= Date.parse(device.expiresAt)) { this.setAuthFailure("device_authorization_expired"); }
      else this.scheduleAuthCheck();
    } catch {
      if (!current() || this.authState !== "pending") return;
      this.authError = "Statusprüfung unterbrochen. Verbindung prüfen; diese Seite versucht es erneut.";
      if (Date.now() >= Date.parse(device.expiresAt)) { this.setAuthFailure("device_authorization_expired"); } else this.scheduleAuthCheck();
    }
    if (current()) this.render();
  }
  private async startAuth(oneDriveSetup = false) {
    if (!this.authorized || this.authBusy || this.authState === "pending" || !["missing", "valid", "quarantined"].includes(this.credential?.result ?? "") || !this.signInReady) return;
    const recovery = this.credential?.result === "quarantined";
    const renewal = recovery || this.credential?.result === "valid";
    if (!renewal && (!validClientId(this.authClientId.trim()) || !validTenant(this.authTenant.trim()))) { this.authError = "Bitte eine gültige Microsoft App-ID und Tenant-ID oder -Domain eingeben."; this.render(); return; }
    const epoch = ++this.authEpoch;
    const current = () => this.authCurrent(epoch);
    this.authRenewal = renewal;
    this.authBusy = true; this.authError = ""; this.render();
    try {
      const started = await this.credentialCall<DeviceStart>(renewal ? "microsoft-graph.credentials.reauthorize-start" : "microsoft-graph.credentials.device-start", renewal ? (recovery ? { recover: true } : oneDriveSetup ? { oneDriveSetup: true } : {}) : { clientId: this.authClientId.trim(), tenant: this.authTenant.trim() });
      if (!current()) return;
      if (!isMicrosoftDeviceVerificationUri(started.verificationUri)) throw new Error("device_authorization_failed");
      if (!renewal && this.accountId === undefined) saveAppIds(this.authClientId.trim(), this.authTenant.trim());
      this.device = started; this.authState = "pending"; this.authFailureCode = ""; this.scheduleAuthCheck();
    } catch (error) {
      if (!current()) return;
      this.setAuthFailure(error instanceof Error ? error.message : "");
    } finally { if (current()) { this.authBusy = false; this.scheduleAuthCheck(); this.render(); } }
  }
  private async cancelAuth() {
    if (!this.authorized || this.authBusy || !this.device || this.authState !== "pending") return;
    // Cancel supersedes any status request already in flight.
    const epoch = ++this.authEpoch, device = this.device;
    const current = () => this.authCurrent(epoch, device.sessionId);
    if (this.authTimer) clearTimeout(this.authTimer);
    this.authTimer = undefined;
    this.authBusy = true; this.render();
    try {
      const result = await this.credentialCall<DeviceStatus>("microsoft-graph.credentials.device-cancel", { sessionId: device.sessionId });
      if (!current()) return;
      if (result.state === "created") { this.authState = "created"; this.authError = ""; await this.refreshCredential(current); }
      else { this.setAuthFailure(result.error ?? "device_authorization_cancelled", result.state === "failed" ? result.microsoftErrorCodes : undefined); }
    } catch { if (current()) this.authError = this.signInError(""); }
    finally { if (current()) { this.authBusy = false; this.scheduleAuthCheck(); this.render(); } }
  }
  private renderEntraSetup(card: HTMLElement, missingScopes: string[] = []) {
    const section = el("details", "mg-admin-details");
    section.open = true;
    const steps = el("ol");
    const link = (label: string, href: string) => {
      const anchor = el("a", "", label);
      anchor.href = href;
      anchor.target = "_blank";
      anchor.rel = "noopener noreferrer";
      return anchor;
    };
    const registration = el("li");
    append(registration, link("App-Registrierungen in Microsoft Entra öffnen", "https://entra.microsoft.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade"), el("p", "mg-hint", "Wechsle zum richtigen Mandanten und öffne die App-Registrierung. Unter „Übersicht“ findest du Anwendungs-ID (Client-ID) und Verzeichnis-ID (Mandant). Verwende nicht die Objekt-ID."));
    const authentication = el("li");
    append(authentication, el("p", "", "Authentifizierung → Erweiterte Einstellungen → Öffentliche Clientflows zulassen → Ja → Speichern. Das ist für die Anmeldung per Gerätecode erforderlich. Du brauchst kein Client Secret."), link("Microsoft-Anleitung für öffentliche Clientflows", "https://learn.microsoft.com/en-us/troubleshoot/entra/entra-id/app-integration/confidential-client-application-authentication-error-aadsts7000218"));
    const permissions = el("li");
    append(permissions, el("p", "", "API-Berechtigungen → Berechtigung hinzufügen → Microsoft Graph → Delegierte Berechtigungen. Wähle nur die unten aufgeführten Berechtigungen und klicke auf „Berechtigungen hinzufügen“. Verwende keine Anwendungsberechtigungen."), link("Microsoft-Anleitung zum Hinzufügen von API-Berechtigungen", "https://learn.microsoft.com/en-us/entra/identity-platform/quickstart-configure-app-access-web-apis#add-permissions-to-access-microsoft-graph"));
    const scopes = missingScopes.length ? missingScopes : this.dirty ? [] : this.folderSetup ? ["Files.Read"] : this.scopes;
    if (scopes.length) {
      const list = el("ul");
      for (const scope of scopes) {
        const item = el("li");
        append(item, link(scope, `https://learn.microsoft.com/en-us/graph/permissions-reference#${encodeURIComponent(scope.toLowerCase().replaceAll(".", ""))}`));
        append(list, item);
      }
      append(permissions, el("p", "", missingScopes.length ? "Im gespeicherten Microsoft-Zugang fehlen:" : "Für diese Verbindung benötigt:"), list, el("p", "mg-hint", "Für die automatische Sitzungserneuerung fordert OpenClaw zusätzlich offline_access an."));
    } else {
      append(permissions, el("p", "mg-hint", "Die benötigten Graph-Berechtigungen sind hier nicht verfügbar. Prüfe zuerst die gespeicherten Zugriffsregeln."));
    }
    append(permissions, el("p", "mg-hint", "Wenn der Mandant Admin-Einwilligung verlangt, muss ein berechtigter Admin sie in „API-Berechtigungen“ erteilen. Starte danach die Microsoft-Anmeldung in OpenClaw."));
    append(steps, registration, authentication, permissions);
    append(section, el("summary", "", "Microsoft Entra vor der Anmeldung einrichten"), steps);
    append(card, section);
  }
  private renderSignIn(main: HTMLElement) {
    if (this.credential?.result === "valid" && this.authState !== "pending" && (this.authState !== "failed" || this.authFailureCode === "device_authorization_cancelled")) {
      const missing = this.credential.missingScopes ?? [];
      const card = missing.length ? el("section", "mg-section mg-auth") : el("details", "mg-admin-details mg-reauthorize-help");
      card.id = "microsoft-connect";
      append(card, missing.length ? el("h2", "", "Microsoft-Zugang erneut autorisieren") : el("summary", "", "Microsoft-Berechtigungen erneuern"));
      if (missing.length) append(card, el("p", "mg-warning", format("Diese Berechtigungen fehlen: {scopes}. Bis zur Erneuerung bleiben die betreffenden Aktionen gesperrt.", { scopes: missing.join(", ") })));
      append(card, el("p", "mg-hint", "Die vorhandene App und der vorhandene Mandant werden sicher wiederverwendet. Du musst keine Kennungen eingeben und keine neue App anlegen."));
      append(card, el("p", "mg-hint", "Melde dich auf der Microsoft-Seite mit demselben Konto an und prüfe die angeforderten Berechtigungen. Der bestehende Zugang bleibt bis zum erfolgreichen Abschluss erhalten. Teile Code und Zugangsdaten nicht im Chat."));
      append(card, el("p", "mg-hint", "Bei verweigertem Zugriff zuerst Regeln, Kontotyp und Einwilligung prüfen. Eine Anmeldung ersetzt keine erforderliche Administratorzustimmung."));
      this.renderEntraSetup(card, missing);
      const start = this.action("Microsoft-Berechtigungen erneuern", () => { void this.startAuth(); }, "primary");
      start.disabled = this.authBusy || !this.signInReady; append(card, start);
      append(card, this.action("Berechtigungen erneut prüfen", () => { void this.refreshCredential().then(() => this.render()); }, "secondary"));
      if (!this.signInReady) append(card, el("p", "mg-warning", "Schließe zuerst die Einrichtung oben ab: Vault-Schlüssel, Agentenzugriff und angewendete Regeln."));
      if (this.authError) append(card, el("p", "mg-error", this.authError));
      append(main, card); return;
    }
    const card = el("section", "mg-section mg-auth"); card.id = "microsoft-connect";
    const result = this.credential?.result;
    if (result === "unavailable") {
      append(main, el("p", "mg-banner", "Der Zugangsstatus ist nicht verfügbar. Prüfe SecretRef und Gateway-Verbindung."),
        this.action("Kontostatus erneut prüfen", () => { void this.refreshCredential().then(() => this.render()); }, "secondary"));
      return;
    }
    if (!result) return;
    if (this.accountId !== undefined && result === "missing" && this.authState !== "pending" && !this.signInReady) return;
    append(card, el("p", "mg-kicker", "MICROSOFT-KONTO VERBINDEN"));
    if (this.authState === "pending" && this.device) {
      append(card, el("h2", "", "Microsoft-Anmeldung abschließen"), el("p", "mg-hint", "Öffne die Microsoft-Seite, gib den Code ein und kehre hierher zurück."));
      if (this.authRenewal) append(card, el("p", "mg-hint", "Wähle dasselbe Microsoft-Konto wie bei dieser Verbindung."));
      else if (this.accountId !== undefined) append(card, el("p", "mg-hint", "Wähle bei Microsoft ausdrücklich das Konto für diese Verbindung. Der Anzeigename in OpenClaw ist keine Microsoft-Kontobestätigung."));
      const link = el("a", "mg-button primary", "Microsoft-Anmeldeseite öffnen"); link.href = this.device.verificationUri; link.target = "_blank"; link.rel = "noopener noreferrer"; append(card, link);
      append(card, el("p", "mg-hint", "Öffnet einen neuen Tab. Diese Seite bleibt offen."));
      const code = el("p", "mg-auth-code", this.device.userCode); code.setAttribute("aria-label", localize("Microsoft-Anmeldecode"));
      append(card, el("h3", "", "Code auf der Microsoft-Seite eingeben"), code, el("p", "mg-hint", "Nur auf der Microsoft-Seite eingeben; nicht im Chat teilen."));
      append(card, this.action("Code kopieren", () => { if (!navigator.clipboard?.writeText) { this.authError = "Kopieren nicht möglich. Markiere den Code und gib ihn bei Microsoft ein."; this.render(); return; } void navigator.clipboard.writeText(this.device!.userCode).catch(() => { this.authError = "Kopieren nicht möglich. Markiere den Code und gib ihn bei Microsoft ein."; this.render(); }); }));
      append(card, el("h3", "", "Hier auf das Ergebnis warten"), el("p", "mg-hint", "Status: Anmeldung ausstehend. Diese Seite erkennt den Abschluss, falls Microsoft ihn liefert. Der Code läuft nach spätestens 15 Minuten ab."));
      const cancel = this.action("Anmeldung abbrechen", () => { void this.cancelAuth(); }, "ghost"); cancel.disabled = this.authBusy; append(card, cancel);
    } else if (this.authState === "failed" && this.authFailureCode !== "device_authorization_cancelled") {
      append(card, el("h2", "", "Anmeldung nicht abgeschlossen"), el("p", "mg-error", "Wir konnten die Anmeldung nicht als abgeschlossen erkennen."));
      const publicClientRejected = this.authMicrosoftErrorCodes?.includes(7000218);
      if (publicClientRejected) {
        append(card, el("p", "", "Microsoft erwartet ein Client Secret, weil die App beim Gerätecode-Abruf nicht als öffentlicher Client erkannt wurde. Prüfe die registrierte App und aktiviere öffentliche Clientflows; starte danach eine neue Anmeldung."));
      } else {
        append(card, el("p", "", this.authError || "Wir kennen die Ursache noch nicht. Bitte deinen Admin um Hilfe."));
      }
      append(card, el("p", "mg-hint", "Ein erneuter Versuch ohne Änderung hilft möglicherweise nicht."));
      append(card, el("p", "mg-hint", "Teile Zeitpunkt und technischen Fehlercode mit. Falls Microsoft einen weiteren Code zeigt, gib ihn zusätzlich an."));
      const details = el("details", "mg-admin-details"); append(details, el("summary", "", "Für den Admin"));
      const code = Object.hasOwn(SIGN_IN_ERRORS, this.authFailureCode) ? this.authFailureCode : "nicht verfügbar";
      const diagnosticCode = format("Fehlercode: {code}", { code: localize(code) });
      append(details, el("p", "", diagnosticCode));
      const microsoftDiagnostic = code === "device_authorization_token_rejected" && this.authMicrosoftErrorCodes
        ? format("Microsoft-Fehlercodes: {codes}", { codes: this.authMicrosoftErrorCodes.map(value => `AADSTS${value}`).join(", ") }) : undefined;
      if (microsoftDiagnostic) append(details, el("p", "", microsoftDiagnostic));
      if (["device_authorization_start_rejected", "device_authorization_token_rejected", "device_authorization_declined"].includes(code)) {
        const logLink = el("a", "", "Anmeldeprotokolle öffnen"); logLink.href = "https://entra.microsoft.com/"; logLink.target = "_blank"; logLink.rel = "noopener noreferrer";
        append(details, logLink);
      }
      append(card, details);
      if (publicClientRejected || this.authFailureCode === "credential_scope_missing") this.renderEntraSetup(card, this.credential?.missingScopes);
      const copy = this.action("Fehlerangaben für Admin kopieren", () => {
        const info = [localize("Microsoft-Anmeldung: nicht abgeschlossen"), format("Zeitpunkt (UTC): {time}", { time: this.authFailureAt || new Date().toISOString() }), diagnosticCode, ...(microsoftDiagnostic ? [microsoftDiagnostic] : [])].join("\n");
        if (!navigator.clipboard?.writeText) { this.authError = "Kopieren nicht möglich. Teile Zeitpunkt und Fehlercode manuell."; this.render(); return; }
        void navigator.clipboard.writeText(info).catch(() => { this.authError = "Kopieren nicht möglich. Teile Zeitpunkt und Fehlercode manuell."; this.render(); });
      }); append(card, copy);
      append(card, this.action("Erneut anmelden", () => { this.authState = "idle"; this.authError = ""; void this.refreshCredential().then(() => this.render()); }, "ghost"));
    } else if (result === "quarantined") {
      append(card, el("h2", "", "Microsoft-Zugang wiederherstellen"),
        el("p", "mg-warning", "Der Zugang ist gesperrt. Melde dich mit demselben Microsoft-Konto neu an. Erst nach erfolgreicher Anmeldung mit allen benötigten Rechten wird der gespeicherte Zugang ersetzt."));
      this.renderEntraSetup(card, this.credential?.missingScopes);
      const recover = this.action("Wiederherstellung starten", () => { void this.startAuth(); }, "primary");
      recover.disabled = this.authBusy || !this.signInReady;
      append(card, recover);
      if (!this.signInReady) append(card, el("p", "mg-hint", "Speichere die Zugriffsregeln und warte, bis sie im Gateway angewendet sind."));
    } else {
      const stored = this.accountId === undefined ? savedAppIds() : undefined;
      if (stored && !this.editAppIds) {
        append(card, el("h2", "", "Konto verbinden"), el("p", "mg-lead", "App-Kennungen sind in diesem Browser gespeichert. Anmeldung und Freigabe prüfen wir beim Verbinden."));
        append(card, el("p", "mg-status", "Microsoft-Konto · Anmeldung noch nicht geprüft"));
        append(card, el("p", "mg-hint", "Du musst nichts kopieren. Danach öffnest du den Microsoft-Link und gibst dort den angezeigten Code ein."));
        this.renderEntraSetup(card);
        const start = this.action("Mit Microsoft verbinden", () => { void this.startAuth(); }, "primary"); start.disabled = this.authBusy || !this.signInReady; append(card, start);
        append(card, this.action("Andere App verwenden oder Einrichtung ändern", () => { this.editAppIds = true; this.render(); }, "ghost"));
      } else {
        append(card, el("h2", "", "Konto verbinden"), el("p", "mg-lead", "Bitte deinen Admin um Anwendungs-ID und Verzeichnis-ID. Ein Client Secret, Kennwort oder Einmalcode gehört nicht hierher."));
        this.renderEntraSetup(card);
        const client = this.field(card, "Anwendungs-ID (Client-ID)", this.authClientId, value => { this.authClientId = value; }); client.placeholder = "00000000-0000-0000-0000-000000000000";
        const tenant = this.field(card, "Verzeichnis-ID (Mandant) oder Domain", this.authTenant, value => { this.authTenant = value; }); tenant.placeholder = "example.onmicrosoft.com";
        if (this.folderSetup) append(card, el("p", "mg-hint", "Für die OneDrive-Einrichtung wird bei Microsoft nur Lesezugriff angefragt. Agenten erhalten erst Zugriff, wenn du einen Ordner freigibst."));
        const start = this.action(this.folderSetup ? "OneDrive-Anmeldung starten" : "Anmeldung starten", () => { this.authClientId = client.value.trim(); this.authTenant = tenant.value.trim(); void this.startAuth(); }, "primary"); start.disabled = this.authBusy || !this.signInReady; append(card, start);
      }
      if (!this.signInReady) append(card, el("p", "mg-warning", "Schließe zuerst die Einrichtung oben ab: Vault-Schlüssel, Agentenzugriff und angewendete Regeln."));
    }
    if (this.authError && (this.authState !== "failed" || this.authFailureCode === "device_authorization_cancelled")) append(card, el("p", "mg-error", this.authError));
    append(main, card);
  }
  private agentLabel(id: string) {
    const ids = new Set(Object.keys(this.toolDrift ?? {}));
    for (const policy of [this.initial, this.policy]) {
      if (!policy) continue;
      for (const service of Object.values(policy.services)) {
        if ("agents" in service) for (const key of Object.keys(service.agents)) ids.add(key);
      }
      for (const root of policy.services.onedrive.allowed_roots)
        for (const key of Object.keys(root.agents)) ids.add(key);
    }
    return agentLabels(this.host.agents.rows, [...ids])(id);
  }

  private recentAgents: string[] = [];

  private renderAgentPicker(body: HTMLElement): string {
    const roster = this.host.agents.rows;
    const current = roster.find(agent => agent.id === this.selectedAgent) ?? roster[0];
    if (!current) return "";
    const context = el("div", "mg-agent-context");
    const identity = el("div");
    append(identity, el("span", "mg-hint", "Ausgewählter Agent"), el("strong", "", this.agentLabel(current.id)));
    const dialog = el("dialog", "mg-agent-picker");
    dialog.setAttribute("aria-label", localize("Agent auswählen"));
    const search = el("input");
    search.type = "search";
    search.setAttribute("aria-label", localize("Agent suchen"));
    search.placeholder = localize("Agent suchen");
    const count = el("p", "mg-hint");
    count.setAttribute("role", "status");
    const list = el("div", "mg-agent-options");
    const populate = () => {
      const query = search.value.trim().toLocaleLowerCase();
      const ordered = [...new Set([...this.recentAgents, ...roster.map(agent => agent.id)])];
      const matches = ordered.flatMap(id => {
        const agent = roster.find(entry => entry.id === id);
        return agent && [agent.id, agent.name ?? ""].some(value => value.toLocaleLowerCase().includes(query)) ? [agent] : [];
      });
      count.textContent = matches.length ? format("{count} Agenten", { count: matches.length }) : localize("Keine Agenten gefunden.");
      list.replaceChildren(...matches.map(agent => {
        const option = this.action(this.agentLabel(agent.id), () => {
          this.selectedAgent = agent.id;
          this.recentAgents = [agent.id, ...this.recentAgents.filter(id => id !== agent.id)].slice(0, 4);
          dialog.close();
          this.render();
          this.container.querySelector<HTMLButtonElement>(".mg-switch-agent")?.focus();
        });
        option.setAttribute("aria-pressed", String(agent.id === current.id));
        return option;
      }));
    };
    search.addEventListener("input", populate);
    const open = this.action("Agent wechseln", () => {
      search.value = "";
      populate();
      dialog.showModal();
      search.focus();
    }, "mg-switch-agent");
    dialog.addEventListener("close", () => open.focus());
    append(dialog, search, count, list, this.action("Schließen", () => dialog.close()));
    append(context, identity, open, dialog);
    append(body, context);
    return current.id;
  }

  private renderAgentFolders(body: HTMLElement, agentId: string) {
    const section = el("section", "mg-section");
    append(section, el("h3", "", "OneDrive"), el("p", "mg-hint", "Freigaben gelten für den Ordner und seine Unterordner."));
    const roots = this.policy.services.onedrive.allowed_roots;
    const folders = el("div", "mg-agent-folders");
    for (const root of roots) {
      const row = el("div", "mg-agent-folder");
      const path = root.path.replaceAll("/", "\\");
      const folderName = root.path.split("/").filter(Boolean).at(-1) ?? (root.path === "/" ? "Eigene Dateien (/)" : root.label);
      row.setAttribute("role", "group");
      row.setAttribute("aria-label", path);
      const identity = el("div", "mg-agent-folder-identity");
      append(identity, el("strong", "", folderName), el("p", "mg-root-path", path));
      const permissions = el("div", "mg-agent-folder-permissions");
      for (const [right, label] of [["read", "Lesen"], ["write", "Schreiben"], ["delete", "Löschen"]] as const) {
        const restricted = !root.permissions[right] && Object.entries(root.agents)
          .some(([id, grant]) => id !== agentId && grant.permissions[right]);
        const control = this.checkbox(permissions, label, root.agents[agentId]?.permissions[right] === true, checked => {
          const grant = root.agents[agentId] ?? { permissions: { read: false, write: false, delete: false } };
          grant.permissions[right] = checked;
          if (Object.values(grant.permissions).some(Boolean)) root.agents[agentId] = grant;
          else delete root.agents[agentId];
          if (checked) root.permissions[right] = true;
        });
        if (restricted) {
          control.disabled = true;
          control.title = localize("Durch die Ordnerregel begrenzt.");
        }
      }
      const original = this.initial?.services.onedrive.allowed_roots.find(folder => folder.label === root.label);
      const changed = original?.agents_instructions !== root.agents_instructions;
      const status = changed ? "AGENTS.md: Ungespeichert"
        : this.applicationStatus !== "applied" ? "AGENTS.md: Aktiver Stand nicht bestätigt"
        : root.agents_instructions === "trusted" ? "AGENTS.md: Ein · Für den Ordner" : "AGENTS.md: Aus · Für den Ordner";
      const folderSettings = el("div", "mg-folder-status");
      const open = this.action("", () => {
        this.step = 6;
        this.render();
        const heading = [...this.container.querySelectorAll<HTMLElement>(".mg-root-card h3")]
          .find(node => node.dataset.folder === root.label);
        heading?.focus();
      }, "ghost");
      open.setAttribute("aria-label", format("Ordner öffnen: {path}", { path: root.path }));
      open.title = open.getAttribute("aria-label") ?? "";
      // Use the same pencil glyph as the OpenClaw Control UI.
      const svgNamespace = "http://www.w3.org/2000/svg";
      const pencil = document.createElementNS(svgNamespace, "svg");
      pencil.setAttribute("viewBox", "0 0 24 24");
      pencil.setAttribute("width", "16");
      pencil.setAttribute("height", "16");
      pencil.setAttribute("aria-hidden", "true");
      pencil.setAttribute("fill", "none");
      pencil.setAttribute("stroke", "currentColor");
      pencil.setAttribute("stroke-width", "2");
      pencil.setAttribute("stroke-linecap", "round");
      pencil.setAttribute("stroke-linejoin", "round");
      const pencilPath = document.createElementNS(svgNamespace, "path");
      pencilPath.setAttribute("d", "M21.174 6.812a1 1 0 0 0-3.986-3.987L3.842 16.174a2 2 0 0 0-.5.83l-1.321 4.352a.5.5 0 0 0 .623.622l4.353-1.32a2 2 0 0 0 .83-.497z M15 5l4 4");
      pencil.append(pencilPath);
      open.append(pencil);
      append(folderSettings, el("span", "mg-hint", status), open);
      append(row, identity, permissions, folderSettings);
      append(folders, row);
    }
    if (roots.length) append(section, folders);
    else append(section, el("p", "mg-hint", "Noch kein OneDrive-Ordner freigegeben."));
    this.renderFolderInput(section);
    append(body, section);
  }

  private folderPreview?: { path: string; drive_id: string; item_id: string;
    link?: { root: Root; snapshot: string; binding: ShortcutBinding; target: string; account?: string } };

  private async addFolder(selectDriveRoot = false) {
    if (this.locked || (this.accountId !== undefined && this.credential?.oneDriveRead === false)) return;
    if (this.credential?.result === "quarantined") { this.step = 5; this.render(); return; }
    let path = this.newFolderPath.trim().replace(/^"(.*)"$/, "$1").replaceAll("\\", "/");
    if (/^[a-z]:\//i.test(path)) {
      const parts = path.slice(3).split("/");
      const root = parts.findIndex(part => /^OneDrive(?: - .+)?$/i.test(part));
      path = root < 0 ? "" : "/" + parts.slice(root + 1).join("/");
    }
    if (selectDriveRoot) path = "/";
    if (!path.startsWith("/") || path.startsWith("//") || (!selectDriveRoot && path === "/") || path.split("/").some(part => part === "." || part === "..")) { this.error = "Bitte einen OneDrive-Ordnerpfad eingeben."; this.render(); return; }
    this.folderPreview = undefined;
    this.busy = true; this.error = ""; this.render();
    try {
      const account = this.accountId;
      const resolved = await this.host.request<{ path: string; drive_id: string; item_id: string; linked?: boolean }>("microsoft-graph.configuration.resolveFolder", this.scoped({ path }));
      if (this.disposed || this.signal.aborted || !this.host.connection.connected || !this.host.connection.canAdmin) return;
      if (account !== this.accountId) return;
      if (resolved.linked) {
        const parents = this.policy.services.onedrive.allowed_roots.filter(root =>
          resolved.path.startsWith(root.path === "/" ? "/" : root.path + "/"));
        const root = parents[0];
        if (!root || parents.length !== 1) throw Error("shortcut_scope_ambiguous");
        const relativePath = resolved.path.slice(root.path === "/" ? 1 : root.path.length + 1);
        const snapshot = canonicalPolicy(root);
        const bindings = clone(root.shortcut_bindings ?? []);
        const verified = await this.read<{ root_drive_id: string; root_item_id: string; binding: ShortcutBinding; targetName?: string }>(
          "microsoft-graph.configuration.resolveFolder", { path: root.path, shortcut: { relativePath, bindings } });
        const pin = verified.binding;
        if (this.disposed || account !== this.accountId || snapshot !== canonicalPolicy(root) ||
            verified.root_drive_id !== root.drive_id || verified.root_item_id !== root.item_id ||
            pin.path !== relativePath || pin.alias_drive_id !== resolved.drive_id || pin.alias_item_id !== resolved.item_id ||
            bindings.some(b => b.path.normalize("NFC").toLowerCase() === relativePath.normalize("NFC").toLowerCase() &&
              canonicalPolicy(b) !== canonicalPolicy(pin))) throw Error("shortcut_scope_changed");
        this.folderPreview = { ...resolved, link: { root, snapshot, binding: pin, target: verified.targetName || pin.path, account } };
      } else this.folderPreview = resolved;
    } catch { this.error = "Ordner nicht gefunden oder nicht prüfbar. Prüfe den Pfad und die OneDrive-Verbindung."; }
    finally { this.busy = false; this.render(); }
  }

  private readonly freshFolders = new WeakSet<Root>();
  private acceptFolder() {
    const resolved = this.folderPreview;
    if (!resolved || this.locked) return;
    this.folderPreview = undefined;
    const roots = this.policy.services.onedrive.allowed_roots;
    if (resolved.link) {
      const { root, snapshot, binding, account } = resolved.link;
      if (account !== this.accountId || !roots.includes(root) || snapshot !== canonicalPolicy(root)) return;
      if (!root.shortcut_bindings?.some(pin => pin.path === binding.path))
        root.shortcut_bindings = [...(root.shortcut_bindings ?? []), binding];
      this.newFolderPath = ""; this.confirmedRemoval = false; this.render(); return;
    }
    if (roots.some(root => root.drive_id === resolved.drive_id && root.item_id === resolved.item_id)) { this.error = "Dieser Ordner ist bereits freigegeben. Wähle in der Ordnerkachel die Rechte für den Agenten."; this.render(); return; }
    let label = "folder_" + (roots.length + 1); let suffix = roots.length + 1;
    while (roots.some(root => root.label === label)) label = "folder_" + ++suffix;
    roots.push({ label, path: resolved.path, drive_id: resolved.drive_id, item_id: resolved.item_id, include_descendants: true, shortcut_bindings: [], permissions: { read: false, write: false, delete: false }, agents: {} });
    this.freshFolders.add(roots[roots.length-1]!);
    this.newFolderPath = ""; this.success = "Ordner geprüft. Wähle jetzt die Rechte für den Agenten.";
    this.render();
  }

  private renderFolderInput(body: HTMLElement) {
    const add = el("section", "mg-add-folder");
    append(add, el("h3", "", "Ordner hinzufügen"), el("p", "mg-hint", "Windows-Explorer-Pfad einfügen. Geprüft wird der Pfad im verbundenen OneDrive."));
    const input = this.field(add, "Ordnerpfad", this.newFolderPath, value => {
      this.newFolderPath = value;
      this.folderPreview = undefined;
      add.querySelector(".mg-folder-preview")?.remove();
    });
    input.placeholder = "\\Projects\\Clients";
    const check = () => { this.newFolderPath = input.value.trim(); void this.addFolder(); };
    input.addEventListener("keydown", event => { if (event.key === "Enter" && !this.locked) { event.preventDefault(); check(); } });
    if (this.credential?.result === "quarantined") {
      append(add, el("p", "mg-warning", "Der Microsoft-Zugang ist gesperrt. Stelle ihn wieder her, bevor du den Ordnerpfad prüfst."));
      append(add, this.action("Zur Wiederherstellung", () => { this.step = 5; this.render(); }));
    } else if (this.accountId !== undefined && this.credential?.result === "valid" && this.credential.oneDriveRead === false) {
      append(add, el("p", "mg-warning", "Für die Ordnerprüfung fehlt der Microsoft-Lesezugriff auf OneDrive (Files.Read). Noch kein Agent erhält dadurch Ordnerzugriff."));
      const connect = this.action("OneDrive verbinden", () => { this.step = 5; void this.startAuth(true); this.render(); }, "primary");
      connect.disabled = !this.signInReady || this.authBusy || this.authState === "pending";
      append(add, connect);
    } else {
      const actions = el("div", "mg-path-actions");
      append(actions, this.action("Pfad prüfen", check), this.action("Gesamtes OneDrive hinzufügen …", () => { void this.addFolder(true); }));
      append(add, actions);
    }
    if (this.folderPreview) {
      const preview = el("div", "mg-folder-preview mg-status");
      if (this.folderPreview.link) {
        const { root, target } = this.folderPreview.link;
        append(preview, el("p", "", this.folderPreview.path + " → " + target),
          el("p", "mg-warning", root.label + ": " + Object.keys(root.agents).join(", ")),
          this.action("Geprüftes Ziel übernehmen", () => this.acceptFolder(), "primary"));
        if (root.shortcut_bindings === undefined && root.path === "/")
          append(preview, el("p", "mg-warning", "Bestandsschutz: bisherige dynamische Verknüpfungen bleiben aktiv. Eine explizite Liste ersetzt dieses Verhalten."));
      } else if (this.folderPreview.path === "/") {
        append(preview, el("p", "mg-warning", "Eigene Dateien umfasst das gesamte OneDrive des ausgewählten Kontos, einschließlich aller heutigen und zukünftigen Unterordner."), this.action("OneDrive-Stamm übernehmen", () => this.acceptFolder(), "primary"));
      } else append(preview, el("p", "", format("Im verbundenen OneDrive gefunden: {path}", { path: this.folderPreview.path })), this.action("Ordner übernehmen", () => this.acceptFolder(), "primary"));
      append(add, preview);
    }
    append(body, add);
  }

  private searchSwitches = new Map<string, SearchSwitch>();
  private searchReads = Promise.resolve();
  private searchPanel?: SearchPanel;
  private closeSearchPanel = () => {
    if (this.searchPanel?.timer !== undefined) clearTimeout(this.searchPanel.timer);
    this.searchPanel = undefined;
  };

  private renderSearchSetup(card: HTMLElement, root: Root, agentId: string, agentName: string) {
    const accountId = this.accountId;
    if (!root.permissions.read || !root.agents[agentId]?.permissions.read) return;
    const rootLabel = root.label;
    const eligible = () => this.step === 6 && root.label === rootLabel && this.authorized && !this.disposed && !this.signal.aborted && !this.locked
      && this.accountId === accountId && this.applicationStatus === "applied" && !this.statusError
      && !this.dirty && this.policy.services.onedrive.allowed_roots.includes(root)
      && root.permissions.read && root.agents[agentId]?.permissions.read === true;
    const de = currentLocale() === "de";
    const scope = [this.accountName, agentName, root.label].join(" · ");
    const key = JSON.stringify([accountId, rootLabel, agentId]);
    const existing = this.searchSwitches.get(key);
    const state: SearchSwitch = existing ?? { eligible, loading: true };
    const valid = () => this.searchSwitches.get(key) === state && eligible();
    if (!existing) {
      this.searchSwitches.set(key, state);
      // One observational read per eligible scope, serialized across renders.
      this.searchReads = this.searchReads.then(async () => {
        if (!valid()) return;
        try {
          const result = await this.read<SearchSetup>("microsoft-graph.search.setup",
            { action: "status", accountId: accountId ?? "@legacy", agentId, rootLabel });
          if (!valid()) return;
          if (result.status === "disabled") state.enabled = false;
          else if (result.status === "ready" || result.status === "preparing" ||
            (result.status === "degraded" && result.reason === "catalog_not_ready")) state.enabled = true;
        } catch { /* Unknown until an explicit status retry. */ }
        if (valid()) {
          state.loading = false;
          state.update?.();
        }
      });
    }
    const current = this.searchPanel;
    const request = async (action: "status" | "enable" | "disable" | "purge") => {
      if (!valid() || state.loading || this.searchPanel !== current || current?.busy) return;
      if (action === "purge" && !window.confirm((de
        ? "Lokalen Index endgültig löschen? Die OneDrive-Dateien bleiben erhalten."
        : "Permanently delete the local index? OneDrive files will be kept.") + "\n" + scope)) return;
      this.closeSearchPanel();
      const panel: SearchPanel = { root, agentId, eligible, busy: true,
        enabled: state.enabled };
      this.searchPanel = panel;
      this.render();
      const active = () => this.searchPanel === panel && valid();
      const run = async (operation: typeof action, remaining: number): Promise<void> => {
        if (!active()) return;
        let result: SearchSetup | undefined;
        try {
          const { status, protection, reason, catalog, activity } = await this.read<SearchSetup>(
            "microsoft-graph.search.setup", { action: operation, accountId: accountId ?? "@legacy", agentId, rootLabel });
          if (status === "disabled" || status === "preparing" || status === "ready" || status === "degraded")
            result = { status, protection, catalog, reason, activity };
          panel.catalogPending = !catalog && status === "degraded" && reason === "catalog_not_ready";
        } catch { /* Never replay an interrupted action. */ }
        if (!active()) return;
        panel.busy = false;
        panel.result = result;
        // A degraded reply is not confirmation of a requested change.
        if (result?.status === "disabled") panel.enabled = false;
        else if (result?.status === "ready" || result?.status === "preparing" ||
          (operation === "status" && result?.reason === "catalog_not_ready")) panel.enabled = true;
        else if (!result || operation === "purge" || result.reason === "setup_unavailable")
          panel.enabled = undefined;
        state.enabled = panel.enabled;
        panel.purgeUnconfirmed = operation === "purge" && result?.status !== "disabled";
        // Keep controls available during background reads; replacing the panel invalidates late replies.
        if (result?.status === "preparing" && remaining > 0)
          panel.timer = setTimeout(() => void run("status", remaining - 1), 5000);
        this.render();
      };
      // Poll bounded setup status only.
      await run(action, action === "enable" || action === "status" ? 37 : 0);
    };
    const check = this.action((de ? "Suchindex prüfen: " : "Check search index: ") + agentName, () => void request("status"), "ghost");
    const toggle = this.action("", () => {
      if (state.enabled !== undefined) void request(state.enabled ? "disable" : "enable");
    });
    toggle.setAttribute("role", "switch");
    state.update = () => {
      const on = state.enabled;
      const unknown = de ? "Suchindex: unbekannt" : "Search index: unknown";
      toggle.textContent = on === undefined ? unknown : on
        ? (de ? "AN · Suchindex deaktivieren" : "ON · Disable search index")
        : (de ? "AUS · Suchindex aktivieren" : "OFF · Enable search index");
      toggle.setAttribute("aria-label", (on === undefined ? unknown : de ? "Suchindex" : "Search index") + ": " + scope);
      toggle.setAttribute("aria-checked", String(on === true));
      toggle.setAttribute("aria-busy", String(state.loading));
      check.disabled = state.loading || !!current?.busy;
      toggle.disabled = check.disabled || on === undefined;
    };
    state.update();
    append(card, toggle, check);
    if (current?.root !== root || current.agentId !== agentId) return;

    const section = el("section", "mg-status mg-search-setup");
    const labels = de
      ? { disabled: "Deaktiviert", preparing: "In Vorbereitung", ready: "Bereit", degraded: "Eingeschränkt" }
      : { disabled: "Disabled", preparing: "Preparing", ready: "Ready", degraded: "Degraded" };
    const result = current.result;
    const status = el("p", "", current.busy ? (de ? "Bitte warten …" : "Please wait…")
      : result ? labels[result.status] : (de ? "Status unbekannt. Erneut prüfen." : "Status unknown. Check again."));
    status.setAttribute("role", "status");
    append(section, el("strong", "", scope), status, el("p", "mg-hint", de
      ? "Basissuche gemäß Zugriffsregeln. Index standardmäßig aktiv. Deaktivieren stoppt den Abgleich und behält lokale Daten. Löschen ist separat."
      : "Basic search remains subject to access rules. Index on by default. Disabling stops sync and retains local data. Delete separately."));
    if (current.purgeUnconfirmed) append(section, el("p", "mg-message", de
      ? "Das Löschen des lokalen Index wurde nicht bestätigt."
      : "Deletion of the local index was not confirmed."));
    if (current.catalogPending) append(section, el("p", "mg-hint", de
      ? "Der Katalog ist noch nicht bereit. Lass diesen Agenten mit seinen bestehenden Berechtigungen eine normale OneDrive-Suche in diesem Ordner ausführen und prüfe den Status erneut."
      : "The catalog is not ready. Have this agent run a normal authorized OneDrive search in this folder, then check the status again."));
    if (result) {
      // Only display local translations and bounded numeric values, never raw RPC text.
      const health = result.catalog;
      const state = health?.state ?? (result.reason === "access_denied" ? "policy-blocked"
        : result.reason === "unsupported_scope" ? "unsupported"
        : result.status === "preparing" ? "pending"
        : result.status === "degraded" && !current.catalogPending ? "failed" : undefined);
      const messages = {
        ready: health?.state === "ready" && health.complete === true
          ? ["Ranking ready. Coverage verified.", "Rangfolge bereit. Abdeckung geprüft."]
          : ["Ranking ready. Coverage is partial.", "Rangfolge bereit. Abdeckung ist unvollständig."],
        queued: ["Queued for automatic indexing.", "Zum automatischen Aufbau vorgemerkt."],
        pending: ["Preparing automatic indexing.", "Automatischer Aufbau wird vorbereitet."],
        "awaiting-session": ["No search session. Run an authorized search with this agent.", "Keine Suchsitzung. Mit diesem Agenten eine autorisierte Suche ausführen."],
        missing: ["No recursive catalog. Run an authorized recursive search if needed.", "Kein rekursiver Katalog. Bei Bedarf eine autorisierte rekursive Suche ausführen."],
        incomplete: ["Incomplete checkpoint. Resume with an authorized search.", "Unvollständiger Zwischenstand. Mit einer autorisierten Suche fortsetzen."],
        building: ["Building in the background.", "Aufbau läuft im Hintergrund."],
        refreshing: ["Catalog busy: check again shortly.", "Katalog belegt: In Kürze erneut prüfen."],
        stale: ["Stale: automatic refresh pending.", "Veraltet: Automatische Aktualisierung steht aus."],
        "policy-blocked": ["Blocked: check read access, session and folder instructions.", "Blockiert: Lesezugriff, Sitzung und Ordneranweisungen prüfen."],
        unsupported: ["Unsupported scope: choose an authorized subfolder.", "Nicht unterstützt: Einen autorisierten Unterordner wählen."],
        failed: ["Failed: check storage permissions, original key and connection. Do not reset the key.", "Fehler: Speicherrechte, ursprünglichen Schlüssel und Verbindung prüfen. Schlüssel nicht zurücksetzen."],
      };
      if (state && Object.hasOwn(messages, state))
        append(section, el("p", "mg-hint", messages[state][de ? 1 : 0]));
      const unknown = de ? "unbekannt" : "unknown";
      const observed = result.activity?.observedAt;
      const labels = {
        waiting: ["Waiting for a worker", "Wartet auf Verarbeitung"],
        active: ["Recent activity", "Kürzlich aktiv"],
        backoff: ["Scheduled pause. Wait before checking again.", "Geplante Pause. Später erneut prüfen."],
        overdue: ["Overdue. Check worker status and connection, then recheck.", "Überfällig. Dienststatus und Verbindung prüfen, dann erneut prüfen."],
        unknown: ["Activity unknown", "Aktivität unbekannt"],
      };
      if (result.status !== "disabled" && health) {
        const valid = typeof observed === "number" && Number.isSafeInteger(observed) && observed > 0 && observed <= 8640000000000000;
        const key = valid && typeof result.activity?.liveness === "string" && Object.hasOwn(labels, result.activity.liveness)
          ? result.activity.liveness : "unknown";
        append(section, el("p", "mg-hint", labels[key][de ? 1 : 0] + " · " +
          (de ? "Beobachtet: " : "Observed: ") + (valid ? new Date(observed).toISOString() : unknown)));
      }
      const at = health?.lastSync;
      const time = typeof at === "number" && Number.isSafeInteger(at) && at > 0 && at <= Date.now()
        ? new Date(at).toISOString() : unknown;
      const files = health?.state === "ready" && Number.isSafeInteger(health.files) && health.files >= 0 ? health.files : unknown;
      const freshness = health?.state === "ready" ? (de ? "aktuell" : "fresh")
        : health?.state === "stale" ? (de ? "veraltet" : "stale") : unknown;
      append(section, el("p", "mg-hint", de
        ? `Letzte erfolgreiche Synchronisierung: ${time} · Stand: ${freshness} · Autorisierte Dateien: ${files}`
        : `Last successful sync: ${time} · Freshness: ${freshness} · Authorized files: ${files}`));
      append(section, el("p", "", de
        ? "Der Suchindex wird lokal verschlüsselt gespeichert. Er enthält Metadaten, keine Dateiinhalte."
        : "The encrypted search index is stored locally. It contains metadata, not file contents."));
      append(section, el("p", "mg-hint", de
        ? "Privaten Schlüssel getrennt vom Backup aufbewahren. Bei TPM-Bindung reicht ein vollständiges Systembackup allein nicht zum Entschlüsseln. Gleichwertiger Zugriff auf dem Originalsystem bleibt ein Risiko."
        : "Keep the private key separate from backups. With TPM protection, a full system backup alone cannot unlock the index. Equivalent access on the original host remains a risk."));
      if (result.protection === "private-key" || result.protection === "system-bound")
        append(section, el("p", "", result.protection === "private-key"
          ? (de ? "Schutz: privater Schlüssel" : "Protection: private key")
          : (de ? "Schutz: systemgebunden" : "Protection: system-bound")));
    }
    const actions = el("div", "mg-root-actions");
    if (result) append(actions,
      this.action(de ? "Lokalen Index löschen …" : "Delete local index…", () => void request("purge"), "danger"));
    append(section, actions);
    append(card, section);
  }

  private renderOneDrive(body: HTMLElement) {
    const roots = this.policy.services.onedrive.allowed_roots;
    const assignments = roots.reduce((total, root) => total + Object.values(root.agents).filter(grant => Object.values(grant.permissions).some(Boolean)).length, 0);
    const heading = el("div", "mg-onedrive-heading");
    const title = el("div");
    append(title, el("p", "mg-hint", "Klicke auf ein Recht, um es zu ändern. Ohne aktives Recht wird der Agent entfernt. Änderungen werden erst nach Prüfen und Speichern wirksam."));
    append(heading, title, el("span", "mg-count", format("{count} Zuweisungen", { count: assignments })));
    append(body, heading);
    this.renderFolderInput(body);
    if (!roots.length) { append(body, el("p", "mg-message", "Noch kein OneDrive-Ordner freigegeben.")); return; }
    append(body, el("h2", "mg-folder-list-title", "Freigegebene Ordner"));
    const showSearch = !this.locked && this.applicationStatus === "applied" && !this.statusError && !this.dirty;
    const grid = el("div", "mg-root-grid");
    for (const [index, root] of roots.entries()) {
      const card = el("article", "mg-root-card");
      const header = el("div", "mg-root-header");
      const name = root.path.split("/").filter(Boolean).at(-1) || "Eigene Dateien (/)";
      const folderHeading = el("h3", "", name);
      folderHeading.tabIndex = -1; folderHeading.dataset.folder = root.label;
      const identity = el("div", "mg-root-identity"); append(identity, folderHeading, el("p", "mg-root-path", root.path));
      append(header, identity, el("span", "mg-descendants", "Inkl. Unterordner")); append(card, header);
      append(card, el("h4", "mg-folder-heading", "Agenten und ihre Rechte"));
      const agents = Object.entries(root.agents).filter(([, grant]) => Object.values(grant.permissions).some(Boolean));
      if (!agents.length) {
        append(card, el("p", "mg-empty-grants", "Noch kein Agent berechtigt."));
        if (this.host.agents.rows.length && !this.initial?.services.onedrive.allowed_roots.some(saved => saved.label === root.label))
          append(card, el("p", "mg-hint", "Der Ordner ist im Entwurf. Wähle als Nächstes über „Agent hinzufügen“ aus, wer Zugriff erhalten soll."));
      }
      for (const [agentId, grant] of agents) {
        const row = el("div", "mg-agent-row");
        const agentName = this.agentLabel(agentId);
        const agentLabel = el("strong", "mg-agent-name", agentName);
        const rights = el("div", "mg-rights");
        for (const [op, label] of [["read", "Lesen"], ["write", "Schreiben"], ["delete", "Löschen"]] as const) {
          const enabled = grant.permissions[op] === true;
          const badge = this.action(`${enabled ? "✓" : "–"} ${localize(label)}`, () => {
            grant.permissions[op] = !enabled;
            if (!Object.values(grant.permissions).some(Boolean)) delete root.agents[agentId];
            for (const right of ["read", "write", "delete"] as const)
              root.permissions[right] = Object.values(root.agents).some(agent => agent.permissions[right] === true);
            this.render();
            const replacement = [...this.container.querySelectorAll<HTMLButtonElement>(".mg-right")]
              .find(control => control.dataset.root === root.label && control.dataset.agent === agentId && control.dataset.right === op);
            (replacement ?? [...this.container.querySelectorAll<HTMLButtonElement>(".mg-add-agent")]
              .find(control => control.dataset.root === root.label))?.focus();
          }, `mg-right ${enabled ? "is-allowed" : "is-denied"}`);
          badge.setAttribute("aria-label", format("{right} für {agent} auf {path}", { right: localize(label), agent: agentName, path: root.path }));
          badge.setAttribute("aria-pressed", String(enabled));
          badge.dataset.root = root.label; badge.dataset.agent = agentId; badge.dataset.right = op;
          append(rights, badge);
        }
        append(row, agentLabel, rights, this.agentAccessMenu(root, agentId, agentName, index)); append(card, row);
        if (showSearch) this.renderSearchSetup(card, root, agentId, agentName);
      }
      if (this.editingAccess?.rootLabel === root.label) this.renderAccessEditor(card, root);
      else {
        const available = this.host.agents.rows.filter(agent => !agents.some(([agentId]) => agentId === agent.id));
        if (available.length) {
          const addAgent = this.action("+ Agent hinzufügen", () => { this.editingAccess = { rootLabel: root.label, agentId: available[0]!.id, permissions: { read: false, write: false, delete: false } }; this.render(); }, "ghost mg-add-agent");
          addAgent.dataset.root = root.label; append(card, addAgent);
        }
        else if (!this.host.agents.rows.length) append(card, el("p", "mg-hint", "Keine Agenten gefunden."));
      }
      const settings = el("div", "mg-folder-settings");
      const instructions = el("section");
      append(instructions, el("h4", "mg-folder-heading", "Arbeitsanweisungen"));
      append(instructions, el("p", "mg-hint", currentLocale() === "de"
        ? "Agentenanweisung: Bei bekanntem Dateinamen mit filename_exact suchen, bei genauem Pfad ab dem freigegebenen Ordner mit filename_ranked. Bei thematischen Anfragen selbst aus dem Auftragskontext wenige passende Varianten bilden (Synonyme, Abkürzungen, ggf. Übersetzungen) und als variants im selben onedrive_search-Aufruf übergeben. Namen, Nummern, Jahre und Suchbereich beibehalten."
        : "For a known filename use filename_exact; for an exact root-relative path use filename_ranked with the path as query. For topical requests derive a few relevant variants yourself from task context (synonyms, abbreviations, translations when useful); pass them together in variants in the same onedrive_search call. Preserve names, numbers, years and scope."));
      this.renderInstructionsControl(instructions, root, index);
      const shortcuts = el("section");
      append(shortcuts, el("h4", "mg-folder-heading", "Verknüpfte Unterordner"));
      if (this.freshFolders.has(root) || root.shortcut_bindings === undefined) {
        append(shortcuts, el("p","mg-hint",currentLocale()==="de"
          ? "Bei Lese- und Schreibrecht prüft das Plugin direkt verknüpfte Ordner beim Start automatisch. Geänderte Ziele bleiben gesperrt."
          : "With read and write access, the plugin verifies directly linked folders at startup. Changed targets remain blocked."));
        if (!this.freshFolders.has(root)) {
          const advanced = el("details");
          append(advanced, el("summary", "", currentLocale()==="de" ? "Optional: Zugriff auf ausgewählte Ziele beschränken" : "Optional: restrict access to selected targets"));
          this.renderShortcutBindings(advanced, root);
          append(shortcuts, advanced);
        }
      } else this.renderShortcutBindings(shortcuts, root);
      append(settings, instructions, shortcuts);
      append(card, settings);
      const actions = el("div", "mg-root-actions");
      append(actions, this.action("Ordnerfreigabe entfernen", () => { if (window.confirm(format("Den Ordner {path} für alle Agenten entfernen?", { path: root.path }))) { roots.splice(index, 1); if (this.editingAccess?.rootLabel === root.label) this.editingAccess = undefined; this.render(); } }, "danger"));
      append(card, actions); append(grid, card);
    }
    append(body, grid);
  }
  private renderShortcutBindings(card: HTMLElement, root: Root) {
    const section = el("div", "mg-shortcut-bindings");
    if (root.shortcut_bindings === undefined && root.path === "/") {
      append(section, el("p", "mg-warning", "Bestandsschutz: bisherige dynamische Verknüpfungen bleiben aktiv. Eine explizite Liste ersetzt dieses Verhalten."));
      append(section, this.action("Auf explizite Verknüpfungsliste umstellen", () => {
        root.shortcut_bindings = [];
        this.confirmedRemoval = false; this.render();
      }, "ghost"));
    }
    for (const binding of root.shortcut_bindings ?? []) {
      append(section, el("p", "", this.shortcutSummary(binding)),
        this.action("Verknüpfung entfernen", () => {
          root.shortcut_bindings = root.shortcut_bindings!.filter(pin => pin.path !== binding.path);
          this.confirmedRemoval = false; this.render();
        }, "ghost"));
    }
    const treeStatus = el("div", "mg-hint");
    const scan = this.action("Verlinkte Unterordner gemeinsam prüfen", async () => {
      const accountId = this.accountId;
      const before = canonicalPolicy(root);
      const current = () => !this.disposed && !this.locked && accountId === this.accountId &&
        section.isConnected && canonicalPolicy(root) === before;
      scan.disabled = true;
      treeStatus.textContent = localize("Unterordner werden geprüft …");
      try {
        const preview = await this.read<{ root_drive_id: string; root_item_id: string; bindings: ShortcutBinding[] }>(
          "microsoft-graph.configuration.resolveFolder", { path: root.path, shortcutTree: true });
        if (!current() || preview.root_drive_id !== root.drive_id || preview.root_item_id !== root.item_id)
          throw Error("shortcut_scope_changed");
        treeStatus.textContent = localize(preview.bindings.length ? "Geprüfte Ziele für diese Ordnerfreigabe:" : "Keine Ordnerverknüpfungen gefunden.");
        for (const pin of preview.bindings) append(treeStatus, el("p", "", this.shortcutSummary(pin)));
        append(treeStatus, this.action("Geprüfte Liste für diese Freigabe übernehmen", () => {
          if (!current()) return;
          root.shortcut_bindings = clone(preview.bindings);
          this.confirmedRemoval = false; this.render();
        }, "primary"));
      } catch {
        treeStatus.textContent = localize("Der Ordnerbaum konnte nicht vollständig geprüft werden. Keine Zielbindung wurde geändert.");
      } finally { scan.disabled = false; }
    }, "ghost");
    append(section, scan, treeStatus);
    const input = el("input") as HTMLInputElement;
    input.placeholder = localize("Unterordner/SharePoint-Verknüpfung");
    input.setAttribute("aria-label", localize("Relativer Pfad der OneDrive-Verknüpfung"));
    const status = el("p", "mg-hint");
    const verify = this.action("Verknüpfung prüfen", async () => {
      const relativePath = input.value.trim();
      const bindings = clone(root.shortcut_bindings ?? []);
      const accountId = this.accountId;
      verify.disabled = true;
      try {
        const preview = await this.read<{ root_drive_id: string; root_item_id: string; binding: ShortcutBinding; targetName?: string }>(
          "microsoft-graph.configuration.resolveFolder", { path: root.path, shortcut: { relativePath, bindings } });
        if (this.disposed || this.locked || accountId !== this.accountId || !section.isConnected ||
            preview.root_drive_id !== root.drive_id || preview.root_item_id !== root.item_id ||
            canonicalPolicy(root.shortcut_bindings ?? []) !== canonicalPolicy(bindings)) throw Error("shortcut_scope_changed");
        status.textContent = [preview.targetName, this.shortcutSummary(preview.binding)].filter(Boolean).join(" · ");
        const accept = this.action("Geprüftes Ziel übernehmen", () => {
          if (this.locked || accountId !== this.accountId ||
              canonicalPolicy(root.shortcut_bindings ?? []) !== canonicalPolicy(bindings)) return;
          root.shortcut_bindings = [...bindings.filter(pin => pin.path !== preview.binding.path), preview.binding];
          this.confirmedRemoval = false; this.render();
        }, "primary");
        append(status, accept);
      } catch { status.textContent = localize("Verknüpfung oder Ziel konnte nicht verifiziert werden."); }
      finally { verify.disabled = false; }
    }, "ghost");
    append(section, input, verify, status);
    append(card, section);
  }

  private shortcutSummary(binding: ShortcutBinding): string {
    return binding.path + " → " + binding.drive_id + " / " + binding.item_id;
  }

  private agentAccessMenu(root: Root, agentId: string, agentName: string, rootIndex: number): HTMLElement {
    const wrap = el("div", "mg-agent-actions");
    const panel = el("div", "mg-agent-menu");
    panel.id = `${this.helpIdPrefix}-agent-${rootIndex}-${Object.keys(root.agents).indexOf(agentId)}`;
    panel.setAttribute("popover", "auto");
    panel.setAttribute("role", "menu");
    const label = format("Aktionen für {agent} auf {path}", { agent: agentName, path: root.path });
    panel.setAttribute("aria-label", label);
    const trigger = this.action("⋯", () => {}, "ghost mg-agent-menu-trigger");
    trigger.dataset.agent = agentId;
    trigger.dataset.root = root.label;
    trigger.dataset.focusKey = JSON.stringify(["agent-menu", root.label, agentId]);
    trigger.setAttribute("aria-label", label);
    trigger.setAttribute("aria-haspopup", "menu");
    trigger.setAttribute("aria-controls", panel.id);
    trigger.setAttribute("aria-expanded", "false");
    trigger.setAttribute("popovertarget", panel.id);
    const remove = this.action("Zugriff entfernen…", () => {
      // This edits only the explicit assignment in the private draft. Root caps,
      // other agents and ancestor grants are deliberately left untouched.
      panel.hidePopover?.();
      const confirmed = window.confirm(format("Zugriff von {agent} auf {path} entfernen? Nur diese direkte Zuweisung wird entfernt. Andere Agenten bleiben unverändert. Zugriffe über übergeordnete Ordner bleiben wirksam. Die Änderung wird erst nach Prüfen und Speichern wirksam.", { agent: agentName, path: root.path }));
      if (!confirmed || this.locked) { trigger.focus(); return; }
      delete root.agents[agentId];
      this.render();
      [...this.container.querySelectorAll<HTMLButtonElement>(".mg-add-agent")]
        .find(control => control.dataset.root === root.label)?.focus();
    }, "danger");
    remove.setAttribute("role", "menuitem");
    remove.setAttribute("autofocus", "");
    panel.addEventListener("beforetoggle", event => {
      const open = (event as ToggleEvent).newState === "open";
      trigger.setAttribute("aria-expanded", String(open));
      if (open) {
        const anchor = trigger.getBoundingClientRect();
        // Set a bounded top-layer position before painting, including RTL.
        panel.style.left = `${Math.max(16, Math.min(anchor.right - 220, window.innerWidth - 236))}px`;
        panel.style.top = `${Math.max(16, Math.min(anchor.bottom + 4, window.innerHeight - 72))}px`;
      }
    });
    trigger.addEventListener("keydown", event => {
      if (event.key === "ArrowDown" || event.key === "ArrowUp") {
        event.preventDefault(); panel.showPopover?.(); remove.focus();
      }
    });
    panel.addEventListener("keydown", event => {
      if (["ArrowDown", "ArrowUp", "Home", "End"].includes(event.key)) { event.preventDefault(); remove.focus(); }
      if (event.key === "Escape") { event.preventDefault(); panel.hidePopover?.(); trigger.focus(); }
      if (event.key === "Tab") panel.hidePopover?.();
    });
    append(panel, remove); append(wrap, trigger, panel);
    return wrap;
  }
  private renderInstructionsControl(card: HTMLElement, root: Root, index: number) {
    const row = el("div", "mg-instructions-control");
    const input = this.checkbox(row, "AGENTS.md als Arbeitsanweisungen verwenden", root.agents_instructions === "trusted", checked => {
      if (checked) root.agents_instructions = "trusted";
      else delete root.agents_instructions;
      this.render();
    });
    input.dataset.focusKey = JSON.stringify(["instructions", "checkbox", root.label]);
    append(row, el("p", "mg-hint", "Gilt für alle Agenten mit Lesezugriff auf diesen Ordner. Erteilt keine zusätzlichen Rechte."));
    const panel = el("div", "mg-instructions-help");
    panel.id = `${this.helpIdPrefix}-${index}`;
    panel.dataset.root = root.label;
    panel.setAttribute("popover", "auto");
    panel.setAttribute("role", "note");
    panel.setAttribute("aria-label", localize("Informationen zu AGENTS.md-Arbeitsanweisungen"));
    append(panel,
      el("p", "", "Vor OneDrive-Zugriffen erhalten berechtigte Agenten die passenden AGENTS.md-Arbeitsanweisungen und müssen deren Empfang bestätigen. Aktiviere dies nur, wenn du den Bearbeitern dieser Dateien vertraust – auch zukünftige Änderungen können die Agenten anleiten."),
      el("p", "", "Zusätzliche Zugriffsrechte entstehen nicht; Sicherheitsregeln bleiben vorrangig. Die Bestätigung garantiert keine vollständige Befolgung."),
      el("p", "", "Voraussetzung: Im freigegebenen Hauptordner liegt eine AGENTS.md. Änderungen an Dateien können wegen des Caches bis zu einer Stunde verzögert erkannt werden."));
    // Declarative invocation lets the browser coordinate touch light-dismiss
    // with same-button toggling, Escape and focus return.
    const info = this.action("ⓘ", () => {}, "ghost mg-instructions-info");
    info.setAttribute("popovertarget", panel.id);
    info.dataset.focusKey = JSON.stringify(["instructions", "help", root.label]);
    info.setAttribute("aria-label", localize("Informationen zu AGENTS.md-Arbeitsanweisungen"));
    info.setAttribute("aria-controls", panel.id);
    info.setAttribute("aria-expanded", "false");
    panel.addEventListener("beforetoggle", event => {
      const open = (event as ToggleEvent).newState === "open";
      info.setAttribute("aria-expanded", String(open));
      panel.dataset.open = String(open);
      if (open) { this.instructionsHelpRoot = root.label; requestAnimationFrame(this.positionInstructionsHelp); }
      else if (panel.isConnected && this.instructionsHelpRoot === root.label) this.instructionsHelpRoot = undefined;
    });
    append(row, info, panel); append(card, row);
  }
  private renderAccessEditor(card: HTMLElement, root: Root) {
    const editing = this.editingAccess!;
    const panel = el("div", "mg-access-editor");
    append(panel, el("h4", "", "Agent hinzufügen"));
    const label = el("label", "mg-field"); append(label, el("span", "mg-label", "Agent"));
    const select = el("select");
    for (const agent of this.host.agents.rows.filter(agent => !Object.values(root.agents[agent.id]?.permissions ?? {}).some(Boolean))) {
      const option = el("option", "", this.agentLabel(agent.id)); option.value = agent.id; option.selected = agent.id === editing.agentId; append(select, option);
    }
    select.addEventListener("change", () => { editing.agentId = select.value; }); append(label, select); append(panel, label);
    const rights = el("div", "mg-editor-rights");
    for (const [op, label] of [["read", "Lesen"], ["write", "Schreiben"], ["delete", "Löschen"]] as const)
      this.checkbox(rights, label, editing.permissions[op], value => { editing.permissions[op] = value; });
    append(panel, rights, el("p", "mg-hint", "Ohne ausgewähltes Recht wird der Agent aus diesem Bereich entfernt."));
    const actions = el("div", "mg-editor-actions");
    append(actions, this.action("Abbrechen", () => { this.editingAccess = undefined; this.render(); }, "ghost"));
    append(actions, this.action("In Entwurf übernehmen", () => {
      if (this.freshFolders.has(root) && root.shortcut_bindings?.length===0 && Object.values(editing.permissions).some(Boolean))
        delete root.shortcut_bindings;
      if (Object.values(editing.permissions).some(Boolean)) root.agents[editing.agentId] = { permissions: { ...editing.permissions } };
      else delete root.agents[editing.agentId];
      for (const op of ["read", "write", "delete"] as const) root.permissions[op] = Object.values(root.agents).some(agent => agent.permissions[op] === true);
      this.editingAccess = undefined; this.render();
    }, "primary"));
    append(panel, actions); append(card, panel);
  }
  private renderServices(body: HTMLElement) {
    append(body, el("p", "", "Wähle, welche Dienste der Agent nutzen darf. Ein neuer Zugang umfasst alle Funktionen des Dienstes. Bestehende eingeschränkte Zugänge bleiben unverändert."));
    const agentId = this.renderAgentPicker(body);
    if (!agentId) { append(body, el("p", "mg-message", "Keine Agenten gefunden.")); return; }
    const grid = el("div", "mg-access-grid");
    const folders = el("div", "mg-access-folders");
    const services = el("section", "mg-access-services mg-section");
    append(services, el("h2", "", "Microsoft-Dienste"), el("p", "mg-hint", "Zugriff auf Kalender, E-Mail, Kontakte und To Do."));
    this.renderAgentFolders(folders, agentId);
    append(grid, folders, services); append(body, grid);
    for (const service of ["calendar", "mail", "contacts", "todo"] as const) {
      const card = el("fieldset", "mg-section"); append(card, el("legend", "", serviceNames[service]));
      const grants = this.policy.services[service]?.agents ?? {}; const existing = grants[agentId];
      this.checkbox(card, format("{service} nutzen", { service: localize(serviceNames[service]) }), !!existing, checked => {
        const key = `${service}:${agentId}`;
        if (checked) {
          if (service === "contacts") this.policy.services.contacts ??= { agents: {} };
          this.policy.services[service]!.agents[agentId] = existing ?? this.removedServiceGrants[key] ?? { operations: [...operations[service]] };
        }
        else { if (existing) this.removedServiceGrants[key] = clone(existing); delete grants[agentId]; }
        this.render();
      });
      if (existing && existing.operations.length < operations[service].length) append(card, el("p", "mg-hint", "Bestehender Zugang ist auf einzelne Funktionen eingeschränkt. Diese Einschränkung bleibt erhalten."));
      if (existing && !this.dirty && this.initial) {
        try {
          const exposure = planSelectedServiceToolExposure(this.initial, service, agentId, this.snapshot?.config.agents?.entries, this.snapshot?.config.tools?.deny);
          if (Object.keys(exposure.patch).length) {
            append(card, el("p", "mg-warning", "Regel gespeichert. Benötigte Agent-Tools fehlen noch; der Zugang ist nicht vollständig aktiv."));
            append(card, el("p", "mg-hint", Object.values(exposure.expected).flatMap(entry => entry.value.filter(name => !this.snapshot?.config.agents?.entries?.[agentId]?.tools?.[entry.key]?.includes(name))).join(", ")));
            append(card, this.action("Agent-Tools aktivieren", () => { void this.repairServiceTools(service, agentId); }));
          }
        } catch { append(card, el("p", "mg-warning", "Agent-Tools sind durch die Agent-Policy gesperrt. Deny-Regeln bleiben unverändert.")); }
      }
      // Calendar access also has a separate resource scope shown below.
      if (service !== "calendar") append(card, el("p", "mg-hint mg-service-scope", !existing ? "Kein Dienstzugriff"
        : existing.operations.length < operations[service].length ? "Eingeschränkter Dienstzugriff" : "Alle Dienstfunktionen freigegeben"));
      if (service === "calendar") this.renderCalendarAccess(card, agentId, existing);
      append(services, card);
    }
  }
  private calendarChoices(): Array<{ id: string; name: string }> {
    return [{ id: "me", name: "Standardkalender" }, ...(this.calendarCatalog?.calendars ?? [])
      .filter(calendar => calendar.id !== this.calendarCatalog?.defaultCalendarId && calendar.id !== "me")];
  }
  private calendarName(id: string): string {
    return this.calendarChoices().find(calendar => calendar.id === id)?.name ?? (id === this.calendarCatalog?.defaultCalendarId ? localize("Standardkalender (direkte Kalender-ID)") : format("Kalender-ID: {id}", { id }));
  }
  private renderCalendarAccess(card: HTMLElement, agentId: string, grant?: Grant) {
    if (!grant) { append(card, el("p", "mg-hint", "Gesperrt · kein Kalender freigegeben.")); return; }
    const selected = grant.resources ?? ["me"];
    const choices = this.calendarChoices();
    const defaultId = this.calendarCatalog?.defaultCalendarId;
    const known = new Set([...choices.map(choice => choice.id), ...(defaultId ? [defaultId] : [])]);
    const unknown = selected.filter(resource => !known.has(resource));
    const summary = selected.length === 1 && selected[0] === "me" ? localize("Eingeschränkt · nur Standardkalender")
      : defaultId && selected.includes(defaultId) ? format("{count} Kalender-Ressourcen freigegeben (inkl. Standardkalender-ID)", { count: selected.length })
      : this.calendarCatalogState === "ready" && !unknown.length ? format("{selected} von {total} Kalendern freigegeben", { selected: selected.length, total: choices.length })
      : format("{count} Kalender freigegeben · Liste nicht vollständig prüfbar", { count: selected.length });
    append(card, el("p", "mg-calendar-summary", summary));
    if (this.calendarCatalogState === "loading") append(card, el("p", "mg-hint", "Verfügbare Kalender werden geladen …"));
    if (this.credential?.result === "quarantined") {
      append(card, el("p", "mg-warning", "Der Microsoft-Zugang ist gesperrt. Bestehende Kalenderfreigaben bleiben erhalten."));
      append(card, this.action("Zur Wiederherstellung", () => { this.step = 5; this.render(); }));
    } else if (this.calendarCatalogState === "error") {
      append(card, el("p", "mg-warning", "Kalenderliste nicht ladbar. Bestehende Freigaben bleiben erhalten; weitere Kalender können erst nach erneutem Laden ausgewählt werden."));
      append(card, this.action("Kalenderliste erneut laden", () => { void this.loadCalendars(); }));
    }
    const list = el("div", "mg-calendar-list");
    const defaultIdChoice = defaultId && selected.includes(defaultId) ? [{ id: defaultId, name: localize("Standardkalender (direkte Kalender-ID)") }] : [];
    for (const choice of [...choices, ...defaultIdChoice, ...unknown.map(id => ({ id, name: this.calendarName(id) }))]) {
      const label = unknown.includes(choice.id) ? format("{name} · nicht verifizierbar", { name: choice.name }) : choice.name;
      this.checkbox(list, label, selected.includes(choice.id), checked => {
        const next = checked ? [...new Set([...selected, choice.id])] : selected.filter(id => id !== choice.id);
        if (next.length) grant.resources = next;
        else { delete this.policy.services.calendar.agents[agentId]; this.removedServiceGrants[`calendar:${agentId}`] = clone(grant); }
        this.confirmedRemoval = false; this.render();
      });
    }
    append(card, list, el("p", "mg-hint", "Die Auswahl gilt nur für diesen Agenten. Funktionsrechte bleiben unverändert; Änderungen werden erst nach Prüfen und Speichern aktiv."));
  }
  private renderApprovals(body: HTMLElement) {
    append(body, el("p", "", "Diese Regeln gelten für das ausgewählte Konto. Agentenrechte bleiben erforderlich."));
    for (const service of ["onedrive", "calendar", "mail", "contacts", "todo"] as const) {
      const card = el("fieldset", "mg-section mg-approval-rules"); append(card, el("legend", "", serviceNames[service]));
      append(card, el("p", "mg-hint", "Unkritisch · Lesen und Suchen: keine Rückfrage."));
      const configured = this.policy.rules.warningApprovalsByService ?? {};
      const baseline = this.snapshot?.config?.plugins?.entries?.[id]?.config?.warningApprovalsRequired !== false;
      this.checkbox(card, "Warn-Aktionen · Erstellen oder Ändern: vorher fragen", configured[service] ?? baseline, checked => {
        this.policy.rules.warningApprovalsByService = { ...configured, [service]: checked }; this.render();
      });
      const critical = service === "onedrive" ? "Löschen" : service === "calendar" ? "Löschen oder auf Termine antworten" : service === "mail" ? "Löschen oder E-Mail senden" : "Löschen";
      const criticalRules = this.policy.rules.criticalApprovalsByService ?? {};
      this.checkbox(card, format("Kritisch · {action}: vorher einzeln fragen", { action: localize(critical) }), criticalRules[service] !== false, checked => {
        this.policy.rules.criticalApprovalsByService = { ...criticalRules, [service]: checked }; this.render();
      });
      append(body, card);
    }
  }
  private renderReview(body: HTMLElement) {
    append(body, el("p", "mg-hint", "Prüfe Konto, Agent und Ordnerpfad. AGENTS.md gilt für den gesamten Ordner und gewährt keine zusätzlichen Rechte."));
    append(body, el("p", "", "Prüfe die Zugriffe und Rückfragen. Benötigte Microsoft-Graph-Tools werden für berechtigte Agenten zusammen mit den Microsoft-Graph-Regeln freigeschaltet."));
    try {
      const exposure = planChangedToolExposure(this.initial ?? this.policy, this.policy, this.snapshot?.config?.agents?.entries, this.snapshot?.config?.tools?.deny);
      for (const [agentId, entry] of Object.entries(exposure.expected)) append(body, el("p", "mg-status", format("{agent}: zusätzliche Microsoft-Graph-Tools · {tools}", { agent: agentId, tools: entry.value.filter(name => !this.snapshot?.config?.agents?.entries?.[agentId]?.tools?.[entry.key]?.includes(name)).join(", ") })));
    } catch { append(body, el("p", "mg-warning", "Microsoft-Graph-Tool-Freigabe ist mit der aktuellen Agent-Policy nicht vereinbar. Speichern wird verhindert.")); }
    append(body, el("p", "mg-status", policySummary(this.policy).join(" · ")));
    const previousRoots = this.initial?.services.onedrive.allowed_roots ?? [];
    const nextRoots = this.policy.services.onedrive.allowed_roots;
    for (const label of new Set([...previousRoots, ...nextRoots].map(root => root.label))) {
      const before = previousRoots.find(root => root.label === label);
      const after = nextRoots.find(root => root.label === label);
      if (after && (after.shortcut_bindings !== undefined || before?.shortcut_bindings !== undefined)) {
        append(body, el("p", "mg-calendar-review", format("{path} · Lokale Unterordner rekursiv; verlinkte Unterordner nur für folgende festgebundene Ziele. Rechte gelten am Original. Microsoft prüft zusätzlich.", { path: after.path })));
        for (const pin of after.shortcut_bindings ?? []) append(body, el("p", "", this.shortcutSummary(pin)));
        for (const pin of before?.shortcut_bindings ?? [])
          if (!after.shortcut_bindings?.some(candidate => canonicalPolicy(candidate) === canonicalPolicy(pin)))
            append(body, el("p", "mg-warning", format("Entzogen: {target}", { target: this.shortcutSummary(pin) })));
        if (before?.path === "/" && before.shortcut_bindings === undefined && after.shortcut_bindings !== undefined)
          append(body, el("p", "mg-warning", "Die bisher dynamische Verknüpfungsreichweite entfällt."));
        for (const [agentId, grant] of Object.entries(after.agents)) {
          const rights = (["read", "write", "delete"] as const).filter(op => after.permissions[op] && grant.permissions[op]);
          if (rights.length) append(body, el("p", "", (this.agentLabel(agentId)) +
            " · " + rights.map(op => localize(({ read: "Lesen", write: "Schreiben", delete: "Löschen" })[op])).join(", ")));
        }
      }
      for (const agentId of new Set([...Object.keys(before?.agents ?? {}), ...Object.keys(after?.agents ?? {})])) {
        const name = this.agentLabel(agentId);
        for (const [right, rightLabel] of [["read", "Lesen"], ["write", "Schreiben"], ["delete", "Löschen"]] as const) {
          const had = before?.agents[agentId]?.permissions[right] === true;
          const has = after?.agents[agentId]?.permissions[right] === true;
          if (had !== has) append(body, el("p", "mg-calendar-review", format(has ? "{agent} · {path}: {right} erlaubt" : "{agent} · {path}: {right} entzogen", { agent: name, path: after?.path ?? before!.path, right: localize(rightLabel) })));
        }
      }
    }
    for (const agentId of new Set([...Object.keys(this.initial?.services.calendar.agents ?? {}), ...Object.keys(this.policy.services.calendar.agents)])) {
      const before = this.initial?.services.calendar.agents[agentId]?.resources ?? (this.initial?.services.calendar.agents[agentId] ? ["me"] : []);
      const after = this.policy.services.calendar.agents[agentId]?.resources ?? (this.policy.services.calendar.agents[agentId] ? ["me"] : []);
      const added = after.filter(id => !before.includes(id)); const removed = before.filter(id => !after.includes(id));
      const name = this.agentLabel(agentId);
      if (added.length) append(body, el("p", "mg-calendar-review", format("{agent}: freigegeben · {calendars}", { agent: name, calendars: added.map(id => this.calendarName(id)).join(", ") })));
      if (removed.length) append(body, el("p", "mg-calendar-review", format("{agent}: entzogen · {calendars}", { agent: name, calendars: removed.map(id => this.calendarName(id)).join(", ") })));
    }

    const newScopes = this.scopes.filter(scope => !this.initialScopes.includes(scope));
    if (this.pluginEnabled && newScopes.length) append(body, el("p", "mg-warning", format("Neue Microsoft-Berechtigungen ({scopes}) benötigen nach dem Speichern eine Reautorisierung. Bis dahin bleiben diese Aktionen gesperrt.", { scopes: newScopes.join(", ") })));
    const approvals = this.policy.rules.warningApprovalsByService ?? {};
    for (const service of ["onedrive", "calendar", "mail", "contacts", "todo"] as const) {
      if (approvals[service] === false) append(body, el("p", "mg-warning", format("{service}: Warn-Aktionen dürfen ohne Rückfrage ausgeführt werden.", { service: localize(serviceNames[service]) })));
      if (this.policy.rules.criticalApprovalsByService?.[service] === false) append(body, el("p", "mg-warning", format("{service}: Kritische Aktionen dürfen ohne Rückfrage ausgeführt werden.", { service: localize(serviceNames[service]) })));
    }
    if (!this.dirty) { append(body, el("p", "", "Keine Änderungen zum Speichern.")); return; }
    if (JSON.stringify(this.initial) !== JSON.stringify(this.policy)) this.checkbox(body, "Ich habe die Zugriffsänderungen geprüft, auch entzogene Rechte", this.confirmedRemoval, v => { this.confirmedRemoval = v; });

  }
  private async validate(candidate = this.policy): Promise<boolean> {
    const epoch = ++this.validationEpoch;
    this.error = "";
    // The host roster is a UI projection, not the authority for unchanged
    // grants. Keep the roster check for access edits and server validation for all saves.
    if (!this.initial || canonicalPolicy(candidate.services) !== canonicalPolicy(this.initial.services)) {
      const roster = new Set(this.host.agents.rows.map(a => a.id));
      for (const service of ["calendar", "mail", "contacts", "todo"] as const) for (const agent of Object.keys(candidate.services[service]?.agents ?? {})) if (!roster.has(agent)) { this.error = format("Unknown configured agent: {agent}", { agent }); this.render(); return false; }
      for (const root of candidate.services.onedrive.allowed_roots) for (const agent of Object.keys(root.agents)) if (!roster.has(agent)) { this.error = format("Unknown configured agent: {agent}", { agent }); this.render(); return false; }
    }
    try { const result = await this.read<{ valid: boolean; requiredScopes: string[]; policyHash?: string }>("microsoft-graph.configuration.validate", { policy: candidate }); if (epoch !== this.validationEpoch || this.disposed) return false; this.scopes = result.requiredScopes; if (this.operation && candidate === this.operation.target) this.operation.targetHash = result.policyHash; this.render(); return result.valid; }
    catch { if (epoch !== this.validationEpoch || this.disposed) return false; this.error = "Policy validation failed. Check root labels, paths, IDs, and grant resources."; this.render(); return false; }
  }
  private async repairServiceTools(service: "calendar" | "mail" | "contacts" | "todo", agent: string) {
    if (this.dirty || this.locked || !this.initial || !this.authorized) return;
    const target = clone(this.initial);
    this.busy = true; this.error = ""; this.render();
    try {
      const [fresh, active, validation] = await Promise.all([
        this.read<ConfigSnapshot>("config.get"), this.readActivePolicy(),
        this.read<{ valid: boolean; policyHash?: string }>("microsoft-graph.configuration.validate", { policy: target }),
      ]);
      if (this.disposed || this.signal.aborted || !this.authorized) return;
      if (canonicalPolicy(policyAt(fresh.config?.plugins?.entries?.[id]?.config, this.accountId)) !== canonicalPolicy(target) || authoredPolicySource(fresh, this.accountId) !== this.includeName)
        throw new Error("Die Regeln wurden inzwischen geändert. Lade den aktuellen Stand neu.");
      if (!validation.valid || !validation.policyHash || !active.available || active.hash !== validation.policyHash)
        throw new Error("Die gespeicherten Regeln sind noch nicht nachweisbar aktiv. Prüfe zuerst den Aktivierungsstatus.");
      const exposure = planSelectedServiceToolExposure(target, service, agent, fresh.config.agents?.entries, fresh.config.tools?.deny);
      if (!Object.keys(exposure.patch).length) { this.snapshot = fresh; return; }
      this.stopStatusChecks(); this.statusEpoch++;
      const operation: SaveOperation = { target, baseline: clone(target), targetHash: validation.policyHash, toolExposure: exposure.expected,
        phase: "saving", issued: false, settled: false, epoch: this.statusEpoch, splitWrite: true, policyPrepared: true, stage: "tools" };
      this.operation = operation; operationsByHost.set(this.host, operation);
      const replacements = Object.entries(exposure.expected).filter(([id, entry]) => Array.isArray(fresh.config.agents?.entries?.[id]?.tools?.[entry.key])).map(([id, entry]) => `agents.entries.${id}.tools.${entry.key}`);
      this.dispatchWrite(operation, fresh.hash, { agents: { entries: exposure.patch } }, replacements);
    } catch { this.error = "Agent-Tools konnten nicht aktiviert werden. Prüfe den aktuellen Regelstand, die Aktivierung und die Deny-Regeln; es wurden keine Zugriffsregeln erweitert."; }
    finally { this.busy = false; this.render(); }
  }
  private dispatchPolicyWrite(operation: SaveOperation, fresh: ConfigSnapshot, agents: unknown = undefined) {
    const replacements: string[] = [];
    const path = this.accountId === undefined ? "policy" : `accounts.${this.accountId}`;
    const policy = collectDiff(operation.baseline, operation.target, `plugins.entries.microsoft-graph.config.${path}`, replacements);
    const config = this.accountId === undefined ? { policy } : { accounts: { [this.accountId]: policy } };
    if (agents) for (const [agent, entry] of Object.entries(operation.toolExposure ?? {})) if (Array.isArray(fresh.config.agents?.entries?.[agent]?.tools?.[entry.key])) replacements.push(`agents.entries.${agent}.tools.${entry.key}`);
    operation.stage = "policy";
    this.dispatchWrite(operation, fresh.hash, { plugins: { entries: { [id]: { config } } }, ...(agents && Object.keys(agents).length ? { agents: { entries: agents } } : {}) }, replacements);
  }
  private dispatchWrite(operation: SaveOperation, baseHash: string, payload: unknown, replacePaths: string[]) {
    operation.phase = "saving"; operation.issued = true; operation.settled = false; operation.rejectedBeforeWrite = false;
    this.statusChecksRemaining = 12; this.scheduleStatusCheck();
    const stage = operation.stage;
    const patch = this.host.request("config.patch", { raw: JSON.stringify(payload), baseHash, replacePaths, note: "Microsoft Graph configuration UI save" });
    this.busy = false;
    void patch.then(() => { if (operation.stage === stage) { operation.settled = true; if (stage === "tools") operation.toolApplicationConfirmed = true; } }, error => {
      if (operation.stage === stage) { operation.settled = true; operation.rejectedBeforeWrite = isPreCommitRejection(error); }
    }).then(async () => { if (!this.disposed && this.operation === operation && operation.stage === stage) await this.checkApplication(); });
  }
  private async save() {
    if (!this.dirty || this.locked || !this.snapshot || !this.initial || this.authBusy || this.authState === "pending") return;
    if (!this.confirmedRemoval) { this.error = "Bitte die Zugriffsänderungen vor dem Speichern bestätigen."; this.render(); return; }
    this.stopStatusChecks(); this.statusEpoch++; this.statusError = "";
    const operation: SaveOperation = { target: clone(this.policy), baseline: clone(this.initial), phase: "validating", issued: false, settled: false, epoch: this.statusEpoch };
    this.operation = operation; operationsByHost.set(this.host, operation);
    this.busy = true; this.error = ""; this.success = ""; this.render();
    try {
      if (!(await this.validate(operation.target))) { operation.phase = "failed"; return; }
      if (this.disposed || this.signal.aborted || !this.authorized) { operation.phase = "failed"; return; }
      const fresh = await this.read<ConfigSnapshot>("config.get");
      if (this.disposed || this.signal.aborted || !this.authorized) { operation.phase = "failed"; return; }
      if (canonicalPolicy(policyAt(fresh.config?.plugins?.entries?.[id]?.config, this.accountId)) !== canonicalPolicy(operation.baseline)) { this.error = "Configuration changed since this draft loaded. Reload and reapply your changes."; operation.phase = "conflict"; return; }
      if (authoredPolicySource(fresh, this.accountId) !== this.includeName) { this.error = "Die Konfigurationsquelle wurde geändert. Bitte neu laden."; operation.phase = "conflict"; return; }
      const exposure = planChangedToolExposure(operation.baseline, operation.target, fresh.config?.agents?.entries, fresh.config?.tools?.deny);
      operation.toolExposure = exposure.expected;
      operation.splitWrite = !!this.includeName && Object.keys(exposure.patch).length > 0;
      if (operation.splitWrite) {
        operation.intent = await this.read<ActivationIntent>("microsoft-graph.configuration.activation", { action: "prepare", baseHash: fresh.hash, baseline: operation.baseline, target: operation.target });
        if (this.disposed || this.signal.aborted || !this.authorized) { operation.phase = "failed"; return; }
      }
      // A mixed root/include write is unsupported. Persist the exact policy
      // first so narrowing existing permissions cannot expose the old grant.
      this.dispatchPolicyWrite(operation, fresh, operation.splitWrite ? undefined : exposure.patch);
      this.render();
    } catch (error) {
      if (!operation.issued) { operation.phase = "failed"; this.error = error instanceof Error && /^(missing_agent_entry|unsupported_agent_id|conflicting_tool_policy|denied_tool):/.test(error.message) ? "Microsoft-Graph-Tool-Freigabe kann wegen der Agent-Tool-Policy nicht sicher gespeichert werden. Prüfe Agent-Eintrag und Deny-Regeln." : "Policy validation failed. Check root labels, paths, IDs, and grant resources."; }
      else { operation.phase = "unknown"; this.busy = false; await this.checkApplication(); }
    } finally {
      this.busy = false; this.render();
    }
  }

}

// Bundle the exact scoped stylesheet into the native entry: activation must not
// wait for a second plugin asset request. Share it across overlapping lifetimes.
let activeStyles: { node: HTMLStyleElement; users: number } | undefined;
function retainStyles(): () => void {
  if (!activeStyles) {
    const node = document.createElement("style");
    node.dataset.microsoftGraph = "styles";
    node.textContent = styles;
    document.head.append(node);
    activeStyles = { node, users: 0 };
  }
  const retained = activeStyles;
  retained.users++;
  return () => { if (--retained.users === 0) { retained.node.remove(); activeStyles = undefined; } };
}

export default defineControlUiPlugin({ id, activate(host) {
  setLocale(host.locale);
  const pageId = "configure";
  const disposers = [retainStyles()];
  const dispose = () => {
    let failure: unknown;
    for (const stop of disposers.splice(0).reverse()) { try { stop(); } catch (error) { failure ??= error; } }
    if (failure) throw failure;
  };
  try {
    disposers.push(host.ui.registerPage({ id: pageId, label: "Microsoft 365 (M365): Outlook, OneDrive & Microsoft To Do", mount(container, context) { const view = new ConfigurationPage(container, context.host, context.signal); return { dispose: () => view.dispose() }; } }));
    disposers.push(host.ui.registerNavigation({ id: "configure", label: "Microsoft 365 (M365): Outlook, OneDrive & Microsoft To Do", page: { id: pageId }, icon: "settings", order: 80 }));
    return dispose;
  } catch (error) { dispose(); throw error; }
} });
