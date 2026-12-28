import { summarizeCatalog } from "./catalog-summary.js";
import { createHash, randomUUID } from "node:crypto";
import { lstatSync, realpathSync, renameSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { manageOneDriveSearchStorage, protectedBytes } from "./onedrive-search-storage.js";
export type SearchScope = { stateDir: string; account: string; agent: string; root: string };
type Api = {
  registerGatewayMethod(name: string, handler: (ctx: {
    params: unknown;
    respond(ok: boolean, value?: unknown, error?: unknown): void;
  }) => Promise<void>, options: { scope: "operator.admin" }): void;
};
export type Liveness = "waiting" | "active" | "backoff" | "overdue" | "unknown";
export type CatalogHealth = { lastAttempt?: number; observedAt?: number; liveness?: Liveness; lastSync?: number; retryAt?: number } & (
  | { state: "ready"; continuing?: boolean; freshness: "fresh"; files: number; lastSync: number; complete: boolean }
  | { state: "stale"; freshness: "stale" }
  | { state: "refreshing" }
  | { state: "queued" | "awaiting-session" | "missing" | "incomplete" | "building" | "policy-blocked" | "unsupported" }
  | { state: "failed"; stage?: import("./onedrive-sync.js").MaintenanceStage });
function statusFields(health: CatalogHealth, diagnostic?: { snapshot?: unknown }) {
  const { observedAt, liveness, lastAttempt, ...catalog } = health;
  return { ...(diagnostic && { summary: summarizeCatalog(health, diagnostic.snapshot) }), catalog, ...(observedAt !== undefined && liveness && { activity: { observedAt, liveness } }) };
}
type Status = { activity?: { observedAt: number; liveness: Liveness }; catalog?: CatalogHealth; status: "disabled" | "preparing" | "ready" | "degraded";
  protection?: "private-key" | "system-bound"; reason?: string };
const unavailable = (reason: string): Status => ({ status: "degraded", reason });
function marker({ stateDir, account, agent, root }: SearchScope) {
  const id = createHash("sha256").update(JSON.stringify([account, root, agent])).digest("hex");
  return join(stateDir, "onedrive-search-" + id);
}

export function safeBase(base: string) {
  const uid = process.getuid?.();
  if (uid === undefined || base === "/" || realpathSync(base) !== base) return false;
  for (let path = base; path !== "/"; path = dirname(path)) {
    const info = lstatSync(path);
    if (!info.isDirectory()) return false;
    if (path === base) {
      if (info.uid !== uid || (info.mode & 0o7777) !== 0o700) return false;
    } else if ((info.uid !== uid && info.uid !== 0) ||
        ((info.mode & 0o022) && !(info.uid === 0 && (info.mode & 0o1000)))) return false;
  }
  return true;
}

export function searchMode(scope: SearchScope): "legacy" | "disabled" | "managed" | "invalid" {
  try {
    if (!safeBase(scope.stateDir)) return "invalid";
    const path = marker(scope);
    if (!lstatSync(path, { throwIfNoEntry: false })) return "legacy";
    const mode = protectedBytes(path, 32)?.toString();
    if (mode && /^disabled:[0-9]{1,15}$/.test(mode)) return "disabled";
    if (mode === "disabled" || mode === "managed") return mode;
  } catch { /* fail closed */ }
  return "invalid";
}

function setMode(scope: SearchScope, mode: "disabled" | "managed") {
  const path = marker(scope);
  const temp = path + "." + randomUUID();
  if (mode === "disabled" && searchMode(scope) === "disabled") return;
  writeFileSync(temp, mode === "disabled" ? "disabled:" + Date.now() : mode, { mode: 0o600, flag: "wx", flush: true });
  renameSync(temp, path);
}

// Keep the opt-out itself. RC9 markers use their original modification time.
export function expireDisabled(scope: SearchScope, current: () => boolean) {
  const path = marker(scope);
  const original = lstatSync(path);
  const value = protectedBytes(path,32)?.toString();
  const since = value === "disabled" ? Math.round(original.mtimeMs) :
    value && /^disabled:[0-9]{1,15}$/.test(value) ? Number(value.slice(9)) : NaN;
  if (!Number.isSafeInteger(since)) return false;
  if (Date.now() - since < 168 * 3600000) return true;
  if (!current() || searchMode(scope) !== "disabled") return false;
  const now = lstatSync(path);
  if (now.dev !== original.dev || now.ino !== original.ino || now.ctimeMs !== original.ctimeMs) return false;
  return manageOneDriveSearchStorage(scope,"purge").status === "disabled";
}

export function registerSearchSetup(api: Api, stateDir: () => string,
  authorize: (scope: SearchScope) => string, probe: (scope: SearchScope) => Promise<CatalogHealth>,
  stop: (scope: SearchScope) => boolean, automatic = false) {
  const checking = new Set<string>();
  async function run(scope: SearchScope, action: string, diagnostic?: { snapshot?: unknown }): Promise<Status> {
    const { stateDir: base } = scope;
    if (!safeBase(base)) return unavailable("unsafe_storage");
    const id = marker(scope);
    // Administrative cleanup must still work after an account or grant is revoked.
    if (action === "disable" || action === "purge") {
      setMode(scope, "disabled");
      // Revoke first. In-flight consumers must observe that change and leave
      // their critical sections before an operator can retry destructive cleanup.
      const idle = stop(scope);
      if (action === "purge") {
        if (!idle || checking.has(id)) return unavailable("busy");
        if (manageOneDriveSearchStorage(scope, "purge").status !== "disabled") return unavailable("purge_failed");
        // Keep the opt-out: an absent marker would restore legacy routing.
      }
      return { status: "disabled" };
    }
    let revision: string;
    try { revision = authorize(scope); }
    catch (error) {
      return unavailable(error instanceof Error && error.message === "unsupported_scope" ? "unsupported_scope" : "access_denied");
    }
    const current = () => stateDir() === base && authorize(scope) === revision;
    if (checking.has(id)) return { status: "preparing" };
    const mode = searchMode(scope);
    if (mode === "invalid") return unavailable("unsafe_storage");
    if (action === "status" && (mode === "disabled" || (!automatic && mode !== "managed"))) return { status: "disabled" };
    if (action === "enable") {
      if (!stop(scope)) return unavailable("busy");
      if (mode === "disabled" && !expireDisabled(scope,current)) return unavailable("purge_failed");
      if (mode !== "managed") setMode(scope, "disabled");
    }
    if (automatic && action === "status") {
      const queued = await probe(scope);
      if (!current() || searchMode(scope) !== mode) return unavailable("access_denied");
      if (queued.state === "queued") return {status:"preparing",...statusFields(queued, diagnostic)};
    }
    const storage = manageOneDriveSearchStorage(scope, action === "enable" ? "enable" : "status");
    if (storage.status !== "enabled") return unavailable("storage_unavailable");
    const { protection } = storage;
    if (action === "enable") {
      setMode(scope, "managed");
      return { status: "preparing", protection };
    }
    checking.add(id);
    try {
      if (!current() || searchMode(scope) !== mode) return unavailable("access_denied");
      const catalog = await probe(scope);
      if (!current() || searchMode(scope) !== mode) return unavailable("access_denied");
      // A fresh children snapshot supports ranking but cannot prove complete coverage.
      return catalog.state === "ready" && (automatic || catalog.complete) ? { status: "ready", protection, ...statusFields(catalog, diagnostic) }
        : { status: "degraded", protection, ...statusFields(catalog, diagnostic), reason: "catalog_not_ready" };
    } finally { checking.delete(id); }
  }

  api.registerGatewayMethod("microsoft-graph.search.setup", async ({ params, respond }) => {
    const p = params as Record<string, unknown>;
    if (!p || typeof p !== "object" || Array.isArray(p) ||
        Object.keys(p).sort().join(",") !== (p.action === "summary" && "snapshot" in p ? "accountId,action,agentId,rootLabel,snapshot" : "accountId,action,agentId,rootLabel") ||
        typeof p.action !== "string" || !["enable", "disable", "purge", "status", "summary"].includes(p.action) ||
        typeof p.accountId !== "string" || !/^(?:@legacy|[a-z][a-z0-9-]{0,62})$/.test(p.accountId) ||
        typeof p.agentId !== "string" || typeof p.rootLabel !== "string" ||
        [p.agentId, p.rootLabel].some(v => !v.trim() || v.length > 256 || /[\x00-\x1f\x7f]/.test(v))) {
      respond(false, undefined, { code: "INVALID_REQUEST", message: "Invalid search setup request" });
      return;
    }
    try {
      respond(true, await run({ stateDir: stateDir(), account: p.accountId, agent: p.agentId, root: p.rootLabel },
        p.action === "summary" ? "status" : p.action, p.action === "summary" ? { snapshot: p.snapshot } : undefined));
    } catch { respond(true, unavailable("setup_unavailable")); }
  }, { scope: "operator.admin" });
}
