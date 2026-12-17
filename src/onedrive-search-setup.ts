import { createHash, randomUUID } from "node:crypto";
import { lstatSync, mkdirSync, realpathSync, renameSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { manageOneDriveSearchStorage, protectedBytes } from "./onedrive-search-storage.js";
import { managedSemanticEmbed, provisionSemanticRuntime } from "./onedrive-semantic-setup.js";
import { hybridRank } from "./onedrive-semantic.js";
import { filenameIndex } from "./onedrive-filename-index.js";

export type SearchScope = { stateDir: string; account: string; agent: string; root: string };
type Api = {
  registerGatewayMethod(name: string, handler: (ctx: {
    params: unknown;
    respond(ok: boolean, value?: unknown, error?: unknown): void;
  }) => Promise<void>, options: { scope: "operator.admin" }): void;
};
type Status = { status: "disabled" | "preparing" | "ready" | "degraded";
  protection?: "private-key" | "system-bound"; reason?: string };
const unavailable = (reason: string): Status => ({ status: "degraded", reason });
export const runtimeRoot = (base: string) => join(base, "onedrive-semantic-runtime");
function marker({ stateDir, account, agent, root }: SearchScope) {
  const id = createHash("sha256").update(JSON.stringify([account, root, agent])).digest("hex");
  return join(stateDir, "onedrive-search-" + id);
}

function safeBase(base: string) {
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

// Absence preserves pre-setup installations. A damaged marker never opts
// back into either managed inference or the legacy environment interpreter.
export function searchMode(scope: SearchScope): "legacy" | "disabled" | "managed" | "invalid" {
  try {
    if (!safeBase(scope.stateDir)) return "invalid";
    const path = marker(scope);
    if (!lstatSync(path, { throwIfNoEntry: false })) return "legacy";
    const mode = protectedBytes(path, 8)?.toString();
    if (mode === "disabled" || mode === "managed") return mode;
  } catch { /* fail closed */ }
  return "invalid";
}

function setMode(scope: SearchScope, mode: "disabled" | "managed") {
  const path = marker(scope);
  const temp = path + "." + randomUUID();
  writeFileSync(temp, mode, { mode: 0o600, flag: "wx", flush: true });
  renameSync(temp, path);
}

async function selfTest(base: string, signal: AbortSignal) {
  const name = "vacation plans.pdf";
  const query = "holiday itinerary";
  const candidates = filenameIndex([{ name, aliases: [name], identity: { drive: "test", item: "test" },
    parent: null, version: "1", kind: "file", modifiedAt: 1 }])("filename_candidates", query, "", {});
  const result = await hybridRank(query, candidates, signal, managedSemanticEmbed(runtimeRoot(base)));
  return result.available && result.hits[0]?.semantic && result.hits[0].path === name;
}

export function registerSearchSetup(api: Api, stateDir: () => string,
  authorize: (scope: SearchScope) => string, probe: (scope: SearchScope) => Promise<boolean>,
  stop: (scope: SearchScope) => boolean) {
  const checking = new Set<string>();
  const jobs = new Map<string, AbortController>();
  const failures = new Map<string, string>();
  async function run(scope: SearchScope, action: string): Promise<Status> {
    const { stateDir: base } = scope;
    if (!safeBase(base)) return unavailable("unsafe_storage");
    const id = marker(scope);
    // Administrative cleanup must still work after an account or grant is revoked.
    if (action === "disable" || action === "purge") {
      jobs.get(id)?.abort();
      failures.delete(id);
      setMode(scope, "disabled");
      // Revoke first. In-flight consumers must observe that change and leave
      // their critical sections before an operator can retry destructive cleanup.
      const idle = stop(scope);
      if (action === "purge") {
        if (!idle || jobs.has(id) || checking.has(id)) return unavailable("busy");
        if (manageOneDriveSearchStorage(scope, "purge").status !== "disabled") return unavailable("purge_failed");
        // Keep the opt-out: an absent marker would restore legacy routing.
      }
      return { status: "disabled" };
    }
    const revision = authorize(scope);
    const current = () => stateDir() === base && authorize(scope) === revision;
    if (jobs.has(id) || checking.has(id)) return { status: "preparing" };
    const mode = searchMode(scope);
    if (mode === "invalid") return unavailable("unsafe_storage");
    if (action === "status" && mode !== "managed") return { status: "disabled" };
    if (action === "enable") {
      if (!stop(scope)) return unavailable("busy");
      if (mode !== "managed") setMode(scope, "disabled");
    }
    const storage = manageOneDriveSearchStorage(scope, action === "enable" ? "enable" : "status");
    if (storage.status !== "enabled") return unavailable("storage_unavailable");
    const { protection } = storage;
    if (action === "enable") {
      const root = runtimeRoot(base);
      if (!lstatSync(root, { throwIfNoEntry: false })) mkdirSync(root, { mode: 0o700 });
      const job = new AbortController();
      setMode(scope, "managed");
      jobs.set(id, job);
      failures.delete(id);
      const signal = AbortSignal.any([job.signal, AbortSignal.timeout(180000)]);
      void provisionSemanticRuntime(root, true, signal).then(result => {
        if (!job.signal.aborted && !result.ready) failures.set(id, result.reason);
      }).catch(() => {
        if (!job.signal.aborted) failures.set(id, "setup_failed");
      }).finally(() => jobs.delete(id));
      return { status: "preparing", protection };
    }
    const failure = failures.get(id);
    if (failure) return { status: "degraded", protection, reason: failure };
    checking.add(id);
    try {
      if (!await selfTest(base, AbortSignal.timeout(15000))) return { ...unavailable("semantic_unavailable"), protection };
      if (!current() || searchMode(scope) !== "managed") return unavailable("access_denied");
      const ready = await probe(scope);
      if (!current() || searchMode(scope) !== "managed") return unavailable("access_denied");
      return ready ? { status: "ready", protection } : { status: "degraded", protection, reason: "catalog_not_ready" };
    } finally { checking.delete(id); }
  }

  api.registerGatewayMethod("microsoft-graph.search.setup", async ({ params, respond }) => {
    const p = params as Record<string, unknown>;
    if (!p || typeof p !== "object" || Array.isArray(p) ||
        Object.keys(p).sort().join(",") !== "accountId,action,agentId,rootLabel" ||
        typeof p.action !== "string" || !["enable", "disable", "purge", "status"].includes(p.action) ||
        typeof p.accountId !== "string" || !/^(?:@legacy|[a-z][a-z0-9-]{0,62})$/.test(p.accountId) ||
        typeof p.agentId !== "string" || typeof p.rootLabel !== "string" ||
        [p.agentId, p.rootLabel].some(v => !v.trim() || v.length > 256 || /[\x00-\x1f\x7f]/.test(v))) {
      respond(false, undefined, { code: "INVALID_REQUEST", message: "Invalid search setup request" });
      return;
    }
    try {
      respond(true, await run({ stateDir: stateDir(), account: p.accountId, agent: p.agentId, root: p.rootLabel }, p.action));
    } catch { respond(true, unavailable("setup_unavailable")); }
  }, { scope: "operator.admin" });
}
