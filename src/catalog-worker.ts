import { expireDisabled, safeBase, searchMode, type SearchScope, type CatalogHealth } from "./onedrive-search-setup.js";
import { catalogId, reconcileRevoked, manageOneDriveSearchStorage } from "./onedrive-search-storage.js";

const grace = 5 * 60_000;
type Job = { lastAttempt?: number; queuedAt: number; progress?: number; scope: SearchScope; revision: string; due: number; failures: number; health: CatalogHealth; controller: AbortController };
const slot = (s: SearchScope) => JSON.stringify([s.stateDir,s.account,s.agent,s.root]);
export function catalogWorker(list: () => SearchScope[], revision: (scope: SearchScope) => string,
  build: (scope: SearchScope, signal: AbortSignal, current: () => boolean) => Promise<CatalogHealth>,
  authority?: () => {stateDir: string; scopes: SearchScope[]} | undefined) {
  const jobs = new Map<string, Job>();
  let timer: ReturnType<typeof setTimeout> | undefined;
  let active: Promise<void> | undefined;
  let running = false;
  let uncertain = false;
  let failed = new Set<string>();
  function cancel(scope: SearchScope) {
    const id = slot(scope);
    jobs.get(id)?.controller.abort();
    jobs.delete(id);
  }
  function reconcile() {
    const inventory = authority?.();
    if (authority && !inventory) throw Error("unknown_authority");
    if (inventory) {
      if (!safeBase(inventory.stateDir)) throw Error("unsafe_storage");
      const allowed = new Set(inventory.scopes.map(catalogId));
      for (const j of jobs.values()) if (!allowed.has(catalogId(j.scope))) cancel(j.scope);
      failed = reconcileRevoked(inventory.stateDir, allowed);
    }
    const keep = new Set<string>();
    for (const scope of inventory?.scopes ?? list()) {
      try {
        if (failed.has(catalogId(scope))) continue;
        const mode = searchMode(scope);
        if (mode === "disabled") {
          cancel(scope);
          const rev = revision(scope);
          if (!expireDisabled(scope, () => running && revision(scope) === rev)) failed.add(catalogId(scope));
          continue;
        }
        if (mode === "invalid") continue;
        const id = slot(scope), rev = revision(scope);
        if (jobs.get(id)?.revision !== rev) {
          cancel(scope);
          jobs.set(id,{ queuedAt: Date.now(), scope, revision: rev, due: 0, failures: 0, health: {state:"queued"}, controller: new AbortController() });
        }
        keep.add(id);
      } catch { /* not authorized */ }
    }
    for (const [id,j] of jobs) if (!keep.has(id)) cancel(j.scope);
  }
  function safeReconcile() {
    try { reconcile(); uncertain = false; return true; }
    catch { uncertain = true; for (const j of jobs.values()) cancel(j.scope); return false; }
  }
  async function tick() {
    if (!safeReconcile()) return;
    const job = [...jobs.values()].filter(j => j.due <= Date.now()).sort((a,b)=>a.due-b.due)[0];
    if (!job) return;
    const {scope, controller} = job;
    const current = () => {
      try { return running && !controller.signal.aborted && revision(scope) === job.revision &&
        ["legacy","managed"].includes(searchMode(scope)); } catch { return false; }
    };
    if (!current()) return;
    job.progress = Date.now();
    job.lastAttempt = job.progress;
    const { lastSync } = job.health;
    job.health = lastSync === undefined ? { state: "building" } : { state: "refreshing", lastSync };
    try {
      if (manageOneDriveSearchStorage(scope,"enable").status !== "enabled") throw Error("storage");
      if (!current()) return;
      job.health = await build(scope,controller.signal,current);
    } catch { job.health = {state:"failed"}; }
    // Reconciliation replaces the entire job on a revision change.
    if (lastSync !== undefined && job.health.state !== "ready") job.health.lastSync = lastSync;
    const {state} = job.health;
    if (state === "ready" || state === "building") job.progress = Date.now();
    job.failures = state === "failed" || state === "policy-blocked" ? job.failures + 1 : 0;
    const backoff = Math.min(300000, 5000 * 2 ** Math.min(6,job.failures-1) + Math.floor(Math.random()*1000));
    const delay = job.health.state === "ready" && !job.health.continuing ? 60000 : job.failures ? backoff : 1000;
    job.due = Math.max(Date.now() + delay, job.health.retryAt ?? 0);
  }
  // One timer. Check active work every second; idle authority reconciliation
  // is bounded to 15 seconds. A wake never overrides provider retry deadlines.
  function schedule(delay = 1000) {
    if (!running || timer) return;
    timer = setTimeout(() => {
      timer = undefined;
      if (active) { safeReconcile(); schedule(); return; }
      active = tick().finally(() => {
        active = undefined;
        clearTimeout(timer);
        timer = undefined;
        let next = uncertain ? 1000 : 15000;
        for (const job of jobs.values()) next = Math.min(next, job.due - Date.now());
        schedule(Math.max(1000,next));
      });
      schedule();
    },delay);
    timer.unref?.();
  }
  return {
    service: { id:"microsoft-graph-onedrive-catalog", start() { running = true; schedule(); },
      async stop() { running = false; clearTimeout(timer); timer = undefined; for (const j of jobs.values()) cancel(j.scope); await active; } },
    cancel(scope: SearchScope) {
      cancel(scope);
      clearTimeout(timer);
      timer = undefined;
      schedule();
    },
    health(scope: SearchScope): CatalogHealth {
      if (failed.has(catalogId(scope))) return {state:"failed"};
      const job = jobs.get(slot(scope));
      try {
        const current = revision(scope);
        if (!job || job.revision !== current) return {state:"queued"};
      } catch { return {state:"unsupported"}; }
      const observedAt = Date.now();
      const last = job.progress ?? job.queuedAt;
      const backoff = job.failures > 0 || (job.health.retryAt ?? 0) > observedAt;
      const liveness = last > observedAt || !Number.isSafeInteger(job.due) ? "unknown"
        : backoff && job.due > observedAt ? "backoff"
        : observedAt > Math.max(job.due, last) + grace ? "overdue"
        : job.progress === undefined ? "waiting" : "active";
      return { ...job.health, observedAt, liveness, ...(job.lastAttempt !== undefined && { lastAttempt: job.lastAttempt }) };
    },
  };
}
