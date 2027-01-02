import { maintenanceTransport } from "./maintenance-transport.js";
import { expireDisabled, safeBase, searchMode, type SearchScope, type CatalogHealth } from "./onedrive-search-setup.js";
import { catalogId, reconcileRevoked, manageOneDriveSearchStorage } from "./onedrive-search-storage.js";

const grace = 5 * 60_000;
export type RepairHint = { generation: string; drive: string; parent: string; item: string; version: string; path: string; observedAt: number };
type Repair = (scope: SearchScope, signal: AbortSignal, current: () => boolean, hint: RepairHint) =>
  Promise<{ repaired: boolean; retryAt?: number }>;
type Pending = { hint?: RepairHint; attempts: number; due: number };
type Job = { repairs: Map<string, Pending>; lastAttempt?: number; queuedAt: number; progress?: number; scope: SearchScope; revision: string; due: number; failures: number; health: CatalogHealth; controller: AbortController };
const slot = (s: SearchScope) => JSON.stringify([s.stateDir,s.account,s.agent,s.root]);
export function catalogWorker(list: () => SearchScope[], revision: (scope: SearchScope) => string,
  build: (scope: SearchScope, signal: AbortSignal, current: () => boolean, transport?: ReturnType<typeof maintenanceTransport>) => Promise<CatalogHealth>,
  authority?: () => {stateDir: string; scopes: SearchScope[]} | undefined, repair?: Repair,
  connectionPass?: (signal: AbortSignal) => Promise<number | { idleUntil: number }>,
  connectionEnabled: () => boolean = () => true,
  clearConnectionViews?: () => void) {
  const transport = maintenanceTransport();
  let connectionController: AbortController | undefined;
  let connectionDue = 0;
  let preferScope = false;
  const jobs = new Map<string, Job>();
  let timer: ReturnType<typeof setTimeout> | undefined;
  let active: Promise<void> | undefined;
  let running = false;
  let uncertain = false;
  let failed = new Set<string>();
  function cancel(scope: SearchScope) {
    const id = slot(scope);
    if (jobs.has(id)) transport.clear();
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
          jobs.set(id,{ repairs: new Map(), queuedAt: Date.now(), scope, revision: rev, due: 0, failures: 0, health: {state:"queued"}, controller: new AbortController() });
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
  function eligible(j: Job) {
    if (j.health.state !== "ready" || j.health.continuing) return j.due;
    let due = j.due;
    for (const entry of j.repairs.values()) if (entry.hint) due = Math.min(due, entry.due);
    return Math.max(due, j.health.retryAt ?? 0);
  }
  function safeConnectionEnabled() {
    try { return connectionEnabled(); }
    catch {
      connectionDue = Math.max(connectionDue, Date.now() + 15000);
      return false;
    }
  }
  async function tick(initial?: SearchScope) {
    if (!safeReconcile()) return;
    const job = initial ? jobs.get(slot(initial)) : [...jobs.values()].filter(j => eligible(j) <= Date.now()).sort((a,b)=>eligible(a)-eligible(b))[0];
    if (!initial && connectionPass && safeConnectionEnabled() && Date.now() >= connectionDue && (!preferScope || !job)) {
      const controller = new AbortController();
      connectionController = controller;
      preferScope = true;
      try {
        const result = await connectionPass(controller.signal);
        const deadline = typeof result === "number" ? result : result.idleUntil;
        connectionDue = Number.isFinite(deadline) ? Math.max(Date.now() + 1000, deadline) : Date.now() + 60000;
        // Only a local no-op may share a tick with due folder maintenance.
        if (typeof result === "number" || controller.signal.aborted || !running || !job ||
            !safeReconcile() || jobs.get(slot(job.scope)) !== job) return;
      } catch {
        connectionDue = Date.now() + 60000;
        return;
      } finally {
        connectionController = undefined;
      }
    }
    if (!initial) preferScope = false;
    if (!job || (initial && (job.health.state !== "queued" || job.lastAttempt !== undefined || eligible(job) > Date.now()))) return;
    const {scope, controller} = job;
    const current = () => {
      try { return running && !controller.signal.aborted && revision(scope) === job.revision &&
        ["legacy","managed"].includes(searchMode(scope)); } catch { return false; }
    };
    if (!current()) return;
    // Normal maintenance wins ties. A repair never advances the regular checkpoint clock.
    if (repair && job.due > Date.now()) {
      const entry = [...job.repairs.values()].find(e => e.hint && e.due <= Date.now());
      if (!entry?.hint) return;
      let result: Awaited<ReturnType<Repair>> = { repaired: false };
      if (Date.now() - entry.hint.observedAt < grace && entry.hint.observedAt <= Date.now()) {
        try { result = await repair(scope, controller.signal, current, entry.hint); }
        catch (error) {
          const delay = (error as {retryAfterMs?:number})?.retryAfterMs;
          if (delay && delay > 0) result.retryAt = Date.now() + delay;
        }
      } else entry.attempts = 2;
      if (!current()) return;
      if (result.retryAt && result.retryAt > Date.now()) {
        job.health.retryAt = result.retryAt;
        job.due = Math.max(job.due, result.retryAt);
      }
      entry.attempts++;
      if (result.repaired || entry.attempts >= 2) {
        delete entry.hint;
        entry.due = Date.now() + grace;
      } else entry.due = Math.max(Date.now() + 5000, result.retryAt ?? 0);
      return;
    }
    job.progress = Date.now();
    job.lastAttempt = job.progress;
    const { lastSync } = job.health;
    job.health = lastSync === undefined ? { state: "building" } : { state: "refreshing", lastSync };
    try {
      if (manageOneDriveSearchStorage(scope,"enable").status !== "enabled") throw Error("storage");
      if (!current()) return;
      job.health = await build(scope,controller.signal,current, initial ? undefined : transport);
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
        if (connectionPass && safeConnectionEnabled()) next = Math.min(next, connectionDue - Date.now());
        for (const job of jobs.values()) next = Math.min(next, eligible(job) - Date.now());
        schedule(Math.max(1000,next));
      });
      schedule();
    },delay);
    timer.unref?.();
  }
  return {
    isRunning:()=>running,
    service: { id:"microsoft-graph-onedrive-catalog", start() { if (!running && clearConnectionViews) connectionDue = 0; running = true; schedule(); },
      async stop() { running = false; transport.clear(); clearConnectionViews?.(); connectionController?.abort(); clearTimeout(timer); timer = undefined; for (const j of jobs.values()) cancel(j.scope); await active; } },
    cancel(scope: SearchScope) {
      cancel(scope);
      clearTimeout(timer);
      timer = undefined;
      schedule();
    },
    prepareStorage(scope: SearchScope) {
      if (!running || active || failed.has(catalogId(scope))) return;
      try {
        const inventory = authority?.();
        if (authority && (!inventory || inventory.stateDir !== scope.stateDir)) return;
        if (!safeBase(scope.stateDir) ||
            !(inventory?.scopes ?? list()).some(candidate => slot(candidate) === slot(scope))) return;
        const job = jobs.get(slot(scope));
        const rev = revision(scope);
        if (job && (job.health.state !== "queued" || job.lastAttempt !== undefined ||
            job.controller.signal.aborted || job.revision !== rev)) return;
        if (["legacy", "managed"].includes(searchMode(scope)))
          manageOneDriveSearchStorage(scope, "enable");
      } catch { /* unavailable; never start acquisition here */ }
    },
    // Let an initial lookup use the existing single worker before its first timer tick.
    async startQueued(scope: SearchScope) {
      if (!running || active || jobs.get(slot(scope))?.lastAttempt !== undefined) return;
      active = tick(scope).finally(() => { active = undefined; });
      await active;
    },
    signalRepair(scope: SearchScope, expected: string, hint: RepairHint) {
      const job = jobs.get(slot(scope));
      if (!running || !repair || !job || job.revision !== expected || job.health.state !== "ready" ||
          job.health.continuing || job.controller.signal.aborted) return false;
      try {
        if (revision(scope) !== expected || !["legacy","managed"].includes(searchMode(scope))) return false;
      } catch { return false; }
      const now = Date.now();
      for (const [key, e] of job.repairs) if (!e.hint && e.due <= now) job.repairs.delete(key);
      const key = JSON.stringify([hint.drive, hint.parent]);
      if (job.repairs.size >= 32 || job.repairs.has(key)) return false;
      job.repairs.set(key, {hint: {...hint}, attempts: 0, due: now});
      clearTimeout(timer);
      timer = undefined;
      schedule();
      return true;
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
