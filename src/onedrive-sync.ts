import { GRAPH, graphHttpErrorStatus, graphRequest, safeId } from "./graph.js";
import { normalizeRelativePath } from "./policy.js";
import { advanceLink } from "./search-page-trail.js";
import {
  catalogFreshMs, forgetCatalogProgress, loadCatalogProgress, manageOneDriveCatalog, saveCatalogProgress,
  routesAllowed, type SyncAccess, type CatalogRoute as Route, type CatalogSnapshot, type CatalogUnit,
} from "./onedrive-catalog.js";

type Ref = CatalogUnit["identity"];
type Row = CatalogUnit["rows"][number];
type State = NonNullable<CatalogSnapshot["sync"]>;
export type { SyncAccess } from "./onedrive-catalog.js";
type Options = { token: string; fetchFn?: typeof fetch; signal?: AbortSignal;
  observationCeiling?: number; yieldAt?: number; preview?: SyncAccess; pages?: number; pagesExhausted?: () => boolean; recoverCheckpoint?: boolean; maintenance?: boolean; allowMaintenance?: boolean };

function check(condition: unknown): asserts condition {
  if (!condition) throw Error("sync_unavailable");
}
function segment(id: string) {
  check(id !== "." && id !== ".." && !id.includes("%"));
  return safeId(id);
}
function key({ drive, item }: Ref) {
  segment(drive); segment(item);
  return JSON.stringify([drive, item]);
}
const fields = "id,name,parentReference,folder,file,remoteItem,eTag,lastModifiedDateTime";
function endpoint(unit: CatalogUnit) {
  const base = "/drives/" + segment(unit.identity.drive);
  if (unit.mode === "root") return base + "/root/delta";
  const children = unit.mode === "children";
  return base + "/items/" + segment(children ? unit.folders[0] : unit.identity.item)
    + (children ? "/children" : "/delta");
}

// Reject even normalized-equivalent paths, extra query switches, fragments,
// duplicate tokens and alternate origins. Never fetch a provider URL directly.
function cursor(link: unknown, path: string, delta: boolean) {
  const prefix = GRAPH + path;
  check(typeof link === "string" && link.startsWith(prefix));
  const tail = link.slice(prefix.length);
  const formats = [
    ["skip", "?$skiptoken=", ""], ["query", "?token=", ""],
    ["function", "(token=", ")"], ["quoted", "(token='", "')"], ["wrapped", "?(token='", "')"],
  ] as const;
  for (const [style, start, end] of formats) {
    if (!tail.startsWith(start) || !tail.endsWith(end)) continue;
    if (style === "skip" ? delta : path.endsWith("/children")) continue;
    const token = tail.slice(start.length, tail.length - end.length);
    if (/^[a-zA-Z0-9._~+%=-]{1,16384}$/.test(token) && !/%(?![\da-f]{2})/i.test(token)) return { style, token };
  }
  throw Error("invalid_cursor");
}

export const catalogChildrenQuery = "?$select=" + fields + "&$top=200";

function suffix(unit: CatalogUnit) {
  const token = unit.next ?? unit.delta;
  if (!token) return unit.mode === "children" ? catalogChildrenQuery : "?$select=" + fields + ",deleted";
  switch (unit.next ? unit.nextStyle : unit.deltaStyle) {
    case "skip": return "?$skiptoken=" + token;
    case "query": return "?token=" + token;
    case "function": return "(token=" + token + ")";
    case "quoted": return "(token='" + token + "')";
    case "wrapped": return "?(token='" + token + "')";
    default: throw Error("invalid_cursor");
  }
}

function applyPage(unit: CatalogUnit, payload: any, path: string, direct = false) {
  check(Array.isArray(payload?.value));
  const children = unit.mode === "children";
  const next = payload["@odata.nextLink"];
  const delta = payload["@odata.deltaLink"];
  check((children || next !== undefined) ? delta === undefined : delta !== undefined);
  const pending = next === undefined ? undefined : cursor(next, path, false);
  advanceLink(unit, pending?.token);
  const rows = new Map(unit.rows.map(row => [row.item, row]));
  for (const raw of payload.value) {
    segment(raw.id);
    check(raw.parentReference?.driveId === undefined || raw.parentReference.driveId === unit.identity.drive);
    if (raw.id === unit.identity.item) {
      check(!children && !raw.deleted && raw.folder && !raw.remoteItem);
      continue;
    }
    if (raw.deleted) {
      check(!children);
      rows.delete(raw.id);
      continue;
    }
    const parent = raw.parentReference.id;
    segment(parent);
    check(!children || parent === unit.folders[0]);
    check(typeof raw.name === "string" && raw.name.length <= 255 && !raw.name.includes("/")
      && normalizeRelativePath(raw.name) === raw.name && raw.name);
    const remote = raw.remoteItem ? { drive: raw.remoteItem.parentReference.driveId, item: raw.remoteItem.id } : undefined;
    if (remote) key(remote);
    const facet = raw.remoteItem ?? raw;
    check(!!facet.folder !== !!facet.file);
    const folder = !!facet.folder;
    const modifiedAt = Date.parse(raw.lastModifiedDateTime);
    check(Number.isSafeInteger(modifiedAt) && typeof raw.eTag === "string" && raw.eTag);
    // Never queue a descendant or follow a shortcut from a direct listing.
    if (direct && (folder || remote)) continue;
    if (children && folder && !remote && !rows.has(raw.id)) unit.folders.push(raw.id);
    rows.set(raw.id, { parent, item: raw.id, name: raw.name, folder, version: raw.eTag, modifiedAt, remote });
  }
  unit.rows = [...rows.values()];
  unit.next = pending?.token;
  unit.nextStyle = pending?.style;
  if (pending) return;
  unit.trail = [];
  if (children) unit.folders.shift();
  else {
    const checkpoint = cursor(delta, path, true);
    unit.delta = checkpoint.token;
    unit.deltaStyle = checkpoint.style;
  }
  if (!unit.folders.length) unit.phase = "done";
}

function start(identity: Ref, mode: CatalogUnit["mode"]): CatalogUnit {
  return { identity, mode, phase: "pending", routes: [], folders: [], rows: [], observedAt: 0 };
}

// Rebuild logical paths from physical parent edges, never from provider path
// strings. Resolve only finished parents; disconnected old links cannot run.
function plan(access: SyncAccess, state: State) {
  const items = new Map<string, CatalogSnapshot["items"][number]>();
  const live = new Set<CatalogUnit>();
  const incomplete = new Set<CatalogUnit>();
  let work: { unit: CatalogUnit; route: Route } | undefined;
  const plannedAt = Date.now();
  let visits = 0;
  function visit(route: Route, ancestors: Set<string>, parentUnit?: CatalogUnit) {
    const id = key(route.target);
    const mode = ancestors.has(id) ? undefined : access.grant(route);
    if (!mode && parentUnit) {
      incomplete.add(parentUnit);
      return;
    }
    check(mode === "root" || mode === "subtree" || mode === "children");
    let unit = state.units.find(entry => key(entry.identity) === id);
    if (!unit) {
      check(state.units.length < 256);
      unit = start(route.target, mode);
      state.units.push(unit);
    }
    check(unit.mode === mode);
    if (!live.has(unit)) unit.routes = [];
    unit.routes.push({ path: route.path, source: route.source });
    live.add(unit);
    if (unit.phase !== "done") {
      // Prefer runnable sources, then the earliest deadline or oldest attempt.
      const due = (u: CatalogUnit) => Math.max(plannedAt, u.retryAt ?? 0);
      if (!work || due(unit) < due(work.unit) ||
          (due(unit) === due(work.unit) && (unit.attemptOrder ?? 0) < (work.unit.attemptOrder ?? 0)))
        work = { unit, route };
      return;
    }
    const children = new Map<string, Row[]>();
    for (const row of unit.rows) {
      const group = children.get(row.parent) ?? [];
      group.push(row);
      children.set(row.parent, group);
    }
    const projected = unit;
    const reached = new Set<string>();
    const drive = route.target.drive;
    function walk(parent: string, path: string, seen: Set<string>) {
      check(seen.size <= 48);
      for (const row of children.get(parent) ?? []) {
        check(++visits <= 100_000);
        reached.add(row.item);
        const identity = { drive, item: row.item };
        const alias = path ? path + "/" + row.name : row.name;
        check(alias.length <= 4096);
        if (row.remote) {
          const edge = { target: row.remote, source: identity, path: alias };
          if (!row.folder) incomplete.add(projected);
          else visit(edge, seen, projected);
          continue;
        }
        const itemId = key(identity);
        if (seen.has(itemId)) continue;
        const item = items.get(itemId) ?? {
          identity, parent: { drive, item: parent }, aliases: [] as string[],
          name: row.name, kind: row.folder ? "folder" : "file", version: row.version, modifiedAt: row.modifiedAt,
        };
        check(item.name === row.name && item.version === row.version && item.parent?.item === parent);
        if (!item.aliases.includes(alias)) item.aliases.push(alias);
        items.set(itemId, item);
        if (row.folder) walk(row.item, alias, new Set(seen).add(itemId));
      }
    }
    walk(route.target.item, route.path, new Set(ancestors).add(id));
    // A folder tombstone can precede moves out of it. Prune only after
    // receiving the terminal deltaLink, not at a page boundary.
    unit.rows = unit.rows.filter(row => reached.has(row.item));
  }
  visit({ target: access.anchor, path: access.directPath ?? "" }, new Set());
  if (!work) state.units = [...live];
  return { work, incomplete, items: [...items.values()] };
}

// Reconstruct the path from the current queue, including after a restart.
// Never accept a provider path string as evidence of containment.
function queuedPath(unit: CatalogUnit, route: Pick<Route, "path">, id = unit.folders[0],
  rows = new Map(unit.rows.map(row => [row.item, row]))) {
  const parts: string[] = [];
  while (id !== unit.identity.item) {
    const row = rows.get(id);
    check(row?.folder && !row.remote && parts.length < 48);
    parts.unshift(row.name);
    id = row.parent;
  }
  return [route.path, ...parts].filter(Boolean).join("/");
}

// Include unfinished children rounds: their rows can survive a restart even
// though there are no projected items yet. A physical target can have several
// policy routes, including ones not yet reached by the current round.
export function checkCatalogDirectories(units: CatalogUnit[], paths: (identity: Ref) => string[],
  ready: (directory: string) => boolean) {
  let visits = 0;
  return units.every(unit => {
    const aliases = paths(unit.identity);
    if (unit.mode !== "children" || !aliases.length || !unit.routes.every(r => aliases.includes(r.path))) return false;
    const rows = new Map(unit.rows.map(row => [row.item, row]));
    return aliases.every(path => ready(path) && unit.rows.every(row => !row.folder || row.remote ||
      (++visits <= 100_000 && ready(queuedPath(unit, { path }, row.item, rows)))));
  });
}

export function inspectOneDriveCatalog(scope: SyncAccess) {
  return inspectWindow(scope, 0);
}

// Reserve headroom for live verification before snapshot expiry.
// Only a scheduling hint: all reads still enforce the original hard expiry.
export function inspectDiscoveryWindow(scope: SyncAccess) {
  return inspectWindow(scope, 15_000);
}

function inspectWindow(scope: SyncAccess, reserve: number) {
  const status = manageOneDriveCatalog(scope, "status");
  if (status !== "enabled") return { status };
  const state = loadCatalogProgress(scope)?.sync;
  if (!state || !routesAllowed(scope, state.units)) return { status: "missing" };
  const now = Date.now();
  const fresh = (at: number) => at <= now && now - at < catalogFreshMs - reserve;
  return {
    lastSync: state.running ? undefined : state.started,
    status: state.running ? "rebuilding" : fresh(state.started) ? "fresh" : "stale",
    units: state.units.map(unit => ({
      identity: unit.identity, mode: unit.mode,
      status: unit.phase === "running" ? "rebuilding" : !unit.observedAt ? "missing"
        : fresh(unit.observedAt) ? "fresh" : "stale",
    })),
  };
}

export type MaintenanceStage = "checkpoint" | "scope" | "request" | "page" | "preview";
export async function syncOneDriveCatalog(scope: SyncAccess, options: Options) {
  if (options.maintenance && options.allowMaintenance !== true) return { status: "disabled" };
  let stage: MaintenanceStage = "checkpoint";
  try {
    const status = manageOneDriveCatalog(scope, "status");
    if (status !== "enabled") return { status };
    const now = Date.now();
    const previous = loadCatalogProgress(scope)?.sync;
    if (previous?.retryAt && previous.retryAt > now) return { status: "throttled", retryAt: previous.retryAt };
    if (options.maintenance && previous && routesAllowed(scope, previous.units) && !previous.running && previous.started <= now
      && now - previous.started < catalogFreshMs) return { status: "fresh" };
    // A follower can consume earlier observations even if a later request
    // diverges. Bound freshness only, never scheduling, attempts or backoff.
    const ceiling = options.maintenance ? options.observationCeiling : undefined;
    const sliceStart = Math.min(now, ceiling ?? now);
    const state: State = previous ?? { started: sliceStart, running: true, units: [] };
    if (state.running && ceiling !== undefined) state.started = Math.min(state.started, sliceStart);
    if (!state.running) {
      state.started = sliceStart;
      state.running = true;
      for (const unit of state.units) unit.phase = "pending";
    }
    const persist = (items: CatalogSnapshot["items"] = [], incomplete = new Set<CatalogUnit>()) => check(saveCatalogProgress(scope, {
      sync: state, items, targets: state.units.map(unit => ({
        identity: unit.identity, observedAt: unit.observedAt, checkpoint: unit.delta,
        coverage: !state.running && !incomplete.has(unit) && unit.mode !== "children" && unit.phase === "done" ? "complete" : "partial",
      })),
    }));
    const budget = options.pages ?? 4;
    check(Number.isInteger(budget) && budget > 0 && budget <= 32);
    persist();
    // A long children traversal may never finish within one freshness window.
    // Publish only rows observed in this slice plus their verified folder chain.
    // Keep the encrypted recursive checkpoint independent and untouched.
    const recent = new Set<string>();
    const linkedRecent = new Map<CatalogUnit, Set<string>>();
    const publish = () => {
      stage = "preview";
      const preview = options.preview;
      const unit = state.units[0];
      // Never publish unfinished rows or continuation tokens. Keep the
      // original round timestamp, even when resuming after throttling.
      if (preview && unit?.phase === "done" && state.units.some(u => u.retryAt) &&
          state.started <= Date.now() && Date.now() - state.started < catalogFreshMs) {
        const sync = structuredClone(state);
        const { items } = plan(preview, sync);
        sync.running = false;
        for (const source of sync.units) {
          if (source.phase !== "done") source.rows = [];
          delete source.next;
          delete source.delta;
          delete source.trail;
        }
        if (items.some(item => item.kind === "file") && saveCatalogProgress(preview, {
          sync, items, targets: sync.units.map(source => ({
            identity: source.identity, observedAt: sync.started, coverage: "partial",
          })),
        })) return;
      }
      if (preview && scope.linkedChildrenOnly && linkedRecent.size && Date.now() >= now && Date.now()-sliceStart < catalogFreshMs) {
        // Children units clear their rows on entry. Only reuse visited units
        // inside this traversal's original freshness window.
        const cumulative = state.started <= now && Date.now() - state.started < catalogFreshMs;
        const observedAt = cumulative ? state.started : sliceStart;
        const units = state.units.map(source => {
          const ids = linkedRecent.get(source) ?? new Set<string>();
          if (cumulative && source !== unit && source.phase !== "pending" && source.mode === "children")
            for (const row of source.rows) if (!row.remote) ids.add(row.item);
          const rows = new Map(source.rows.map(row => [row.item, row]));
          for (const id of ids) {
            let row = rows.get(id);
            for (let depth = 0; row && row.parent !== source.identity.item; depth++) {
              check(depth < 48);
              row = rows.get(row.parent);
              check(row?.folder && !row.remote);
              ids.add(row.item);
            }
          }
          return { identity: source.identity, observedAt, phase: "done", mode: "children",
            folders: [], routes: [], rows: source === unit ? source.rows : source.rows.filter(row => ids.has(row.item) && !row.remote) } satisfies CatalogUnit;
        });
        const sync: State = { started: observedAt, running: false, units };
        const {items, work} = plan(preview, sync);
        // A folder-only linked slice can still have later children pages.
        if (!work && (cumulative || items.some(item => item.kind === "file")))
          saveCatalogProgress(preview, { sync, items, targets: sync.units.map(u => ({identity: u.identity, observedAt, coverage: "partial"})) });
        return;
      }
      if (!preview || !options.maintenance || state.units.length !== 1 || unit.mode !== "children" ||
          !recent.size || Date.now() < now || Date.now() - sliceStart >= catalogFreshMs) return;
      // Keep earlier children only within this traversal's original freshness
      // window. Never renew their observation time on a later page.
      const cumulative = state.started <= now && Date.now() - state.started < catalogFreshMs;
      const observedAt = cumulative ? state.started : sliceStart;
      if (cumulative) for (const row of unit.rows) if (!row.remote) recent.add(row.item);
      const rows = new Map(unit.rows.map(row => [row.item, row]));
      for (const id of [...recent]) {
        let row = rows.get(id);
        for (let depth = 0; row && row.parent !== unit.identity.item; depth++) {
          check(depth < 48);
          row = rows.get(row.parent);
          check(row?.folder && !row.remote);
          recent.add(row.item);
        }
      }
      const copy: CatalogUnit = { identity: unit.identity, observedAt, phase: "done", mode: "children",
        folders: [], routes: [], rows: unit.rows.filter(row => recent.has(row.item) && !row.remote) };
      const sync = { started: observedAt, running: false, units: [copy] };
      const {items, work} = plan(preview, sync);
      if (!work && items.some(item => item.kind === "file"))
        saveCatalogProgress(preview, { sync, items, targets: [{identity: unit.identity, observedAt, coverage: "partial"}] });
    };
    let recoverCheckpoint = options.recoverCheckpoint === true;
    for (let page = 0; page < budget; page++) {
      // A resumed walk may skip the reusable mount page. Yield normally
      // before another provider request so the preview survives the slice.
      if (options.pagesExhausted?.()) break;
      if (page > 0 && options.maintenance && options.yieldAt !== undefined && performance.now() >= options.yieldAt) break;
      const { work } = plan(scope, state);
      check(work);
      const { unit, route } = work;
      if (unit.retryAt && unit.retryAt > Date.now()) {
        publish();
        return { status: "throttled", retryAt: unit.retryAt };
      }
      delete unit.retryAt;
      delete unit.error;
      unit.lastAttempt = Date.now();
      unit.attemptOrder = 1 + Math.max(0, ...state.units.map(u => u.attemptOrder ?? 0));
      if (unit.phase === "pending") {
        unit.phase = "running";
        unit.observedAt = Date.now();
        if (unit.mode === "children") {
          unit.rows = [];
          unit.folders = [unit.identity.item];
        }
      }
      if (ceiling !== undefined) unit.observedAt = Math.min(unit.observedAt, sliceStart);
      persist();
      stage = "scope";
      const path = endpoint(unit);
      const query = suffix(unit);
      const relative = unit.mode === "children" ? queuedPath(unit, route) : "";
      const permitted = async () => scope.authorized() === true && scope.grant(route) === unit.mode &&
        (unit.mode !== "children" || await scope.contains(route, { drive: unit.identity.drive, item: unit.folders[0] }, relative) === true);
      check(await permitted());
      let payload;
      try {
        stage = "request";
        payload = await graphRequest(options.token, path + query, {
          redirect: "error", readRetries: 0, signal: options.signal, ...(scope.linkedChildrenOnly && !route.source ? { headers: { Prefer: "Include-Feature=AddToOneDrive" } } : {}), requestTimeoutMs: 15_000, maxBytes: 4_194_304,
        }, options.fetchFn);
      } catch (error) {
        const code = graphHttpErrorStatus(error);
        const retryAfter = (error as { retryAfterMs?: number } | null)?.retryAfterMs;
        if (code === 429 || (code !== undefined && code !== null && code >= 500 && code < 600 && retryAfter !== undefined)) {
          stage = "checkpoint";
          unit.error = "throttled";
          unit.retryAt = Date.now() + Math.max(1000, retryAfter ?? 1000 + Math.floor(Math.random() * 1000));
          persist();
          const next = plan(scope, state).work?.unit;
          if (next?.retryAt && next.retryAt > Date.now()) {
            publish();
            return { status: "throttled", retryAt: next.retryAt };
          }
          continue;
        }
        if (code === 410) {
          stage = "checkpoint";
          state.units[state.units.indexOf(unit)] = { ...start(unit.identity, unit.mode), routes: unit.routes };
          persist();
          // Ignore Location. Re-plan the same verified feed, at most once,
          // within the original page/deadline limits. Never retry a fresh 410.
          if (recoverCheckpoint && unit.mode === "subtree" && (unit.delta || unit.next)) {
            recoverCheckpoint = false;
            continue;
          }
          return { status: "rebuilding" };
        }
        if (code === 401 || code === 403 || code === 404) {
          forgetCatalogProgress(scope);
          return { status: "unavailable", denied: true };
        }
        throw error;
      }
      stage = "scope";
      check(await permitted());
      stage = "page";
      applyPage(unit, payload, path, scope.directPath !== undefined);
      // Keep the separately refreshed local inventory out of the linked
      // partition. Its anchor contributes only direct folder edges.
      if (scope.linkedChildrenOnly && !route.source) {
        unit.rows = unit.rows.filter(row => row.folder && row.remote);
        unit.folders = unit.folders.filter(id => id === scope.anchor.item);
        if (!unit.folders.length) unit.phase = "done";
      }
      if (options.preview && scope.linkedChildrenOnly && route.source) {
        const ids = linkedRecent.get(unit) ?? new Set<string>();
        for (const row of payload.value) ids.add(row.id);
        linkedRecent.set(unit, ids);
      } else if (options.preview) for (const row of payload.value) recent.add(row.id);
      if (unit.phase === "done") unit.lastSuccess = Date.now();
      const result = plan(scope, state);
      state.running = !!result.work;
      stage = "checkpoint";
      persist(state.running ? [] : result.items, result.incomplete);
      if (!state.running) {
        const inspection = inspectOneDriveCatalog(scope);
        if (inspection.status === "stale") publish();
        return inspection;
      }
    }
    publish();
    if (options.maintenance && Date.now() - state.started >= catalogFreshMs) return { status: "stale" };
    return { status: "rebuilding" };
  } catch { return options.maintenance ? { status: "unavailable", stage } : { status: "unavailable" }; }
}

// Insert only a re-resolved file under an already represented physical parent.
// Preserve source clocks, coverage, delta tokens and unrelated projections.
export function repairCatalogFile(scope: SyncAccess, hint: import("./catalog-worker.js").RepairHint,
  generationOf: (snapshot: CatalogSnapshot) => string, metadata: any) {
  const snapshot = loadCatalogProgress(scope);
  if (!snapshot?.sync || snapshot.sync.running || !scope.authorized(snapshot) ||
      generationOf({ items:snapshot.items, targets:snapshot.targets }) !== hint.generation) return false;
  const { drive, parent, item, path, version } = hint;
  const name = path.slice(path.lastIndexOf("/") + 1);
  const modifiedAt = Date.parse(metadata?.lastModifiedDateTime);
  if (!metadata?.file || metadata.remoteItem || metadata.folder || metadata.deleted ||
      metadata.name !== name || metadata.id !== item || metadata.eTag !== version ||
      metadata.parentReference?.driveId !== drive || metadata.parentReference.id !== parent ||
      !Number.isSafeInteger(modifiedAt) || modifiedAt < 0 ||
      snapshot.items.some(i => (i.identity.drive === drive && i.identity.item === item) || i.aliases.includes(path))) return false;
  const state = structuredClone(snapshot.sync);
  const owners = state.units.filter(u => u.identity.drive === drive &&
    (u.identity.item === parent || u.rows.some(r => r.item === parent && r.folder && !r.remote)));
  const unit = owners[0];
  if (owners.length !== 1 || unit.phase !== "done" || unit.retryAt || modifiedAt > unit.observedAt ||
      unit.observedAt > hint.observedAt || Date.now() - unit.observedAt >= catalogFreshMs ||
      unit.rows.some(r => r.item === item || (r.parent === parent && r.name.toLowerCase() === name.toLowerCase()))) return false;
  unit.rows.push({item,parent,name,folder:false,version,modifiedAt});
  const result = plan(scope,state);
  const added = result.items.find(i => i.identity.drive === drive && i.identity.item === item);
  if (result.work || !added?.aliases.includes(path) || result.items.length !== snapshot.items.length + 1 ||
      state.units.length !== snapshot.sync.units.length || !scope.authorized()) return false;
  return saveCatalogProgress(scope, {sync:state, items:[...snapshot.items, added], targets:snapshot.targets}, snapshot);
}
