import { catalogPrincipal } from "./credential.js";
import { debuglog } from "node:util";
import { ONEDRIVE_AGENTS_MAX_BATCH_DIRECTORIES as batchSize } from "./onedrive-agents-instructions.js";
import { createHash, createHmac } from "node:crypto";
import { installedStorage, protectedBytes } from "./onedrive-search-storage.js";
import { searchMode, type CatalogHealth, type SearchScope } from "./onedrive-search-setup.js";
import { catalogVerificationSignal, safeDriveItem } from "./graph.js";
import { catalogMounts, resolveOneDriveShortcutPath } from "./onedrive-shortcuts.js";
import { catalogReadScope, rememberCatalogRead, loadCatalogProgress, forgetCatalogProgress, manageOneDriveCatalog, readOneDriveCatalog, catalogFreshMs, routesAllowed, type SyncAccess, type CatalogSnapshot } from "./onedrive-catalog.js";
import { catalogChildrenQuery, repairCatalogFile, checkCatalogDirectories, syncOneDriveCatalog, inspectOneDriveCatalog, inspectDiscoveryWindow } from "./onedrive-sync.js";
import { filenameIndex, discoveryEvidence } from "./onedrive-filename-index.js";
import type { AllowedRoot } from "./policy.js";

// Only named trusted drive roots have the account-bound instruction pin
// required here. Never synthesize shortcut grants or change the policy root.
export function localCatalogRoot(root: AllowedRoot, account?: string) {
  return !!account && root.path === "/" && root.agents_instructions === "trusted" &&
    root.shortcut_bindings === undefined;
}

type Binding = Pick<SyncAccess, "directory" | "key" | "account" | "root" | "agent" | "principal" | "sessionGrant"> & {
  sessionId?: string;
  current?: () => boolean;
  // Affirmative provider capability for the exact item feeds, never a broader drive.
  subtreeFeeds: SyncAccess["anchor"][];
};
type Host = {
  stateDir?: () => string;
  bindings: Binding[];
  busy: Set<string>;
  maintenanceLocks?: Set<string>;
  sessions?: Map<string, { sessionKey: string; sessionId: string }>;
  cached?: { linkedPins?: AllowedRoot["shortcut_bindings"]; linkedHint?: string; generation: string; context: string; items: CatalogSnapshot["items"]; targets: CatalogSnapshot["targets"]; find: ReturnType<typeof filenameIndex>; timer: NodeJS.Timeout };
};
const hosts = new WeakMap<object, Host>();

// A write may have succeeded even if its response was lost. Drop the derived
// filename index; persisted candidates still require live identity verification.
export function invalidateMutationIndex(api: object) {
  const host = hosts.get(api);
  if (!host?.cached) return;
  clearTimeout(host.cached.timer);
  host.cached = undefined;
}

// Host-only, before registration. No policy predicates or credentials from tool arguments.
export function bindOneDriveCatalogSearch(api: object, bindings: Binding[]) {
  const host = hosts.get(api) ?? { bindings: [], busy: new Set<string>() };
  if (host.cached) clearTimeout(host.cached.timer);
  host.cached = undefined;
  host.bindings = bindings;
  hosts.set(api, host);
}
export function attachCatalogHost(api: object, proxy: object, stateDir?: () => string) {
  hosts.set(proxy, hosts.get(api) ?? { bindings: [], busy: new Set<string>(), stateDir });
}

const sessionSlot = (scope: SearchScope) => digest([scope.stateDir, scope.account, scope.agent, scope.root]);
export function catalogSession(api: object, scope: SearchScope) {
  return hosts.get(api)?.sessions?.get(sessionSlot(scope));
}
export function stopCatalogSession(api: object, scope: SearchScope) {
  const host = hosts.get(api);
  if (!host) return false;
  host.sessions?.delete(sessionSlot(scope));
  if (host.cached) clearTimeout(host.cached.timer);
  host.cached = undefined;
  return !host.busy.has(JSON.stringify([scope.account, scope.root]));
}
export function endCatalogSession(api: object, sessionId: string) {
  const host = hosts.get(api);
  const sessions = host?.sessions;
  if (sessions) for (const [key, session] of sessions) if (session.sessionId === sessionId) sessions.delete(key);
}
export function catalogMode(api: object, account: string | undefined, agent: string | undefined, root: string) {
  const stateDir = hosts.get(api)?.stateDir?.();
  return stateDir && agent ? searchMode({ stateDir, account: account ?? "@legacy", agent, root }) : "legacy";
}

type LinkedProgress = { checkpoint?: string; seen: string[]; slices: number; advance: boolean };
export type CatalogCursor = { warmRecursive?: true; matched?: boolean; delivered?: string[]; rebased?: boolean; generation: string; offset: number; order?: string; linked?: LinkedProgress };
const digest = (value: unknown) => createHash("sha256").update(JSON.stringify(value)).digest("hex");

// Only policy supplies identities. An offline confirmation cannot name a new route.
function confirmedFeeds(directory: string, key: Buffer, account: string, root: AllowedRoot, agent: string): Binding["subtreeFeeds"] {
  try {
    const bytes = protectedBytes(directory + ".subtree-v1", 65 * 256);
    if (!bytes) return [];
    const lines = bytes.toString("latin1").split("\n");
    if (lines.pop() !== "" || lines.some(line => !/^[0-9a-f]{64}$/.test(line))) return [];
    const pending = new Set(lines);
    if (pending.size !== lines.length) return [];
    const targets = [root, ...(root.shortcut_bindings ?? [])];
    const feeds = [];
    for (const { drive_id: drive, item_id: item } of targets) {
      const mac = createHmac("sha256", key).update(JSON.stringify([
        "subtree-v1", account, root.label, agent, root.drive_id, root.item_id, drive, item,
      ])).digest("hex");
      if (pending.delete(mac)) feeds.push({ drive, item });
    }
    return pending.size ? [] : feeds;
  } catch { return []; }
}

// Fixed location; never interpret operator bytes as paths or routing instructions.
function localBinding(host: Host, account: string, root: AllowedRoot, agent: string, sessionId?: string): Binding | undefined {
  try {
    const base = host.stateDir?.();
    if (!base) return;
    const { directory, key, current } = installedStorage({ stateDir: base, account, root: root.label, agent });
    return { account, root: root.label, agent, sessionId, directory, key, current: () => host.stateDir?.() === base && current(), principal: "installed",
      sessionGrant: "children-v1", subtreeFeeds: confirmedFeeds(directory, key, account, root, agent) };
  } catch { return; }
}

const timing = debuglog("openclaw-onedrive-catalog");

type CatalogRequest = {
  maintenanceBatch?: { request: typeof fetch; startedAt: number };
  agent?: string; account?: string; sessionId?: string; sessionKey?: string;
  policyDigest: string; current: () => boolean;
  yieldAt?: number;
  omission?: (generation: string, oldest: number) => void;
  repair?: { hint: import("./catalog-worker.js").RepairHint; repaired: boolean; retryAt?: number };
  maintenance?: (health: CatalogHealth) => void;
  automatic?: boolean;
  probe?: (health: CatalogHealth) => void;
  catalogOnly?: boolean;
  maintenanceBusy?: () => void;
  recovery?: {remaining:number; targeted?:boolean};
  snapshotOnly?: boolean;
  recoveryChild?: string;
  preferSnapshot?: boolean;
  snapshotMiss?: () => void;
  connectionHint?: () => void;
  rankedConnectionReady?: () => boolean;
  blockLiveFallback?: () => void;
  unavailable?: (reason: "busy" | "session_required" | "policy-blocked" | "preflight_failed" |
    "snapshot_missing" | "rebuilding" | "stale" | "verification_failed" | "snapshot_changed") => void;
  prepareDirectories?: (paths: string[]) => Promise<void>;
  instructionReady?: (directory: string) => boolean;
  root: AllowedRoot; path: string; query: string; variants?: string[]; mode: string; filters: Parameters<ReturnType<typeof filenameIndex>>[3];
  discovery?: boolean; limit: number; exhaustive: boolean; cursor?: CatalogCursor; token: string; signal: AbortSignal;
};

type LocalSnapshot = { window?: boolean; items: CatalogSnapshot["items"]; generation: string; current: () => boolean };

export async function catalogSearch(api: object, request: CatalogRequest) {
  if (!request.automatic || request.probe || request.maintenance || !localCatalogRoot(request.root, request.account))
    return searchPartition(api, request, false);
  if (request.preferSnapshot && request.root.agents_instructions === "trusted" &&
      (request.discovery || request.mode === "filename_ranked")) {
    request = {...request, recovery: {remaining:8}};
  }
  if (request.path) return searchPartition(api, request, true);
  if (request.filters.directOnly) return searchPartition(api, request, false);
  // Capture the authenticated local projection, not a pre-paginated prefix.
  // Local-only cursors must never migrate to a different ordering.
  let local: LocalSnapshot | undefined;
  let expiredWindow = false;
  const page = await searchPartition(api, request, false, snapshot => { local = snapshot; },
    undefined, false, () => { expiredWindow = true; });
  if (page || !request.current()) return page;
  // Read the direct partition only after releasing the recursive reader lock.
  // Bind both generations even when only the local ordering is returned.
  let anchor: LocalSnapshot | undefined;
  if ((local?.window || expiredWindow || (!local && (request.discovery || request.mode === "filename_ranked"))) && request.root.agents_instructions === "trusted") {
    await searchPartition(api, { ...request, filters: { ...request.filters, directOnly: true } },
      false, snapshot => { anchor = snapshot; }, undefined, true);
    // A rebuilding local walk may have no fresh preview. Only use the
    // independently authorized direct snapshot, never the expired rows.
    if (anchor && !local) local = anchor;
    else if (anchor && local) {
      const base = local;
      const direct = anchor;
      local = { items: [...direct.items, ...base.items],
        generation: digest(["joint-v1", direct.generation, base.generation]),
        current: () => direct.current() && base.current() };
      if (request.cursor?.generation === local.generation)
        return searchPartition(api, request, false, undefined, direct);
    }
  }
  // No usable local projection: don't enumerate mounts to bootstrap a lookup.
  // Catalog-only reads still need their connection hint; resumes keep their ordering.
  if (!local && !request.cursor && !request.catalogOnly &&
      (request.discovery || request.mode === "filename_ranked")) return;
  const combined = await searchPartition(api, request, true, undefined, local);
  if (combined || request.cursor || !local || !request.current()) return combined;
  return searchPartition(api, request, false, undefined, anchor);
}

async function searchPartition(api: object, request: CatalogRequest, linked: boolean,
  capture?: (snapshot: LocalSnapshot) => void, localSnapshot?: LocalSnapshot, captureOnly = false, onPendingWindow?: () => void) {
  const { agent, account: routedAccount, sessionId, root, path, token, signal, cursor } = request;
  const started = performance.now();
  const host = hosts.get(api);
  const collect = !!request.maintenance;
  if (collect && (!host?.stateDir || !request.automatic || path || cursor || request.filters.directOnly)) return;
  if (!collect && (!sessionId || (host?.stateDir && !request.sessionKey?.trim())))
    request.unavailable?.("session_required");
  const localDriveRoot = !!host?.stateDir && localCatalogRoot(root, routedAccount);
  if (!host || !agent || (!sessionId && !collect) || !root.include_descendants ||
      (root.path === "/" && !root.shortcut_bindings && !localDriveRoot)) return;
  const installed = !!host.stateDir;
  if (!installed && routedAccount === undefined) return;
  const managed = root.agents_instructions === "trusted";
  // Policy-only legacy folders use the original two-part instruction pin.
  // Never synthesize bindings for readiness or enable legacy shortcut routes.
  const legacyFolder = routedAccount === undefined && root.shortcut_bindings === undefined && root.path !== "/";
  if (managed && (!installed || (!collect && !request.instructionReady) ||
      (!legacyFolder && !localDriveRoot && (!routedAccount || !root.shortcut_bindings)))) return;
  // This storage-only namespace is outside the named account ID grammar.
  const account = routedAccount ?? "@legacy";
  const mode = catalogMode(api, account, agent, root.label);
  if (mode === "disabled" || mode === "invalid") return;
  const batch = collect && !request.repair && mode === "legacy" ? request.maintenanceBatch : undefined;
  const maintenanceFetch = batch?.request;
  const bindings = host.bindings.filter(b => b.account === account && b.agent === agent &&
    b.sessionId === sessionId && b.root === root.label);
  const discovery = request.discovery && !request.exhaustive;
  const deterministic = installed && !discovery &&
    ["filename_exact", "filename_stem", "filename_contains"].includes(request.mode);
  if (installed && (request.exhaustive || (!collect && !request.sessionKey?.trim()) ||
      (!discovery && !deterministic && request.mode !== "filename_ranked"))) return;
  const local = () => localBinding(host, account, root, agent, sessionId);
  const binding = installed ? local() : bindings.length === 1 ? bindings[0] : undefined;
  if (!binding || !token) return;
  const currentBinding = () => {
    if (!installed) return host.bindings.includes(binding);
    return binding.current?.() === true && digest(confirmedFeeds(binding.directory, binding.key, account, root, agent))
      === digest(binding.subtreeFeeds);
  };
  const lock = JSON.stringify([account, root.label]);
  if (host.busy.has(lock)) {
    timing("stage=lock outcome=busy");
    if (host.maintenanceLocks?.has(lock)) request.maintenanceBusy?.();
    request.unavailable?.("busy");
    request.probe?.({ state: "refreshing" });
    if (managed || request.discovery || request.mode === "filename_ranked") request.blockLiveFallback?.();
    return;
  }
  host.busy.add(lock);
  if (collect) (host.maintenanceLocks ??= new Set()).add(lock);
  try {
    const rootRef = { drive: root.drive_id, item: root.item_id };
    const pins = root.shortcut_bindings ?? [];
    // Delta can deliver descendants before their local instruction checks.
    const capable = (drive: string, item: string) => !managed && binding.subtreeFeeds.some(f => f.drive === drive && f.item === item);
    if ((!installed && (!capable(rootRef.drive, rootRef.item) || pins.some(p => !capable(p.drive_id, p.item_id)))) ||
        manageOneDriveCatalog(binding, "status") !== "enabled") return;
    // Once enabled, an incomplete managed round must not bypass alias preflight.
    if (managed) request.blockLiveFallback?.();
    if (!binding.sessionGrant?.trim() || !binding.principal?.trim()) return;
    // A verified scoped route can disclose a fresh snapshot without acquiring
    // shared children. Keep the full policy for structural/identity checks.
    const scopedRead = managed && !cursor && request.mode === "filename_ranked" && !collect && !request.probe && !request.maintenance &&
      !!path && pins.some(pin => pin.path === path || path.startsWith(pin.path + "/")) &&
      pins.some(pin => !request.instructionReady?.(pin.path));

    if (scopedRead) request = { ...request, snapshotOnly: true, catalogOnly: true };
    const routePins = scopedRead ? pins.filter(pin => pin.path === path || path.startsWith(pin.path + "/")) : pins;
    const onRoute = (dir: string) => !dir || dir === path || path.startsWith(dir + "/") || dir.startsWith(path + "/");
    const directories = new Set(["", path, ...routePins.map(pin => pin.path)]);
    let blocked = false;
    const ready = (directory: string) => {
      directories.add(directory);
      try {
        if (!request.instructionReady?.(directory)) blocked = true;
      } catch { blocked = true; }
      if (blocked) {
        request.unavailable?.("policy-blocked");
        request.probe?.({ state: "policy-blocked" });
      }
      return !blocked;
    };
    const authorized = () => !signal.aborted && catalogMode(api, account, agent, root.label) === mode &&
      currentBinding() && request.current() &&
      (collect || !managed || (!blocked && [...directories].every(ready)));
    if (mode === "managed" && !collect && sessionId && !request.probe && request.sessionKey && !cursor && request.current()) {
      const sessions = host.sessions ??= new Map();
      const slot = sessionSlot({ stateDir: host.stateDir!(), account, agent, root: root.label });
      sessions.set(slot, { sessionId, sessionKey: request.sessionKey });
    }
    if (!authorized()) return;
    const recovery = request.recovery;
    // A scoped connection fallback verifies the requested mount during discovery.
    // Keep its subsequent inventory read independent of the discovery response.
    const verifyAtMount = !!(linked && path && recovery && !cursor && !request.catalogOnly &&
      request.recoveryChild && request.instructionReady?.(request.recoveryChild) && request.rankedConnectionReady?.());
    // One partition, one token, same inventory headers and initial query.
    // Reuse only the first mount page, never a continuation or a remote page.
    let firstMount: {url:string; response:Response} | undefined;
    let discovering = false;
    const acquire: typeof fetch = async (url, init) => {
      if (!authorized()) throw Error("access_denied");
      if (!discovering && firstMount && String(url) === firstMount.url) {
        const {response} = firstMount;
        firstMount = undefined;
        return response;
      }
      if (recovery && /\/(children|delta)$/.test(new URL(typeof url === "string" || url instanceof URL ? url : url.url).pathname)) {
        if (recovery.remaining <= 0) throw Error("shortcut_preview_limit");
        recovery.remaining--;
      }
      const response = await (maintenanceFetch ?? fetch)(url, init);
      if (discovering && recovery && !firstMount && response.ok && String(url).endsWith("/children" + catalogChildrenQuery))
        firstMount = {url:String(url), response:response.clone()};
      return response;
    };
    if (!verifyAtMount && recovery && !cursor && !request.catalogOnly && (linked || request.filters.directOnly)) {
      if (recovery.targeted === undefined) {
        recovery.targeted = false;
        const child = request.recoveryChild;
        if (child && request.instructionReady?.(child)) {
          try {
            let observed = false;
            await resolveOneDriveShortcutPath({...root, shortcut_bindings:[]}, child, token,
              signal, acquire, undefined, undefined, () => { observed = true; });
            recovery.targeted = observed && authorized() && request.instructionReady(child);
          } catch { signal.throwIfAborted(); }
        }
      }
      if (!recovery.targeted) request = {...request, catalogOnly:true, snapshotOnly:true};
    }
    // A request-local observation, never a policy write. Only existing dynamic
    // read scopes qualify. Re-resolve every observed edge under strict rules.
    // A previous linked index can only suppress discovery for an explicitly
    // partial empty answer. Never use it to release a row or assert coverage.
    const linkedHint = () => createHmac("sha256", binding.key).update(JSON.stringify([
      account, agent, sessionId, request.sessionKey, root, request.policyDigest,
      binding.sessionGrant, binding.principal, catalogPrincipal(signal, token) ?? token,
    ])).digest("hex");
    let reuseRecursive = false;
    if (linked) {
      if (!localDriveRoot || !request.automatic || !authorized()) return;
      // A cache hit is a route candidate only. Recheck all bound aliases,
      // instructions and live metadata below without enumerating the drive.
      const fastRanked = request.catalogOnly && !cursor && request.mode === "filename_ranked" &&
        request.rankedConnectionReady?.();
      const warmPins = (fastRanked || cursor?.warmRecursive) && host.cached?.linkedHint === linkedHint() &&
        host.cached.find(request.mode, request.query, path, request.filters, request.variants).length
        ? host.cached.linkedPins : undefined;
      if (cursor?.warmRecursive && !warmPins) return;
      if (warmPins && !warmPins.every(pin => ready(pin.path))) return;
      if ((fastRanked && !warmPins) || (request.catalogOnly && !cursor && deterministic &&
          host.cached?.linkedHint !== linkedHint())) {
        request.connectionHint?.();
        return;
      }
      if (request.catalogOnly && deterministic && !cursor && !path && localSnapshot?.current() &&
          host.cached?.linkedHint === linkedHint() &&
          !host.cached.find(request.mode, request.query, path, request.filters, request.variants).length &&
          !filenameIndex(localSnapshot.items)(request.mode, request.query, path, request.filters, request.variants).length &&
          authorized() && localSnapshot.current())
        return {
          items: [], scan_complete: false, truncated: false, match_satisfied: false,
          match_basis: "filename", match_rule: request.mode, freshness: "catalog_snapshot",
          coverage: { relative_path: path, includes_descendants: true, status: "partial",
            scope: "catalog_snapshot", catalog_status: "partial", shortcut_coverage: "verified_partial",
            terminal_reason: "children_snapshot" },
        };
      if (request.snapshotOnly && !warmPins) {
        request.unavailable?.("snapshot_missing");
        return;
      }
      discovering = !verifyAtMount;
      const observed = warmPins ?? await catalogMounts(root, token, signal, acquire, path, name => request.instructionReady?.(name) === true, recovery ? catalogChildrenQuery : undefined);
      discovering = false;
      if (verifyAtMount && (!observed.some(pin => pin.path === request.recoveryChild) ||
          !ready(request.recoveryChild!))) return;
      if (!authorized() || (!path && !observed.every(pin => ready(pin.path)))) return;
      if (!observed.length && !path) return;
      reuseRecursive = !!warmPins;
      pins.push(...observed);
    }
    const dynamic = linked && pins.length > 0;
    // Force strict segment names and reject any unbound shortcut at every depth.
    const strict = { ...root, shortcut_bindings: pins };
    // Recheck before each segment and every transport retry. Preserve
    // the original operation signal and its request/deadline policy.
    const resolve = (relative: string, pending?: Map<string, Promise<unknown>>, valid = authorized, budget = signal) =>
      resolveOneDriveShortcutPath(strict, relative, token, budget, (url, init) => {
        if (!valid()) throw Error("access_denied");
        return (maintenanceFetch ?? fetch)(url, init);
      }, undefined, undefined, undefined, false, true, undefined, pending);
    let folderRef: { drive: string; id: string } | undefined;
    const preflight = async () => {
      let found: { drive: string; id: string } | undefined;
      let preflightPassed = false;
      try {
        for (const relative of new Set(["", ...routePins.map(p => p.path), path])) {
          if (!authorized()) return;
          const resolved = await resolve(relative);
          if (!resolved.metadata?.folder) return;
          if (relative === path) found = resolved.ref;
        }
        preflightPassed = authorized();
        if (!preflightPassed) return;
      } finally {
        if (!preflightPassed) {
          if (!blocked) request.unavailable?.("preflight_failed");
          request.blockLiveFallback?.();
        }
      }
      return found;
    };
    const direct = !reuseRecursive && managed && request.filters.directOnly && (!!path || localDriveRoot);
    // A configured mount can locate a partition, never authorize disclosure.
    const mount = routePins.find(pin => pin.path === path);
    const defer = scopedRead && (!direct || !!mount);
    if (!defer) {
      // Nested direct slots bind the live folder ID; resolve only the acknowledged route.
      folderRef = await preflight();
      if (!folderRef) return;
    }
    const anchor = !direct ? rootRef : folderRef ? { drive: folderRef.drive, item: folderRef.id }
      : { drive: mount!.drive_id, item: mount!.item_id };
    const directAliases = new Set([path]);
    if (direct && !scopedRead) {
      // Project the same suffix through every equivalent policy mount.
      // Checking just the selected alias could bypass nested AGENTS.md.
      const mounts = [{ path: "", drive_id: rootRef.drive, item_id: rootRef.item }, ...pins];
      const base = mounts.filter(m => !m.path || path === m.path || path.startsWith(m.path + "/"))
        .sort((a, b) => b.path.length - a.path.length)[0];
      const suffix = path.slice(base.path.length).replace(/^\//, "");
      for (const mount of mounts) {
        if (mount.drive_id === base.drive_id && mount.item_id === base.item_id)
          directAliases.add([mount.path, suffix].filter(Boolean).join("/"));
        if (mount.drive_id === anchor.drive && mount.item_id === anchor.item) directAliases.add(mount.path);
      }
      for (const alias of directAliases) {
        if (!ready(alias) || !authorized()) return;
        if (alias === path) continue;
        const { ref, metadata } = await resolve(alias);
        if (!metadata.folder || ref.drive !== anchor.drive || ref.id !== anchor.item) return;
      }
    }
    // Only the reader deep-freezes authenticated JSON. Remember its structural
    // proof for this invocation, never a permission or a mutable sync object.
    const checkedTrees = new WeakSet<CatalogSnapshot>();
    const proof = catalogPrincipal(signal, token);
    const scope: SyncAccess = {
      account, agent, root: root.label, anchor, directory: binding.directory, key: binding.key,
      // Without authenticated continuity keep the RC9 token-specific partition.
      principal: createHmac("sha256", binding.key).update(JSON.stringify([binding.principal,
        proof ? ["verified-v1", proof] : token])).digest("hex"),
      policyRevision: request.policyDigest,
      directPath: direct ? path : undefined,
      linkedChildrenOnly: dynamic && !direct,
      sessionGrant: dynamic && !direct ? digest([binding.sessionGrant, "linked-children-v1", account, agent, root.label, pins.map(pin => pin.path)]) : request.automatic && !direct ? digest([binding.sessionGrant,"metadata-v1",account,agent,root.label]) : digest([binding.sessionGrant, sessionId, request.sessionKey,
        ...(direct ? ["direct-v1", anchor, path] : [])]),
      bindingRevision: digest(["coverage-v2", {...root,agents:{[agent]:root.agents[agent]}}, binding.subtreeFeeds,
        ...(dynamic ? ["observed-v1", pins] : []),
        ...(direct ? ["direct-v1", anchor, path] : [])]),
      authorized(snapshot?: CatalogSnapshot) {
        if (!authorized()) return false;
        if (!snapshot) return true;
        const state = snapshot.sync;
        if (!state || !routesAllowed(scope, state.units)) return false;
        if (direct && state.units.some(unit => unit.folders.some(id => id !== anchor.item) ||
            unit.rows.some(row => row.folder || row.remote || row.parent !== anchor.item))) return false;
        if (managed && !collect && (!request.automatic || direct) && !checkCatalogDirectories(state.units, ({ drive, item }) => direct ? [...directAliases] : [
          ...(anchor.drive === drive && anchor.item === item ? [""] : []),
          ...pins.filter(pin => pin.drive_id === drive && pin.item_id === item).map(pin => pin.path),
        ], directory => (scopedRead && !onRoute(directory)) || ready(directory))) return false;
        if (state.running) return !snapshot.items.length;
        // A feed can omit a pinned shortcut entirely. Such a round cannot
        // establish coverage, even when Graph returned a terminal deltaLink.
        if (!direct && !pins.every(pin => state.units.some(u => u.routes.some(r => r.path === pin.path)))) return false;
        if (checkedTrees.has(snapshot)) return true;
        const folders = direct ? new Map([[path, anchor]]) : new Map([["", anchor], ...pins.map(p =>
          [p.path, { drive: p.drive_id, item: p.item_id }] as const)]);
        for (const item of snapshot.items) {
          if (item.kind === "folder") for (const alias of item.aliases) {
            if (folders.has(alias)) return false;
            folders.set(alias, item.identity);
          }
        }
        const validTree = snapshot.items.every(item => item.aliases.length && item.aliases.every(alias => {
          const index = alias.lastIndexOf("/");
          const directory = index < 0 ? "" : alias.slice(0, index);
          if (managed && (!request.automatic || direct) && (!scopedRead || onRoute(directory)) && !directories.has(directory)) return false;
          const parent = folders.get(directory);
          return parent && alias.slice(index + 1) === item.name && item.identity.drive === parent.drive &&
            item.parent?.drive === parent.drive && item.parent.item === parent.item;
        }));
        if (validTree && Object.isFrozen(snapshot)) checkedTrees.add(snapshot);
        return validTree;
      },
      async contains(route, folder, relative) {
        if (!installed || !authorized()) return false;
        // A linked children walk reaches new directories before hit preparation.
        // Discover instructions across equivalent aliases, never acknowledge them.
        if (managed && dynamic && !direct && route.source) {
          const suffix = relative.slice(route.path.length);
          const aliases = pins.filter(pin => pin.drive_id === route.target.drive && pin.item_id === route.target.item)
            .map(pin => pin.path + suffix);
          if (!aliases.includes(relative)) return false;
          const unseen = aliases.filter(alias => !directories.has(alias));
          for (let i=0; i<unseen.length; i+=batchSize) {
            if (!authorized()) return false;
            const batch = unseen.slice(i,i+batchSize);
            try { await request.prepareDirectories?.(batch); }
            catch { request.unavailable?.("policy-blocked"); return false; }
            if (!batch.every(ready) || !authorized()) return false;
          }
          if (!aliases.every(ready) || !authorized()) return false;
        }
        if (managed && !collect && !ready(relative)) return false;
        const { ref, metadata } = await resolve(relative);
        return authorized() && !!metadata.folder && ref.drive === folder.drive && ref.id === folder.item;
      },
      grant({ target, source, path }) {
        if (!authorized()) return;
        const feed = capable(target.drive, target.item) ? "subtree" : installed ? "children" : undefined;
        if (!source) return path === (scope.directPath ?? "") && target.drive === anchor.drive && target.item === anchor.item ? feed : undefined;
        if (direct) return;
        if (pins.some(p => p.path === path && p.alias_drive_id === source.drive && p.alias_item_id === source.item &&
            p.drive_id === target.drive && p.item_id === target.item)) return feed;
      },
    };
    const preview = request.automatic && !direct && (pins.length || dynamic || !capable(anchor.drive, anchor.item))
      ? { ...scope, sessionGrant: digest([scope.sessionGrant, pins.length && !dynamic ? "partial-pins-v1" : "partial-children-v1"]) } : undefined;
    // Metadata only: never enter the result/index/cache or session acknowledgement paths.
    const generationOf = (snapshot: CatalogSnapshot) => digest([account, agent, scope.sessionGrant, scope.bindingRevision,
      scope.policyRevision, scope.principal, snapshot]);
    if (request.repair && collect) {
      const repair = request.repair;
      const snapshot = readOneDriveCatalog(scope);
      if (!snapshot || generationOf(snapshot) !== repair.hint.generation || !authorized()) return;
      try {
        const {metadata, ref} = await resolve(repair.hint.path);
        if (authorized() && ref.drive === repair.hint.drive && ref.id === repair.hint.item)
          repair.repaired = repairCatalogFile(scope, repair.hint, generationOf, metadata);
      } catch (error) {
        const delay = (error as {retryAfterMs?:number})?.retryAfterMs;
        if (delay && delay > 0) repair.retryAt = Date.now() + delay;
      }
      return;
    }
    if (request.maintenance) {
      const result = await syncOneDriveCatalog(scope, { token, signal, fetchFn: maintenanceFetch,
        observationCeiling: batch?.startedAt, pages: 16, preview, yieldAt: request.yieldAt,
        recoverCheckpoint: true, maintenance: true, allowMaintenance: true });
      if (!authorized()) return;
      if (preview && (result.status === "fresh" || ("denied" in result && result.denied))) forgetCatalogProgress(preview);
      if (preview && (result.status === "rebuilding" || result.status === "stale")) {
        const partial = readOneDriveCatalog(preview);
        if (partial?.targets.length && authorized()) {
          request.maintenance({ state: "ready", complete: false, freshness: "fresh", continuing: true,
            files: partial.items.filter(i => i.kind === "file").length, lastSync: partial.targets[0].observedAt });
          return;
        }
      }
      if (result.status !== "fresh") {
        if (result.status === "stale") {
          request.maintenance({ state: "stale", freshness: "stale", lastSync: "lastSync" in result ? result.lastSync : undefined });
        } else if ("denied" in result && result.denied) {
          request.maintenance({ state: "policy-blocked" });
        } else {
          request.maintenance(result.status === "rebuilding" || result.status === "throttled"
            ? { state: "building", ...(result.status === "throttled" && "retryAt" in result && { retryAt: result.retryAt }) } : { state: "failed", ...("stage" in result && { stage: result.stage }) });
        }
        return;
      }
      const snapshot = readOneDriveCatalog(scope);
      if (snapshot?.targets.length && authorized()) request.maintenance({state:"ready",freshness:"fresh",
        complete:snapshot.targets.every(t=>t.coverage==="complete"), files:snapshot.items.filter(i=>i.kind==="file").length,
        lastSync:Math.min(...snapshot.targets.map(t=>t.observedAt))});
      return;
    }
    let localWindow = false;
    let reader = catalogReadScope(scope, host.cached, true);
    const inspect = discovery && !cursor && !request.probe ? inspectDiscoveryWindow : inspectOneDriveCatalog;
    let inspection = inspect(reader);
    if (preview && (!dynamic || (cursor && !cursor.linked?.advance)) && (inspection.status === "rebuilding" || inspection.status === "stale")) {
      const candidate = catalogReadScope(preview, host.cached, true);
      const window = inspect(candidate);
      if (window.status === "fresh") {
        localWindow = !linked;
        reader = candidate;
        inspection = window;
      }
    }
    const { status } = inspection;
    if (defer) {
      if (status !== "fresh") { request.unavailable?.("policy-blocked"); return; }
      folderRef = await preflight();
      if (!folderRef || (direct && (folderRef.drive !== anchor.drive || folderRef.id !== anchor.item))) return;
    }
    // A non-fresh warm index must not hide an independently verified exact hit.
    if (linked && request.catalogOnly && !cursor && !blocked &&
        request.mode === "filename_ranked" && (status === "stale" || status === "rebuilding") &&
        authorized() && request.rankedConnectionReady?.()) request.connectionHint?.();
    if (request.probe && status !== "fresh") {
      if (!authorized()) return;
      if (status === "stale") request.probe({ state: "stale", freshness: "stale", lastSync: inspection.lastSync });
      else if (status === "missing") request.probe({ state: "missing" });
      // A saved checkpoint can outlive the worker. It is not a liveness signal.
      else if (status === "rebuilding") request.probe({ state: "incomplete" });
      return;
    }
    if (request.automatic && !direct && !dynamic && status !== "fresh") {
      if (preview && !blocked && (status === "stale" || status === "rebuilding") && authorized()) onPendingWindow?.();
      if (!blocked) request.unavailable?.(status === "stale" || status === "rebuilding" ? status : "snapshot_missing");
      return;
    }
    if (request.snapshotOnly && status !== "fresh") {
      request.unavailable?.(status === "stale" || status === "rebuilding" ? status : "snapshot_missing");
      return;
    }
    if (request.catalogOnly && status !== "fresh") {
      // A direct root lookup skips the linked partition. Only a separate
      // live-verified reader may supply ranked hits, never the stale index.
      if (direct && !cursor && !blocked && authorized() &&
          ((deterministic && status !== "stale") ||
           (localDriveRoot && !path && request.mode === "filename_ranked" && request.rankedConnectionReady?.())))
        request.connectionHint?.();
      if (!blocked && status === "stale" && authorized()) request.unavailable?.("stale");
      return;
    }
    // A linked preview is only one bounded slice. Finish paging that immutable
    // ranking before advancing its authenticated checkpoint. Bind both the
    // local projection and the exact recursive state, not just the mount list.
    const resumable = dynamic && !direct && !request.catalogOnly && (request.mode === "filename_ranked" || discovery);
    const checkpoint = () => {
      const progress = loadCatalogProgress(scope);
      if (progress?.sync?.running && progress.sync.started <= Date.now() &&
          Date.now() - progress.sync.started < catalogFreshMs)
        return digest([generationOf(progress), localSnapshot?.generation]);
    };
    let prior = dynamic && !direct ? cursor?.linked : undefined;
    if (prior && (!resumable || (localSnapshot && !localSnapshot.current()))) return;
    let paging = prior?.advance ? undefined : cursor;
    // A concurrent search can finish our linked preview. Rebase once on a
    // newly authorized global projection, never across a purge or scope change.
    const recoverable = dynamic && !path && !direct && !request.catalogOnly && !!cursor?.delivered && !cursor.rebased;
    let rebased = cursor?.rebased;
    if (prior?.checkpoint && prior.checkpoint !== checkpoint()) {
      if (!recoverable) return;
      rebased = true;
      prior = undefined;
      paging = undefined;
    }
    let pending = prior?.checkpoint;
    if (status !== "fresh" && !paging) {
      if (recovery && recovery.remaining <= 0) {
        request.unavailable?.("rebuilding");
        return;
      }
      const refreshed = await syncOneDriveCatalog(scope, { token, signal,
        ...(dynamic && { preview }), ...(recovery && { fetchFn: acquire, pagesExhausted: () => recovery.remaining <= 0 }),
        pages: dynamic ? 8 : 4, recoverCheckpoint: mode === "managed" });
      if (refreshed.status === "throttled" || ("denied" in refreshed && refreshed.denied)) request.blockLiveFallback?.();
      if (refreshed.status !== "fresh") {
        if (!dynamic || !preview || (refreshed.status !== "rebuilding" && refreshed.status !== "stale" && refreshed.status !== "throttled")) return;
        reader = catalogReadScope(preview, host.cached, true);
        if (inspect(reader).status !== "fresh") return;
      }
      pending = resumable && refreshed.status === "rebuilding" ? checkpoint() : undefined;
    }
    const data = readOneDriveCatalog(reader);
    const fresh = () => data && data.targets.length && data.targets.every(t =>
      (installed || t.coverage === "complete") && t.observedAt <= Date.now() && Date.now() - t.observedAt < catalogFreshMs);
    if (!data || !fresh() || !authorized()) {
      if (!blocked) request.unavailable?.(data ? "snapshot_changed" : "snapshot_missing");
      return;
    }
    if (!direct && path && !pins.some(pin => pin.path === path) && !data.items.some(item =>
      item.kind === "folder" && item.aliases.includes(path) &&
      item.identity.drive === folderRef?.drive && item.identity.item === folderRef.id)) return;
    // Only the authenticated, deep-frozen projection can be identical across
    // calls. A policy, principal or session change must still invalidate it.
    const context = digest([account, agent, scope.sessionGrant, scope.bindingRevision,
      scope.policyRevision, scope.principal]);
    const generation = host.cached?.context === context && host.cached.items === data.items &&
      host.cached.targets === data.targets ? host.cached.generation : generationOf(data);
    const matches = (snapshot?: CatalogSnapshot) => !!snapshot && !!fresh() && authorized() &&
      ((snapshot.items === data.items && snapshot.targets === data.targets) || generationOf(snapshot) === generation);
    const current = () => authorized() && matches(readOneDriveCatalog(reader));
    // filenameIndex deduplicates identities across projections before paging.
    const projected = localSnapshot ? [...localSnapshot.items, ...data.items] : data.items;
    const pageGeneration = localSnapshot ? digest(["joint-v1",localSnapshot.generation,generation]) : generation;
    if (capture && (captureOnly || !cursor || cursor.generation !== pageGeneration)) {
      capture({window:localWindow, items:projected, generation:pageGeneration, current: () => current() && (!localSnapshot || localSnapshot.current())});
      return;
    }
    if (paging && paging.generation !== pageGeneration) {
      if (!recoverable) return;
      rebased = true;
      paging = undefined;
      pending = resumable ? checkpoint() : undefined;
    }
    if (localSnapshot && !localSnapshot.current()) return;
    // Only reuse postings after the encrypted snapshot passed the entire
    // current scope check. Never retain queries, tokens or live hit metadata.
    if (managed && !authorized()) return;
    if (host.cached?.generation !== generation) {
      const find = filenameIndex(data.items);
      const remaining = Math.min(...data.targets.map(t => t.observedAt)) + catalogFreshMs - Date.now();
      if (remaining <= 0) return;
      if (host.cached) clearTimeout(host.cached.timer);
      const timer = setTimeout(() => { host.cached = undefined; }, remaining).unref();
      host.cached = { generation, context, items: data.items, targets: data.targets, find, timer };
      rememberCatalogRead(reader, host.cached);
    }
    if (dynamic && !path && !direct && host.cached.context === context) {
      host.cached.linkedHint = linkedHint();
      host.cached.linkedPins = pins.slice();
    }
    type DiscoveryHit = ReturnType<ReturnType<typeof filenameIndex>>[number];
    const verifyOne = async (hit: DiscoveryHit, pending: Map<string, Promise<unknown>>, valid: () => boolean, budget: AbortSignal) => {
      if (!valid()) return;
      const { ref, metadata } = await resolve(hit.path, pending, valid, budget);
      if (ref.drive !== hit.item.identity.drive || ref.id !== hit.item.identity.item ||
          !metadata.file || metadata.folder || metadata.eTag !== hit.item.version ||
          metadata.parentReference.id !== hit.item.parent?.item || metadata.name !== hit.item.name ||
          Date.parse(metadata.lastModifiedDateTime) !== hit.item.modifiedAt) return;
      return valid() ? metadata : undefined;
    };
    let timedOut = false;
    const boundedRanking = discovery || request.mode === "filename_ranked";
    const verifyWave = async (wave: DiscoveryHit[]) => {
      const pending = new Map<string, Promise<unknown>>();
      let failed = false;
      const valid = () => !failed && authorized() && !!fresh();
      // Drain even on failure before releasing the scope lock or falling
      // back. Do not start another segment, retry or wave after failure.
      const budget = boundedRanking ? catalogVerificationSignal(signal) : signal;
      if (!budget) { timedOut = true; return []; }
      const results = await Promise.all(wave.map(async hit => {
        try {
          const metadata = await verifyOne(hit, pending, valid, budget);
          if (!metadata) failed = true;
          if (budget.aborted) { timedOut = true; return; }
          return metadata;
        } catch (error) {
          if (boundedRanking && !signal.aborted && error instanceof DOMException && error.name === "TimeoutError")
            timedOut = true;
          else failed = true;
          return;
        }
      }));
      signal.throwIfAborted();
      return failed ? undefined : results;
    };
    if (request.probe) {
      if (current()) request.probe({
        state: "ready", freshness: "fresh", files: data.items.filter(item => item.kind === "file").length,
        lastSync: Math.min(...data.targets.map(t => t.observedAt)),
        complete: data.targets.every(t => t.coverage === "complete"),
      });
      return;
    }
    const lookup = performance.now();
    timing("stage=prepare ms=%d", Math.round(lookup - started));
    // Keep the joint index request-local; neither partition owns the other.
    const find = localSnapshot ? filenameIndex(projected) : host.cached.find;
    const delivered = new Set(cursor?.delivered);
    const seen = rebased ? delivered : new Set(prior?.seen);
    const candidates = find(discovery ? "filename_ranked" : request.mode,
      request.query, path, request.filters, request.variants);
    const hits = seen.size ? candidates.filter(hit => !seen.has(digest(hit.key))) : candidates;
    timing("stage=lookup ms=%d", Math.round(performance.now() - lookup));
    // A snapshot miss is not proof of absence. Only a new request can
    // switch to live traversal; never mix a cursor with another ordering.
    // A terminal delta for every authorized source is stronger than a
    // children preview, but never certifies current live inventory.
    const synced = !localDriveRoot && !localSnapshot && !pending && !rebased &&
      data.targets.length > 0 &&
      data.targets.every(t => t.coverage === "complete" && !!t.checkpoint);
    const snapshotMiss = deterministic && !cursor && !hits.length &&
      (request.catalogOnly || (synced && request.preferSnapshot));
    const datedMiss = synced && snapshotMiss;
    if (!snapshotMiss && !hits.length && !pending && !rebased && (deterministic || (!managed && (discovery || request.mode === "filename_ranked")) ||
        (installed && discovery && !request.variants && request.mode === "filename_exact"))) {
      if (!cursor && !direct && !path && deterministic && request.mode === "filename_exact" &&
          !request.filters.directOnly && request.automatic && !localSnapshot && current())
        request.omission?.(generation, Math.min(...data.targets.map(t => t.observedAt)));
      if (!cursor && !managed) request.snapshotMiss?.();
      return;
    }
    const order = digest((rebased ? candidates : hits).map(hit => [hit.key, hit.path, hit.score]));
    if (paging && paging.order !== order) return;
    const offset = rebased ? 0 : paging?.offset ?? 0;
    const items = [];
    // A continuation itself discloses another match. Verify the lookahead too.
    const page = hits.slice(offset, offset + request.limit + 1);
    if (managed && request.automatic && !direct) {
      const parents = [...new Set(page.flatMap(hit => (scopedRead ? [hit.path] : hit.item.aliases).map(alias =>
        alias.slice(0, Math.max(0, alias.lastIndexOf("/"))))))];
      for (let i=0; i<parents.length; i+=batchSize) {
        if (!authorized()) return;
        const batch = parents.slice(i,i+batchSize);
        try { await request.prepareDirectories?.(batch); }
        catch (error) { request.unavailable?.("policy-blocked"); throw error; }
        if (!batch.every(ready)) return;
      }
      if (!parents.every(ready) || !current()) return;
    }
    const width = 6;
    for (let start = 0; start < page.length; start += width) {
      const wave = page.slice(start, start + width);
      const waveStart = performance.now();
      const verified = await verifyWave(wave);
      timing("stage=verify ms=%d outcome=%s", Math.round(performance.now()-waveStart),
        !verified ? "failed" : timedOut ? "timeout" : "ok");
      if (!verified) {
        if (discovery || request.mode === "filename_ranked") {
          request.blockLiveFallback?.();
          if (!blocked) request.unavailable?.("verification_failed");
          if (current()) forgetCatalogProgress(reader);
        }
        signal.throwIfAborted();
        return;
      }
      for (const [i, hit] of wave.entries()) {
        if (!verified[i]) break;
        if (items.length < request.limit) items.push({ ...safeDriveItem(root, verified[i]), parent: null, relative_path: hit.path,
          ...(discovery || request.mode === "filename_ranked" ? discoveryEvidence(hit.score, "catalog", request.filters) : {}) });
      }
      if (timedOut) break;
    }
    if (!current() || (localSnapshot && !localSnapshot.current())) {
      if (!blocked) request.unavailable?.("snapshot_changed");
      return;
    }
    const next = offset + items.length;
    const advance = next === hits.length;
    // At most 32 linked slices of eight provider pages, with the same
    // identity tracking ceiling as live shortcut enumeration.
    const slices = (cursor?.linked?.slices ?? 1) + (prior?.advance ? 1 : 0);
    const exhausted = rebased && delivered.size + items.length >= 5000 && (!advance || pending) ? "result_tracking_limit" : pending && advance ? slices >= 32 ? "slice_limit"
      : seen.size + hits.length >= 5000 ? "result_tracking_limit" : undefined : undefined;
    // Keep only opaque physical identities across slices. New matches may
    // rank ahead of prior results, so an offset alone would skip or repeat.
    let linkedProgress: LinkedProgress | undefined;
    if (!timedOut && !exhausted && (pending || (!advance && prior))) {
      if (advance) for (const hit of hits) seen.add(digest(hit.key));
      linkedProgress = { checkpoint: pending, seen: [...seen], slices, advance };
    }
    const track = dynamic && !path && !direct && !request.catalogOnly && (!cursor || !!cursor.delivered);
    if (track) for (const hit of page.slice(0, items.length)) delivered.add(digest(hit.key));
    const more = !timedOut && !exhausted && (!advance || !!linkedProgress);
    const partial = timedOut || installed || discovery;
    const hasChildren = installed && data.targets.some(({ identity }) => !capable(identity.drive, identity.item));
    return {
      items, verification: "live_metadata", scan_complete: !partial && !more, truncated: more, match_satisfied: items.length > 0 || !!cursor?.matched || seen.size > 0,
      ...(discovery || request.mode === "filename_ranked" ? { ranking_available: true,
        match_basis: "filename_and_path", match_rule: "filename_ranked" }
        : { match_basis: "filename", match_rule: request.mode }), freshness: "catalog_snapshot",
      coverage: { relative_path: path, includes_descendants: !request.filters.directOnly,
        catalog_status: synced ? "synced" : "partial",
        ...(synced ? { catalog_as_of: new Date(Math.min(...data.targets.map(t => t.observedAt))).toISOString() } : {}),
        ...(datedMiss ? { catalog_no_match: true } : {}),
        ...(localDriveRoot ? { shortcut_coverage: dynamic ? "verified_partial" : "excluded" } : {}),
        status: partial || more ? "partial" : "complete", scope: "catalog_snapshot",
        ...(partial && !more ? { terminal_reason: timedOut ? "verification_timeout" : exhausted ?? (hasChildren ? "children_snapshot" : deterministic ? "filename_snapshot" : "ranked_discovery") } : {}) },
      ...(more ? { continuationState: { catalog: {
        matched: items.length > 0 || !!cursor?.matched || seen.size > 0,
        ...(track && delivered.size <= 5000 ? { delivered: [...delivered], rebased } : {}),
        ...(reuseRecursive ? { warmRecursive: true as const } : {}),
        generation: pageGeneration, offset: next, order, linked: linkedProgress } } } : {}),
    };
  } catch (error) {
    const delay = (error as {retryAfterMs?:number})?.retryAfterMs;
    if (delay && delay > 0) {
      const retryAt = Date.now() + delay;
      if (request.repair) request.repair.retryAt = retryAt;
      else request.maintenance?.({state:"building", retryAt});
    }
    signal.throwIfAborted();
    return;
  } finally {
    host.busy.delete(lock);
    if (collect) host.maintenanceLocks?.delete(lock);
    if (!request.current()) throw Error("access_denied");
  }
}
