import { dualRank, dualRevision } from "./onedrive-dual-rank.js";
import { createHash, createHmac } from "node:crypto";
import { installedStorage, protectedBytes } from "./onedrive-search-storage.js";
import { runtimeRoot, searchMode, type SearchScope } from "./onedrive-search-setup.js";
import { managedSemanticEmbed } from "./onedrive-semantic-setup.js";
import { safeDriveItem } from "./graph.js";
import { resolveOneDriveShortcutPath } from "./onedrive-shortcuts.js";
import { catalogReadScope, rememberCatalogRead, catalogVectors, forgetCatalogProgress, manageOneDriveCatalog, readOneDriveCatalog, catalogFreshMs, routesAllowed, type SyncAccess, type CatalogSnapshot } from "./onedrive-catalog.js";
import { checkCatalogDirectories, syncOneDriveCatalog, inspectOneDriveCatalog, inspectDiscoveryWindow } from "./onedrive-sync.js";
import { embedLocal, hybridRank, semanticRevision, type DiscoveryHit } from "./onedrive-semantic.js";
import { filenameIndex } from "./onedrive-filename-index.js";
import type { AllowedRoot } from "./policy.js";

type Binding = Pick<SyncAccess, "directory" | "key" | "account" | "root" | "agent" | "principal" | "sessionGrant"> & {
  sessionId: string;
  current?: () => boolean;
  // Affirmative provider capability for the exact item feeds, never a broader drive.
  subtreeFeeds: SyncAccess["anchor"][];
};
type Host = {
  stateDir?: () => string;
  bindings: Binding[];
  busy: Set<string>;
  sessions?: Map<string, { sessionKey: string; sessionId: string }>;
  worker?: { id: string; sessionId: string; life: AbortController; infer: ReturnType<typeof managedSemanticEmbed> };
  cached?: { generation: string; context: string; items: CatalogSnapshot["items"]; targets: CatalogSnapshot["targets"]; find: ReturnType<typeof filenameIndex>; timer: NodeJS.Timeout };
};
const hosts = new WeakMap<object, Host>();

function retire(host: Host) {
  host.worker?.life.abort();
  host.worker = undefined;
}
export function shutdownCatalogWorker(api: object) {
  const host = hosts.get(api);
  if (host) retire(host);
}
function scopedInference(host: Host, runtime: string, generation: string, sessionId: string) {
  const id = digest([runtime, generation]);
  if (host.worker?.id !== id) {
    retire(host);
    const life = new AbortController();
    host.worker = { id, sessionId, life, infer: managedSemanticEmbed(runtime, life.signal) };
  }
  return host.worker.infer;
}

// Host-only, before registration. No policy predicates or credentials from tool arguments.
export function bindOneDriveCatalogSearch(api: object, bindings: Binding[]) {
  const host = hosts.get(api) ?? { bindings: [], busy: new Set<string>() };
  retire(host);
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
  retire(host);
  if (host.cached) clearTimeout(host.cached.timer);
  host.cached = undefined;
  return !host.busy.has(JSON.stringify([scope.account, scope.root]));
}
export function endCatalogSession(api: object, sessionId: string) {
  const host = hosts.get(api);
  if (host?.worker?.sessionId === sessionId) retire(host);
  const sessions = host?.sessions;
  if (sessions) for (const [key, session] of sessions) if (session.sessionId === sessionId) sessions.delete(key);
}
export function catalogMode(api: object, account: string | undefined, agent: string | undefined, root: string) {
  const stateDir = hosts.get(api)?.stateDir?.();
  return stateDir && agent ? searchMode({ stateDir, account: account ?? "@legacy", agent, root }) : "legacy";
}

export type CatalogCursor = { generation: string; offset: number; order?: string; positions?: number[] };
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
function localBinding(host: Host, account: string, root: AllowedRoot, agent: string, sessionId: string): Binding | undefined {
  try {
    const base = host.stateDir?.();
    if (!base) return;
    const { directory, key, current } = installedStorage({ stateDir: base, account, root: root.label, agent });
    return { account, root: root.label, agent, sessionId, directory, key, current: () => host.stateDir?.() === base && current(), principal: "installed",
      sessionGrant: "children-v1", subtreeFeeds: confirmedFeeds(directory, key, account, root, agent) };
  } catch { return; }
}

export async function catalogSearch(api: object, request: {
  agent?: string; account?: string; sessionId?: string; sessionKey?: string;
  policyDigest: string; current: () => boolean;
  probe?: (ready: boolean) => void;
  blockLiveFallback?: () => void;
  instructionReady?: (directory: string) => boolean;
  root: AllowedRoot; path: string; query: string; mode: string; filters: Parameters<ReturnType<typeof filenameIndex>>[3];
  discovery?: boolean; limit: number; exhaustive: boolean; cursor?: CatalogCursor; token: string; signal: AbortSignal;
}) {
  const { agent, account: routedAccount, sessionId, root, path, token, signal, cursor } = request;
  const host = hosts.get(api);
  if (!host || !agent || !sessionId || !root.include_descendants ||
      (root.path === "/" && !root.shortcut_bindings)) return;
  const installed = !!host.stateDir;
  if (!installed && routedAccount === undefined) return;
  const managed = root.agents_instructions === "trusted";
  // Policy-only legacy folders use the original two-part instruction pin.
  // Never synthesize bindings for readiness or enable legacy shortcut routes.
  const legacyFolder = routedAccount === undefined && root.shortcut_bindings === undefined && root.path !== "/";
  if (managed && (!installed || !request.instructionReady ||
      (!legacyFolder && (!routedAccount || !root.shortcut_bindings)))) return;
  // This storage-only namespace is outside the named account ID grammar.
  const account = routedAccount ?? "@legacy";
  const mode = catalogMode(api, account, agent, root.label);
  if (mode === "disabled" || mode === "invalid") return;
  const runtime = mode === "managed" ? runtimeRoot(host.stateDir!()) : undefined;
  const bindings = host.bindings.filter(b => b.account === account && b.agent === agent &&
    b.sessionId === sessionId && b.root === root.label);
  const discovery = request.discovery && !request.exhaustive;
  const deterministic = installed && !discovery &&
    ["filename_exact", "filename_stem", "filename_contains"].includes(request.mode);
  if (installed && (request.exhaustive || !request.sessionKey?.trim() ||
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
    if (managed) request.blockLiveFallback?.();
    return;
  }
  host.busy.add(lock);
  const preparation = new AbortController();
  try {
    const anchor = { drive: root.drive_id, item: root.item_id };
    const pins = root.shortcut_bindings ?? [];
    // Delta can deliver descendants before their local instruction checks.
    const capable = (drive: string, item: string) => !managed && binding.subtreeFeeds.some(f => f.drive === drive && f.item === item);
    if ((!installed && (!capable(anchor.drive, anchor.item) || pins.some(p => !capable(p.drive_id, p.item_id)))) ||
        manageOneDriveCatalog(binding, "status") !== "enabled") return;
    // Once enabled, an incomplete managed round must not bypass alias preflight.
    if (managed) request.blockLiveFallback?.();
    if (!binding.sessionGrant?.trim() || !binding.principal?.trim()) return;
    const directories = new Set(["", path, ...pins.map(pin => pin.path)]);
    let blocked = false;
    const ready = (directory: string) => {
      directories.add(directory);
      try {
        if (!request.instructionReady?.(directory)) blocked = true;
      } catch { blocked = true; }
      return !blocked;
    };
    const authorized = () => !signal.aborted && catalogMode(api, account, agent, root.label) === mode &&
      currentBinding() && request.current() &&
      (!managed || (!blocked && [...directories].every(ready)));
    if (!authorized()) return;
    const warm = runtime && discovery && !cursor && !request.probe && host.worker?.sessionId === sessionId
      ? host.worker : undefined;
    const prepared = warm?.infer.prepare?.(AbortSignal.any([signal, preparation.signal]), authorized);
    // Force strict segment names and reject any unbound shortcut at every depth.
    const strict = { ...root, shortcut_bindings: pins };
    // Recheck before each segment and every transport retry. Preserve
    // the original operation signal and its request/deadline policy.
    const resolve = (relative: string, pending?: Map<string, Promise<unknown>>, valid = authorized) =>
      resolveOneDriveShortcutPath(strict, relative, token, signal, (url, init) => {
        if (!valid()) throw Error("access_denied");
        return fetch(url, init);
      }, undefined, undefined, undefined, false, true, undefined, pending);
    let folderRef: { drive: string; id: string } | undefined;
    let preflightPassed = false;
    try {
      for (const relative of new Set(["", ...pins.map(p => p.path), path])) {
        if (!authorized()) return;
        const resolved = await resolve(relative);
        if (!resolved.metadata?.folder) return;
        if (relative === path) folderRef = resolved.ref;
      }
      preflightPassed = authorized();
      if (!preflightPassed) return;
    } finally {
      if (!preflightPassed) request.blockLiveFallback?.();
    }
    // Only the reader deep-freezes authenticated JSON. Remember its structural
    // proof for this invocation, never a permission or a mutable sync object.
    const checkedTrees = new WeakSet<CatalogSnapshot>();
    const scope: SyncAccess = {
      account, agent, root: root.label, anchor, directory: binding.directory, key: binding.key,
      // Access tokens are opaque. A refresh also invalidates the slot, even
      // when the principal did not change. Never persist or parse the token.
      principal: createHmac("sha256", binding.key).update(JSON.stringify([binding.principal, token])).digest("hex"), policyRevision: request.policyDigest,
      sessionGrant: digest([binding.sessionGrant, sessionId, request.sessionKey]),
      bindingRevision: digest(["coverage-v2", root, binding.subtreeFeeds]),
      authorized(snapshot?: CatalogSnapshot) {
        if (!authorized()) return false;
        if (!snapshot) return true;
        const state = snapshot.sync;
        if (!state || !routesAllowed(scope, state.units)) return false;
        if (managed && !checkCatalogDirectories(state.units, ({ drive, item }) => [
          ...(anchor.drive === drive && anchor.item === item ? [""] : []),
          ...pins.filter(pin => pin.drive_id === drive && pin.item_id === item).map(pin => pin.path),
        ], ready)) return false;
        if (state.running) return !snapshot.items.length;
        // A feed can omit a pinned shortcut entirely. Such a round cannot
        // establish coverage, even when Graph returned a terminal deltaLink.
        if (!pins.every(pin => state.units.some(u => u.routes.some(r => r.path === pin.path)))) return false;
        if (checkedTrees.has(snapshot)) return true;
        const folders = new Map([["", anchor], ...pins.map(p =>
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
          if (managed && !directories.has(directory)) return false;
          const parent = folders.get(directory);
          return parent && alias.slice(index + 1) === item.name && item.identity.drive === parent.drive &&
            item.parent?.drive === parent.drive && item.parent.item === parent.item;
        }));
        if (validTree && Object.isFrozen(snapshot)) checkedTrees.add(snapshot);
        return validTree;
      },
      async contains(_route, folder, relative) {
        if (!installed || !authorized() || (managed && !ready(relative))) return false;
        const { ref, metadata } = await resolve(relative);
        return authorized() && !!metadata.folder && ref.drive === folder.drive && ref.id === folder.item;
      },
      grant({ target, source, path }) {
        if (!authorized()) return;
        const feed = capable(target.drive, target.item) ? "subtree" : installed ? "children" : undefined;
        if (!source) return !path && target.drive === anchor.drive && target.item === anchor.item ? feed : undefined;
        if (pins.some(p => p.path === path && p.alias_drive_id === source.drive && p.alias_item_id === source.item &&
            p.drive_id === target.drive && p.item_id === target.item)) return feed;
      },
    };
    const reader = catalogReadScope(scope, host.cached, true);
    const inspect = discovery && !cursor && !request.probe ? inspectDiscoveryWindow : inspectOneDriveCatalog;
    const status = inspect(reader).status;
    if (request.probe && status !== "fresh") return;
    if (status !== "fresh" && !cursor) {
      const refreshed = await syncOneDriveCatalog(scope, { token, signal });
      if (refreshed.status !== "fresh") return;
    }
    const data = readOneDriveCatalog(reader);
    const fresh = () => data && data.targets.length && data.targets.every(t =>
      (installed || t.coverage === "complete") && t.observedAt <= Date.now() && Date.now() - t.observedAt < catalogFreshMs);
    if (!data || !fresh() || !authorized()) return;
    if (path && !pins.some(pin => pin.path === path) && !data.items.some(item =>
      item.kind === "folder" && item.aliases.includes(path) &&
      item.identity.drive === folderRef?.drive && item.identity.item === folderRef.id)) return;
    const generationOf = (snapshot: CatalogSnapshot) => digest([account, agent, scope.sessionGrant, scope.bindingRevision,
      scope.policyRevision, scope.principal, snapshot]);
    // Only the authenticated, deep-frozen projection can be identical across
    // calls. A policy, principal or session change must still invalidate it.
    const context = digest([account, agent, scope.sessionGrant, scope.bindingRevision,
      scope.policyRevision, scope.principal]);
    const generation = host.cached?.context === context && host.cached.items === data.items &&
      host.cached.targets === data.targets ? host.cached.generation : generationOf(data);
    const matches = (snapshot?: CatalogSnapshot) => !!snapshot && !!fresh() && authorized() &&
      ((snapshot.items === data.items && snapshot.targets === data.targets) || generationOf(snapshot) === generation);
    const current = () => authorized() && matches(readOneDriveCatalog(reader));
    if (cursor && cursor.generation !== generation) return;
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
    const verifyOne = async (hit: DiscoveryHit, pending: Map<string, Promise<unknown>>, valid: () => boolean) => {
      if (!valid()) return;
      const { ref, metadata } = await resolve(hit.path, pending, valid);
      if (ref.drive !== hit.item.identity.drive || ref.id !== hit.item.identity.item ||
          !metadata.file || metadata.folder || metadata.eTag !== hit.item.version ||
          metadata.parentReference.id !== hit.item.parent?.item || metadata.name !== hit.item.name ||
          Date.parse(metadata.lastModifiedDateTime) !== hit.item.modifiedAt) return;
      return valid() ? metadata : undefined;
    };
    const verifyWave = async (wave: DiscoveryHit[]) => {
      const pending = new Map<string, Promise<unknown>>();
      let failed = false;
      const valid = () => !failed && authorized() && !!fresh();
      // Drain even on failure before releasing the scope lock or falling
      // back. Do not start another segment, retry or wave after failure.
      const results = await Promise.all(wave.map(async hit => {
        const metadata = await verifyOne(hit, pending, valid).catch(() => undefined);
        if (!metadata) failed = true;
        return metadata;
      }));
      return failed ? undefined : results;
    };
    const candidates = host.cached.find(discovery ? "filename_candidates" : request.mode, request.query, path, request.filters);
    // A snapshot miss cannot establish absence. Page positives through the
    // same live verification (including lookahead) as ranked results.
    const encoder = runtime ? dualRevision : semanticRevision;
    if (request.probe) {
      // No sync or inference on operator polling. Require the complete, current
      // projection, not just the filtered candidates of the last successful hit.
      if (runtime && candidates.length && data.targets.every(t => t.coverage === "complete") &&
          catalogVectors(reader, encoder, candidates, matches, runtime ? "dual-i16le" : "static-i8").read().size === candidates.length && current())
        request.probe(true);
      return;
    }
    if (runtime && discovery && request.sessionKey && !cursor && authorized()) {
      const sessions = host.sessions ??= new Map();
      const slot = sessionSlot({ stateDir: host.stateDir!(), account, agent, root: root.label });
      sessions.set(slot, { sessionId, sessionKey: request.sessionKey });
    }
    if (deterministic && !candidates.length) return;
    let hits: DiscoveryHit[] = candidates;
    let available = false;
    let order: string | undefined;
    let positions = cursor?.positions;
    if (discovery) {
      if (cursor) {
        // Only the private, criteria-bound continuation store owns these indices.
        available = positions !== undefined;
        hits = positions ? positions.map(i => {
          const hit = candidates[i];
          return Number.isFinite(hit.score) ? hit : { ...hit, semantic: true };
        }) : candidates.filter(hit => Number.isFinite(hit.score));
      } else {
        const cache = catalogVectors(reader, encoder, candidates, matches, runtime ? "dual-i16le" : "static-i8");
        const infer = runtime ? scopedInference(host, runtime, generation, sessionId) : undefined;
        const embed: typeof embedLocal = (texts, deadline) => {
          if ((runtime || managed) && !current()) throw Error("access_denied");
          if (!infer) return embedLocal(texts, deadline);
          return (prepared && warm?.infer === infer ? prepared : infer)(texts, deadline, current);
        };
        ({ hits, available } = await (runtime ? dualRank : hybridRank)(request.query, candidates, signal, embed, { ...cache, current }));
        // A known filename already has a scoped answer. Keep every lexical
        // hit, but don't page and live-check unrelated vector neighbors.
        // Freeze that selection in the continuation, not just the first page.
        if (request.mode === "filename_exact" && hits.some(hit => hit.score === 0)) {
          hits = hits.filter(hit => !hit.semantic);
        }
        if (available) {
          const indices = new Map(candidates.map((hit, i) => [hit.key, i]));
          positions = hits.map(hit => indices.get(hit.key)!);
        }
        if (!current()) return;
      }
      order = digest([encoder, available, hits.map(hit => [hit.key, hit.path, hit.semantic])]);
    }
    if (cursor && cursor.order !== order) return;
    const offset = cursor?.offset ?? 0;
    const items = [];
    // A continuation itself discloses another match. Verify the lookahead too.
    const page = hits.slice(offset, offset + request.limit + 1);
    const width = 6;
    for (let start = 0; start < page.length; start += width) {
      const wave = page.slice(start, start + width);
      const verified = await verifyWave(wave);
      if (!verified) {
        if (discovery) {
          request.blockLiveFallback?.();
          if (current()) forgetCatalogProgress(scope);
        }
        signal.throwIfAborted();
        return;
      }
      for (const [i, hit] of wave.entries()) {
        if (items.length < request.limit) items.push({ ...safeDriveItem(root, verified[i]), parent: null, relative_path: hit.path,
          ...(discovery ? { match_type: hit.semantic ? "semantic_suggestion" : hit.score <= 0 ? "exact" : "lexical" } : {}) });
      }
    }
    if (!current()) return;
    const next = offset + items.length;
    const more = next < hits.length;
    const partial = installed || discovery;
    const hasChildren = installed && data.targets.some(({ identity }) => !capable(identity.drive, identity.item));
    return {
      items, scan_complete: !partial && !more, truncated: more, match_satisfied: next > 0,
      ...(request.mode === "filename_ranked" ? { ranking_available: true } : {}),
      ...(discovery ? { ranking_available: true, semantic_available: available,
        match_basis: available ? "filename_and_path" : "filename", match_rule: available ? "hybrid" : "filename_ranked" }
        : { match_basis: "filename", match_rule: request.mode }), freshness: "catalog_snapshot",
      coverage: { relative_path: path, includes_descendants: !request.filters.directOnly,
        status: partial || more ? "partial" : "complete", scope: "catalog_snapshot",
        ...(partial && !more ? { terminal_reason: hasChildren ? "children_snapshot" : deterministic ? "filename_snapshot" : "ranked_discovery" } : {}) },
      ...(more ? { continuationState: { catalog: { generation, offset: next, order, positions } } } : {}),
    };
  } catch {
    signal.throwIfAborted();
    return;
  } finally {
    preparation.abort();
    host.busy.delete(lock);
    // A changed runtime grant is a denial, not permission to traverse
    // using the old root and token as a fallback.
    if (!request.current()) { retire(host); throw Error("access_denied"); }
  }
}
