import { createHash, createHmac } from "node:crypto";
import { closeSync, constants, fstatSync, lstatSync, openSync, readSync, realpathSync } from "node:fs";
import { isAbsolute, join } from "node:path";
import { safeDriveItem } from "./graph.js";
import { resolveOneDriveShortcutPath } from "./onedrive-shortcuts.js";
import { catalogVectors, forgetCatalogProgress, manageOneDriveCatalog, readOneDriveCatalog, catalogFreshMs, routesAllowed, type SyncAccess, type CatalogSnapshot } from "./onedrive-catalog.js";
import { syncOneDriveCatalog, inspectOneDriveCatalog } from "./onedrive-sync.js";
import { embedLocal, hybridRank, semanticRevision, type DiscoveryHit } from "./onedrive-semantic.js";
import { filenameIndex } from "./onedrive-filename-index.js";
import type { AllowedRoot } from "./policy.js";

type Binding = Pick<SyncAccess, "directory" | "key" | "account" | "root" | "agent" | "principal" | "sessionGrant"> & {
  sessionId: string;
  // Affirmative provider capability for the exact item feeds, never a broader drive.
  subtreeFeeds: SyncAccess["anchor"][];
};
type Host = {
  stateDir?: () => string;
  bindings: Binding[];
  busy: Set<string>;
  cached?: { generation: string; find: ReturnType<typeof filenameIndex>; timer: NodeJS.Timeout };
};
const hosts = new WeakMap<object, Host>();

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

export type CatalogCursor = { generation: string; offset: number; order?: string; positions?: number[] };
const digest = (value: unknown) => createHash("sha256").update(JSON.stringify(value)).digest("hex");

// Fixed location; never interpret operator bytes as paths or routing instructions.
function localBinding(host: Host, account: string, root: string, agent: string, sessionId: string): Binding | undefined {
  try {
    const base = host.stateDir?.();
    if (!base || !isAbsolute(base) || !process.getuid) return;
    const directory = join(base, "onedrive-catalog-" + digest([account, root, agent]));
    for (const dir of [base, directory]) {
      const stat = lstatSync(dir);
      if (!stat.isDirectory() || stat.uid !== process.getuid() || (stat.mode & 0o7777) !== 0o700 ||
          realpathSync(dir) !== dir) return;
    }
    const path = directory + ".key";
    const stat = lstatSync(path);
    if (!stat.isFile() || stat.nlink !== 1 || stat.uid !== process.getuid() ||
        stat.size !== 32 || (stat.mode & 0o7777) !== 0o600) return;
    const fd = openSync(path, constants.O_RDONLY | constants.O_NOFOLLOW | constants.O_NONBLOCK);
    try {
      const opened = fstatSync(fd);
      const key = Buffer.alloc(32);
      if (opened.dev !== stat.dev || opened.ino !== stat.ino || opened.ctimeMs !== stat.ctimeMs ||
          readSync(fd, key, 0, 32, 0) !== 32) return;
      return { account, root, agent, sessionId, directory, key, principal: "installed",
        sessionGrant: "children-v1", subtreeFeeds: [] };
    } finally { closeSync(fd); }
  } catch { return; }
}

export async function catalogSearch(api: object, request: {
  agent?: string; account?: string; sessionId?: string; sessionKey?: string;
  policyDigest: string; current: () => boolean;
  root: AllowedRoot; path: string; query: string; mode: string; filters: Parameters<ReturnType<typeof filenameIndex>>[3];
  discovery?: boolean; limit: number; exhaustive: boolean; cursor?: CatalogCursor; token: string; signal: AbortSignal;
}) {
  const { agent, account, sessionId, root, path, token, signal, cursor } = request;
  const host = hosts.get(api);
  if (!host || !agent || !account || !sessionId || !root.include_descendants || root.agents_instructions ||
      (root.path === "/" && !root.shortcut_bindings)) return;
  const bindings = host.bindings.filter(b => b.account === account && b.agent === agent &&
    b.sessionId === sessionId && b.root === root.label);
  const children = !!host.stateDir;
  const discovery = request.discovery && !request.exhaustive;
  if (children && ((!discovery && request.mode !== "filename_ranked") || request.exhaustive || !request.sessionKey?.trim())) return;
  const local = () => localBinding(host, account, root.label, agent, sessionId);
  const binding = children ? local() : bindings.length === 1 ? bindings[0] : undefined;
  if (!binding || !token) return;
  const currentBinding = () => {
    if (!children) return host.bindings.includes(binding);
    const live = local();
    return live?.directory === binding.directory && live.key.equals(binding.key);
  };
  const lock = JSON.stringify([account, root.label]);
  if (host.busy.has(lock)) return;
  host.busy.add(lock);
  try {
    const anchor = { drive: root.drive_id, item: root.item_id };
    const pins = root.shortcut_bindings ?? [];
    const capable = (drive: string, item: string) => children || binding.subtreeFeeds.some(f => f.drive === drive && f.item === item);
    if (!capable(anchor.drive, anchor.item) || pins.some(p => !capable(p.drive_id, p.item_id)) ||
        manageOneDriveCatalog(binding, "status") !== "enabled") return;
    if (!binding.sessionGrant?.trim() || !binding.principal?.trim()) return;
    const authorized = () => !signal.aborted && currentBinding() && request.current();
    if (!authorized()) return;
    // Force strict segment names and reject any unbound shortcut at every depth.
    const strict = { ...root, shortcut_bindings: pins };
    const resolve = (relative: string) => resolveOneDriveShortcutPath(strict, relative, token, signal,
      fetch, undefined, undefined, undefined, false, true);
    let folderRef: { drive: string; id: string } | undefined;
    for (const relative of new Set(["", ...pins.map(p => p.path), path])) {
      if (!authorized()) return;
      const resolved = await resolve(relative);
      if (!resolved.metadata?.folder) return;
      if (relative === path) folderRef = resolved.ref;
    }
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
        if (state.running) return !snapshot.items.length;
        // A feed can omit a pinned shortcut entirely. Such a round cannot
        // establish coverage, even when Graph returned a terminal deltaLink.
        if (!pins.every(pin => state.units.some(u => u.routes.some(r => r.path === pin.path)))) return false;
        const folders = new Map([["", anchor], ...pins.map(p =>
          [p.path, { drive: p.drive_id, item: p.item_id }] as const)]);
        for (const item of snapshot.items) {
          if (item.kind === "folder") for (const alias of item.aliases) {
            if (folders.has(alias)) return false;
            folders.set(alias, item.identity);
          }
        }
        return snapshot.items.every(item => item.aliases.length && item.aliases.every(alias => {
          const index = alias.lastIndexOf("/");
          const parent = folders.get(index < 0 ? "" : alias.slice(0, index));
          return parent && alias.slice(index + 1) === item.name && item.identity.drive === parent.drive &&
            item.parent?.drive === parent.drive && item.parent.item === parent.item;
        }));
      },
      async contains(_route, folder, relative) {
        if (!children || !authorized()) return false;
        const { ref, metadata } = await resolve(relative);
        return authorized() && !!metadata.folder && ref.drive === folder.drive && ref.id === folder.item;
      },
      grant({ target, source, path }) {
        if (!authorized() || !capable(target.drive, target.item)) return;
        const feed = children ? "children" : "subtree";
        if (!source) return !path && target.drive === anchor.drive && target.item === anchor.item ? feed : undefined;
        if (pins.some(p => p.path === path && p.alias_drive_id === source.drive && p.alias_item_id === source.item &&
            p.drive_id === target.drive && p.item_id === target.item)) return feed;
      },
    };
    const status = inspectOneDriveCatalog(scope).status;
    if (status !== "fresh" && !cursor) {
      const refreshed = await syncOneDriveCatalog(scope, { token, signal });
      if (refreshed.status !== "fresh") return;
    }
    const data = readOneDriveCatalog(scope);
    const fresh = () => data && data.targets.length && data.targets.every(t =>
      (children || t.coverage === "complete") && t.observedAt <= Date.now() && Date.now() - t.observedAt < catalogFreshMs);
    if (!data || !fresh() || !authorized()) return;
    if (path && !pins.some(pin => pin.path === path) && !data.items.some(item =>
      item.kind === "folder" && item.aliases.includes(path) &&
      item.identity.drive === folderRef?.drive && item.identity.item === folderRef.id)) return;
    const generationOf = (snapshot: CatalogSnapshot) => digest([account, agent, scope.sessionGrant, scope.bindingRevision,
      scope.policyRevision, scope.principal, snapshot]);
    const generation = generationOf(data);
    const matches = (snapshot?: CatalogSnapshot) => !!snapshot && !!fresh() && authorized() && generationOf(snapshot) === generation;
    const current = () => authorized() && matches(readOneDriveCatalog(scope));
    if (cursor && cursor.generation !== generation) return;
    // Only reuse postings after the encrypted snapshot passed the entire
    // current scope check. Never retain queries, tokens or live hit metadata.
    if (host.cached?.generation !== generation) {
      const find = filenameIndex(data.items);
      const remaining = Math.min(...data.targets.map(t => t.observedAt)) + catalogFreshMs - Date.now();
      if (remaining <= 0) return;
      if (host.cached) clearTimeout(host.cached.timer);
      const timer = setTimeout(() => { host.cached = undefined; }, remaining).unref();
      host.cached = { generation, find, timer };
    }
    const verify = async (hit: DiscoveryHit) => {
      if (!authorized() || !fresh()) return;
      const { ref, metadata } = await resolve(hit.path);
      if (ref.drive !== hit.item.identity.drive || ref.id !== hit.item.identity.item ||
          !metadata.file || metadata.folder || metadata.eTag !== hit.item.version ||
          metadata.parentReference.id !== hit.item.parent?.item || metadata.name !== hit.item.name ||
          Date.parse(metadata.lastModifiedDateTime) !== hit.item.modifiedAt) return;
      return authorized() ? metadata : undefined;
    };
    const candidates = host.cached.find(discovery ? "filename_candidates" : request.mode, request.query, path, request.filters);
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
        const cache = catalogVectors(scope, semanticRevision, candidates, matches);
        ({ hits, available } = await hybridRank(request.query, candidates, signal, embedLocal, { ...cache, current }));
        if (available) {
          const indices = new Map(candidates.map((hit, i) => [hit.key, i]));
          positions = hits.map(hit => indices.get(hit.key)!);
        }
        if (!current()) return;
      }
      order = digest([semanticRevision, available, hits.map(hit => [hit.key, hit.path, hit.semantic])]);
    }
    if (cursor && cursor.order !== order) return;
    const offset = cursor?.offset ?? 0;
    const items = [];
    // A continuation itself discloses another match. Verify the lookahead too.
    for (const hit of hits.slice(offset, offset + request.limit + 1)) {
      const metadata = await verify(hit).catch(() => undefined);
      if (!metadata) {
        if (discovery && current()) forgetCatalogProgress(scope);
        signal.throwIfAborted();
        return;
      }
      if (items.length < request.limit) items.push({ ...safeDriveItem(root, metadata), parent: null, relative_path: hit.path,
        ...(discovery ? { match_type: hit.semantic ? "semantic_suggestion" : hit.score <= 0 ? "exact" : "lexical" } : {}) });
    }
    if (!current()) return;
    const next = offset + items.length;
    const more = next < hits.length;
    const partial = children || discovery;
    return {
      items, scan_complete: !partial && !more, truncated: more, match_satisfied: next > 0,
      ...(request.mode === "filename_ranked" ? { ranking_available: true } : {}),
      ...(discovery ? { ranking_available: true, semantic_available: available,
        match_basis: available ? "filename_and_path" : "filename", match_rule: available ? "hybrid" : "filename_ranked" }
        : { match_basis: "filename", match_rule: request.mode }), freshness: "catalog_snapshot",
      coverage: { relative_path: path, includes_descendants: !request.filters.directOnly,
        status: partial || more ? "partial" : "complete", scope: "catalog_snapshot",
        ...(partial && !more ? { terminal_reason: children ? "children_snapshot" : "ranked_discovery" } : {}) },
      ...(more ? { continuationState: { catalog: { generation, offset: next, order, positions } } } : {}),
    };
  } catch {
    signal.throwIfAborted();
    return;
  } finally {
    host.busy.delete(lock);
    // A changed runtime grant is a denial, not permission to traverse
    // using the old root and token as a fallback.
    if (!request.current()) throw Error("access_denied");
  }
}
