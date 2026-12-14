import { debuglog } from "node:util";
import { canonicalProviderContinuation, driveSearchPath, driveSearchScoped, graphHttpErrorStatus, graphRequest, ITEM_METADATA_SELECT, validateMetadataIdentity, safeDriveItem, safeId, type NormalizedDriveSearch } from "./graph.js";
import { normalizeRelativePath, type AllowedRoot, type ShortcutBinding } from "./policy.js";

const SELECT = "id,name,size,file,folder,webUrl,createdDateTime,lastModifiedDateTime,parentReference,remoteItem";
const MAX_DEPTH = 48;
// Local opt-in: NODE_DEBUG=openclaw-onedrive-shortcuts. Never pass provider data to this logger.
const debug = debuglog("openclaw-onedrive-shortcuts");
type ShortcutStage = "alias_metadata" | "remote_target_metadata" | "target_children" | "root_children" | "target_index" | "target_hit_verification";

async function shortcutRequest(stage: ShortcutStage, token: string, pathname: string, signal: AbortSignal | undefined, fetchFn: typeof fetch) {
  try {
    return await graphRequest(token, pathname, { signal }, fetchFn);
  } catch (error) {
    const status = graphHttpErrorStatus(error);
    if (status !== undefined) debug("stage=%s http_status=%d", stage, status);
    throw error; // Preserve the existing mapping and reliability metadata.
  }
}
type ItemRef = { drive: string; id: string };
type Cursor = { path: string; parent?: string; next?: string; offset?: number; discover?: true; edge?: { id: string; remote?: string } };
type SearchState = { queue: Cursor[]; incomplete: boolean; providerDone?: boolean; providerState?: unknown; matched?: boolean; providerIds?: string[] };

export function followsOneDriveShortcuts(root: AllowedRoot) {
  return root.include_descendants && (root.shortcut_bindings !== undefined || root.path === "/");
}

function id(value: string) {
  if (value === "." || value === "..") throw new Error("invalid_provider_response");
  return safeId(value);
}
function itemPath(ref: ItemRef) {
  return `/drives/${id(ref.drive)}/items/${id(ref.id)}`;
}
function segment(name: unknown): name is string {
  return typeof name === "string" && name.length <= 255 && !!name && !name.includes("/") &&
    name !== "." && normalizeSegment(name);
}
function normalizeSegment(name: string) {
  try { return normalizeRelativePath(name) === name; } catch { return false; }
}
function describe(root: AllowedRoot, item: any, relative_path: string) {
  const projected = safeDriveItem(root, item);
  return { ...projected, parent: null, relative_path };
}

export async function resolveOneDriveShortcutPath(root: AllowedRoot, path: string, token: string, signal?: AbortSignal, fetchFn: typeof fetch = fetch, edge?: Cursor["edge"], folderMemo?: Map<string, any>, preview?: (pin: ShortcutBinding, metadata: any) => void, requireWriteBinding = false, includeEtag: boolean | "metadata" = false) {
  const parts = path ? path.split("/") : [];
  if (parts.length > MAX_DEPTH || !parts.every(segment)) throw new Error("invalid_relative_path");
  let ref: ItemRef = { drive: root.drive_id, id: root.item_id };
  let metadata: any;
  let canonicalName: unknown;
  let followedShortcut = false;
  const pinned = root.shortcut_bindings !== undefined;
  if (pinned && parts.length === 0) {
    metadata = await shortcutRequest("alias_metadata", token, itemPath(ref) + "?$select=" + SELECT, signal, fetchFn);
    if (metadata?.id !== ref.id || metadata.parentReference?.driveId !== ref.drive || !metadata.folder || metadata.remoteItem != null)
      throw new Error("invalid_provider_response");
    canonicalName = metadata.name;
  }
  const seen = new Set([itemPath(ref)]);
  const load = async (stage: "alias_metadata" | "remote_target_metadata", pathname: string) => {
    signal?.throwIfAborted();
    if (stage === "alias_metadata" && folderMemo?.has(pathname)) return folderMemo.get(pathname);
    const select = includeEtag === "metadata" ? ITEM_METADATA_SELECT : SELECT + (pinned || includeEtag ? ",eTag" : "");
    const value = await shortcutRequest(stage, token, `${pathname}?$select=${select}`, signal, fetchFn);
    if (includeEtag === "metadata") {
      if (value?.remoteItem == null) validateMetadataIdentity(value);
      else if (value.package != null || typeof value.name !== "string" || !value.name.trim()) throw new Error("invalid_provider_response");
      if (stage === "remote_target_metadata" && value.parentReference?.driveId !== ref.drive) throw new Error("invalid_provider_response");
    }
    if (stage === "alias_metadata" && value?.folder && value.remoteItem == null && (folderMemo?.size ?? 0) < 256)
      folderMemo?.set(pathname, value);
    return value;
  };
  for (const [index, part] of parts.entries()) {
    metadata = await load("alias_metadata", `${itemPath(ref)}:/${encodeURIComponent(part)}:`);
    if (metadata?.parentReference?.id !== ref.id || metadata.parentReference.driveId !== ref.drive) throw new Error("invalid_provider_response");
    if (pinned && metadata.name !== part) throw new Error("item_not_found");
    const logical = parts.slice(0, index + 1).join("/");
    const pin = root.shortcut_bindings?.find(binding => binding.path === logical);
    const previewHere = preview && index === parts.length - 1;
    if (pin && metadata.remoteItem == null) throw new Error("item_not_found");
    if (previewHere && metadata.remoteItem == null) throw new Error("not_folder");
    if (edge && index === parts.length - 1) {
      const remote = metadata.remoteItem;
      const remotePath = remote == null ? undefined : itemPath({ drive: remote.parentReference?.driveId, id: remote.id });
      if (metadata.id !== edge.id || remotePath !== edge.remote) throw new Error("invalid_continuation");
    }
    ref = { drive: ref.drive, id: metadata.id };
    if (seen.has(itemPath(ref))) throw new Error("invalid_provider_response");
    seen.add(itemPath(ref));
    while (metadata.remoteItem != null) {
      followedShortcut = true;
      if (requireWriteBinding && !pin) throw new Error("access_denied_shortcut_binding_required");
      if (!followsOneDriveShortcuts(root)) throw new Error("item_not_found");
      const remote = metadata.remoteItem;
      const alias = ref;
      ref = { drive: remote.parentReference?.driveId, id: remote.id };
      const observed = { path: logical, alias_drive_id: alias.drive, alias_item_id: alias.id, drive_id: ref.drive, item_id: ref.id };
      if (pinned && !previewHere && (!pin || pin.alias_drive_id !== alias.drive || pin.alias_item_id !== alias.id ||
          pin.drive_id !== ref.drive || pin.item_id !== ref.id)) throw new Error("item_not_found");
      const target = itemPath(ref);
      if (seen.has(target) || seen.size >= MAX_DEPTH * 2) throw new Error("invalid_provider_response");
      seen.add(target);
      metadata = await load("remote_target_metadata", target);
      if (metadata?.id !== ref.id || (metadata.parentReference?.driveId && metadata.parentReference.driveId !== ref.drive)) throw new Error("invalid_provider_response");
      if (pinned) {
        if (metadata.parentReference?.driveId !== ref.drive || !metadata.folder || metadata.remoteItem != null) throw new Error("invalid_provider_response");
        if (previewHere) preview(observed, metadata);
      }
    }
    if (!metadata?.folder && (index < parts.length - 1 || !metadata?.file)) throw new Error("item_not_found");
    // Keep the alias, not the canonical SharePoint name, in tool results.
    canonicalName = metadata?.name;
    metadata = { ...metadata, name: part };
  }
  return { metadata, pathname: itemPath(ref), ref, canonicalName, followedShortcut };
}

async function children(root: AllowedRoot, cursor: Cursor, token: string, limit: number, signal?: AbortSignal, fetchFn: typeof fetch = fetch, folderMemo?: Map<string, any>) {
  const target = await resolveOneDriveShortcutPath(root, cursor.path, token, signal, fetchFn, cursor.edge, folderMemo);
  if (target.metadata && !target.metadata.folder) throw new Error("not_folder");
  const prefix = target.pathname + "/children";
  if (cursor.parent !== undefined && cursor.parent !== prefix) throw new Error("invalid_continuation");
  const payload = await shortcutRequest(cursor.path ? "target_children" : "root_children", token,
    cursor.next ? canonicalProviderContinuation(cursor.next, prefix) : `${prefix}?$top=${limit}&$select=${SELECT}`, signal, fetchFn);
  if (!Array.isArray(payload?.value) || payload.value.length > limit) throw new Error("invalid_provider_response");
  const next = payload["@odata.nextLink"];
  const parsed = payload.value as any[];
  const values = parsed.map(item => item?.parentReference?.id === target.ref.id &&
    item.parentReference.driveId === target.ref.drive ? item : null);
  // Count before filtering so absent facets can be distinguished from dropped entries.
  const receivedRemoteItemFacets = !cursor.path && debug.enabled ? parsed.filter(item => item?.remoteItem != null).length : 0;
  return { values, receivedRemoteItemFacets, prefix, next: next === undefined ? undefined : canonicalProviderContinuation(next, prefix, "invalid_provider_response") };
}

/** Review-time discovery only: never changes runtime permissions or live policy. */
export async function previewOneDriveShortcutTree(root: AllowedRoot, token: string, signal?: AbortSignal, fetchFn: typeof fetch = fetch) {
  const pins: ShortcutBinding[] = [];
  const candidate = { ...root, shortcut_bindings: pins };
  const directories = [""];
  const paths = new Set(directories);
  const memo = new Map<string, any>();
  let pages = 0;
  for (const path of directories) {
    let cursor: Cursor = { path };
    do {
      signal?.throwIfAborted();
      if (++pages > 128) throw new Error("shortcut_preview_limit");
      const page = await children(candidate, cursor, token, 100, signal, fetchFn, memo);
      for (const item of page.values) {
        if (!item) throw new Error("invalid_provider_response");
        if (!item.folder && !item.remoteItem?.folder) continue;
        if (!segment(item.name)) throw new Error("invalid_provider_response");
        const logical = path ? path + "/" + item.name : item.name;
        if (logical.length > 1024 || logical.split("/").length > MAX_DEPTH || paths.has(logical) || directories.length >= 128)
          throw new Error("shortcut_preview_limit");
        if (item.remoteItem != null) {
          if (pins.length >= 64) throw new Error("shortcut_preview_limit");
          let observed: ShortcutBinding | undefined;
          await resolveOneDriveShortcutPath(candidate, logical, token, signal, fetchFn, {
            id: item.id, remote: itemPath({ drive: item.remoteItem.parentReference?.driveId, id: item.remoteItem.id }),
          }, memo, pin => { observed = pin; });
          if (!observed) throw new Error("invalid_provider_response");
          pins.push(observed);
        }
        paths.add(logical);
        directories.push(logical);
      }
      cursor = { path, parent: page.prefix, next: page.next };
    } while (cursor.next);
  }
  return pins;
}

export async function listOneDriveShortcuts(root: AllowedRoot, path: string, token: string, limit: number, state: Record<string, unknown> | undefined, signal?: AbortSignal, fetchFn: typeof fetch = fetch) {
  const bindings = root.shortcut_bindings === undefined ? undefined : JSON.stringify(root.shortcut_bindings);
  if (state && state.bindings !== bindings) throw new Error("invalid_continuation");
  const page = await children(root, { ...(state as Partial<Cursor>), path }, token, limit, signal, fetchFn);
  const entries = [];
  for (const item of page.values) {
    if (!segment(item?.name)) continue;
    const relative = [path, item.name].filter(Boolean).join("/");
    if (root.shortcut_bindings !== undefined &&
        (item.remoteItem != null || root.shortcut_bindings.some(pin => pin.path === relative))) {
      if (!root.shortcut_bindings.some(pin => pin.path === relative)) continue;
      try {
        const target = await resolveOneDriveShortcutPath(root, relative, token, signal, fetchFn);
        entries.push(target.metadata);
      } catch (error) {
        if (signal?.aborted || !unavailableBranch(error)) throw error;
      }
    } else entries.push(item);
  }
  if (!path && debug.enabled) debug("stage=root_listing received=%d remote_item_facets=%d filtered=%d",
    page.values.length, page.receivedRemoteItemFacets, page.values.length - entries.length);
  return {
    items: entries.map(item =>
      describe(root, { ...(item.remoteItem ?? {}), ...item, file: item.file ?? item.remoteItem?.file, folder: item.folder ?? item.remoteItem?.folder }, [path, item.name].filter(Boolean).join("/"))),
    truncated: !!page.next || page.values.some(item => !segment(item?.name)),
    ...(page.next ? { continuationState: { bindings, parent: page.prefix, next: page.next } } : {}),
  };
}

function bindingEdge(item: any, root: AllowedRoot, logical: string): NonNullable<Cursor["edge"]> {
  const pin = root.shortcut_bindings?.find(binding => binding.path === logical);
  return { id: item.id, ...(pin ? { remote: itemPath({ drive: pin.drive_id, id: pin.item_id }) } : {}) };
}

function matches(name: string, search: NormalizedDriveSearch) {
  const fold = (value: string) => value.normalize("NFC").toLocaleLowerCase("en-US");
  const stem = (value: string) => value.lastIndexOf(".") > 0 ? value.slice(0, value.lastIndexOf(".")) : value;
  const n = fold(name), q = fold(search.query);
  if (search.mode === "filename_exact") return n === q;
  if (search.mode === "filename_stem") return stem(n) === stem(q);
  return n.includes(q);
}

// Treat index paths as hints only. Resolve each named segment strictly below the
// verified target and never follow a remoteItem supplied by the index.
function indexPathParts(value: unknown): string[] | undefined {
  if (typeof value !== "string" || value.length > 4096) return;
  const match = /^(?:\/drives\/[^/]+)?\/root:(?:\/(.*))?$/.exec(value);
  if (!match) return;
  try {
    const parts = match[1] ? match[1].split("/").map(decodeURIComponent) : [];
    return parts.every(segment) ? parts : undefined;
  } catch { return; }
}

async function verifyTargetHit(target: Awaited<ReturnType<typeof resolveOneDriveShortcutPath>>, hit: any, aliasPath: string, token: string, signal: AbortSignal | undefined, fetchFn: typeof fetch) {
  if (hit?.remoteItem != null || hit?.parentReference?.driveId !== target.ref.drive || !segment(hit?.name) || !hit.id) return;
  let folders: string[] = [];
  if (hit.parentReference.id !== target.ref.id) {
    const base = indexPathParts(target.metadata?.parentReference?.path);
    // resolveOneDriveShortcutPath returns the logical alias name; retain the
    // canonical target name separately for comparing indexed parent paths.
    const name = target.canonicalName;
    const parent = indexPathParts(hit.parentReference.path);
    if (!parent) return;
    if (base && segment(name)) {
      const prefix = [...base, name];
      if (parent.length <= prefix.length || !prefix.every((part, i) => part === parent[i])) return;
      folders = parent.slice(prefix.length);
    } else {
      // Library roots can omit their own parent path. Use the indexed path
      // only as a candidate, walking down from the selected target and
      // verifying every edge and the exact indexed IDs below.
      if (!parent.length) return;
      folders = parent;
    }
  }
  const parts = [...folders, hit.name];
  const relativePath = [aliasPath, ...parts].filter(Boolean).join("/");
  if (relativePath.length > 1024 || relativePath.split("/").length > MAX_DEPTH) return;
  let ref = target.ref;
  let metadata: any;
  for (const [i, part] of parts.entries()) {
    metadata = await shortcutRequest("target_hit_verification", token, `${itemPath(ref)}:/${encodeURIComponent(part)}:?$select=${SELECT}`, signal, fetchFn);
    if (metadata?.remoteItem != null || metadata?.name !== part || metadata?.parentReference?.id !== ref.id ||
        metadata.parentReference.driveId !== ref.drive || (i < parts.length - 1 && !metadata.folder)) return;
    ref = { drive: ref.drive, id: metadata.id };
  }
  if (ref.id !== hit.id || metadata.parentReference.id !== hit.parentReference.id || (!metadata.file && !metadata.folder)) return;
  id(ref.id);
  return { metadata, relativePath, key: itemPath(ref) };
}

type IndexedState = {
  kind: "shortcut_index"; queue: Cursor[]; active?: Cursor; incomplete: boolean;
  localDone?: boolean; localState?: unknown; shortcutTurn?: boolean; seen: string[]; targets: string[];
};
const unavailableBranch = (error: unknown) => error instanceof Error && [
  "item_not_found", "not_folder", "provider_access_denied", "invalid_provider_response", "invalid_resource_id",
  "invalid_continuation", "provider_error_400", "provider_error_405", "provider_error_501",
].includes(error.message);

async function searchShortcutIndex(root: AllowedRoot, search: NormalizedDriveSearch, token: string, limit: number, state: Record<string, unknown> | undefined, signal: AbortSignal | undefined, fetchFn: typeof fetch) {
  if (!followsOneDriveShortcuts(root) || (state && state.kind !== "shortcut_index")) throw new Error("invalid_continuation");
  const current = state as IndexedState | undefined ?? { kind: "shortcut_index", queue: [{ path: "" }], incomplete: false, seen: [], targets: [] };
  const seen = new Set(current.seen), targets = new Set(current.targets);
  const items: ReturnType<typeof safeDriveItem>[] = [];
  const remember = (key: string) => {
    if (seen.has(key)) return false;
    if (seen.size >= 5000) throw new Error("search_budget_exhausted");
    seen.add(key);
    return true;
  };
  const shortcutPending = !!current.active || current.queue.length > 0;
  // Alternate bounded pages, keeping a full result budget for each source.
  if (!current.localDone && !(current.shortcutTurn && shortcutPending)) {
    const page = await driveSearchScoped(root, search.query, token, limit, current.localState, signal, fetchFn, { excludeRemoteItems: true }, "full_text");
    for (const item of page.items) if (item.id && remember(itemPath({ drive: root.drive_id, id: item.id }))) items.push(item);
    current.localState = page.continuationState;
    current.localDone = !page.continuationState;
    current.shortcutTurn = true;
    debug("stage=local_index_page returned=%d pending=%d", items.length, Number(!current.localDone));
  } else {
    current.shortcutTurn = false;
    for (let pages = 0; pages < 8 && (current.active || current.queue.length) && items.length < limit; pages++) {
      const cursor = current.active ?? current.queue.shift()!;
      try {
        signal?.throwIfAborted();
        if (cursor.edge?.remote && !cursor.discover) {
          const target = await resolveOneDriveShortcutPath(root, cursor.path, token, signal, fetchFn, cursor.edge);
          if (!target.metadata?.folder) throw new Error("not_folder");
          if (cursor.parent && cursor.parent !== target.pathname) throw new Error("invalid_continuation");
          if (!current.active && targets.has(target.pathname)) continue;
          if (!current.active && targets.size >= 256) { current.incomplete = true; continue; }
          debug("stage=target_index_query");
          const prefix = driveSearchPath({ ...root, drive_id: target.ref.drive, item_id: target.ref.id }, search.query);
          // Keep the provider page size fixed across calls; never save raw hits.
          const payload = await shortcutRequest("target_index", token, cursor.next
            ? canonicalProviderContinuation(cursor.next, prefix)
            : `${prefix}?$top=${limit}&$select=${SELECT}`, signal, fetchFn);
          if (!Array.isArray(payload?.value) || payload.value.length > limit) throw new Error("invalid_provider_response");
          const next = payload["@odata.nextLink"] === undefined ? undefined
            : canonicalProviderContinuation(payload["@odata.nextLink"], prefix, "invalid_provider_response");
          targets.add(target.pathname);
          // Start each remote provider page with the entire public result budget.
          let verifiedCount = 0;
          for (const hit of payload.value) {
            let verified;
            try { verified = await verifyTargetHit(target, hit, cursor.path, token, signal, fetchFn); }
            catch (error) { if (signal?.aborted || !unavailableBranch(error)) throw error; }
            if (!verified) { current.incomplete = true; continue; }
            verifiedCount++;
            if (remember(verified.key)) items.push(describe(root, verified.metadata, verified.relativePath));
          }
          debug("stage=target_index_page received=%d verified=%d rejected=%d returned=%d pending=%d",
            payload.value.length, verifiedCount, payload.value.length - verifiedCount, items.length, Number(!!next));
          current.active = next ? { ...cursor, parent: target.pathname, next } : undefined;
          if (!next && current.queue.length < 256) current.queue.push({ path: cursor.path, edge: cursor.edge, parent: target.pathname + "/children", discover: true });
          else if (!next) current.incomplete = true;
          break;
        }
        const page = await children(root, cursor, token, 50, signal, fetchFn);
        if (page.next) current.queue.unshift({ ...cursor, parent: page.prefix, next: page.next });
        for (const item of page.values) {
          if (!segment(item?.name)) { current.incomplete = true; continue; }
          if (!item.folder && item.remoteItem == null) continue;
          const path = [cursor.path, item.name].filter(Boolean).join("/");
          if (current.queue.length >= 256 || path.length > 1024 || path.split("/").length > MAX_DEPTH) { current.incomplete = true; continue; }
          try {
            id(item.id);
            const remote = item.remoteItem;
            current.queue.push({ path, edge: { id: item.id, ...(remote == null ? {} : { remote: itemPath({ drive: remote.parentReference?.driveId, id: remote.id }) }) } });
          } catch { current.incomplete = true; }
        }
      } catch (error) {
        if (!cursor.path || signal?.aborted || !unavailableBranch(error)) throw error;
        current.incomplete = true;
        current.active = undefined;
      }
    }
  }
  current.seen = [...seen];
  current.targets = [...targets];
  const pending = !current.localDone || !!current.active || current.queue.length > 0;
  return { items, match_basis: "provider_index" as const, truncated: pending, scan_complete: !pending && !current.incomplete,
    match_satisfied: seen.size > 0, ...(pending ? { continuationState: current } : {}) };
}

export async function searchOneDriveShortcuts(root: AllowedRoot, search: NormalizedDriveSearch, token: string, limit: number, state: Record<string, unknown> | undefined, signal?: AbortSignal, fetchFn: typeof fetch = fetch) {
  if (search.mode === "full_text") return searchShortcutIndex(root, search, token, limit, state, signal, fetchFn);
  // State is minted and bound to account, agent, pinned root and query by the
  // server-side continuation store. Resolve each queued path again before use.
  const current = state as SearchState | undefined ?? { queue: [{ path: "" }], incomplete: false };
  const { queue } = current;
  let incomplete = current.incomplete;
  if (search.mode === "provider" && !current.providerDone) {
    const provider = await driveSearchScoped(root, search.query, token, limit, current.providerState, signal, fetchFn, {}, "provider");
    const ids = new Set(current.providerIds);
    const items = provider.items.filter(item => !item.id || !ids.has(item.id));
    for (const item of items) if (item.id) ids.add(item.id);
    current.providerDone = !provider.continuationState;
    current.providerState = provider.continuationState;
    current.providerIds = [...ids];
    current.matched ||= items.length > 0;
    return { items, truncated: true, scan_complete: false, match_satisfied: !!current.matched, continuationState: current };
  }
  const items = [];
  for (let pages = 0; pages < 8 && queue.length && items.length < limit && !signal?.aborted; pages++) {
    const cursor = queue.shift()!;
    let page;
    try { page = await children(root, cursor, token, 50, signal, fetchFn); }
    catch (error) {
      if (!cursor.path || signal?.aborted || !(error instanceof Error) ||
        !["item_not_found", "not_folder", "provider_access_denied", "invalid_provider_response", "invalid_continuation"].includes(error.message)) throw error;
      incomplete = true;
      continue;
    }
    for (let i = cursor.offset ?? 0; i < page.values.length; i++) {
      const item = page.values[i];
      if (!segment(item?.name)) { incomplete = true; continue; }
      const path = [cursor.path, item.name].filter(Boolean).join("/");
      if (path.length > 1024) { incomplete = true; continue; }
      const facet = item.remoteItem ?? item;
      if (facet.folder || (item.remoteItem && !facet.file)) {
        if (queue.length < 256 && path.split("/").length <= MAX_DEPTH) queue.push({ path });
        else incomplete = true;
      }
      if (matches(item.name, search) && (item.remoteItem || !current.providerIds?.includes(item.id))) {
        items.push(describe(root, { ...facet, name: item.name, id: item.id }, path));
        if (items.length >= limit) {
          if (i + 1 < page.values.length) queue.unshift({ ...cursor, parent: page.prefix, offset: i + 1 });
          else if (page.next) queue.unshift({ path: cursor.path, parent: page.prefix, next: page.next });
          break;
        }
      }
    }
    if (items.length < limit && page.next) queue.unshift({ path: cursor.path, parent: page.prefix, next: page.next });
  }
  current.incomplete = incomplete;
  current.matched ||= items.length > 0;
  return {
    items, truncated: queue.length > 0, scan_complete: !incomplete && queue.length === 0,
    match_satisfied: !!current.matched,
    ...(queue.length ? { continuationState: current } : {}),
  };
}

type FolderSearchFilters = { directOnly?: boolean; fileName?: string; fileExtension?: string; modifiedAfter?: string; modifiedBefore?: string };
type FolderState = { target: string; bindings?: string; next?: string; seen: string[]; incomplete: boolean; queue: Cursor[]; fallbackPages?: number; indexDone?: boolean; childTurns?: number };
const MAX_FOLDER_INDEX_FALLBACK_PAGES = 192;
const MAX_FOLDER_INDEX_STEPS_PER_CALL = 64;
const FOLDER_INDEX_SOFT_MS = 12_000;

// The explicit folder is resolved through the same pinned namespace on every
// call. Descendant shortcuts are not followed: the selected physical tree is
// the search boundary, including when the selected folder is itself an alias.
export async function searchOneDriveFolder(root: AllowedRoot, path: string, search: NormalizedDriveSearch, filters: FolderSearchFilters,
  token: string, limit: number, state: Record<string, unknown> | undefined, signal?: AbortSignal, fetchFn: typeof fetch = fetch, childIndexConcurrency: 1 | 2 = 2) {
  // Measure only fixed phase names, request counts and elapsed fetch time.
  type Phase = "resolve" | "parent_index" | "discover" | "child_resolve" | "child_index" | "hit_verify" | "filename";
  const metrics = new Map<Phase, { requests: number; ms: number }>();
  const started = performance.now();
  const measured = (phase: Phase): typeof fetch => !debug.enabled ? fetchFn : async (input, init) => {
    const bucket = metrics.get(phase) ?? { requests: 0, ms: 0 };
    metrics.set(phase, bucket);
    const start = performance.now();
    bucket.requests++;
    try { return await fetchFn(input, init); }
    finally { bucket.ms += performance.now() - start; }
  };
  try {
    return await run();
  } finally {
    if (debug.enabled) {
      for (const [phase, { requests, ms }] of metrics) {
        debug("stage=scoped_search phase=%s requests=%d fetch_ms=%d", phase, requests, Math.round(ms));
      }
      debug("stage=scoped_search total_ms=%d", Math.round(performance.now() - started));
    }
  }

  async function run() {
    if (!root.include_descendants) throw new Error("access_denied");
    const target = await resolveOneDriveShortcutPath(root, path, token, signal, measured("resolve"));
    if (!target.metadata?.folder) throw new Error("not_folder");
    const saved = state as FolderState | undefined;
    const bindings = root.shortcut_bindings === undefined ? undefined : JSON.stringify(root.shortcut_bindings);
    if (saved && (saved.bindings !== bindings || saved.target !== target.pathname)) throw new Error("invalid_continuation");
    const current: FolderState = saved ? structuredClone(saved) : { target: target.pathname, bindings, seen: [], incomplete: false, queue: [{ path: "" }] };
    const seen = new Set(current.seen);
    // Only reuse physical folder metadata inside this call; never cache hit
    // verification or reuse path evidence across calls or authorization checks.
    const folderMemo = new Map<string, any>();
    const stopAt = performance.now() + FOLDER_INDEX_SOFT_MS;
    let stopReason: "work_budget" | "provider_throttled" | "results_returned" = "results_returned";
    // A pre-upgrade fallback-only cursor had already exhausted the parent index.
    current.indexDone ??= current.fallbackPages !== undefined;
    const items: ReturnType<typeof describe>[] = [];
    const indexed = search.mode === "provider" || search.mode === "full_text";
    const pinned = root.shortcut_bindings !== undefined;
    const qualify = (relative: string) => [path, relative].filter(Boolean).join("/");
    const narrowed = { ...root, drive_id: target.ref.drive, item_id: target.ref.id, path: "/scoped" };
    const walkRoot = pinned ? root : narrowed;
    const walkCursor = (cursor: Cursor) => pinned ? { ...cursor, path: qualify(cursor.path) } : cursor;
    const walkResolve = (cursor: Cursor) => resolveOneDriveShortcutPath(walkRoot, walkCursor(cursor).path, token,
      signal, measured("child_resolve"), cursor.edge, pinned ? undefined : folderMemo);
    const permitted = (item: any, relative: string) => {
      if (!segment(item?.name) || !segment(item.id)) return false;
      const pin = root.shortcut_bindings?.find(binding => binding.path === qualify(relative));
      return item.remoteItem != null ? !!pin : !pin;
    };
    const accept = (item: any, relativePath: string, key: string) => {
      if (!item.file || seen.has(key)) return;
      if (filters.fileName !== undefined && item.name.normalize("NFC").toLowerCase() !== filters.fileName) return;
      if (filters.fileExtension && !item.name.toLowerCase().endsWith("." + filters.fileExtension)) return;
      if (filters.modifiedAfter || filters.modifiedBefore) {
        const ms = Date.parse(item.lastModifiedDateTime);
        if (!Number.isFinite(ms)) { current.incomplete = true; return; }
        if ((filters.modifiedAfter && ms < Date.parse(filters.modifiedAfter)) ||
            (filters.modifiedBefore && ms >= Date.parse(filters.modifiedBefore))) return;
      }
      seen.add(key);
      items.push(describe(root, item, relativePath));
    };
    const indexPage = async (scope: typeof target, scopePath: string, phase: "parent_index" | "child_index", next?: string) => {
      const prefix = driveSearchPath({ ...narrowed, drive_id: scope.ref.drive, item_id: scope.ref.id }, search.query);
      const top = Math.min(limit, 20);
      const payload = await shortcutRequest("target_index", token, next
        ? canonicalProviderContinuation(next, prefix)
        : `${prefix}?$top=${top}&$select=${SELECT}`, signal, measured(phase));
      if (!Array.isArray(payload?.value) || payload.value.length > top) throw new Error("invalid_provider_response");
      const hits: NonNullable<Awaited<ReturnType<typeof verifyTargetHit>>>[] = [];
      let incomplete = false;
      for (const hit of payload.value) {
        signal?.throwIfAborted();
        if (filters.directOnly && hit?.parentReference?.id !== scope.ref.id) continue;
        let verified;
        try { verified = await verifyTargetHit(scope, hit, scopePath, token, signal, measured("hit_verify")); }
        catch (error) { if (signal?.aborted || !unavailableBranch(error)) throw error; }
        if (!verified) { incomplete = true; continue; }
        if (pinned) {
          try {
            const fresh = await resolveOneDriveShortcutPath(root, verified.relativePath, token, signal, measured("hit_verify"));
            if (fresh.pathname !== verified.key) { incomplete = true; continue; }
          } catch (error) { if (signal?.aborted || !unavailableBranch(error)) throw error; incomplete = true; continue; }
        }
        hits.push(verified);
      }
      return { hits, incomplete, next: payload["@odata.nextLink"] === undefined ? undefined
        : canonicalProviderContinuation(payload["@odata.nextLink"], prefix, "invalid_provider_response") };
    };
    const commitPage = (page: Awaited<ReturnType<typeof indexPage>>) => {
      current.incomplete ||= page.incomplete;
      for (const hit of page.hits) accept(hit.metadata, hit.relativePath, pinned ? hit.relativePath : hit.key);
      return page.next;
    };
    const fallbackPending = () => current.fallbackPages !== undefined && current.queue.length > 0;
    const fallbackLimitReached = () => fallbackPending() && current.fallbackPages! >= MAX_FOLDER_INDEX_FALLBACK_PAGES;
    if (indexed) {
      for (let steps = 0; !items.length; steps++) {
        const canSearchChild = fallbackPending() && !fallbackLimitReached();
        if (current.indexDone && !canSearchChild) break;
        if (steps >= MAX_FOLDER_INDEX_STEPS_PER_CALL || (steps > 0 && performance.now() >= stopAt)) {
          stopReason = "work_budget";
          break;
        }
        signal?.throwIfAborted();
        // Start with the parent, then allow two child steps (discovery and
        // search) before the next parent page. Keep the turn across calls.
        if (!current.indexDone && (!canSearchChild || (current.childTurns ?? 0) >= 2)) {
          try {
            current.next = commitPage(await indexPage(target, path, "parent_index", current.next));
          } catch (error) {
            if (signal?.aborted || graphHttpErrorStatus(error) !== 429) throw error;
            stopReason = "provider_throttled";
            break;
          }
          current.indexDone = !current.next;
          current.childTurns = 0;
          if ((pinned || search.mode === "full_text") && !filters.directOnly && current.fallbackPages === undefined) {
            current.fallbackPages = 0;
            current.queue = [{ path: "", discover: true }];
          }
          continue;
        }
        // Speculate only on adjacent child index pages, never across discovery
        // or a parent turn. Commit in queue order after both lanes settle.
        if (childIndexConcurrency === 2 && search.mode === "full_text" && !filters.directOnly &&
            current.queue.length >= 2 && current.queue.slice(0, 2).every(cursor => !cursor.discover) &&
            (current.indexDone || (current.childTurns ?? 0) === 0) &&
            steps + 2 <= MAX_FOLDER_INDEX_STEPS_PER_CALL &&
            current.fallbackPages! + 2 <= MAX_FOLDER_INDEX_FALLBACK_PAGES) {
          const batch = current.queue.slice(0, 2);
          const results = await Promise.allSettled(batch.map(async cursor => {
            const scope = await walkResolve(cursor);
            if (!scope.metadata?.folder) throw new Error("not_folder");
            try { return await indexPage(scope, qualify(cursor.path), "child_index", cursor.next); }
            catch (error) {
              if (signal?.aborted || !unavailableBranch(error)) throw error;
              return { hits: [], incomplete: true, next: undefined };
            }
          }));
          signal?.throwIfAborted();
          steps++; // Charge speculative work even when its cursor is retained.
          for (const [i, result] of results.entries()) {
            if (result.status === "rejected" && graphHttpErrorStatus(result.reason) === 429) {
              stopReason = "provider_throttled";
              break;
            }
            if (items.length) break; // Preserve baseline page boundary and limit.
            const cursor = batch[i]!;
            if (result.status === "rejected" && !unavailableBranch(result.reason)) throw result.reason;
            current.queue.shift();
            if (result.status === "fulfilled") {
              const next = commitPage(result.value);
              if (!cursor.next) current.queue.push({ path: cursor.path, edge: cursor.edge, discover: true });
              if (next) current.queue.push({ ...cursor, next });
            } else current.incomplete = true;
            current.fallbackPages!++;
            current.childTurns = (current.childTurns ?? 0) + 1;
          }
          if (stopReason === "provider_throttled") break;
          continue;
        }
        const cursor = current.queue.shift()!;
        let scheduleDiscovery = false;
        try {
          if (cursor.discover) {
            const page = await children(walkRoot, walkCursor(cursor), token, 25, signal, measured("discover"), pinned ? undefined : folderMemo);
            for (const item of page.values) {
              const relative = [cursor.path, item?.name].filter(Boolean).join("/");
              if (!permitted(item, relative)) {
                current.incomplete = true;
                continue;
              }
              if (!item.folder && !item.remoteItem) continue;
              const qualified = qualify(relative);
              if (qualified.length > 1024 || qualified.split("/").length > MAX_DEPTH || current.queue.length >= 254) {
                current.incomplete = true;
                continue;
              }
              current.queue.push({ path: relative, edge: bindingEdge(item, root, qualify(relative)) });
            }
            if (page.next) current.queue.push({ ...cursor, parent: page.prefix, next: page.next });
          } else {
            const scope = await walkResolve(cursor);
            if (!scope.metadata?.folder) throw new Error("not_folder");
            // A failed or paginated index request must not suppress discovery.
            scheduleDiscovery = !cursor.next;
            const next = commitPage(await indexPage(scope, qualify(cursor.path), "child_index", cursor.next));
            if (scheduleDiscovery) current.queue.push({ path: cursor.path, edge: cursor.edge, discover: true });
            if (next) current.queue.push({ ...cursor, next });
          }
        } catch (error) {
          if (signal?.aborted) throw error;
          if (graphHttpErrorStatus(error) === 429) {
            current.queue.unshift(cursor);
            stopReason = "provider_throttled";
            break;
          }
          if (!unavailableBranch(error)) throw error;
          if (scheduleDiscovery) current.queue.push({ path: cursor.path, edge: cursor.edge, discover: true });
          current.incomplete = true;
        }
        current.fallbackPages = current.fallbackPages! + 1;
        current.childTurns = (current.childTurns ?? 0) + 1;
      }
    } else {
      for (let pages = 0; pages < 8 && current.queue.length && items.length < limit; pages++) {
        signal?.throwIfAborted();
        const cursor = current.queue.shift()!;
        let page;
        try { page = await children(walkRoot, walkCursor(cursor), token, 50, signal, measured("filename")); }
        catch (error) {
          if (!cursor.path || signal?.aborted || !unavailableBranch(error)) throw error;
          current.incomplete = true;
          continue;
        }
        let i = cursor.offset ?? 0;
        for (; i < page.values.length && items.length < limit; i++) {
          const item = page.values[i];
          const relative = [cursor.path, item?.name].filter(Boolean).join("/");
          if (!permitted(item, relative)) { current.incomplete = true; continue; }
          const qualified = qualify(relative);
          if (qualified.length > 1024 || qualified.split("/").length > MAX_DEPTH) { current.incomplete = true; continue; }
          if ((item.folder || item.remoteItem) && !filters.directOnly) {
            if (current.queue.length < 256) current.queue.push({ path: relative, edge: bindingEdge(item, root, qualify(relative)) });
            else current.incomplete = true;
          }
          if (matches(item.name, search)) accept(item, qualified, pinned ? qualified : item.id);
        }
        if (i < page.values.length) current.queue.unshift({ ...cursor, parent: page.prefix, offset: i });
        else if (page.next) current.queue.unshift({ ...cursor, parent: page.prefix, next: page.next, offset: 0 });
      }
    }
    current.seen = [...seen];
    const fallbackLimited = indexed && fallbackLimitReached();
    const pending = indexed
      ? !current.indexDone || (fallbackPending() && !fallbackLimited)
      : current.queue.length > 0;
    const terminalReason = pending && seen.size >= 5000 ? "result_tracking_limit"
      : pending ? undefined
      : fallbackLimited ? "fallback_step_limit"
      : current.incomplete ? "coverage_gap"
      : undefined;
    const resumable = pending && !terminalReason;
    const complete = !resumable && !terminalReason;
    return { items, match_basis: indexed ? "provider_index" : "filename",
      truncated: resumable, scan_complete: complete, match_satisfied: seen.size > 0,
      coverage: { relative_path: path, includes_descendants: !filters.directOnly, status: complete ? "complete" : "partial",
        ...(terminalReason ? { terminal_reason: terminalReason } : {}) },
      ...(resumable ? { continuationState: current, ...(indexed ? { continuation_reason: stopReason } : {}) } : {}) };
  }
}

/** Resolve all mutation parents/items through the authorized logical tree. */
export async function resolvePinnedMutation(root: AllowedRoot, path: string, mode: "create" | "folder" | "item" | "update", token: string, signal?: AbortSignal, fetchFn: typeof fetch = fetch) {
  const bindings = root.shortcut_bindings;
  const requireWriteBinding = (mode === "update" || (mode === "create" && path.includes("/"))) &&
    bindings === undefined && followsOneDriveShortcuts(root);
  if (bindings === undefined && !requireWriteBinding) return;
  const isItem = mode === "item" || mode === "update";
  if (isItem && (!path || bindings?.some(pin => pin.path === path)))
    throw new Error("access_denied"); // Do not mutate the root or a mounted boundary itself.
  const parts = path.split("/");
  const name = mode === "create" ? parts.pop() : undefined;
  if (mode === "create" && (!segment(name) || bindings?.some(pin => pin.path === path))) throw new Error("invalid_relative_path");
  // Use the same strict path and metadata checks as pinned roots, but never
  // follow a read-compatible legacy alias without a configured write boundary.
  const mutationRoot = requireWriteBinding ? { ...root, shortcut_bindings: [] } : root;
  const target = await resolveOneDriveShortcutPath(mutationRoot, parts.join("/"), token, signal, fetchFn, undefined, undefined, undefined, requireWriteBinding);
  if (!isItem && !target.metadata?.folder) throw new Error("not_folder");
  const eTag = target.metadata?.eTag;
  if (isItem && (typeof eTag !== "string" || !eTag || eTag === "*")) throw new Error("invalid_provider_response");
  return { ...target, eTag: eTag as string, pathname: name ? target.pathname + ":/" + encodeURIComponent(name) + ":" : target.pathname };
}
