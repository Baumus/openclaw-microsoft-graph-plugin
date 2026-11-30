import { debuglog } from "node:util";
import { canonicalProviderContinuation, driveSearchScoped, graphHttpErrorStatus, graphRequest, safeDriveItem, safeId, type NormalizedDriveSearch } from "./graph.js";
import { normalizeRelativePath, type AllowedRoot } from "./policy.js";

const SELECT = "id,name,size,file,folder,webUrl,createdDateTime,lastModifiedDateTime,parentReference,remoteItem";
const MAX_DEPTH = 48;
// Local opt-in: NODE_DEBUG=openclaw-onedrive-shortcuts. Never pass provider data to this logger.
const debug = debuglog("openclaw-onedrive-shortcuts");
type ShortcutStage = "alias_metadata" | "remote_target_metadata" | "target_children" | "root_children";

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
type Cursor = { path: string; parent?: string; next?: string; offset?: number };
type SearchState = { queue: Cursor[]; incomplete: boolean; providerDone?: boolean; providerState?: unknown; matched?: boolean; providerIds?: string[] };

export function followsOneDriveShortcuts(root: AllowedRoot) {
  return root.path === "/" && root.include_descendants;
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

export async function resolveOneDriveShortcutPath(root: AllowedRoot, path: string, token: string, signal?: AbortSignal, fetchFn: typeof fetch = fetch) {
  const parts = path ? path.split("/") : [];
  if (parts.length > MAX_DEPTH || !parts.every(segment)) throw new Error("invalid_relative_path");
  let ref: ItemRef = { drive: root.drive_id, id: root.item_id };
  let metadata: any;
  const seen = new Set([itemPath(ref)]);
  const load = (stage: "alias_metadata" | "remote_target_metadata", pathname: string) =>
    shortcutRequest(stage, token, `${pathname}?$select=${SELECT}`, signal, fetchFn);
  for (const [index, part] of parts.entries()) {
    metadata = await load("alias_metadata", `${itemPath(ref)}:/${encodeURIComponent(part)}:`);
    if (metadata?.parentReference?.id !== ref.id || metadata.parentReference.driveId !== ref.drive) throw new Error("invalid_provider_response");
    ref = { drive: ref.drive, id: metadata.id };
    if (seen.has(itemPath(ref))) throw new Error("invalid_provider_response");
    seen.add(itemPath(ref));
    while (metadata.remoteItem != null) {
      const remote = metadata.remoteItem;
      ref = { drive: remote.parentReference?.driveId, id: remote.id };
      const target = itemPath(ref);
      if (seen.has(target) || seen.size >= MAX_DEPTH * 2) throw new Error("invalid_provider_response");
      seen.add(target);
      metadata = await load("remote_target_metadata", target);
      if (metadata?.id !== ref.id || (metadata.parentReference?.driveId && metadata.parentReference.driveId !== ref.drive)) throw new Error("invalid_provider_response");
    }
    if (!metadata?.folder && (index < parts.length - 1 || !metadata?.file)) throw new Error("item_not_found");
    // Keep the alias, not the canonical SharePoint name, in tool results.
    metadata = { ...metadata, name: part };
  }
  return { metadata, pathname: itemPath(ref), ref };
}

async function children(root: AllowedRoot, cursor: Cursor, token: string, limit: number, signal?: AbortSignal, fetchFn: typeof fetch = fetch) {
  const target = await resolveOneDriveShortcutPath(root, cursor.path, token, signal, fetchFn);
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

export async function listOneDriveShortcuts(root: AllowedRoot, path: string, token: string, limit: number, state: Record<string, unknown> | undefined, signal?: AbortSignal, fetchFn: typeof fetch = fetch) {
  const page = await children(root, { ...(state as Partial<Cursor>), path }, token, limit, signal, fetchFn);
  const entries = page.values.filter(item => segment(item?.name));
  if (!path && debug.enabled) debug("stage=root_listing received=%d remote_item_facets=%d filtered=%d",
    page.values.length, page.receivedRemoteItemFacets, page.values.length - entries.length);
  return {
    items: entries.map(item =>
      describe(root, { ...(item.remoteItem ?? {}), ...item, file: item.file ?? item.remoteItem?.file, folder: item.folder ?? item.remoteItem?.folder }, [path, item.name].filter(Boolean).join("/"))),
    truncated: !!page.next || page.values.some(item => !segment(item?.name)),
    ...(page.next ? { continuationState: { parent: page.prefix, next: page.next } } : {}),
  };
}

function matches(name: string, search: NormalizedDriveSearch) {
  const fold = (value: string) => value.normalize("NFC").toLocaleLowerCase("en-US");
  const stem = (value: string) => value.lastIndexOf(".") > 0 ? value.slice(0, value.lastIndexOf(".")) : value;
  const n = fold(name), q = fold(search.query);
  if (search.mode === "filename_exact") return n === q;
  if (search.mode === "filename_stem") return stem(n) === stem(q);
  return n.includes(q);
}

export async function searchOneDriveShortcuts(root: AllowedRoot, search: NormalizedDriveSearch, token: string, limit: number, state: Record<string, unknown> | undefined, signal?: AbortSignal, fetchFn: typeof fetch = fetch) {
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
