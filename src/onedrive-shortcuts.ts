import { filenameIndex, discoveryEvidence } from "./onedrive-filename-index.js";
import { advanceLink, type PageTrail } from "./search-page-trail.js";
import { createHash } from "node:crypto";
import { debuglog } from "node:util";
import { canonicalProviderContinuation, driveSearchPath, driveSearchScoped, graphHttpErrorStatus, graphRequest, ITEM_METADATA_SELECT, validateMetadataIdentity, safeDriveItem, safeId, type NormalizedDriveSearch } from "./graph.js";
import { normalizeRelativePath, type AllowedRoot, type ShortcutBinding } from "./policy.js";

const SELECT = "id,name,size,file,folder,webUrl,createdDateTime,lastModifiedDateTime,parentReference,remoteItem";
const MAX_DEPTH = 48;
// Local opt-in: NODE_DEBUG=openclaw-onedrive-shortcuts. Never pass provider data to this logger.
const debug = debuglog("openclaw-onedrive-shortcuts");
type ShortcutStage = "alias_metadata" | "remote_target_metadata" | "target_children" | "root_children" | "target_index" | "target_hit_verification";

async function shortcutRequest(stage: ShortcutStage, token: string, pathname: string, signal: AbortSignal | undefined, fetchFn: typeof fetch, inventory = false) {
  try {
    return await graphRequest(token, pathname, { signal, ...(inventory ? { headers: { Prefer: "Include-Feature=AddToOneDrive" } } : {}) }, fetchFn);
  } catch (error) {
    const status = graphHttpErrorStatus(error);
    if (status !== undefined) debug("stage=%s http_status=%d", stage, status);
    throw error; // Preserve the existing mapping and reliability metadata.
  }
}
type ItemRef = { drive: string; id: string };
type Cursor = PageTrail & { path: string; rankedOrder?: string; observed?: string[]; parent?: string; next?: string; offset?: number; discover?: true; edge?: { id: string; remote?: string; ancestors?: string } };
type SearchState = { terminal?: string; walkTurn?: boolean; queue: Cursor[]; incomplete: boolean; providerDone?: boolean; providerState?: unknown; matched?: boolean; seen?: string[] };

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
// Continuations are server-side and account-bound. Within that namespace the
// physical identity is the drive/item pair; a route is its ordered ancestry.
function routeKey(seen: Set<string>) {
  return createHash("sha256").update(JSON.stringify([...seen])).digest("base64url");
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

export function resolveShortcutRead(root: AllowedRoot, path: string, token: string, signal: AbortSignal | undefined,
  fetchFn: typeof fetch, includeEtag: boolean | "metadata") {
  return resolveOneDriveShortcutPath(root, path, token, signal, fetchFn, undefined, undefined, undefined,
    false, includeEtag, undefined, undefined, true);
}

export async function resolveOneDriveShortcutPath(root: AllowedRoot, path: string, token: string, signal?: AbortSignal, fetchFn: typeof fetch = fetch, edge?: Cursor["edge"], folderMemo?: Map<string, any>, preview?: (pin: ShortcutBinding, metadata: any) => void, requireWriteBinding = false, includeEtag: boolean | "metadata" = false, prefixIdentities?: ReadonlySet<string>,
  pendingAncestors?: Map<string, Promise<unknown>>, recoverReadLeaf = false,
  catalogLeaf?: {drive:string; id:string; parent:string; version:string}) {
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
  const seen = new Set(prefixIdentities);
  seen.add(itemPath(ref));
  const load = async (stage: "alias_metadata" | "remote_target_metadata", pathname: string, index: number) => {
    signal?.throwIfAborted();
    if (stage === "alias_metadata" && folderMemo?.has(pathname)) return folderMemo.get(pathname);
    const select = includeEtag === "metadata" ? ITEM_METADATA_SELECT : SELECT + (pinned || includeEtag ? ",eTag" : "");
    const read = () => shortcutRequest(stage, token, `${pathname}?$select=${select}`, signal, fetchFn);
    // One catalog verification wave only. Join outstanding ancestor GETs,
    // never a completed decision or a leaf. Each resolver still validates
    // its own parent chain, pin, cycle and target before descending.
    let value: any;
    if (pendingAncestors && index < parts.length - 1) {
      const key = JSON.stringify([parts.slice(0, index + 1), stage, pathname, select]);
      let pending = pendingAncestors.get(key);
      if (!pending) {
        pending = read().finally(() => pendingAncestors.delete(key));
        pendingAncestors.set(key, pending);
      }
      value = await pending;
    } else value = await read();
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
    if (edge?.ancestors && index === parts.length - 1 && routeKey(seen) !== edge.ancestors)
      throw new Error("invalid_continuation");
    try {
      metadata = await load("alias_metadata", `${itemPath(ref)}:/${encodeURIComponent(part)}:`, index);
    } catch (error) {
      // Only a provider 404 on a final read below a verified shortcut can recover.
      // Never use search hits, cached identities or alternate roots as authority.
      if (!followedShortcut || index !== parts.length - 1 || graphHttpErrorStatus(error) !== 404)
        throw error;
      // A catalog ID is a locator only. Bind it to the already live-verified
      // parent and check the returned file before normal path validation.
      if (catalogLeaf && pinned && !requireWriteBinding && !preview && !edge &&
          catalogLeaf.drive === ref.drive && catalogLeaf.parent === ref.id && catalogLeaf.version) {
        metadata = await load("alias_metadata", itemPath(catalogLeaf), index);
        if (metadata?.id !== catalogLeaf.id || metadata.name !== part || metadata.remoteItem != null ||
            !metadata.file || metadata.folder || metadata.package || metadata.eTag !== catalogLeaf.version) throw error;
      } else {
      if (!recoverReadLeaf) throw error;
      const prefix = itemPath(ref) + "/children";
      let url = prefix + "?$top=200&$select=" + SELECT;
      let candidate: string | undefined;
      for (let page = 0; ; page++) {
        if (page >= 10) throw error;
        const result = await shortcutRequest("target_children", token, url, signal, fetchFn);
        if (!Array.isArray(result?.value) || result.value.length > 200) throw new Error("invalid_provider_response");
        for (const child of result.value) {
          if (child?.name !== part) continue;
          if (candidate || child.parentReference?.driveId !== ref.drive || child.parentReference.id !== ref.id ||
              child.remoteItem != null || !child.file || child.folder || child.package) throw error;
          id(child.id); // Validate here; itemPath encodes the raw ID once.
          candidate = child.id;
        }
        const next = result["@odata.nextLink"];
        if (next == null) break;
        url = canonicalProviderContinuation(next, prefix);
      }
      if (!candidate) throw error;
      metadata = await load("alias_metadata", itemPath({ drive: ref.drive, id: candidate }), index);
      if (metadata?.id !== candidate || metadata.name !== part || metadata.remoteItem != null ||
          !metadata.file || metadata.folder || metadata.package) throw error;
      }
    }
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
      metadata = await load("remote_target_metadata", target, index);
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
  return { metadata, pathname: itemPath(ref), ref, canonicalName, followedShortcut, route: routeKey(seen), seen };
}

async function children(root: AllowedRoot, cursor: Cursor, token: string, limit: number, signal?: AbortSignal, fetchFn: typeof fetch = fetch, folderMemo?: Map<string, any>, prefixIdentities?: ReadonlySet<string>, inventory = false, firstQuery?: string) {
  const target = await resolveOneDriveShortcutPath(root, cursor.path, token, signal, fetchFn, cursor.edge, folderMemo, undefined, false, false, prefixIdentities);
  if (target.metadata && !target.metadata.folder) throw new Error("not_folder");
  const prefix = target.pathname + "/children";
  if (cursor.parent !== undefined && cursor.parent !== prefix) throw new Error("invalid_continuation");
  const payload = await shortcutRequest(cursor.path ? "target_children" : "root_children", token,
    cursor.next ? canonicalProviderContinuation(cursor.next, prefix) : prefix + (firstQuery ?? `?$top=${limit}&$select=${SELECT}`), signal, fetchFn, inventory);
  if (!Array.isArray(payload?.value) || payload.value.length > limit) throw new Error("invalid_provider_response");
  const next = payload["@odata.nextLink"];
  const parsed = payload.value as any[];
  const values = parsed.map(item => item?.parentReference?.id === target.ref.id &&
    item.parentReference.driveId === target.ref.drive ? item : null);
  // Count before filtering so absent facets can be distinguished from dropped entries.
  const receivedRemoteItemFacets = !cursor.path && debug.enabled ? parsed.filter(item => item?.remoteItem != null).length : 0;
  return { values, parsed, target, receivedRemoteItemFacets, prefix, next: next === undefined ? undefined : canonicalProviderContinuation(next, prefix, "invalid_provider_response") };
}

/** Read-only discovery. At upgrade, inspect direct links without crawling their libraries. */
// Read-only catalog observation. Inventory includes AddToOneDrive aliases.
// Narrow before touching remote targets, preserving every equivalent mount.
export async function catalogMounts(root: AllowedRoot, token: string, signal: AbortSignal, fetchFn: typeof fetch, path: string,
  ready?: (name: string) => boolean, firstQuery?: string) {
  const edges = new Map<string, { id: string; remote: string }>();
  const candidate = { ...root, shortcut_bindings: [] };
  let cursor: Cursor = { path: "" };
  for (let pageNumber = 0; ; pageNumber++) {
    if (pageNumber >= 128) throw Error("shortcut_preview_limit");
    const page = await children(candidate, cursor, token, firstQuery ? 200 : 100, signal, fetchFn, undefined, undefined, true, firstQuery);
    for (const row of page.values) {
      if (!row) throw Error("invalid_provider_response");
      if (!row.remoteItem?.folder) continue;
      if (!segment(row.name) || edges.has(row.name) || edges.size >= 64) throw Error("invalid_provider_response");
      edges.set(row.name, { id: row.id, remote: itemPath({ drive: row.remoteItem.parentReference?.driveId, id: row.remoteItem.id }) });
    }
    if (!page.next) break;
    cursor = { path: "", next: page.next, parent: page.prefix };
  }
  // Do not open a remote drive for an unprepared root-wide alias group.
  const excluded = new Set<string>();
  if (!path && ready) for (const [name, edge] of edges) if (!ready(name)) excluded.add(edge.remote);
  const selected = edges.get(path.split("/")[0]);
  const pins: ShortcutBinding[] = [];
  for (const [name, edge] of edges) {
    if (excluded.has(edge.remote) || (path && edge.remote !== selected?.remote)) continue;
    await resolveOneDriveShortcutPath(candidate, name, token, signal, fetchFn, edge, undefined, pin => pins.push(pin));
  }
  return pins.sort((a,b) => a.path < b.path ? -1 : a.path > b.path ? 1 : 0);
}

export async function previewOneDriveShortcutTree(root: AllowedRoot, token: string, signal?: AbortSignal, fetchFn: typeof fetch = fetch, scope: "tree" | "direct" = "tree", before?: number, onPartial?: () => void) {
  let skipped = 0;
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
      const page = await children(candidate, cursor, token, 100, signal, fetchFn, memo, undefined, true);
      for (const item of page.values) {
        if (!item) throw new Error("invalid_provider_response");
        if (!item.folder && !item.remoteItem?.folder) continue;
        if (!segment(item.name)) throw new Error("invalid_provider_response");
        const logical = path ? path + "/" + item.name : item.name;
        if (logical.length > 1024 || logical.split("/").length > MAX_DEPTH || paths.has(logical) || directories.length >= 128)
          throw new Error("shortcut_preview_limit");
        if (item.remoteItem != null) {
          if (pins.length + skipped >= 64) throw new Error("shortcut_preview_limit");
          if (before !== undefined) {
            // Alias creation, not the creation date of its remote target.
            const created = item.createdDateTime, modified = item.lastModifiedDateTime;
            if (typeof created !== "string" || !/^\d{4}-\d{2}-\d{2}T.*Z$/.test(created) ||
                typeof modified !== "string" || !/^\d{4}-\d{2}-\d{2}T.*Z$/.test(modified) ||
                !(Date.parse(created) <= Date.parse(modified) && Date.parse(modified) < Math.floor(before / 1000) * 1000)) {
              if (scope !== "direct") throw Error("shortcut_upgrade_unverified");
              paths.add(logical);
              skipped++;
              continue;
            }
          }
          let observed: ShortcutBinding | undefined;
          await resolveOneDriveShortcutPath(candidate, logical, token, signal, fetchFn, {
            id: item.id, remote: itemPath({ drive: item.remoteItem.parentReference?.driveId, id: item.remoteItem.id }),
          }, memo, pin => { observed = pin; });
          if (!observed) throw new Error("invalid_provider_response");
          pins.push(observed);
        }
        paths.add(logical);
        if (scope === "tree") directories.push(logical);
      }
      cursor = { path, parent: page.prefix, next: page.next };
    } while (cursor.next);
  }
  if (skipped) {
    if (!pins.length) throw Error("shortcut_upgrade_unverified");
    onPartial?.();
  }
  return pins;
}

// A binding is a candidate for a fresh path lookup, never DriveItem metadata.
// Track only policy paths (at most 64), not arbitrary provider names or IDs.
function discover(root: AllowedRoot, cursor: Cursor, page: Awaited<ReturnType<typeof children>>) {
  const values: any[] = [];
  const pins = new Map<string, ShortcutBinding>();
  const observed = new Set(cursor.observed);
  const prefix = cursor.path ? cursor.path + "/" : "";
  const direct = new Map<string, ShortcutBinding>();
  const ancestors = new Set<string>();
  for (const pin of root.shortcut_bindings ?? []) {
    if (!pin.path.startsWith(prefix)) continue;
    const [name, nested] = pin.path.slice(prefix.length).split("/");
    if (nested) ancestors.add(prefix + name);
    else direct.set(pin.path, pin);
  }
  let incomplete = false, missingFacet = 0, parentMismatch = 0, omitted = 0, conflicts = 0;
  for (const [i, raw] of page.parsed.entries()) {
    const item = page.values[i];
    const path = segment(raw?.name) ? prefix + raw.name : undefined;
    const pin = path && direct.get(path);
    if (pin) {
      if (!item) parentMismatch++;
      if (raw.remoteItem == null) missingFacet++;
      const remote = raw.remoteItem;
      if ((raw.id != null && raw.id !== pin.alias_item_id) ||
          (remote?.id != null && remote.id !== pin.item_id) ||
          (remote?.parentReference?.driveId != null && remote.parentReference.driveId !== pin.drive_id)) {
        pins.delete(pin.path);
        conflicts++;
        incomplete = true;
      } else if (!observed.has(pin.path)) pins.set(pin.path, pin);
      observed.add(pin.path);
      continue;
    }
    // Never reveal excluded names, counts or targets, even in debug output.
    if (root.shortcut_bindings && raw?.remoteItem != null) continue;
    if (!item || !path) {
      if (!item) parentMismatch++;
      incomplete = true;
      continue;
    }
    if (item.folder && ancestors.has(path)) observed.add(path);
    values.push(item);
  }
  if (!page.next) {
    for (const pin of direct.values()) {
      if (observed.has(pin.path)) continue;
      pins.set(pin.path, pin);
      omitted++;
    }
    for (const path of ancestors) if (!observed.has(path) && !direct.has(path)) incomplete = true;
  }
  if (root.shortcut_bindings && debug.enabled)
    debug("stage=discovery policy=explicit_exclusion local=%d candidates=%d omitted=%d missing_facet=%d parent_mismatch=%d conflict=%d",
      values.length, pins.size, omitted, missingFacet, parentMismatch, conflicts);
  return { values, pins: [...pins.values()], incomplete, observed: [...observed] };
}

function legacyEdge(item: any) {
  id(item.id);
  return { id: item.id, remote: itemPath({ drive: item.remoteItem.parentReference?.driveId, id: item.remoteItem.id }) };
}

function childEdge(item: any, target: Awaited<ReturnType<typeof resolveOneDriveShortcutPath>>): NonNullable<Cursor["edge"]> {
  const edge = item.remoteItem ? legacyEdge(item) : { id: item.id };
  return { ...edge, ancestors: target.route };
}

function pinEdge(pin: ShortcutBinding) {
  return { id: pin.alias_item_id, remote: itemPath({ drive: pin.drive_id, id: pin.item_id }) };
}

type ListCursor = Partial<Cursor> & { route?: string; files?: string[]; bindings?: string; pending?: string[]; incomplete?: boolean };

export async function listOneDriveShortcuts(root: AllowedRoot, path: string, token: string, limit: number, state: Record<string, unknown> | undefined, signal?: AbortSignal, fetchFn: typeof fetch = fetch) {
  const bindings = root.shortcut_bindings === undefined ? undefined : JSON.stringify(root.shortcut_bindings);
  const cursor: ListCursor = state ?? {};
  if (state && cursor.bindings !== bindings) throw new Error("invalid_continuation");
  const entries = [];
  const files = new Set(cursor.files);
  let incomplete = !!cursor.incomplete;
  let continuationState: ListCursor | undefined;
  let failed = 0;
  let pins: ShortcutBinding[];
  if (cursor.pending) {
    // Overflow after the last provider page. Never replay a projected item.
    pins = cursor.pending.map(name => {
      const pin = root.shortcut_bindings?.find(binding => binding.path === name);
      if (!pin || name.split("/").slice(0, -1).join("/") !== path) throw new Error("invalid_continuation");
      return pin;
    });
  } else {
    const request = { ...cursor, path };
    const page = await children(root, request, token, limit, signal, fetchFn);
    if (cursor.route && cursor.route !== page.target.route) throw new Error("invalid_continuation");
    const discovery = discover(root, request, page);
    incomplete ||= discovery.incomplete;
    for (const item of discovery.values) {
      if (!item.remoteItem) {
        if (item.file) {
          const key = itemPath({ drive: page.target.ref.drive, id: item.id });
          if (files.has(key)) continue;
          files.add(key);
        }
        entries.push(item);
        continue;
      }
      // Legacy whole-drive grants have no independent inventory. Only use
      // provider-observed edges, and check the same edge again before display.
      try {
        const relative = [path, item.name].filter(Boolean).join("/");
        const target = await resolveOneDriveShortcutPath(root, relative, token, signal, fetchFn, childEdge(item, page.target));
        if (!(item.remoteItem.file ? target.metadata.file : target.metadata.folder) || target.metadata.parentReference?.driveId !== target.ref.drive)
          throw new Error("invalid_provider_response");
        if (target.metadata.file) {
          if (files.has(target.pathname)) continue;
          files.add(target.pathname);
        }
        entries.push(target.metadata);
      } catch (error) {
        if (signal?.aborted || !disconnectedBranch(error)) throw error;
        failed++;
        incomplete = true;
      }
    }
    pins = discovery.pins;
    if (page.next) continuationState = { bindings, route: page.target.route, files: [...files], parent: page.prefix, next: page.next, observed: discovery.observed };
    if (!bindings && !path && debug.enabled) debug("stage=root_listing received=%d remote_item_facets=%d filtered=%d",
      page.values.length, page.receivedRemoteItemFacets, page.values.length - entries.length);
  }
  const capacity = limit - entries.length;
  for (const pin of pins.slice(0, capacity)) {
    try {
      const target = await resolveOneDriveShortcutPath(root, pin.path, token, signal, fetchFn, pinEdge(pin));
      entries.push(target.metadata);
    } catch (error) {
      if (signal?.aborted || !disconnectedBranch(error)) throw error;
      failed++;
      incomplete = true;
    }
  }
  if (pins.length > capacity) continuationState = { bindings, pending: pins.slice(capacity).map(pin => pin.path) };
  if (continuationState?.files && files.size >= 5000) { incomplete = true; continuationState = undefined; }
  if (continuationState) continuationState.incomplete = incomplete;
  if (bindings && debug.enabled) debug("stage=list_projection projected=%d resolution_failure=%d", entries.length, failed);
  const complete = !!bindings && !incomplete && !continuationState;
  return {
    items: entries.map(item =>
      describe(root, { ...(item.remoteItem ?? {}), ...item, file: item.file ?? item.remoteItem?.file, folder: item.folder ?? item.remoteItem?.folder }, [path, item.name].filter(Boolean).join("/"))),
    truncated: !!continuationState || incomplete,
    completeness: complete ? "complete" : "partial",
    ...(continuationState ? { continuationState } : {}),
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

// Treat index paths as hints only. Resolve each named segment strictly below the
// verified target and never follow a remoteItem supplied by the index.
function indexPathParts(value: unknown, expectedDrive?: string): string[] | undefined {
  if (typeof value !== "string" || value.length > 4096) return;
  const match = /^(?:\/drives\/([^/]+))?\/root:(?:\/(.*))?$/.exec(value);
  if (!match) return;
  try {
    if (expectedDrive !== undefined && match[1] && decodeURIComponent(match[1]) !== expectedDrive) return;
    const parts = match[2] ? match[2].split("/").map(decodeURIComponent) : [];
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
    if (!parent) {
      if (hit.parentReference.path != null) return;
      // No path hint: collect candidate names by parent ID in this drive.
      // The forward walk below must still verify every edge and both IDs.
      const seen = new Set<string>();
      let parentId = hit.parentReference.id;
      while (parentId !== target.ref.id) {
        if (!parentId || seen.has(parentId) || seen.size >= MAX_DEPTH - 1) return;
        seen.add(parentId);
        let folder;
        try {
          folder = await shortcutRequest("target_hit_verification", token,
            `${itemPath({ drive: target.ref.drive, id: parentId })}?$select=${SELECT}`, signal, fetchFn);
        } catch (error) {
          if (signal?.aborted || !disconnectedBranch(error)) throw error;
          return;
        }
        if (folder?.id !== parentId || !folder.folder || folder.remoteItem != null || !segment(folder.name) ||
            folder.parentReference?.driveId !== target.ref.drive) return;
        folders.unshift(folder.name);
        parentId = folder.parentReference.id;
      }
    } else if (base && segment(name)) {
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
  const ancestry = new Set(target.seen);
  let metadata: any;
  for (const [i, part] of parts.entries()) {
    metadata = await shortcutRequest("target_hit_verification", token, `${itemPath(ref)}:/${encodeURIComponent(part)}:?$select=${SELECT}`, signal, fetchFn);
    if (metadata?.remoteItem != null || metadata?.name !== part || metadata?.parentReference?.id !== ref.id ||
        metadata.parentReference.driveId !== ref.drive || (i < parts.length - 1 && !metadata.folder)) return;
    ref = { drive: ref.drive, id: metadata.id };
    if (ancestry.has(itemPath(ref))) return;
    ancestry.add(itemPath(ref));
  }
  if (ref.id !== hit.id || metadata.parentReference.id !== hit.parentReference.id || (!metadata.file && !metadata.folder)) return;
  id(ref.id);
  return { metadata, relativePath, key: itemPath(ref) };
}

// The root index returns projected items after its ID-based containment
// proof. Bind the path hint to the same item before using it as a route.
function localIndexFolders(root: AllowedRoot, parent: { id: string | null; path: string | null } | null) {
  if (!parent?.id) return;
  const direct = parent.id === root.item_id;
  if (direct && parent.path === null) return [];
  // Graph hints start at the drive root; live resolution starts at the pinned item.
  const parts = indexPathParts(parent.path, root.drive_id);
  const prefix = root.path === "/" ? [] : root.path.slice(1).split("/");
  if (!parts || !prefix.every((name, i) => parts[i] === name)) return;
  if (direct !== (parts.length === prefix.length)) return;
  return parts.slice(prefix.length);
}

async function localIndexItems(root: AllowedRoot, page: Awaited<ReturnType<typeof driveSearchScoped>>,
  state: { incomplete: boolean }, token: string, signal: AbortSignal | undefined, fetchFn: typeof fetch) {
  const verified = [];
  for (const item of page.items) {
    const folders = item.parent?.path == null && "relative_path" in item && item.relative_path
      ? item.relative_path.split("/").slice(0, -1) : localIndexFolders(root, item.parent);
    if (!folders || !segment(item.name)) { state.incomplete = true; continue; }
    const path = [...folders, item.name].join("/");
    if (path.length > 1024 || folders.length >= MAX_DEPTH) { state.incomplete = true; continue; }
    try {
      const fresh = await resolveOneDriveShortcutPath({ ...root, shortcut_bindings: [] }, path, token, signal, fetchFn);
      if (fresh.ref.id !== item.id || fresh.metadata.parentReference.id !== item.parent?.id) { state.incomplete = true; continue; }
      verified.push(describe(root, fresh.metadata, path));
    } catch (error) {
      if (signal?.aborted || !disconnectedBranch(error)) throw error;
      state.incomplete = true;
    }
  }
  return verified;
}

type IndexedState = {
  terminal?: string; kind: "shortcut_index"; queue: Cursor[]; active?: Cursor; incomplete: boolean;
  localDone?: boolean; localState?: unknown; shortcutTurn?: boolean; seen: string[]; targets: string[];
};
const unavailableBranch = (error: unknown) => error instanceof Error && [
  "item_not_found", "not_folder", "provider_access_denied", "invalid_provider_response", "invalid_resource_id",
  "invalid_continuation", "provider_error_400", "provider_error_405", "provider_error_501",
].includes(error.message);

function withinBounds(state: { incomplete: boolean; terminal?: string; queue: Cursor[] }, path: string, capacity = 256) {
  const reason = path.length > 1024 ? "path_limit" : path.split("/").length > MAX_DEPTH ? "depth_limit"
    : state.queue.length >= capacity ? "queue_limit" : undefined;
  if (!reason) return true;
  state.incomplete = true;
  state.terminal ??= reason;
  return false;
}

function disconnectedBranch(error: unknown) {
  const status = graphHttpErrorStatus(error);
  return unavailableBranch(error) || (status !== undefined && status >= 500) ||
    (error instanceof Error && error.message === "provider_unavailable");
}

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
    for (const item of await localIndexItems(root, page, current, token, signal, fetchFn)) if (item.id && remember(itemPath({ drive: root.drive_id, id: item.id }))) items.push(item);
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
          if (!current.active && targets.has(target.pathname)) {
            // Index work is shared, but nested aliases are route-specific.
            current.queue.push({ path: cursor.path, edge: cursor.edge, discover: true });
            continue;
          }
          if (!current.active && targets.size >= 256) { current.incomplete = true; current.terminal ??= "target_limit"; continue; }
          debug("stage=target_index_query");
          const prefix = driveSearchPath({ ...root, drive_id: target.ref.drive, item_id: target.ref.id }, search.query);
          // Keep the provider page size fixed across calls; never save raw hits.
          const payload = await shortcutRequest("target_index", token, cursor.next
            ? canonicalProviderContinuation(cursor.next, prefix)
            : `${prefix}?$top=${limit}&$select=${SELECT}`, signal, fetchFn);
          if (!Array.isArray(payload?.value) || payload.value.length > limit) throw new Error("invalid_provider_response");
          const next = payload["@odata.nextLink"] === undefined ? undefined
            : canonicalProviderContinuation(payload["@odata.nextLink"], prefix, "invalid_provider_response");
          advanceLink(cursor, next);
          if (!next) targets.add(target.pathname);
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
          else if (!next) { current.incomplete = true; current.terminal ??= "queue_limit"; }
          break;
        }
        const page = await children(root, cursor, token, 50, signal, fetchFn);
        advanceLink(cursor, page.next);
        if (page.next) current.queue.push({ ...cursor, parent: page.prefix, next: page.next });
        for (const item of page.values) {
          if (!segment(item?.name)) { current.incomplete = true; continue; }
          if (!item.folder && item.remoteItem == null) continue;
          const path = [cursor.path, item.name].filter(Boolean).join("/");
          if (!withinBounds(current, path)) continue;
          try {
            id(item.id);
            current.queue.push({ path, edge: childEdge(item, page.target) });
          } catch { current.incomplete = true; }
        }
      } catch (error) {
        if (!cursor.path || signal?.aborted || !disconnectedBranch(error)) throw error;
        current.incomplete = true;
        current.active = undefined;
      }
    }
  }
  current.seen = [...seen];
  current.targets = [...targets];
  const pending = !current.localDone || !!current.active || current.queue.length > 0;
  return { items, completeness: "partial", match_basis: "provider_index" as const, truncated: pending, scan_complete: !pending && !current.incomplete,
    ...(!pending && current.incomplete ? { coverage: { terminal_reason: current.terminal ?? "coverage_gap" } } : {}),
    match_satisfied: seen.size > 0, ...(pending ? { continuationState: current } : {}) };
}

export async function searchOneDriveShortcuts(root: AllowedRoot, search: NormalizedDriveSearch, token: string, limit: number, state: Record<string, unknown> | undefined, signal?: AbortSignal, fetchFn: typeof fetch = fetch) {
  if (search.mode === "full_text") return searchShortcutIndex(root, search, token, limit, state, signal, fetchFn);
  // State is minted and bound to account, agent, pinned root and query by the
  // server-side continuation store. Resolve each queued path again before use.
  const current = state as SearchState | undefined ?? { queue: [{ path: "" }], incomplete: false };
  const { queue } = current;
  let incomplete = current.incomplete;
  const seen = new Set(current.seen);
  const providerPending = search.mode === "provider" && !current.providerDone;
  if (providerPending && (!current.walkTurn || !queue.length)) {
    current.walkTurn = true;
    const provider = await driveSearchScoped(root, search.query, token, limit, current.providerState, signal, fetchFn, { excludeRemoteItems: true }, "provider");
    const local = await localIndexItems(root, provider, current, token, signal, fetchFn);
    incomplete = current.incomplete;
    const items = local.filter(item => {
      if (!item.id) return false;
      const key = itemPath({ drive: root.drive_id, id: item.id });
      if (seen.has(key)) return false;
      seen.add(key);
      return true;
    });
    current.providerDone = !provider.continuationState;
    current.providerState = provider.continuationState;
    current.seen = [...seen];
    current.matched ||= items.length > 0;
    const pending = !current.providerDone || queue.length > 0;
    return { items, truncated: pending, scan_complete: !pending && !incomplete, match_satisfied: !!current.matched,
      ...(!pending && incomplete ? { coverage: { terminal_reason: current.terminal ?? "coverage_gap" } } : {}),
      ...(pending ? { continuationState: current } : {}) };
  }
  current.walkTurn = false;
  const items = [];
  for (let pages = 0; pages < 8 && queue.length && items.length < limit; pages++) {
    signal?.throwIfAborted();
    const cursor = queue.shift()!;
    let page;
    try { page = await children(root, cursor, token, 50, signal, fetchFn); }
    catch (error) {
      if (!cursor.path || signal?.aborted || !disconnectedBranch(error)) throw error;
      incomplete = true;
      continue;
    }
    for (let i = cursor.offset ?? 0; i < page.values.length; i++) {
      const item = page.values[i];
      if (!segment(item?.name)) { incomplete = true; continue; }
      const path = [cursor.path, item.name].filter(Boolean).join("/");
      if (!withinBounds(current, path, Infinity)) { incomplete = true; continue; }
      const facet = item.remoteItem ?? item;
      if (item.remoteItem && !facet.file) {
        try {
          const edge = childEdge(item, page.target);
          if (matches(item.name, search)) {
            const target = await resolveOneDriveShortcutPath(root, path, token, signal, fetchFn, edge);
            if (!target.metadata.folder || target.metadata.parentReference?.driveId !== target.ref.drive)
              throw new Error("invalid_provider_response");
            items.push(describe(root, target.metadata, path));
          }
          if (withinBounds(current, path, 255)) queue.push({ path, edge });
          else incomplete = true;
        } catch (error) {
          if (signal?.aborted || !disconnectedBranch(error)) throw error;
          incomplete = true;
        }
      } else if (facet.folder) {
        if (withinBounds(current, path, 255)) queue.push({ path, edge: childEdge(item, page.target) });
        else incomplete = true;
      }
      if ((!item.remoteItem || facet.file) && matches(item.name, search)) {
        try {
          const linked = item.remoteItem ? await resolveOneDriveShortcutPath(root, path, token, signal, fetchFn, childEdge(item, page.target)) : undefined;
          const key = linked?.pathname ?? itemPath({ drive: page.target.ref.drive, id: item.id });
          if (!seen.has(key)) {
            seen.add(key);
            items.push(describe(root, linked?.metadata ?? item, path));
          }
        } catch (error) {
          if (signal?.aborted || !disconnectedBranch(error)) throw error;
          incomplete = true;
        }
      }
      if (items.length >= limit) {
        if (i + 1 < page.values.length) queue.unshift({ ...cursor, parent: page.prefix, offset: i + 1 });
        else if (page.next) {
          advanceLink(cursor, page.next);
          queue.push({ ...cursor, parent: page.prefix, next: page.next, offset: 0 });
        }
        break;
      }
    }
    if (items.length < limit && page.next) {
      advanceLink(cursor, page.next);
      queue.push({ ...cursor, parent: page.prefix, next: page.next, offset: 0 });
    }
  }
  current.seen = [...seen];
  current.incomplete = incomplete;
  current.matched ||= items.length > 0;
  return {
    items, completeness: "partial", truncated: providerPending || queue.length > 0, scan_complete: !providerPending && !incomplete && queue.length === 0,
    ...(!providerPending && !queue.length && incomplete ? { coverage: { terminal_reason: current.terminal ?? "coverage_gap" } } : {}),
    match_satisfied: !!current.matched,
    ...(providerPending || queue.length ? { continuationState: current } : {}),
  };
}

type FolderSearchFilters = import("./onedrive-filename-index.js").DiscoveryOptions & { onFile?: (file: any, path: string) => void; beforeListing?: (directory: string) => Promise<void>; probeIndex?: boolean; liveRank?: { variants?: string[] }; directOnly?: boolean; fileName?: string; fileExtension?: string; modifiedAfter?: string; modifiedBefore?: string };
type FolderState = PageTrail & { terminal?: string; target: string; route?: string; bindings?: string; next?: string; seen: string[]; incomplete: boolean; queue: Cursor[]; fallbackPages?: number; indexDone?: boolean; childTurns?: number };
const MAX_FOLDER_INDEX_FALLBACK_PAGES = 192;
const MAX_FOLDER_INDEX_STEPS_PER_CALL = 64;
const FOLDER_INDEX_SOFT_MS = 12_000;

// The explicit folder is resolved through the same pinned namespace on every
// call. Descendants inherit the original shortcut policy, never a new grant.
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
    // An unpinned grant starts directly at its authorized item ID, as in
    // children(). Only resolved descendants and pinned roots have metadata.
    if ((path || root.shortcut_bindings !== undefined) && !target.metadata?.folder) throw new Error("not_folder");
    const saved = state as FolderState | undefined;
    const bindings = root.shortcut_bindings === undefined ? undefined : JSON.stringify(root.shortcut_bindings);
    if (saved && (saved.bindings !== bindings || saved.target !== target.pathname || saved.route !== target.route)) throw new Error("invalid_continuation");
    const current: FolderState = saved ? structuredClone(saved) : { target: target.pathname, route: target.route, bindings, seen: [], incomplete: false, queue: [{ path: "" }] };
    const seen = new Set(current.seen);
    // Only reuse physical folder metadata inside this call; never cache hit
    // verification or reuse path evidence across calls or authorization checks.
    const folderMemo = new Map<string, any>();
    const stopAt = performance.now() + FOLDER_INDEX_SOFT_MS;
    let retryAfterMs: number | undefined;
    const throttle = (error: unknown) => {
      retryAfterMs = Math.max(retryAfterMs ?? 0, (error as { retryAfterMs?: number }).retryAfterMs ?? 1000);
      stopReason = "provider_throttled";
    };
    let stopReason: "work_budget" | "provider_throttled" | "results_returned" = "results_returned";
    // A pre-upgrade fallback-only cursor had already exhausted the parent index.
    current.indexDone ??= current.fallbackPages !== undefined;
    const items: ReturnType<typeof describe>[] = [];
    const indexed = search.mode === "provider" || search.mode === "full_text";
    const pinned = root.shortcut_bindings !== undefined;
    const qualify = (relative: string) => [path, relative].filter(Boolean).join("/");
    // Legacy walks reuse only this call's resolved prefix, retaining its
    // physical ancestry to reject back-edges. Explicit pins need full paths.
    const narrowed = { ...root, drive_id: target.ref.drive, item_id: target.ref.id };
    const prefixIdentities = pinned ? undefined : target.seen;
    const legacy = !pinned && followsOneDriveShortcuts(root);
    const logical = pinned || legacy;
    const walkRoot = pinned ? root : narrowed;
    const walkCursor = (cursor: Cursor) => pinned ? { ...cursor, path: qualify(cursor.path) } : cursor;
    const walkResolve = (cursor: Cursor) => resolveOneDriveShortcutPath(walkRoot, walkCursor(cursor).path, token,
      signal, measured("child_resolve"), cursor.edge, pinned ? undefined : folderMemo, undefined, false, false, prefixIdentities);
    const permitted = (item: any, relative: string) => {
      if (!segment(item?.name) || !segment(item.id)) return false;
      const pin = root.shortcut_bindings?.find(binding => binding.path === qualify(relative));
      return item.remoteItem != null ? legacy : !pin;
    };
    const branchFailed = (cursor: Cursor, error: unknown) => {
      if (!cursor.edge?.remote) return disconnectedBranch(error);
      if (!disconnectedBranch(error)) return false;
      debug("stage=discovery resolution_failure=%d", 1);
      return true;
    };
    const enqueuePins = (pins: ShortcutBinding[], ancestors: string) => {
      if (filters.directOnly) return;
      for (const pin of pins) {
        if (!withinBounds(current, pin.path, 254)) continue;
        current.queue.push({ path: path ? pin.path.slice(path.length + 1) : pin.path, edge: { ...pinEdge(pin), ancestors } });
      }
    };
    const enqueueChild = (item: any, relative: string, parent: typeof target) => {
      try {
        const edge = childEdge(item, parent);
        if (edge.remote && parent.seen.has(edge.remote)) { current.incomplete = true; return; }
        current.queue.push({ path: relative, edge });
      } catch { current.incomplete = true; }
    };
    const accept = (item: any, relativePath: string, key: string, score?: number) => {
      if (!item.file || seen.has(key)) return;
      if (filters.fileName !== undefined && item.name.normalize("NFC").toLowerCase() !== filters.fileName) return;
      if (filters.fileExtensions && !filters.fileExtensions.some(ext => item.name.toLowerCase().endsWith("." + ext))) return;
      if (filters.fileExtension && !item.name.toLowerCase().endsWith("." + filters.fileExtension)) return;
      if (filters.modifiedAfter || filters.modifiedBefore) {
        const ms = Date.parse(item.lastModifiedDateTime);
        if (!Number.isFinite(ms)) { current.incomplete = true; return; }
        if ((filters.modifiedAfter && ms < Date.parse(filters.modifiedAfter)) ||
            (filters.modifiedBefore && ms >= Date.parse(filters.modifiedBefore))) return;
      }
      seen.add(key);
      filters.onFile?.(item, relativePath);
      items.push({ ...describe(root, item, relativePath),
        ...(score === undefined ? {} : discoveryEvidence(score, "live", filters)) });
    };
    const indexPage = async (scope: typeof target, scopePath: string, phase: "parent_index" | "child_index", next?: string,
      onHint?: (hit: NonNullable<Awaited<ReturnType<typeof verifyTargetHit>>>) => void) => {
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
        if (onHint && !filters.liveRank && (!segment(hit?.name) || !matches(hit.name, { ...search, mode: "filename_exact" }))) continue;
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
        if (onHint) {
          onHint(verified);
          if (items.length) return { hits, incomplete, next: undefined };
        } else hits.push(verified);
      }
      return { hits, incomplete, next: payload["@odata.nextLink"] === undefined ? undefined
        : canonicalProviderContinuation(payload["@odata.nextLink"], prefix, "invalid_provider_response") };
    };
    const commitPage = (page: Awaited<ReturnType<typeof indexPage>>) => {
      current.incomplete ||= page.incomplete;
      for (const hit of page.hits) accept(hit.metadata, hit.relativePath, hit.key);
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
            advanceLink(current, current.next);
          } catch (error) {
            if (signal?.aborted || graphHttpErrorStatus(error) !== 429) throw error;
            throttle(error);
            break;
          }
          current.indexDone = !current.next;
          current.childTurns = 0;
          if ((logical || search.mode === "full_text") && !filters.directOnly && current.fallbackPages === undefined) {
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
          // Honor both delays, even when the first child stops sequential consumption.
          for (const result of results) {
            if (result.status === "rejected" && graphHttpErrorStatus(result.reason) === 429) throttle(result.reason);
          }
          for (const [i, result] of results.entries()) {
            if (result.status === "rejected" && graphHttpErrorStatus(result.reason) === 429) break;
            if (items.length) break; // Preserve baseline page boundary and limit.
            const cursor = batch[i]!;
            if (result.status === "rejected" && !branchFailed(cursor, result.reason)) throw result.reason;
            current.queue.shift();
            if (result.status === "fulfilled") {
              const next = commitPage(result.value);
              advanceLink(cursor, next);
              if (!cursor.next && withinBounds(current, cursor.path, next ? 255 : 256))
                current.queue.push({ path: cursor.path, edge: cursor.edge, discover: true });
              if (next) current.queue.push({ ...cursor, next });
            } else current.incomplete = true;
            current.fallbackPages!++;
            current.childTurns = (current.childTurns ?? 0) + 1;
          }
          if (retryAfterMs !== undefined) break;
          continue;
        }
        const cursor = current.queue.shift()!;
        let scheduleDiscovery = false;
        try {
          if (cursor.discover) {
            const page = await children(walkRoot, walkCursor(cursor), token, 25, signal, measured("discover"), pinned ? undefined : folderMemo, prefixIdentities);
            const discovery = discover(walkRoot, walkCursor(cursor), page);
            current.incomplete ||= discovery.incomplete;
            enqueuePins(discovery.pins, page.target.route);
            for (const item of discovery.values) {
              const relative = [cursor.path, item?.name].filter(Boolean).join("/");
              if (!permitted(item, relative)) {
                current.incomplete = true;
                continue;
              }
              if (item.remoteItem?.file || (!item.folder && !item.remoteItem)) continue;
              const qualified = qualify(relative);
              if (!withinBounds(current, qualified, 254)) continue;
              enqueueChild(item, relative, page.target);
            }
            advanceLink(cursor, page.next);
            if (page.next) current.queue.push({ ...cursor, observed: discovery.observed, parent: page.prefix, next: page.next });
          } else {
            const scope = await walkResolve(cursor);
            if (!scope.metadata?.folder) throw new Error("not_folder");
            // A failed or paginated index request must not suppress discovery.
            scheduleDiscovery = !cursor.next;
            const next = commitPage(await indexPage(scope, qualify(cursor.path), "child_index", cursor.next));
            advanceLink(cursor, next);
            if (scheduleDiscovery && withinBounds(current, cursor.path, next ? 255 : 256))
              current.queue.push({ path: cursor.path, edge: cursor.edge, discover: true });
            if (next) current.queue.push({ ...cursor, next });
          }
        } catch (error) {
          if (signal?.aborted) throw error;
          if (graphHttpErrorStatus(error) === 429) {
            current.queue.unshift(cursor);
            throttle(error);
            break;
          }
          if (!branchFailed(cursor, error)) throw error;
          if (scheduleDiscovery) current.queue.push({ path: cursor.path, edge: cursor.edge, discover: true });
          current.incomplete = true;
        }
        current.fallbackPages = current.fallbackPages! + 1;
        current.childTurns = (current.childTurns ?? 0) + 1;
      }
    } else {
      // A single scoped index page is a hint, never a coverage proof. Resume
      // via the ordinary children queue, which tracks verified identities.
      const probe = filters.probeIndex && !saved;
      if (probe) {
        try {
          await indexPage(target, path, "parent_index", undefined, hit => {
            if (!filters.liveRank && !matches(hit.metadata.name, { ...search, mode: "filename_exact" })) return;
            let score: number | undefined;
            if (filters.liveRank) {
              const item = hit.metadata;
              const [ranked] = filenameIndex([{ identity: {drive:target.ref.drive,item:item.id},
                parent:{drive:target.ref.drive,item:item.parentReference.id}, kind:"file", aliases:[hit.relativePath],
                name:item.name, modifiedAt:Date.parse(item.lastModifiedDateTime), version:"" }])
                ("filename_ranked", search.query, path, filters, filters.liveRank.variants);
              if (!ranked) return;
              score = ranked.score;
            }
            accept(hit.metadata, hit.relativePath, hit.key, score);
          });
        } catch (error) {
          if (signal?.aborted) throw error;
          if (graphHttpErrorStatus(error) === 429) throttle(error);
          else if (!unavailableBranch(error) && !(error instanceof Error && error.message === "provider_unavailable")) throw error;
        }
      }
      for (let pages = probe ? 1 : 0; !retryAfterMs && !(probe && items.length) &&
          pages < 8 && current.queue.length && items.length < limit; pages++) {
        if (filters.liveRank && items.length) break;
        signal?.throwIfAborted();
        const cursor = current.queue.shift()!;
        let page;
        if (cursor.path) await filters.beforeListing?.(qualify(cursor.path));
        try { page = await children(walkRoot, walkCursor(cursor), token, 50, signal, measured("filename"), undefined, prefixIdentities); }
        catch (error) {
          if (!cursor.path || signal?.aborted || !branchFailed(cursor, error)) throw error;
          current.incomplete = true;
          continue;
        }
        const discovery = discover(walkRoot, walkCursor(cursor), page);
        current.incomplete ||= discovery.incomplete;
        // Rank a single bounded children page. Recompute on resume; retain
        // no hit metadata and never use an unresolved remote facet as a file.
        let values = discovery.values;
        const ranking = filters.liveRank;
        const scores = new Map<string, number>();
        if (ranking) {
          const rows = new Map<string, any>();
          const candidates = values.flatMap(item => {
            if (!item.file || item.folder || item.remoteItem != null || !segment(item.id)) return [];
            const alias = qualify([cursor.path, item.name].filter(Boolean).join("/"));
            if (!withinBounds(current, alias, Infinity)) return [];
            const modifiedAt = Date.parse(item.lastModifiedDateTime);
            if ((filters.modifiedAfter || filters.modifiedBefore) && !Number.isFinite(modifiedAt)) {
              current.incomplete = true;
              return [];
            }
            if (rows.has(alias)) throw Error("invalid_provider_response");
            rows.set(alias, item);
            return [{ identity: { drive: page.target.ref.drive, item: item.id },
              parent: { drive: page.target.ref.drive, item: page.target.ref.id },
              kind: "file" as const, aliases: [alias], name: item.name, modifiedAt, version: "" }];
          });
          const hits = filenameIndex(candidates)("filename_ranked", search.query, path, filters, ranking.variants);
          const order = createHash("sha256").update(JSON.stringify([
            values.map(item => [item.id, item.name]), hits.map(hit => [hit.path, hit.key, hit.score, hit.item.modifiedAt]),
          ])).digest("base64url");
          if (cursor.rankedOrder && order !== cursor.rankedOrder) throw Error("invalid_continuation");
          cursor.rankedOrder = order;
          values = [...values.filter(item => !item.file && !item.remoteItem?.file), ...hits.map(hit => {
            scores.set(hit.path, hit.score);
            return rows.get(hit.path);
          })];
        }
        let i = cursor.offset ?? 0;
        for (; i < values.length && (ranking || items.length < limit); i++) {
          const item = values[i];
          const relative = [cursor.path, item?.name].filter(Boolean).join("/");
          if (!permitted(item, relative)) { current.incomplete = true; continue; }
          const qualified = qualify(relative);
          if (!withinBounds(current, qualified, Infinity)) continue;
          if (!item.remoteItem?.file && (item.folder || item.remoteItem) && !filters.directOnly) {
            if (withinBounds(current, qualified, 255)) enqueueChild(item, relative, page.target);
          }
          if (ranking) {
            const score = scores.get(qualified);
            if (score === undefined || !item.file || item.remoteItem != null) continue;
            const key = itemPath({ drive: page.target.ref.drive, id: item.id });
            if (seen.has(key)) continue;
            const fresh = await resolveOneDriveShortcutPath(root, qualified, token, signal,
              measured("hit_verify"), childEdge(item, page.target));
            if (fresh.pathname !== key || fresh.canonicalName !== item.name || !fresh.metadata.file ||
                fresh.metadata.folder || fresh.metadata.parentReference.id !== page.target.ref.id ||
                fresh.metadata.lastModifiedDateTime !== item.lastModifiedDateTime) throw Error("invalid_provider_response");
            // A ranked offset reveals a further candidate; verify it first.
            if (items.length >= limit) break;
            accept(fresh.metadata, qualified, key, score);
            continue;
          }
          if (!matches(item.name, search)) continue;
          if (!item.remoteItem) accept(item, qualified, itemPath({ drive: page.target.ref.drive, id: item.id }));
          else if (item.remoteItem.file) {
            try {
              const file = await resolveOneDriveShortcutPath(root, qualified, token, signal, measured("filename"), childEdge(item, page.target));
              accept(file.metadata, qualified, file.pathname);
            } catch (error) {
              if (signal?.aborted || !disconnectedBranch(error)) throw error;
              current.incomplete = true;
            }
          }
        }
        if (i < values.length) current.queue.unshift({ ...cursor, parent: page.prefix, offset: i });
        else {
          enqueuePins(discovery.pins, page.target.route);
          advanceLink(cursor, page.next);
          delete cursor.rankedOrder;
          if (page.next) current.queue.push({ ...cursor, observed: discovery.observed, parent: page.prefix, next: page.next, offset: 0 });
        }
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
      : current.incomplete ? current.terminal ?? "coverage_gap"
      : undefined;
    const resumable = pending && !terminalReason;
    const complete = !resumable && !terminalReason;
    return { items, match_basis: indexed ? "provider_index" : "filename",
      ...(indexed && pinned && !seen.size ? { completeness: "unknown" } : {}),
      truncated: resumable, scan_complete: complete, match_satisfied: seen.size > 0,
      coverage: { relative_path: path, includes_descendants: !filters.directOnly, status: complete ? "complete" : "partial",
        ...(terminalReason ? { terminal_reason: terminalReason } : {}) },
      ...(retryAfterMs !== undefined ? { retry_after_ms: retryAfterMs } : {}),
      ...(resumable ? { continuationState: current, ...(indexed || retryAfterMs !== undefined ? { continuation_reason: stopReason } : {}) } : {}) };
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

// Resolve only inside the granted namespace. Never delete an alias, its
// mounted root or an ancestor containing another mounted boundary.
export async function inspectDelete(root: AllowedRoot, path: string, folder: boolean, token: string, signal?: AbortSignal) {
  if (!path || root.shortcut_bindings?.some(pin => pin.path === path || pin.path.startsWith(path + "/")))
    throw Error("access_denied");
  const pins = root.shortcut_bindings ?? [];
  if (new Set(pins.map(pin => pin.path.normalize("NFC").toLowerCase())).size !== pins.length)
    throw Error("access_denied_ambiguous_shortcut_binding");
  const target = await resolveOneDriveShortcutPath({ ...root, shortcut_bindings: pins },
    path, token, signal, fetch, undefined, undefined, undefined, true, true);
  const item = target.metadata;
  if (folder ? !item.folder || item.file : !item.file || item.folder) throw Error("access_denied");
  const version = (value: any) => {
    if (typeof value !== "string" || !value.trim() || /[*\r\n]/.test(value)) throw Error("invalid_provider_response");
    return value;
  };
  const eTag = version(item.eTag);
  const rows: string[] = [];
  const seen = new Set(target.seen);
  const queue = folder ? [item] : [];
  for (const parent of queue) {
    const prefix = itemPath({ drive: target.ref.drive, id: parent.id }) + "/children";
    let next = prefix + "?$top=200&$select=" + ITEM_METADATA_SELECT;
    let count = 0;
    const pages = new Set<string>();
    while (next) {
      if (pages.has(next) || pages.size >= 100) throw Error("invalid_provider_response");
      pages.add(next);
      const page = await graphRequest(token, next, { signal });
      if (!Array.isArray(page?.value)) throw Error("invalid_provider_response");
      for (const child of page.value) {
        if (!segment(child?.name) || child.remoteItem != null || child.package != null ||
            !!child.file === !!child.folder || child.parentReference?.id !== parent.id ||
            child.parentReference.driveId !== target.ref.drive) throw Error("access_denied");
        const identity = itemPath({ drive: target.ref.drive, id: child.id });
        if (seen.has(identity) || rows.length >= 10000) throw Error("invalid_provider_response");
        seen.add(identity);
        rows.push(JSON.stringify([parent.id, child.id, child.name, !!child.folder, version(child.eTag)]));
        if (child.folder) queue.push(child);
        count++;
      }
      next = page["@odata.nextLink"] == null ? "" : canonicalProviderContinuation(page["@odata.nextLink"], prefix);
    }
    if (parent.folder.childCount !== count) throw Error("invalid_provider_response");
  }
  return { pathname: target.pathname, route: target.route, eTag, descendants: rows.length,
    digest: createHash("sha256").update(JSON.stringify(rows.sort())).digest("hex") };
}
