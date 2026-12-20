import { driveCreateFolder, driveMetadataUpdate, graphRequest, safeDriveItem, safeId, validateDriveFolderInput } from "./graph.js";
import { resolveOneDriveShortcutPath } from "./onedrive-shortcuts.js";
import { normalizeRelativePath, type AllowedRoot } from "./policy.js";

// Mutation-only resolution. Do not change legacy read, upload, update or delete semantics.
export async function resolveMutationRoute(root: AllowedRoot, relative: string, kind: "folder" | "item",
  token: string, signal?: AbortSignal, fetchFn: typeof fetch = fetch) {
  const path = normalizeRelativePath(relative);
  const pins = root.shortcut_bindings ?? [];
  if (kind === "item" && (!path || pins.some(pin => pin.path === path || pin.path.startsWith(path + "/"))))
    throw Error("access_denied");
  if (new Set(pins.map(pin => pin.path.normalize("NFC").toLowerCase())).size !== pins.length)
    throw Error("access_denied_ambiguous_shortcut_binding");
  const target = await resolveOneDriveShortcutPath({ ...root, shortcut_bindings: pins }, path,
    token, signal, fetchFn, undefined, undefined, undefined, true);
  const { metadata, ref, pathname, route } = target;
  if (kind === "folder" && !metadata.folder) throw Error("invalid_destination_not_folder");
  const eTag = metadata.eTag;
  if (kind === "item" && (typeof eTag !== "string" || !eTag.trim() || eTag.trim() === "*" || /[\r\n]/.test(eTag)))
    throw Error("invalid_provider_response");
  return { ref, pathname, route, eTag: kind === "item" ? eTag as string : "", metadata };
}

export async function planMutation(root: AllowedRoot, sourcePath: string | undefined, destinationPath: string | undefined,
  token: string, signal?: AbortSignal, fetchFn: typeof fetch = fetch) {
  const source = sourcePath === undefined ? undefined : await resolveMutationRoute(root, sourcePath, "item", token, signal, fetchFn);
  const destination = destinationPath === undefined ? undefined : await resolveMutationRoute(root, destinationPath, "folder", token, signal, fetchFn);
  if (!source && !destination) throw Error("invalid_destination");
  if (source && destination && source.ref.drive !== destination.ref.drive) throw Error("invalid_destination_cross_drive");
  if (source && destination?.route && destination.metadata.folder &&
      (sourcePath === destinationPath || destinationPath?.startsWith(sourcePath + "/") || source.pathname === destination.pathname))
    throw Error("invalid_destination");
  const identity = JSON.stringify([source?.route, source?.pathname, source?.eTag, destination?.route, destination?.pathname]);
  return { source, destination, identity };
}


type Route = Awaited<ReturnType<typeof resolveMutationRoute>>;
export async function inspectChild(parent: Pick<Route,"pathname"|"ref">, name: string, token: string,
  signal?: AbortSignal, fetchFn: typeof fetch = fetch) {
  validateDriveFolderInput(name);
  try {
    const child = await graphRequest(token, parent.pathname + ":/" + encodeURIComponent(name) +
      ":?$select=id,name,parentReference,folder,file,remoteItem,eTag", {signal}, fetchFn);
    if (!child || child.parentReference?.driveId !== parent.ref.drive || child.parentReference.id !== parent.ref.id ||
        child.name !== name || child.remoteItem != null || Boolean(child.folder) === Boolean(child.file) ||
        typeof child.id !== "string" || !child.id || child.id === parent.ref.id) throw Error("invalid_provider_response");
    safeId(child.id);
    return child;
  } catch (error) {
    if ((error as {providerStatus?: number})?.providerStatus === 404) return undefined;
    throw error;
  }
}

export async function createVerifiedFolder(root: AllowedRoot, parentPath: string, parent: Route, name: string,
  conflict: "fail" | "rename", token: string, signal?: AbortSignal, fetchFn: typeof fetch = fetch) {
  validateDriveFolderInput(name);
  if (conflict !== "fail" && conflict !== "rename") throw Error("invalid_conflict_behavior");
  const child = (actual: string) => inspectChild(parent, actual, token, signal, fetchFn);
  const existing = (item: any) => {
    throw Object.assign(Error(item.folder ? "item_folder_exists" : "item_file_conflict"), {providerStatus:409});
  };
  if (conflict === "fail") {
    const found = await child(name);
    if (found) existing(found);
  }
  let receipt;
  try {
    receipt = await driveCreateFolder(root, parentPath, name, conflict, token, signal, fetchFn, parent.pathname);
  } catch (error) {
    const status = (error as {providerStatus?: number})?.providerStatus;
    if (status === 409) {
      const current = await child(name).catch(() => undefined);
      if (current && conflict === "fail") existing(current);
      throw Object.assign(Error("item_conflict_unresolved"), {providerStatus:409});
    }
    if (status && status < 500 && status !== 408) throw error;
    const observed = conflict === "fail" && !signal?.aborted ? await child(name).catch(() => undefined) : undefined;
    throw Error(observed?.folder ? "item_folder_observed_after_uncertain_write" : "item_write_uncertain");
  }
  const actual = receipt.item.name;
  if (actual && receipt.item.id && (conflict === "rename" || actual === name)) {
    const observed = await child(actual).catch(() => undefined);
    if (observed?.folder && observed.id === receipt.item.id)
      return { ok:true, operation:"create_folder", verified:true, created:true,
        relative_path:[parentPath,actual].filter(Boolean).join("/"), item:safeDriveItem(root,observed) };
  }
  // HTTP acceptance is not verification. Never expose an unrelated response item.
  return { ok:true, operation:"create_folder", verified:false, incomplete:true, appliedButUnverified:true,
    outcome:"applied_with_warning", warning:"item_folder_readback_failed" };
}

export async function moveVerified(root: AllowedRoot, path: string, source: Route, destination: Route | undefined,
  changes: Parameters<typeof driveMetadataUpdate>[3], token: string, signal?: AbortSignal, fetchFn: typeof fetch = fetch) {
  const name = changes.name ?? source.metadata.name;
  validateDriveFolderInput(name);
  if (destination && source.ref.drive !== destination.ref.drive) throw Error("invalid_destination_cross_drive");
  const originalParent = source.metadata.parentReference;
  const parent = destination ?? {
    pathname: "/drives/" + safeId(source.ref.drive) + "/items/" + safeId(originalParent.id),
    ref: {drive:source.ref.drive,id:originalParent.id},
  };
  const finalPath = [changes.destinationRelativePath ?? path.split("/").slice(0,-1).join("/"),name].filter(Boolean).join("/");
  if (root.shortcut_bindings?.some(pin => pin.path === finalPath || pin.path.startsWith(finalPath+"/")))
    throw Error("access_denied");
  const same = originalParent.id === parent.ref.id && name === source.metadata.name;
  if (same && changes.description === undefined && changes.fileSystemInfo === undefined)
    return {ok:true, operation:"metadata_update", verified:true, noOp:true, relative_path:finalPath, item:safeDriveItem(root,source.metadata)};
  const read = () => inspectChild(parent,name,token,signal,fetchFn);
  if (!same && await read()) throw Object.assign(Error("item_name_conflict"), {providerStatus:409});
  let receipt;
  try {
    receipt = await driveMetadataUpdate(root,path,token,changes,signal,fetchFn,{...source,destinationId:destination?.ref.id});
  } catch (error) {
    const status = (error as {providerStatus?: number})?.providerStatus;
    if (status === 412) throw Object.assign(Error("item_version_changed"),{providerStatus:412});
    if (status && status < 500 && status !== 408) throw error;
    const observed = !signal?.aborted ? await read().catch(()=>undefined) : undefined;
    throw Error(observed?.id === source.ref.id ? "item_move_observed_after_uncertain_write" : "item_write_uncertain");
  }
  const current = await read().catch(()=>undefined);
  if (receipt.item.id === source.ref.id && current?.id === source.ref.id &&
      Boolean(current.file) === Boolean(source.metadata.file) && Boolean(current.folder) === Boolean(source.metadata.folder))
    return {ok:true,operation:"metadata_update",verified:true,relative_path:finalPath,item:safeDriveItem(root,current)};
  return {ok:true,operation:"metadata_update",verified:false,incomplete:true,appliedButUnverified:true,
    outcome:"applied_with_warning",warning:"item_move_readback_failed"};
}

import { createHash } from "node:crypto";

export function moveFingerprint(identity: string) {
  return createHash("sha256").update(identity).digest("hex");
}

export async function previewMoves(root: AllowedRoot, sources: string[], directory: string,
  token: string, signal?: AbortSignal, fetchFn: typeof fetch = fetch) {
  if (!Array.isArray(sources) || !sources.length || sources.length > 4) throw Error("invalid_destination");
  const paths = sources.map(path => normalizeRelativePath(path));
  const rows = [];
  const names = paths.map(path => path.split("/").at(-1)!);
  const keys = names.map(name => name.normalize("NFC").toLowerCase());
  for (const [i,path] of paths.entries()) {
    const name = names[i]!;
    const target = [directory,name].filter(Boolean).join("/");
    const duplicate = keys.indexOf(keys[i]!) !== keys.lastIndexOf(keys[i]!);
    const plan = await planMutation(root,path,directory,token,signal,fetchFn);
    if (!plan.source || !plan.destination || plan.source.metadata.name !== name ||
        Boolean(plan.source.metadata.file) === Boolean(plan.source.metadata.folder) ||
        (plan.source.metadata.folder && paths.length !== 1))
      throw Error("invalid_destination");
    const collision = Boolean(await inspectChild(plan.destination,name,token,signal,fetchFn));
    const reserved = Boolean(root.shortcut_bindings?.some(pin => pin.path === target || pin.path.startsWith(target+"/")));
    rows.push({relativePath:path,destinationRelativePath:directory,target,duplicate,collision,reserved,
      expectedMove:moveFingerprint(plan.identity)});
  }
  const blocked = rows.some(row => row.duplicate || row.collision || row.reserved);
  return {ok:true,preview:true,blocked,rows:blocked ? rows.map(({expectedMove,...row})=>row) : rows};
}
