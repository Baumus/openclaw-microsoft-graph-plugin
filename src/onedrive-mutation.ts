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
    throw Error("ambiguous_shortcut_binding");
  const target = await resolveOneDriveShortcutPath({ ...root, shortcut_bindings: pins }, path,
    token, signal, fetchFn, undefined, undefined, undefined, true);
  const { metadata, ref, pathname, route } = target;
  if (kind === "folder" && !metadata.folder) throw Error("not_folder");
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
  if (source && destination && source.ref.drive !== destination.ref.drive) throw Error("invalid_destination");
  if (source && destination?.route && destination.metadata.folder &&
      (sourcePath === destinationPath || destinationPath?.startsWith(sourcePath + "/") || source.pathname === destination.pathname))
    throw Error("invalid_destination");
  const identity = JSON.stringify([source?.route, source?.pathname, source?.eTag, destination?.route, destination?.pathname]);
  return { source, destination, identity };
}
