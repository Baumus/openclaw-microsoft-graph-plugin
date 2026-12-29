// Synthetic Graph children responses only. No policy, catalog or search code.
export type Identity = { driveId: string; itemId: string };
export type OracleRow = Identity & { path: string };
type Item = {
  id: string;
  name: string;
  parentReference: { driveId: string; id: string };
  file?: {};
  folder?: {};
  remoteItem?: { id: string; parentReference: { driveId: string }; folder: {} };
};
export type ChildrenPage = { value: Item[]; "@odata.nextLink"?: string };
export type Snapshot = "initial" | "retarget" | "move" | "remove";

export function childrenUrl({ driveId, itemId }: Identity) {
  return `https://graph.microsoft.com/v1.0/drives/${driveId}/items/${itemId}/children`;
}

// Count refers to initial direct shortcuts. Link 1 aliases Link 0. Changes
// are independent alternatives to initial, not cumulative updates.
export function connectionCatalogOracle(count: number, snapshot: Snapshot = "initial", cycles = false) {
  if (!Number.isSafeInteger(count) || count < 0) throw new RangeError("Invalid shortcut count");
  const root = { driveId: "home", itemId: "anchor" };
  const local = { driveId: "home", itemId: "local" };
  const pages = new Map<string, ChildrenPage>();

  function list(parent: Identity, children: Omit<Item, "parentReference">[]) {
    const url = childrenUrl(parent);
    const link = (offset: number) => offset ? url + "?$skiptoken=cursor-" + offset : url;
    for (let i = 0; i < children.length || i === 0; i += 4) {
      const value = children.slice(i, i + 4).map(child => ({
        ...child, parentReference: { driveId: parent.driveId, id: parent.itemId },
      }));
      pages.set(link(i), i + 4 < children.length ? { value, "@odata.nextLink": link(i + 4) } : { value });
    }
  }

  function shortcut(id: string, name: string, target: Identity) {
    return { id, name, remoteItem: {
      id: target.itemId, parentReference: { driveId: target.driveId }, folder: {},
    } };
  }
  const common = { id: "shared-id", name: "Common.txt", file: {} };
  const direct: Omit<Item, "parentReference">[] = [{ id: local.itemId, name: "Local", folder: {} }];
  const moved: Omit<Item, "parentReference">[] = [common];
  for (let i = 0; i < count; i++) {
    const last = i === count - 1;
    if (last && snapshot === "remove") continue;
    const driveId = last && snapshot === "retarget" ? "replacement" : "site-" + (i === 1 ? 0 : i);
    const target = { driveId, itemId: "folder" };
    const source = shortcut("link-" + i, "Link " + i, target);
    (last && snapshot === "move" ? moved : direct).push(source);
    if (pages.has(childrenUrl(target))) continue;

    const deep = { driveId: "deep-" + driveId, itemId: "folder" };
    list(target, [common, shortcut("nested", "Nested", deep)]);
    list(deep, [
      ...(cycles ? [shortcut("back", "Back", target)] : []),
      ...Array.from({ length: 4 }, (_, n) => ({ id: "file-" + n, name: "Note-" + n + ".txt", file: {} })),
      { id: "hit", name: "Needle-" + driveId + ".txt", file: {} },
    ]);
  }
  list(root, direct);
  list(local, moved);
  return { root, pages };
}

// Exhaust all continuations per logical route. Only ancestors cut a cycle:
// a global visited set would silently drop a second alias of a physical file.
export function referenceFiles(root: Identity, pages: ReadonlyMap<string, ChildrenPage>): OracleRow[] {
  const files: OracleRow[] = [];
  const ancestors = new Set<string>();
  function visit(parent: Identity, prefix: string) {
    const start = childrenUrl(parent);
    if (ancestors.has(start)) return;
    ancestors.add(start);
    const seen = new Set<string>();
    let url: string | undefined = start;
    while (url) {
      const page: ChildrenPage | undefined = pages.get(url);
      if (!page || seen.has(url)) throw new Error("Missing or repeated children page: " + url);
      seen.add(url);
      for (const item of page.value) {
        const path = prefix + item.name;
        const physical = item.remoteItem ?? item;
        const identity = { driveId: physical.parentReference.driveId, itemId: physical.id };
        if (physical.folder) visit(identity, path + "/");
        else files.push({ ...identity, path });
      }
      url = page["@odata.nextLink"];
    }
    ancestors.delete(start);
  }
  visit(root, "");
  return files;
}
