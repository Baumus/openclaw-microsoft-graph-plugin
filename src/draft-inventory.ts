import { isDeepStrictEqual } from "node:util";

type Entry = Record<string, unknown> & { id: string };
export function draftInventory(rows: unknown[]): ReadonlyMap<string, Entry> {
  const inventory = new Map<string, Entry>();
  for (const row of rows) {
    const item = row as Entry;
    if (!item || typeof item.id !== "string" || !item.id.trim() || inventory.has(item.id))
      throw new Error("invalid_provider_response");
    inventory.set(item.id, item);
  }
  return inventory;
}

export function withoutDraftFile(inventory: ReadonlyMap<string, Entry>, id: string) {
  const target = inventory.get(id);
  if (!target) throw new Error("attachment_not_found");
  if (target["@odata.type"] !== "#microsoft.graph.fileAttachment" ||
      target.isInline !== false || target.contentId || target.contentLocation)
    throw new Error("protected_attachment");
  const remaining = new Map(inventory);
  remaining.delete(id);
  return remaining;
}

export function verifyDraftInventory(expected: ReadonlyMap<string, Entry>, actual: ReadonlyMap<string, Entry>) {
  if (!isDeepStrictEqual(expected, actual)) throw new Error("attachment_inventory_changed");
}
