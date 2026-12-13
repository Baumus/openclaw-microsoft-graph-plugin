import type { DatabaseSync } from "node:sqlite";

// Service and management share a handle, but not necessarily a store instance.
// Only live cycles are tracked; the persisted admission epoch guards new ones.
const active = new WeakMap<DatabaseSync, Map<string, Set<AbortController>>>();

export function trackAssignmentWork(db: DatabaseSync, id: string) {
  const assignments = active.get(db) ?? new Map<string, Set<AbortController>>();
  active.set(db, assignments);
  const cycles = assignments.get(id) ?? new Set<AbortController>();
  assignments.set(id, cycles);
  const controller = new AbortController();
  cycles.add(controller);
  return {
    signal: controller.signal,
    release() {
      cycles.delete(controller);
      if (!cycles.size && assignments.get(id) === cycles) assignments.delete(id);
    },
  };
}

export function abortAssignmentWork(db: DatabaseSync, id: string) {
  const assignments = active.get(db);
  const cycles = assignments?.get(id);
  if (!assignments || !cycles) return;
  // Detach before notifying listeners: a later borrow has a separate lifetime.
  assignments.delete(id);
  for (const controller of cycles) controller.abort();
}
