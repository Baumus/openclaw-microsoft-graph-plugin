import type { DatabaseSync } from "node:sqlite";
import { ensureOutlookAssignmentPauseTable } from "./mail-assignment-admission.js";

/** Scheduling metadata only. A cadence reservation never grants access;
 * the dispatcher must recheck the current assignment before doing work. */
export function createMailAssignmentDueStore(db: DatabaseSync) {
  db.exec(`CREATE TABLE IF NOT EXISTS assignment_due (
    id TEXT NOT NULL PRIMARY KEY, due_ms INTEGER NOT NULL,
    interval_ms INTEGER NOT NULL CHECK(interval_ms > 0)
  ) STRICT`);
  ensureOutlookAssignmentPauseTable(db);
  const add = db.prepare("INSERT INTO assignment_due VALUES (?, ?, ?) ON CONFLICT(id) DO NOTHING");
  const remove = db.prepare("DELETE FROM assignment_due WHERE id = ?");
  const take = db.prepare(`UPDATE assignment_due SET due_ms = ? + interval_ms WHERE id IN (
    SELECT id FROM assignment_due WHERE due_ms <= ? AND NOT EXISTS (
      SELECT 1 FROM assignment_pause WHERE assignment_id = id AND paused = 1
    ) ORDER BY due_ms, id LIMIT ?
  ) RETURNING id`);
  return {
    add(id: string, dueMs: number, intervalMs: number) {
      if (!id || !Number.isSafeInteger(dueMs) || dueMs < 0 ||
          !Number.isSafeInteger(intervalMs) || intervalMs <= 0 || intervalMs > 86_400_000) {
        throw Error("invalid_assignment_cadence");
      }
      return add.run(id, dueMs, intervalMs).changes === 1;
    },
    remove(id: string) { remove.run(id); },
    takeDue(nowMs: number, limit: number) {
      if (!Number.isSafeInteger(nowMs) || nowMs < 0 || nowMs > Number.MAX_SAFE_INTEGER - 86_400_000 ||
          !Number.isInteger(limit) || limit < 1 || limit > 8) throw Error("invalid_assignment_tick_bound");
      return take.all(nowMs, nowMs, limit).map(row => String(row.id));
    },
  };
}
