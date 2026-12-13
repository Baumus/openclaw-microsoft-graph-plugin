import type { runMailAssignmentCycle } from "./mail-assignment-wake.js";

type Binding = Parameters<typeof runMailAssignmentCycle>[1];
type Target = Binding["target"];
type AdmissionHost = {
  admit(input: { id: string; agentId: string; sessionKey: string; toolName: string }): Promise<{
    recoverable: boolean;
    target: Target;
  }>;
};

/** Called only inside the live activation tool invocation. Never persist an
 * unrecoverable or changed host target as an active background assignment. */
export async function acquireOutlookAssignmentAdmission(
  host: AdmissionHost,
  binding: Binding,
  activationToolName: string,
  assertCurrent: () => void,
): Promise<Binding | undefined> {
  const snapshot = { ...binding, target: { ...binding.target } };
  const expected = snapshot.target;
  assertCurrent();
  const admitted = await host.admit({
    id: snapshot.id, agentId: expected.agentId, sessionKey: expected.sessionKey, toolName: activationToolName,
  });
  assertCurrent();
  if (!admitted.recoverable || expected.agentId !== admitted.target.agentId ||
      expected.sessionKey !== admitted.target.sessionKey || expected.sessionId !== admitted.target.sessionId ||
      expected.lifecycleRevision !== admitted.target.lifecycleRevision) return undefined;
  return snapshot;
}

export function ensureOutlookAssignmentPauseTable(db: import("node:sqlite").DatabaseSync) {
  db.exec(`CREATE TABLE IF NOT EXISTS assignment_pause (
    assignment_id TEXT PRIMARY KEY NOT NULL,
    paused INTEGER NOT NULL CHECK(paused IN (0, 1)),
    epoch INTEGER NOT NULL CHECK(epoch > 0)
  ) STRICT`);
}

/** These are references, not grants; the runtime must still borrow the
 * admission from Core and check Graph policy before any provider effect. */
export function createOutlookAdmissionRegistry(db: import("node:sqlite").DatabaseSync) {
  db.exec(`CREATE TABLE IF NOT EXISTS assignment_admission (
    assignment_id TEXT PRIMARY KEY NOT NULL, admission_id TEXT UNIQUE NOT NULL,
    binding TEXT NOT NULL, revoked INTEGER NOT NULL DEFAULT 0 CHECK(revoked IN (0, 1))
  ) STRICT`);
  ensureOutlookAssignmentPauseTable(db);
  const pauseState = db.prepare("SELECT paused, epoch FROM assignment_pause WHERE assignment_id = ?");
  const add = db.prepare("INSERT INTO assignment_admission (assignment_id, admission_id, binding) VALUES (?, ?, ?)");
  const revoke = db.prepare("UPDATE assignment_admission SET revoked = 1, binding = '{}' WHERE assignment_id = ? AND admission_id = ? AND revoked = 0");
  const read = db.prepare("SELECT admission_id, binding FROM assignment_admission WHERE assignment_id = ? AND revoked = 0");
  const authorizedPause = db.prepare(`
    INSERT INTO assignment_pause
      SELECT assignment_id, ?, 1 FROM assignment_admission
      WHERE assignment_id = ? AND admission_id = ? AND revoked = 0
    ON CONFLICT(assignment_id) DO UPDATE SET paused = excluded.paused, epoch = epoch + 1
    WHERE paused <> excluded.paused
  `);
  return {
    add(binding: Binding) {
      add.run(binding.assignmentId, binding.id, JSON.stringify(binding));
    },
    revoke(assignmentId: string, admissionId: string) {
      return revoke.run(assignmentId, admissionId).changes === 1;
    },
    // Only the owner-verified caller may change intent; this cannot create or
    // renew an admission. A new epoch permanently invalidates earlier borrows.
    setPaused(assignmentId: string, admissionId: string, paused: boolean) {
      return authorizedPause.run(Number(paused), assignmentId, admissionId).changes === 1;
    },
    borrow(assignmentId: string, includePaused = false) {
      const row = read.get(assignmentId);
      if (typeof row?.binding !== "string") return undefined;
      const serialized = row.binding;
      const binding = JSON.parse(serialized) as Binding;
      const pause = pauseState.get(assignmentId);
      const paused = pause?.paused === 1;
      if (binding.assignmentId !== assignmentId || binding.id !== row.admission_id || (paused && !includePaused)) return undefined;
      return {
        binding,
        paused,
        epoch: Number(pause?.epoch ?? 0),
        assertCurrent() {
          if (read.get(assignmentId)?.binding !== serialized) throw Error("outlook_assignment_admission_retired");
          if (pauseState.get(assignmentId)?.epoch !== pause?.epoch) throw Error("outlook_assignment_intent_changed");
        },
      };
    },
  };
}
