import type { DatabaseSync } from "node:sqlite";

import { MAIL_ASSIGNMENT_CRON_KEY } from "./mail-assignment-cron-payload.js";

type Intent = { declarationKey: string; agentId: string; intervalMs: number };
type Binding = Intent & { id: string };

/** A reservation survives crashes, including the gap between Core add and
 * saving its receipt. A pending row is deliberately not recoverable by name. */
export function createMailAssignmentCronStore(db: DatabaseSync) {
  db.exec(`CREATE TABLE IF NOT EXISTS assignment_cron_binding (
    declaration_key TEXT PRIMARY KEY NOT NULL CHECK(declaration_key = '${MAIL_ASSIGNMENT_CRON_KEY}'),
    agent_id TEXT NOT NULL,
    interval_ms INTEGER NOT NULL CHECK(interval_ms > 0),
    core_job_id TEXT UNIQUE
  ) STRICT`);
  const reserve = db.prepare(`INSERT INTO assignment_cron_binding
    (declaration_key, agent_id, interval_ms) VALUES (?, ?, ?)
    ON CONFLICT(declaration_key) DO NOTHING`);
  const save = db.prepare(`UPDATE assignment_cron_binding SET core_job_id = ?
    WHERE declaration_key = ? AND agent_id = ? AND interval_ms = ? AND core_job_id IS NULL`);
  return {
    reserveReplacement(intent: Intent, previousId: string) {
      return db.prepare(`UPDATE assignment_cron_binding SET core_job_id = NULL
        WHERE declaration_key = ? AND agent_id = ? AND interval_ms = ? AND core_job_id = ?`)
        .run(intent.declarationKey, intent.agentId, intent.intervalMs, previousId).changes === 1;
    },
    reserveOnce(intent: Intent) {
      if (intent.declarationKey !== MAIL_ASSIGNMENT_CRON_KEY) return false;
      return reserve.run(intent.declarationKey, intent.agentId, intent.intervalMs).changes === 1;
    },
    saveVerified(binding: Binding) {
      if (binding.declarationKey !== MAIL_ASSIGNMENT_CRON_KEY) return false;
      return save.run(binding.id, binding.declarationKey, binding.agentId, binding.intervalMs).changes === 1;
    },
    read: readMailAssignmentCronBinding.bind(null, db),
  };
}

export function readMailAssignmentCronBinding(db: DatabaseSync, declarationKey: string) {
  const read = db.prepare(`SELECT agent_id AS agentId, interval_ms AS intervalMs, core_job_id AS id
    FROM assignment_cron_binding WHERE declaration_key = ?`);
      const row = read.get(declarationKey) as { agentId: string; intervalMs: number; id: string | null } | undefined;
      if (!row) return { kind: "absent" } as const;
      if (row.id === null) return { kind: "pending" } as const;
      return { kind: "verified", binding: { declarationKey, ...row, id: row.id } } as const;
}
