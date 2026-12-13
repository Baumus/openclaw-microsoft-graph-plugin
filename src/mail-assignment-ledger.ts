import { createHash, randomUUID } from "node:crypto";
import type { DatabaseSync } from "node:sqlite";
import { loseMailAssignmentCheckpoint, planMailAssignmentRound, type MailAssignmentDeltaRound, type MailAssignmentSync } from "./mail-assignment-reconcile.js";

type LedgerRow = { revision: number; checkpoint: string | null; possible_gap: number };
function syncOf(row: LedgerRow): MailAssignmentSync {
  const possibleGap = row.possible_gap === 1;
  return row.checkpoint === null ? { kind: "baseline", possibleGap }
    : { kind: "tracking", checkpoint: row.checkpoint, possibleGap };
}

/**
 * The caller owns a dedicated private database and maps IDs to immutable
 * assignment bindings. This ledger never admits work or authorizes an effect.
 */
export function createMailAssignmentLedger(db: DatabaseSync, now: () => number = Date.now) {
  // Receipts outlive transient content. Migrate the original result FK once,
  // preserving uncertain attempts; undated legacy results expire immediately.
  db.exec("PRAGMA secure_delete = ON");
  const migrateIds = !db.prepare("SELECT 1 FROM sqlite_master WHERE type='table' AND name='assignment_raw_age'").get();
  const legacy = db.prepare("PRAGMA foreign_key_list(assignment_delivery)").all().some(row => row.table === "assignment_result");
  if (legacy) db.exec("BEGIN IMMEDIATE; ALTER TABLE assignment_delivery RENAME TO assignment_delivery_legacy;");
  db.exec(`
    CREATE TABLE IF NOT EXISTS assignment_delta (
      id TEXT PRIMARY KEY NOT NULL,
      revision INTEGER NOT NULL DEFAULT 0,
      checkpoint TEXT,
      possible_gap INTEGER NOT NULL DEFAULT 0 CHECK (possible_gap IN (0, 1))
    ) STRICT;
    CREATE TABLE IF NOT EXISTS assignment_poll_status (
      assignment_id TEXT PRIMARY KEY NOT NULL REFERENCES assignment_delta(id),
      last_successful_check_ms INTEGER NOT NULL
    ) STRICT;
    CREATE TABLE IF NOT EXISTS assignment_poll_interruption (
      assignment_id TEXT PRIMARY KEY NOT NULL REFERENCES assignment_delta(id)
    ) STRICT;
    CREATE TABLE IF NOT EXISTS assignment_candidate (
      assignment_id TEXT NOT NULL REFERENCES assignment_delta(id),
      message_id TEXT NOT NULL,
      PRIMARY KEY (assignment_id, message_id)
    ) STRICT;
    CREATE TABLE IF NOT EXISTS assignment_processing (
      assignment_id TEXT NOT NULL,
      message_id TEXT NOT NULL,
      claim TEXT NOT NULL,
      outcome TEXT CHECK (outcome IN ('processed', 'skipped', 'indeterminate')),
      PRIMARY KEY (assignment_id, message_id),
      FOREIGN KEY (assignment_id, message_id) REFERENCES assignment_candidate(assignment_id, message_id)
    ) STRICT;
    CREATE TABLE IF NOT EXISTS assignment_result (
      assignment_id TEXT NOT NULL,
      message_id TEXT NOT NULL,
      analysis TEXT NOT NULL,
      PRIMARY KEY (assignment_id, message_id),
      FOREIGN KEY (assignment_id, message_id) REFERENCES assignment_processing(assignment_id, message_id)
    ) STRICT;
    CREATE TABLE IF NOT EXISTS assignment_delivery (
      assignment_id TEXT NOT NULL,
      message_id TEXT NOT NULL,
      attempt_id TEXT NOT NULL,
      delivered INTEGER NOT NULL DEFAULT 0 CHECK(delivered IN (0, 1)),
      PRIMARY KEY (assignment_id, message_id),
      FOREIGN KEY (assignment_id, message_id) REFERENCES assignment_processing(assignment_id, message_id)
    ) STRICT;
    CREATE TABLE IF NOT EXISTS assignment_retention (
      assignment_id TEXT NOT NULL, message_id TEXT NOT NULL, created_ms INTEGER NOT NULL,
      PRIMARY KEY (assignment_id, message_id),
      FOREIGN KEY (assignment_id, message_id) REFERENCES assignment_result(assignment_id, message_id) ON DELETE CASCADE
    ) STRICT;
    CREATE TABLE IF NOT EXISTS assignment_raw_age (
      assignment_id TEXT NOT NULL, message_id TEXT NOT NULL, created_ms INTEGER NOT NULL,
      PRIMARY KEY (assignment_id, message_id)
    ) STRICT;
    CREATE INDEX IF NOT EXISTS assignment_raw_created ON assignment_raw_age(created_ms);
    CREATE TABLE IF NOT EXISTS assignment_retired (
      assignment_id TEXT PRIMARY KEY NOT NULL, retired_ms INTEGER NOT NULL
    ) STRICT;
    CREATE TABLE IF NOT EXISTS assignment_expiry (
      assignment_id TEXT PRIMARY KEY NOT NULL, expired INTEGER NOT NULL
    ) STRICT;
  `);
  if (legacy) db.exec(`INSERT INTO assignment_delivery SELECT * FROM assignment_delivery_legacy;
    DROP TABLE assignment_delivery_legacy; COMMIT;`);
  if (migrateIds) db.prepare(`INSERT OR IGNORE INTO assignment_raw_age
    SELECT assignment_id, message_id, ? FROM assignment_candidate WHERE message_id NOT LIKE ':%'`).run(now());
  const dateId = db.prepare("INSERT INTO assignment_raw_age VALUES (?, ?, ?)");
  const forgetId = db.prepare("DELETE FROM assignment_raw_age WHERE assignment_id=? AND message_id=?");
  const dateResult = db.prepare("INSERT INTO assignment_retention VALUES (?, ?, ?)");
  const purge = db.prepare("DELETE FROM assignment_result WHERE assignment_id = ?");
  const expire = db.prepare(`DELETE FROM assignment_result AS r WHERE NOT EXISTS (
    SELECT 1 FROM assignment_retention AS t WHERE t.assignment_id=r.assignment_id AND t.message_id=r.message_id
    AND t.created_ms > ? AND t.created_ms <= ?
  ) RETURNING assignment_id, message_id`);
  const expiredCount = db.prepare("SELECT expired FROM assignment_expiry WHERE assignment_id = ?");
  const increment = db.prepare(`INSERT INTO assignment_expiry VALUES (?, 1)
    ON CONFLICT(assignment_id) DO UPDATE SET expired = expired + 1`);
  const sent = db.prepare("SELECT 1 FROM assignment_delivery WHERE assignment_id = ? AND message_id = ? AND delivered = 1");
  const pending = db.prepare(`SELECT message_id, analysis FROM assignment_result
    JOIN assignment_retention USING (assignment_id, message_id)
    LEFT JOIN assignment_delivery USING (assignment_id, message_id)
    WHERE assignment_id = ? AND attempt_id IS NULL AND created_ms <= ? AND created_ms > ?
    ORDER BY created_ms, message_id LIMIT 5`);
  // Keep the provider ID only while a read or a private delivery needs it.
  // The ":" prefix cannot occur in Graph's base64 immutable IDs.
  const key = (id: string, message: string) => ":" + createHash("sha256")
    .update(JSON.stringify([id, message])).digest("hex");
  const historic = db.prepare("SELECT 1 FROM assignment_candidate WHERE assignment_id=? AND message_id=?");
  const compactIds = ["assignment_candidate", "assignment_processing", "assignment_delivery"].map(table =>
    db.prepare(`UPDATE ${table} SET message_id=? WHERE assignment_id=? AND message_id=?`));
  function compact(id: string, message: string) {
    // All callers hold a transaction. Foreign keys must match again at commit.
    db.exec("PRAGMA defer_foreign_keys=ON");
    forgetId.run(id, message);
    const digest = key(id, message);
    for (const statement of compactIds) statement.run(digest, id, message);
  }
  const staleIds = db.prepare(`SELECT assignment_id, message_id FROM assignment_raw_age AS raw
    WHERE (created_ms <= ? OR created_ms > ?) AND NOT EXISTS (SELECT 1 FROM assignment_result AS r
      WHERE r.assignment_id=raw.assignment_id AND r.message_id=raw.message_id)`);
  const staleRetired = db.prepare("SELECT assignment_id FROM assignment_retired WHERE retired_ms <= ? OR retired_ms > ?");
  const removeHistory = ["assignment_delivery", "assignment_processing", "assignment_candidate", "assignment_expiry",
    "assignment_poll_status", "assignment_poll_interruption", "assignment_retired"].map(table =>
    db.prepare(`DELETE FROM ${table} WHERE assignment_id=?`));
  function sweep() {
    transaction(() => {
      const current = now();
      // Outside the active lifetime keep only the ID tombstone after a day.
      for (const row of staleRetired.all(current - 86_400_000, current)) {
        for (const remove of removeHistory) remove.run(row.assignment_id);
        db.prepare("DELETE FROM assignment_delta WHERE id=?").run(row.assignment_id);
      }
      for (const row of staleIds.all(current - 86_400_000, current)) {
        db.prepare("INSERT OR IGNORE INTO assignment_processing VALUES (?, ?, '', 'indeterminate')").run(row.assignment_id, row.message_id);
        db.prepare("UPDATE assignment_processing SET outcome='indeterminate' WHERE assignment_id=? AND message_id=? AND outcome IS NULL")
          .run(row.assignment_id, row.message_id);
        compact(String(row.assignment_id), String(row.message_id));
        db.prepare("UPDATE assignment_delta SET possible_gap=1 WHERE id=?").run(row.assignment_id);
      }
      for (const row of expire.all(current - 86_400_000, current)) {
        if (!sent.get(row.assignment_id, row.message_id)) increment.run(row.assignment_id);
        compact(String(row.assignment_id), String(row.message_id));
      }
    });
  }
  sweep();
  const init = db.prepare("INSERT INTO assignment_delta (id) VALUES (?) ON CONFLICT(id) DO NOTHING");
  const read = db.prepare("SELECT revision, checkpoint, possible_gap FROM assignment_delta WHERE id = ?");
  const advance = db.prepare("UPDATE assignment_delta SET revision = revision + 1, checkpoint = ?, possible_gap = ? WHERE id = ?");
  const checkAt = db.prepare("SELECT last_successful_check_ms FROM assignment_poll_status WHERE assignment_id = ?");
  const recordCheck = db.prepare(`
    INSERT INTO assignment_poll_status VALUES (?, ?)
    ON CONFLICT(assignment_id) DO UPDATE SET last_successful_check_ms = excluded.last_successful_check_ms
  `);
  const interrupted = db.prepare("SELECT 1 FROM assignment_poll_interruption WHERE assignment_id = ?");
  const markInterrupted = db.prepare("INSERT OR IGNORE INTO assignment_poll_interruption VALUES (?)");
  const clearInterrupted = db.prepare("DELETE FROM assignment_poll_interruption WHERE assignment_id = ?");
  const reserve = db.prepare("INSERT INTO assignment_candidate VALUES (?, ?) ON CONFLICT(assignment_id, message_id) DO NOTHING");
  const take = db.prepare(`
    INSERT INTO assignment_processing (assignment_id, message_id, claim)
    SELECT c.assignment_id, c.message_id, ? FROM assignment_candidate AS c
    WHERE c.assignment_id = ? AND NOT EXISTS (
      SELECT 1 FROM assignment_processing AS p WHERE p.assignment_id = c.assignment_id AND p.message_id = c.message_id
    ) ORDER BY c.message_id LIMIT 1 RETURNING message_id
  `);
  const finish = db.prepare(`
    UPDATE assignment_processing SET outcome = ? WHERE assignment_id = ? AND message_id = ?
    AND claim = ? AND outcome IS NULL
  `);
  const saveResult = db.prepare("INSERT INTO assignment_result VALUES (?, ?, ?)");
  const reserveDelivery = db.prepare(`
    INSERT INTO assignment_delivery (assignment_id, message_id, attempt_id)
    SELECT assignment_id, message_id, ? FROM assignment_result
    WHERE assignment_id = ? AND message_id = ?
    ON CONFLICT(assignment_id, message_id) DO NOTHING
  `);
  const confirmDelivery = db.prepare(`
    UPDATE assignment_delivery SET delivered = 1
    WHERE assignment_id = ? AND message_id = ? AND attempt_id = ? AND delivered = 0
  `);
  const deliveryCounts = db.prepare(`
    SELECT count(*) FILTER (WHERE delivered = 1) AS delivered,
      count(*) FILTER (WHERE delivered = 0) AS deliveryUnconfirmed
    FROM assignment_delivery WHERE assignment_id = ?
  `);
  const counts = db.prepare(`
    SELECT
      count(*) FILTER (WHERE p.message_id IS NULL) AS queued,
      count(*) FILTER (WHERE p.message_id IS NOT NULL AND p.outcome IS NULL) AS unresolved,
      count(*) FILTER (WHERE p.outcome = 'processed') AS processed,
      count(*) FILTER (WHERE p.outcome = 'skipped') AS skipped,
      count(*) FILTER (WHERE p.outcome = 'indeterminate') AS indeterminate
    FROM assignment_candidate AS c
    LEFT JOIN assignment_processing AS p ON p.assignment_id = c.assignment_id AND p.message_id = c.message_id
    WHERE c.assignment_id = ?
  `);
  function transaction<T>(fn: () => T): T {
    db.exec("BEGIN IMMEDIATE");
    try {
      const result = fn();
      db.exec("COMMIT");
      return result;
    } catch (error) {
      db.exec("ROLLBACK");
      throw error;
    }
  }
  function lookup(id: string) {
    return read.get(id) as LedgerRow | undefined;
  }
  return {
    sweep,
    discard(id: string) {
      const discard = () => {
        for (const row of db.prepare("SELECT message_id FROM assignment_result WHERE assignment_id=?").all(id)) {
          db.prepare("DELETE FROM assignment_result WHERE assignment_id=? AND message_id=?").run(id, row.message_id);
          compact(id, String(row.message_id));
        }
      };
      if (db.isTransaction) discard(); else transaction(discard);
    },
    // Caller holds the same transaction as the pause/retirement change.
    suspend(id: string, retired = false) {
      if (retired) db.prepare("INSERT INTO assignment_retired VALUES (?, ?)").run(id, now());
      purge.run(id);
      db.prepare(`INSERT OR IGNORE INTO assignment_processing
        SELECT assignment_id, message_id, '', 'skipped' FROM assignment_candidate WHERE assignment_id=?`).run(id);
      db.prepare("UPDATE assignment_processing SET outcome='indeterminate' WHERE assignment_id=? AND outcome IS NULL").run(id);
      for (const row of db.prepare("SELECT message_id FROM assignment_candidate WHERE assignment_id=? AND message_id NOT LIKE ':%'").all(id))
        compact(id, String(row.message_id));
      advance.run(null, 1, id);
    },
    pending(id: string, digest: boolean) {
      sweep();
      const current = now();
      return pending.all(id, digest ? Math.floor(current / 3_600_000) * 3_600_000 - 1 : current,
        current - 86_400_000) as { message_id: string; analysis: string }[];
    },
    initialize(id: string) { init.run(id); },
    read(id: string) {
      const row = lookup(id);
      return row && { revision: row.revision, sync: syncOf(row) };
    },
    health(id: string) {
      const row = lookup(id);
      if (!row) return undefined;
      const { queued, unresolved, processed, skipped, indeterminate } = counts.get(id) as Record<string, number>;
      const { delivered, deliveryUnconfirmed } = deliveryCounts.get(id) as Record<string, number>;
      const expired = expiredCount.get(id)?.expired;
      return { ...(expired ? { expired } : {}), queued, unresolved, processed, skipped, indeterminate, delivered, deliveryUnconfirmed,
        possibleGap: Boolean(row.possible_gap), baselineEstablished: row.checkpoint !== null,
        checkInterrupted: Boolean(interrupted.get(id)),
        lastSuccessfulCheckMs: (checkAt.get(id)?.last_successful_check_ms as number | undefined) ?? null };
    },
    recordPollInterruption(id: string, revision: number) {
      return transaction(() => {
        if (lookup(id)?.revision !== revision) return false;
        markInterrupted.run(id);
        return true;
      });
    },
    commitRound(id: string, revision: number, round: MailAssignmentDeltaRound) {
      return transaction(() => {
        const row = lookup(id);
        if (!row || row.revision !== revision) return { kind: "ignored" } as const;
        const plan = planMailAssignmentRound(syncOf(row), round, new Set());
        if (plan.kind === "ignored") return plan;
        const reserved = plan.candidateIds.filter(messageId => {
          if (historic.get(id, key(id, messageId)) || !reserve.run(id, messageId).changes) return false;
          dateId.run(id, messageId, now());
          return true;
        });
        advance.run(plan.next.checkpoint, Number(plan.next.possibleGap), id);
        recordCheck.run(id, now());
        clearInterrupted.run(id);
        return { kind: "committed", detectedCount: reserved.length } as const;
      });
    },
    // A stranded claim is never made eligible again merely because the
    // process restarted; the external execution outcome may be unknown.
    claimNext(id: string) {
      const claim = randomUUID();
      const row = take.get(claim, id) as { message_id: string } | undefined;
      return row && { messageId: row.message_id, claim };
    },
    finishProcessing(id: string, messageId: string, claim: string, outcome: "processed" | "skipped" | "indeterminate") {
      return transaction(() => {
        if (finish.run(outcome, id, messageId, claim).changes !== 1) return false;
        compact(id, messageId);
        return true;
      });
    },
    // Results stay in the private database. Delivery requires a separate
    // recipient authorization check; this method does not publish anything.
    recordAnalysis(id: string, messageId: string, claim: string, analysis: string) {
      if (!analysis || Buffer.byteLength(analysis) > 24_000) throw new Error("invalid_assignment_result");
      return transaction(() => {
        if (finish.run("processed", id, messageId, claim).changes !== 1) return false;
        saveResult.run(id, messageId, analysis);
        dateResult.run(id, messageId, now());
        return true;
      });
    },
    // The publisher must hold current assignment and destination authority.
    // Once reserved, a crash or missing receipt is not a license to resend.
    reserveDeliveryAttempt(id: string, messageId: string) {
      sweep();
      const attemptId = randomUUID();
      return reserveDelivery.run(attemptId, id, messageId).changes === 1 ? attemptId : undefined;
    },
    // Only call after verifying an exact, positive transport acknowledgment.
    confirmDeliveryAttempt(id: string, messageId: string, attemptId: string) {
      return transaction(() => {
        if (confirmDelivery.run(id, messageId, attemptId).changes !== 1) return false;
        db.prepare("DELETE FROM assignment_result WHERE assignment_id = ? AND message_id = ?").run(id, messageId);
        compact(id, messageId);
        return true;
      });
    },
    loseCheckpoint(id: string, revision: number) {
      return transaction(() => {
        const row = lookup(id);
        if (!row || row.revision !== revision) return false;
        const sync = loseMailAssignmentCheckpoint(syncOf(row));
        advance.run(null, Number(sync.possibleGap), id);
        return true;
      });
    },
  };
}
