import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { DatabaseSync } from "node:sqlite";
import { expect, it } from "vitest";
import { createMailAssignmentLedger } from "./mail-assignment-ledger.js";

const round = (from: string | null, next: string, id = "mail") =>
  ({ source: "created" as const, from, next, entries: [{ kind: "present" as const, id }] });

it("preserves checkpoint and deduplication across close and reopen", () => {
  const dir = mkdtempSync(join(tmpdir(), "assignment-ledger-"));
  const path = join(dir, "test.sqlite");
  try {
    {
      using db = new DatabaseSync(path);
      const ledger = createMailAssignmentLedger(db, () => 1_000);
      ledger.initialize("assignment");
      expect(ledger.commitRound("assignment", 0, round(null, "base", "old")))
        .toEqual({ kind: "committed", detectedCount: 0 });
      expect(ledger.commitRound("assignment", 1, round("base", "c1")))
        .toEqual({ kind: "committed", detectedCount: 1 });
    }
    {
      using db = new DatabaseSync(path);
      const ledger = createMailAssignmentLedger(db, () => 2_000);
      ledger.initialize("assignment");
      expect(ledger.health("assignment")?.lastSuccessfulCheckMs).toBe(1_000);
      expect(ledger.read("assignment")).toEqual({
        revision: 2, sync: { kind: "tracking", checkpoint: "c1", possibleGap: false },
      });
      expect(ledger.commitRound("assignment", 1, round("base", "c1"))).toEqual({ kind: "ignored" });
      expect(ledger.health("assignment")?.lastSuccessfulCheckMs).toBe(1_000);
      expect(ledger.commitRound("assignment", 2, round("c1", "c2")))
        .toEqual({ kind: "committed", detectedCount: 0 });
      expect(ledger.loseCheckpoint("assignment", 3)).toBe(true);
      expect(ledger.health("assignment")).toMatchObject({ baselineEstablished: false, possibleGap: true, lastSuccessfulCheckMs: 2_000 });
      expect(ledger.commitRound("assignment", 4, round(null, "newbase", "different")))
        .toEqual({ kind: "committed", detectedCount: 0 });
      expect(ledger.read("assignment")?.sync.possibleGap).toBe(true);
      expect(ledger.commitRound("assignment", 5, round("newbase", "c3")))
        .toEqual({ kind: "committed", detectedCount: 0 });
    }
  } finally { rmSync(dir, { recursive: true, force: true }); }
});

it("ages stranded IDs to scoped replay hashes and deletes retired tracking history", () => {
  using db = new DatabaseSync(":memory:");
  let now = 0;
  const ledger = createMailAssignmentLedger(db, () => now);
  for (const id of ["one", "two"]) {
    ledger.initialize(id);
    ledger.commitRound(id, 0, round(null, "start"));
    ledger.commitRound(id, 1, round("start", "next", "shared"));
  }
  ledger.claimNext("one");
  now = 86_400_000;
  const recovered = createMailAssignmentLedger(db, () => now);
  expect(recovered.health("one")).toMatchObject({ possibleGap: true, indeterminate: 1 });
  expect(recovered.claimNext("two")).toBeUndefined();
  expect(recovered.commitRound("one", 2, round("next", "again", "shared"))).toMatchObject({ detectedCount: 0 });
  const ids = db.prepare("SELECT message_id FROM assignment_candidate").all().map(row => row.message_id);
  expect(new Set(ids).size).toBe(2);
  expect(ids).not.toContain("shared");
  expect(db.prepare("SELECT count(*) AS n FROM assignment_raw_age").get()?.n).toBe(0);
  db.exec("BEGIN IMMEDIATE");
  recovered.suspend("one", true);
  db.exec("COMMIT");
  now += 86_400_000;
  recovered.sweep();
  expect(recovered.health("one")).toBeUndefined();
  expect(recovered.health("two")?.indeterminate).toBe(1);
  expect(db.prepare("PRAGMA foreign_key_check").all()).toEqual([]);
});

it("rolls back candidate insertion if the checkpoint write fails", () => {
  using db = new DatabaseSync(":memory:");
  const ledger = createMailAssignmentLedger(db);
  ledger.initialize("assignment");
  ledger.commitRound("assignment", 0, round(null, "base"));
  db.exec("CREATE TRIGGER broken BEFORE UPDATE ON assignment_delta BEGIN SELECT RAISE(ABORT, 'fixture'); END");
  expect(() => ledger.commitRound("assignment", 1, round("base", "c1"))).toThrow("fixture");
  expect(ledger.read("assignment")?.revision).toBe(1);
  db.exec("DROP TRIGGER broken");
  expect(ledger.commitRound("assignment", 1, round("base", "c1")))
    .toEqual({ kind: "committed", detectedCount: 1 });
});

it("does not automatically repeat an unfinished claim after reopening the database", () => {
  const dir = mkdtempSync(join(tmpdir(), "assignment-claim-"));
  const path = join(dir, "test.sqlite");
  try {
    {
      using db = new DatabaseSync(path);
      const ledger = createMailAssignmentLedger(db);
      ledger.initialize("assignment");
      ledger.commitRound("assignment", 0, round(null, "base"));
      ledger.commitRound("assignment", 1, round("base", "c1", "first"));
      ledger.commitRound("assignment", 2, round("c1", "c2", "second"));
      const claimed = ledger.claimNext("assignment");
      expect(claimed?.messageId).toBe("first");
      expect(ledger.finishProcessing("assignment", "first", "wrong-claim", "processed")).toBe(false);
    }
    {
      using db = new DatabaseSync(path);
      const ledger = createMailAssignmentLedger(db);
      const claimed = ledger.claimNext("assignment")!;
      expect(claimed.messageId).toBe("second");
      expect(ledger.finishProcessing("assignment", claimed.messageId, claimed.claim, "processed")).toBe(true);
      expect(ledger.finishProcessing("assignment", claimed.messageId, claimed.claim, "skipped")).toBe(false);
      expect(ledger.claimNext("assignment")).toBeUndefined();
    }
  } finally { rmSync(dir, { recursive: true, force: true }); }
});

it("reports content-free counters without treating an unresolved claim as processed", () => {
  using db = new DatabaseSync(":memory:");
  const ledger = createMailAssignmentLedger(db);
  ledger.initialize("health");
  db.prepare("INSERT INTO assignment_candidate VALUES (?, ?)").run("health", "first-private-id");
  db.prepare("INSERT INTO assignment_candidate VALUES (?, ?)").run("health", "second-private-id");
  const claim = ledger.claimNext("health")!;
  expect(ledger.health("health")).toEqual({ queued: 1, unresolved: 1, processed: 0,
    skipped: 0, indeterminate: 0, delivered: 0, deliveryUnconfirmed: 0, possibleGap: false, baselineEstablished: false, checkInterrupted: false, lastSuccessfulCheckMs: null });
  expect(ledger.recordAnalysis("health", claim.messageId, claim.claim, "private analysis")).toBe(true);
  expect(ledger.health("health")).toMatchObject({ queued: 1, unresolved: 0, processed: 1 });
  expect(JSON.stringify(ledger.health("health"))).not.toContain("private");
  expect(ledger.health("unknown")).toBeUndefined();
});

it("never repeats a reserved result delivery after reopening and requires the exact attempt to mark delivered", () => {
  const dir = mkdtempSync(join(tmpdir(), "assignment-delivery-"));
  const path = join(dir, "test.sqlite");
  let attemptId: string;
  try {
    {
      using db = new DatabaseSync(path);
      const ledger = createMailAssignmentLedger(db);
      ledger.initialize("test");
      ledger.commitRound("test", 0, round(null, "base"));
      ledger.commitRound("test", 1, round("base", "next", "result"));
      expect(ledger.reserveDeliveryAttempt("test", "result")).toBeUndefined();
      const claim = ledger.claimNext("test")!;
      expect(ledger.recordAnalysis("test", claim.messageId, claim.claim, "synthetic result")).toBe(true);
      expect(ledger.health("test")).toMatchObject({ processed: 1, delivered: 0, deliveryUnconfirmed: 0 });
      attemptId = ledger.reserveDeliveryAttempt("test", "result")!;
      expect(attemptId).toBeTruthy();
    }
    {
      using db = new DatabaseSync(path);
      const ledger = createMailAssignmentLedger(db);
      expect(ledger.health("test")).toMatchObject({ processed: 1, delivered: 0, deliveryUnconfirmed: 1 });
      expect(ledger.reserveDeliveryAttempt("test", "result")).toBeUndefined();
      expect(ledger.confirmDeliveryAttempt("test", "result", "wrong-attempt")).toBe(false);
      expect(ledger.confirmDeliveryAttempt("other", "result", attemptId)).toBe(false);
      expect(ledger.confirmDeliveryAttempt("test", "result", attemptId)).toBe(true);
      expect(ledger.confirmDeliveryAttempt("test", "result", attemptId)).toBe(false);
      expect(ledger.health("test")).toMatchObject({ processed: 1, delivered: 1, deliveryUnconfirmed: 0 });
      expect(db.prepare("SELECT message_id FROM assignment_delivery").get()?.message_id).toMatch(/^:[a-f0-9]{64}$/);
      expect(ledger.commitRound("test", 2, round("next", "replay", "result"))).toMatchObject({ detectedCount: 0 });
      expect(db.prepare("PRAGMA foreign_key_check").all()).toEqual([]);
    }
  } finally { rmSync(dir, { recursive: true, force: true }); }
});
