import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { DatabaseSync } from "node:sqlite";
import { expect, it } from "vitest";
import { MAIL_ASSIGNMENT_CRON_KEY } from "./mail-assignment-cron-payload.js";
import { createMailAssignmentCronStore } from "./mail-assignment-cron-store.js";

it("keeps a consumed reservation across restart and accepts exactly one matching receipt", () => {
  const dir = mkdtempSync(join(tmpdir(), "assignment-cron-"));
  const file = join(dir, "fixture.sqlite");
  const intent = { declarationKey: MAIL_ASSIGNMENT_CRON_KEY, agentId: "owner", intervalMs: 300_000 };
  let db = new DatabaseSync(file);
  try {
    let store = createMailAssignmentCronStore(db);
    expect(store.read(MAIL_ASSIGNMENT_CRON_KEY)).toEqual({ kind: "absent" });
    expect(store.reserveOnce(intent)).toBe(true);
    expect(store.reserveOnce({ ...intent, declarationKey: "per-assignment" })).toBe(false);
    expect(store.reserveOnce({ ...intent, agentId: "another-agent" })).toBe(false);
    db.close();
    db = new DatabaseSync(file);
    store = createMailAssignmentCronStore(db);
    expect(store.read(MAIL_ASSIGNMENT_CRON_KEY)).toEqual({ kind: "pending" });
    expect(store.reserveOnce(intent)).toBe(false);
    expect(store.saveVerified({ ...intent, agentId: "foreign", id: "job" })).toBe(false);
    expect(store.saveVerified({ ...intent, id: "job" })).toBe(true);
    expect(store.saveVerified({ ...intent, id: "replacement" })).toBe(false);
    expect(store.read(MAIL_ASSIGNMENT_CRON_KEY)).toEqual({ kind: "verified", binding: { ...intent, id: "job" } });
  } finally { db.close(); rmSync(dir, { recursive: true, force: true }); }
});
