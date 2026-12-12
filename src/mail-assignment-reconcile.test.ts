import { describe, expect, it } from "vitest";
import { loseMailAssignmentCheckpoint, planMailAssignmentRound, type MailAssignmentSync, type MailAssignmentDeltaRound } from "./mail-assignment-reconcile.js";

const baseline = { kind: "baseline", possibleGap: false } as const;
const tracking = { kind: "tracking", checkpoint: "c1", possibleGap: false } as const;
const present = (id: string) => ({ id, kind: "present" as const });
const removed = (id: string) => ({ id, kind: "removed" as const });
const run = (sync: MailAssignmentSync, from: string | null, next: string,
  entries: MailAssignmentDeltaRound["entries"] = [present("mail")], reserved = new Set<string>()) =>
  planMailAssignmentRound(sync, { source: "created", from, next, entries }, reserved);

describe("Outlook assignment Delta round planning", () => {
  it("uses a full initial round only as a baseline", () => {
    expect(run(baseline, null, "c1")).toEqual({ kind: "commit", next: tracking, candidateIds: [] });
  });

  it("queues old and read additions and deduplicates entries without inferring delivery provenance", () => {
    const old = { ...present("old"), isRead: true, receivedDateTime: "2020-01-01T10:00:00Z" };
    expect(run(tracking, "c1", "c2", [
      old,
      present("old"), present("direct"), present("routed"), removed("gone"),
    ])).toMatchObject({ kind: "commit", candidateIds: ["old", "direct", "routed"] });
  });

  it("rejects a stale checkpoint after restart and suppresses re-entry of a reserved item", () => {
    const restored = JSON.parse(JSON.stringify({ ...tracking, checkpoint: "c2" })) as MailAssignmentSync;
    expect(run(restored, "c1", "c2")).toEqual({ kind: "ignored" });
    expect(run(restored, "c2", "c3", [removed("mail"), present("mail")], new Set(["mail"])))
      .toMatchObject({ candidateIds: [] });
  });

  it("shows a gap after checkpoint loss and does not backfill the replacement baseline", () => {
    const interrupted = loseMailAssignmentCheckpoint(tracking);
    expect(run(interrupted, "c1", "c2")).toEqual({ kind: "ignored" });
    expect(run(interrupted, null, "c3")).toEqual({
      kind: "commit", next: { kind: "tracking", checkpoint: "c3", possibleGap: true }, candidateIds: [],
    });
  });
});
