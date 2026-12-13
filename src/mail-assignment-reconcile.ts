/** Pure planning for one complete, validated per-folder Graph Delta round.
 * Not an authorization check or a durable store. Checkpoints and IDs stay private.
 */
type Sync =
  | { kind: "baseline"; possibleGap: boolean }
  | { kind: "tracking"; checkpoint: string; possibleGap: boolean };

type Round = {
  source: "created";
  from: string | null;
  next: string;
  entries: readonly { id: string; kind: "present" | "removed" }[];
};

export type MailAssignmentSync = Sync;
export type MailAssignmentDeltaRound = Round;

export function loseMailAssignmentCheckpoint(sync: Sync): Sync {
  return { kind: "baseline", possibleGap: sync.kind === "tracking" || sync.possibleGap };
}

/**
 * The caller must atomically compare the assignment revision and source checkpoint,
 * advance the checkpoint, and insert candidate IDs under a unique assignment/ID key.
 * Incomplete pages never enter here. A candidate is not permission to read or run;
 * current folder membership and authority must still be checked before processing.
 */
export function planMailAssignmentRound(sync: Sync, round: Round, reservedIds: ReadonlySet<string>) {
  if (round.source !== "created" || !round.next
    || round.from !== (sync.kind === "baseline" ? null : sync.checkpoint)) {
    return { kind: "ignored" } as const;
  }
  const next: Sync = { kind: "tracking", checkpoint: round.next, possibleGap: sync.possibleGap };
  const candidates = new Set<string>();
  if (sync.kind === "tracking") {
    // Graph does not guarantee ordering or uniqueness across pages. If both
    // representations occur, defer to the consumer's current membership check.
    for (const entry of round.entries) {
      if (entry.kind === "present" && !reservedIds.has(entry.id)) candidates.add(entry.id);
    }
  }
  return { kind: "commit", next, candidateIds: [...candidates] } as const;
}
