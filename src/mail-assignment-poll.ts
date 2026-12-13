import { collectMailAssignmentDeltaRound, InvalidMailDeltaState } from "./mail-delta.js";
import type { createMailAssignmentLedger } from "./mail-assignment-ledger.js";

type Ledger = ReturnType<typeof createMailAssignmentLedger>;

type AuthorizedPoll = {
  // Resolved together from the immutable, host-authorized assignment binding.
  assignmentId: string;
  folderId: string;
  signal: AbortSignal;
  assertCurrent: () => void;
  tokenForExactBinding: (signal: AbortSignal) => Promise<string>;
};

export function assignmentAccessLost(error: unknown) {
  return error instanceof Error && ["access_denied", "connector_disabled", "provider_access_denied",
    "authentication_failed", "credential_reauthorization_required", "credential_scope_missing",
    "assignment_service_denied", "assignment_destination_changed", "outlook_assignment_admission_retired"].includes(error.message);
}

/** One internal poll, invoked only inside the host's current authority borrow.
 * Neither starts processing nor sends a notification. No cursors or IDs escape.
 */
export async function pollMailAssignment(ledger: Ledger, authority: AuthorizedPoll) {
  function assertCurrent() {
    authority.signal.throwIfAborted();
    authority.assertCurrent();
  }
  assertCurrent();
  const state = ledger.read(authority.assignmentId);
  if (!state) return { kind: "uninitialized" } as const;
  const from = state.sync.kind === "tracking" ? state.sync.checkpoint : null;
  let round: Awaited<ReturnType<typeof collectMailAssignmentDeltaRound>>;
  try {
    const token = await authority.tokenForExactBinding(authority.signal);
    assertCurrent();
    round = await collectMailAssignmentDeltaRound(authority.folderId, from, token, authority.signal, assertCurrent);
  } catch (error) {
    // A revoked or cancelled borrow must not update even operational metadata.
    assertCurrent();
    if (assignmentAccessLost(error)) ledger.discard(authority.assignmentId);
    if (error instanceof InvalidMailDeltaState && from !== null) {
      return { kind: ledger.loseCheckpoint(authority.assignmentId, state.revision) ? "rebaseline_required" : "ignored" } as const;
    }
    return { kind: ledger.recordPollInterruption(authority.assignmentId, state.revision) ? "check_interrupted" : "ignored" } as const;
  }
  assertCurrent();
  const result = ledger.commitRound(authority.assignmentId, state.revision, round);
  if (result.kind === "ignored") return result;
  return { ...result, baselineEstablished: from === null, possibleGap: state.sync.possibleGap } as const;
}
