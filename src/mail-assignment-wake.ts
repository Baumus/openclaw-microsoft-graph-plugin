import { checkRecipient, publishPending, type Delivery, type Recipient } from "./mail-assignment-delivery.js";
import { processNextMailAssignment } from "./mail-assignment-process.js";
import { pollMailAssignment } from "./mail-assignment-poll.js";

type Target = Readonly<{ agentId: string; sessionKey: string; sessionId: string; lifecycleRevision?: string }>;
type Borrow = { target: Target; signal: AbortSignal; assertCurrent: () => void };
type SessionWork = {
  run<T>(id: string, work: (context: Borrow) => Promise<T>): Promise<
    { status: "completed"; value: T } | { status: "unavailable"; reason: string; retryAfterMs?: number }>;
};
type SavedAdmission = {
  id: string;
  recipient?: Recipient;
  mailboxKey?: string;
  folderId: string;
  assignmentId: string;
  target: Target;
};

/** Internal adapter: saved records must originate from recoverable host admission.
 * The current assignment and Graph entitlement are independently rechecked by the
 * supplied authorization guard, which must be bound to the exact saved assignment.
 */
async function withAssignmentWake<T>(
  sessionWork: SessionWork,
  admission: SavedAdmission,
  work: (context: Borrow) => Promise<T>,
) {
  const result = await sessionWork.run(admission.id, async current => {
    const expected = admission.target;
    const target = current.target;
    if (expected.agentId !== target.agentId || expected.sessionKey !== target.sessionKey
      || expected.sessionId !== target.sessionId || expected.lifecycleRevision !== target.lifecycleRevision) {
      return { kind: "target_changed" } as const;
    }
    return work(current);
  });
  return result.status === "completed" ? result.value : { kind: "authority_unavailable" } as const;
}

export function wakeMailAssignment(
  sessionWork: SessionWork, admission: SavedAdmission, ledger: Parameters<typeof pollMailAssignment>[0],
  assertAssignmentAndGraphCurrent: () => void, tokenForExactBinding: (signal: AbortSignal) => Promise<string>,
) {
  return withAssignmentWake(sessionWork, admission, current => pollMailAssignment(ledger, {
    assignmentId: admission.assignmentId, folderId: admission.folderId, signal: current.signal,
    assertCurrent: () => { current.assertCurrent(); assertAssignmentAndGraphCurrent(); },
    tokenForExactBinding,
  }));
}

/** Run one bounded detection/analysis cycle. Delivery is intentionally separate. */
export function runMailAssignmentCycle(
  sessionWork: SessionWork, admission: SavedAdmission & { connectionKey: string; analysisAgentId: string },
  ledger: Parameters<typeof pollMailAssignment>[0], draft: Parameters<typeof processNextMailAssignment>[1],
  assertAssignmentAndGraphCurrent: () => void, tokenForExactBinding: (signal: AbortSignal) => Promise<string>,
  complete: Parameters<typeof processNextMailAssignment>[3], transportSignal?: AbortSignal, delivery?: Delivery,
) {
  return withAssignmentWake(sessionWork, admission, async current => {
    const bound = {
      assignmentId: admission.assignmentId, folderId: admission.folderId, connectionKey: admission.connectionKey,
      agentId: admission.analysisAgentId, signal: transportSignal ? AbortSignal.any([current.signal, transportSignal]) : current.signal,
      assertCurrent: () => {
        current.assertCurrent();
        assertAssignmentAndGraphCurrent();
        if (delivery) checkRecipient(delivery, admission.recipient);
      },
      tokenForExactBinding,
    };
    if (draft.connectionKey !== bound.connectionKey || draft.folderId !== bound.folderId || draft.agentId !== bound.agentId) {
      return { kind: "binding_mismatch" } as const;
    }
    if (delivery) {
      if (draft.recipient !== admission.target.sessionId || await delivery.inspectCron() !== "matching")
        throw Error("assignment_route_interrupted");
      bound.assertCurrent();
      await delivery.load(checkRecipient(delivery, admission.recipient));
      bound.assertCurrent();
    }
    const poll = await pollMailAssignment(ledger, bound);
    if (poll.kind !== "committed" || poll.baselineEstablished) return { kind: "poll_only", poll } as const;
    const processing = await processNextMailAssignment(ledger, draft, bound, complete);
    if (delivery) {
      bound.assertCurrent();
      await publishPending(ledger, admission.assignmentId, draft.delivery === "digest", delivery,
        checkRecipient(delivery, admission.recipient), bound.signal, bound.assertCurrent);
    }
    return { kind: "cycle", poll, processing } as const;
  });
}
