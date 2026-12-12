import { assignmentAccessLost } from "./mail-assignment-poll.js";
import { tickMailAssignments } from "./mail-assignment-trigger.js";
import { runMailAssignmentCycle } from "./mail-assignment-wake.js";

type Cycle = Parameters<typeof runMailAssignmentCycle>;
type Authority = Parameters<typeof tickMailAssignments>[1];
type BoundAssignment = Readonly<{
  admission: Cycle[1];
  draft: Cycle[3];
  assertCurrent: () => void;
  tokenForExactBinding: Cycle[5];
}>;

/** The registry must scope lookup to the verified automation identity. No
 * request field selects an account, folder, agent, or assignment. */
export function dispatchMailAssignmentTick(input: unknown, authority: Authority, deps: {
  listDue: Parameters<typeof tickMailAssignments>[2]["listDue"];
  resolveCurrent(id: string, authority: Authority): Promise<BoundAssignment | undefined>;
  sessionWork: Cycle[0];
  ledger: Cycle[2];
  complete: Cycle[6];
  delivery?: Cycle[8];
  retireRecipient?(id: string, admissionId: string): void;
}) {
  return tickMailAssignments(input, authority, {
    listDue: deps.listDue,
    async runIfAuthorized(id, current) {
      const interrupt = () => {
        const state = deps.ledger.read(id);
        if (state) deps.ledger.recordPollInterruption(id, state.revision);
      };
      let admissionId: string | undefined;
      try {
        const bound = await deps.resolveCurrent(id, current);
        if (!bound || bound.admission.assignmentId !== id) return "skipped";
        admissionId = bound.admission.id;
        const guard = () => {
          current.signal.throwIfAborted();
          current.assertCurrent();
          bound.assertCurrent();
        };
        guard();
        const result = await runMailAssignmentCycle(
          deps.sessionWork, bound.admission, deps.ledger, bound.draft, guard,
          bound.tokenForExactBinding, deps.complete, current.signal, deps.delivery,
        );
        if (result.kind === "cycle" || result.kind === "poll_only" && result.poll.kind === "committed") return "ran";
        interrupt();
        if (result.kind === "authority_unavailable" || result.kind === "target_changed" || result.kind === "binding_mismatch")
          deps.ledger.discard(id);
        return "skipped";
      } catch (error) {
        interrupt();
        if (admissionId && error instanceof Error && error.message === "assignment_destination_changed")
          deps.retireRecipient?.(id, admissionId);
        if (assignmentAccessLost(error)) deps.ledger.discard(id);
        throw error;
      }
    },
  });
}

type Registry = Pick<ReturnType<typeof import("./mail-assignment-admission.js").createOutlookAdmissionRegistry>, "borrow">;

/** Resolve only the saved admission for this assignment. Policy and credentials
 * remain live dependencies, never values persisted with the host reference. */
export function createRegisteredOutlookAssignmentResolver(
  registry: Registry,
  load: (admission: Cycle[1]) => Promise<Pick<BoundAssignment, "draft" | "assertCurrent" | "tokenForExactBinding"> | undefined>,
) {
  return async (id: string, authority: Authority): Promise<BoundAssignment | undefined> => {
    authority.signal.throwIfAborted();
    authority.assertCurrent();
    const saved = registry.borrow(id);
    if (!saved) return undefined;
    const current = await load(saved.binding);
    authority.signal.throwIfAborted();
    authority.assertCurrent();
    saved.assertCurrent();
    if (!current) return undefined;
    return {
      admission: saved.binding,
      draft: current.draft,
      assertCurrent() { saved.assertCurrent(); current.assertCurrent(); },
      tokenForExactBinding: current.tokenForExactBinding,
    };
  };
}

type DraftStore = Pick<ReturnType<typeof import("./mail-assignment-activation.js").createActivatedOutlookDraftStore>, "read">;

/** Reject stale or mismatched local state before asking for a policy binding. */
export function createActivatedOutlookAssignmentResolver(
  registry: Registry,
  drafts: DraftStore,
  loadPolicy: (admission: Cycle[1]) => Promise<Pick<BoundAssignment, "assertCurrent" | "tokenForExactBinding"> | undefined>,
) {
  return createRegisteredOutlookAssignmentResolver(registry, async admission => {
    const draft = drafts.read(admission.assignmentId, admission.id);
    if (!draft || draft.connectionKey !== admission.connectionKey ||
        draft.folderId !== admission.folderId || draft.agentId !== admission.analysisAgentId) return undefined;
    const policy = await loadPolicy(admission);
    return policy ? { ...policy, draft } : undefined;
  });
}
