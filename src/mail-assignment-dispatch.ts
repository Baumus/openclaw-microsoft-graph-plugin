import { assignmentAccessLost } from "./mail-assignment-poll.js";
import { tickMailAssignments } from "./mail-assignment-trigger.js";
import { runMailAssignmentCycle } from "./mail-assignment-wake.js";

type Cycle = Parameters<typeof runMailAssignmentCycle>;
type Authority = Parameters<typeof tickMailAssignments>[1];
type Work = ReturnType<typeof import("./mail-assignment-cancellation.js").trackAssignmentWork>;
type BoundAssignment = Readonly<{
  trackWork?: () => Work;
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
  sessionWork?: Exclude<Cycle[0], { standingPolicy: unknown }>;
  service?: import("./mail-assignment-wake.js").ServiceAuthority;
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
      let work: Work | undefined;
      let admissionId: string | undefined;
      try {
        const bound = await deps.resolveCurrent(id, current);
        if (!bound || bound.admission.assignmentId !== id) return "skipped";
        admissionId = bound.admission.id;
        work = bound.trackWork?.();
        const signal = work ? AbortSignal.any([current.signal, work.signal]) : current.signal;
        const guard = () => {
          signal.throwIfAborted();
          current.assertCurrent();
          bound.assertCurrent();
        };
        guard();
        const authority = deps.service ?? deps.sessionWork;
        if (!authority) throw Error("assignment_service_denied");
        const result = await runMailAssignmentCycle(
          authority, bound.admission, deps.ledger, bound.draft, guard,
          bound.tokenForExactBinding, deps.complete, signal, deps.delivery,
        );
        if (result.kind === "cycle" || result.kind === "poll_only" && result.poll.kind === "committed") return "ran";
        interrupt();
        if (result.kind === "authority_unavailable" || result.kind === "target_changed" || result.kind === "binding_mismatch")
          deps.ledger.discard(id);
        return "skipped";
      } catch (error) {
        if (work?.signal.aborted) return "skipped";
        interrupt();
        if (admissionId && error instanceof Error && error.message === "assignment_destination_changed")
          deps.retireRecipient?.(id, admissionId);
        if (assignmentAccessLost(error)) deps.ledger.discard(id);
        throw error;
      } finally {
        work?.release();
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
  trackWork?: (id: string) => Work,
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
      trackWork: trackWork && (() => trackWork(id)),
      draft: current.draft,
      assertCurrent() { saved.assertCurrent(); current.assertCurrent(); },
      tokenForExactBinding: current.tokenForExactBinding,
    };
  };
}

type DraftStore = { trackWork?: (id: string) => Work } &
  Pick<ReturnType<typeof import("./mail-assignment-activation.js").createActivatedOutlookDraftStore>, "read">;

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
    if (!policy) return undefined;
    const serialized = JSON.stringify(draft);
    return { ...policy, draft, assertCurrent() {
      if (JSON.stringify(drafts.read(admission.assignmentId, admission.id)) !== serialized)
        throw Error("assignment_service_denied");
      policy.assertCurrent();
    } };
  }, drafts.trackWork);
}
