import { isDeepStrictEqual } from "node:util";
import { bindOutlookActivationReview } from "./mail-assignment-activation-approval.js";
import type { PreviewDraft } from "./mail-assignment-draft.js";
import type { DatabaseSync } from "node:sqlite";
import { acquireOutlookAssignmentAdmission, createOutlookAdmissionRegistry } from "./mail-assignment-admission.js";
import { createMailAssignmentDueStore } from "./mail-assignment-due.js";
import { abortAssignmentWork, trackAssignmentWork } from "./mail-assignment-cancellation.js";
import { createMailAssignmentLedger } from "./mail-assignment-ledger.js";

/** Only the calling live activation handler establishes approval. Keep network
 * admission outside SQLite and commit all local scheduling state together. */
export async function activateOutlookAssignment(
  db: DatabaseSync,
  args: Parameters<typeof acquireOutlookAssignmentAdmission>,
  cadence: { dueMs: number; intervalMs: number },
  draft: PreviewDraft,
  ensureScheduler?: () => Promise<void>,
): Promise<boolean> {
  const { dueMs, intervalMs } = cadence;
  const { connectionKey, folderId, folderPath, agentId, sender, subjectContains,
    assignment, expectedOutput, recipient, delivery } = draft;
  const snapshot = { connectionKey, folderId, folderPath, agentId, sender, subjectContains,
    assignment, expectedOutput, recipient, delivery };
  const expected = args[1];
  if (connectionKey !== expected.connectionKey || folderId !== expected.folderId ||
      agentId !== expected.analysisAgentId) return false;
  const admitted = await acquireOutlookAssignmentAdmission(...args);
  if (!admitted) return false;
  const assertCurrent = args[3];
  assertCurrent();
  await ensureScheduler?.();
  assertCurrent();
  return commitAssignment(db, admitted, snapshot, dueMs, intervalMs, assertCurrent);
}

/** Called inside a current native invocation only after one-shot approval.
 * The target identifies the management conversation, not background authority. */
export function commitAssignment(
  db: DatabaseSync, admitted: AcquireArgs[1], snapshot: PreviewDraft,
  dueMs: number, intervalMs: number, assertCurrent: () => void, pausedEpoch?: number,
) {
  const registry = createOutlookAdmissionRegistry(db);
  const due = createMailAssignmentDueStore(db);
  const ledger = createMailAssignmentLedger(db);
  const drafts = createActivatedOutlookDraftStore(db);
  db.exec("BEGIN IMMEDIATE");
  try {
    assertCurrent();
    const { assignmentId, id } = admitted;
    if (pausedEpoch === undefined) {
      registry.add(admitted);
      drafts.add(assignmentId, id, snapshot);
      ledger.initialize(assignmentId);
      if (!due.add(assignmentId, dueMs, intervalMs)) throw Error("assignment_cadence_conflict");
    } else {
      const prior = registry.borrow(assignmentId, true);
      if (!prior?.paused || prior.epoch !== pausedEpoch || !prior.binding.standing || !admitted.standing ||
          prior.binding.id !== id || prior.binding.target.agentId !== admitted.target.agentId ||
          prior.binding.target.sessionKey !== admitted.target.sessionKey ||
          prior.binding.mailboxKey !== admitted.mailboxKey || prior.binding.connectionKey !== admitted.connectionKey ||
          prior.binding.folderId !== admitted.folderId || !isDeepStrictEqual(prior.binding.recipient, admitted.recipient) ||
          db.prepare("UPDATE assignment_activation_draft SET draft=? WHERE assignment_id=? AND admission_id=?")
            .run(JSON.stringify(snapshot), assignmentId, id).changes !== 1 ||
          db.prepare("UPDATE assignment_admission SET binding=? WHERE assignment_id=? AND admission_id=? AND revoked=0")
            .run(JSON.stringify(admitted), assignmentId, id).changes !== 1 ||
          !registry.setPaused(assignmentId, id, false)) throw Error("assignment_edit_stale");
    }
    // The edit itself changes the pause epoch. No async work between the
    // transaction's last guard and COMMIT.
    if (pausedEpoch === undefined) assertCurrent();
    db.exec("COMMIT");
    return true;
  } catch (error) {
    db.exec("ROLLBACK");
    throw error;
  }
}

export function createActivatedOutlookDraftStore(db: DatabaseSync) {
  db.exec(`CREATE TABLE IF NOT EXISTS assignment_activation_draft (
    assignment_id TEXT PRIMARY KEY NOT NULL, admission_id TEXT UNIQUE NOT NULL, draft TEXT NOT NULL
  ) STRICT`);
  const add = db.prepare("INSERT INTO assignment_activation_draft VALUES (?, ?, ?)");
  const read = db.prepare("SELECT draft FROM assignment_activation_draft WHERE assignment_id = ? AND admission_id = ?");
  return {
    trackWork: (id: string) => trackAssignmentWork(db, id),
    add(assignmentId: string, admissionId: string, draft: PreviewDraft) {
      add.run(assignmentId, admissionId, JSON.stringify(draft));
    },
    read(assignmentId: string, admissionId: string): PreviewDraft | undefined {
      const row = read.get(assignmentId, admissionId);
      return typeof row?.draft === "string" ? JSON.parse(row.draft) as PreviewDraft : undefined;
    },
  };
}

type AcquireArgs = Parameters<typeof acquireOutlookAssignmentAdmission>;
type LiveBinding = Omit<AcquireArgs[1], "target">;
type LiveHost = AcquireArgs[0] & {
  withCurrent<T>(input: { agentId: string; sessionKey: string; toolName: string }, run: (current: {
    target: AcquireArgs[1]["target"]; signal: AbortSignal; assertCurrent(): void;
  }) => Promise<T>): Promise<T>;
};

/** live must be derived from the native tool execution context, not tool args. */
export function activateOutlookAssignmentFromLiveTool(
  db: DatabaseSync, host: LiveHost,
  live: { agentId: string; sessionKey: string; sessionId: string; toolName: string; assertApproved(): void; ensureScheduler?(): Promise<void> },
  binding: LiveBinding, cadence: Parameters<typeof activateOutlookAssignment>[2], draft: PreviewDraft,
) {
  live.assertApproved();
  return host.withCurrent({ agentId: live.agentId, sessionKey: live.sessionKey, toolName: live.toolName }, async current => {
    const assert = () => {
      current.signal.throwIfAborted();
      current.assertCurrent();
      live.assertApproved();
      if (current.target.agentId !== live.agentId || current.target.sessionKey !== live.sessionKey ||
          current.target.sessionId !== live.sessionId) {
        throw Error("outlook_assignment_activation_target_changed");
      }
    };
    assert();
    return activateOutlookAssignment(db, [host, { ...binding, target: current.target }, live.toolName, assert], cadence, draft, live.ensureScheduler);
  });
}

/** One shared controller for the approval hook and execution handler. Resolve
 * the reviewed snapshot again at execute time; a changed review cannot consume
 * the earlier approval. Host context comes only from the registered tool. */
export function createOutlookAssignmentActivationController(
  approve: ReturnType<typeof import("./mail-assignment-activation-approval.js").createOutlookActivationApprovals>,
) {
  type Invocation = Parameters<typeof approve.consume>[0];
  return async (
    db: DatabaseSync, host: LiveHost, invocation: Invocation, toolName: string,
    review: { canonical: string; draft: PreviewDraft; binding: LiveBinding; cadence: Parameters<typeof activateOutlookAssignment>[2] },
    assertCurrent: () => void,
  ) => {
    assertCurrent();
    if (!approve.consume(invocation, review.canonical)) throw Error("assignment_activation_approval_required");
    return activateOutlookAssignmentFromLiveTool(db, host, {
      agentId: invocation.agentId, sessionKey: invocation.sessionKey, sessionId: invocation.sessionId, toolName, assertApproved: assertCurrent,
    }, review.binding, review.cadence, review.draft);
  };
}

type ActivationController = ReturnType<typeof createOutlookAssignmentActivationController>;
type ActivationArgs = Parameters<ActivationController>;
type ReviewDisplay = ReturnType<typeof import("./mail-assignment-activation-approval.js").bindOutlookActivationReview>;

export function createReviewedOutlookActivationFlow(
  approvals: Parameters<typeof createOutlookAssignmentActivationController>[0],
  readReview: (id: string, invocation: ActivationArgs[2]) =>
    (Omit<ActivationArgs[4], "canonical"> & { display: ReviewDisplay }) | undefined,
  requestApproval: typeof import("./mail-assignment-activation-approval.js").requireOutlookActivationApproval,
) {
  const activate = createOutlookAssignmentActivationController(approvals);
  const review = (id: string, invocation: ActivationArgs[2]) => {
    const saved = readReview(id, invocation);
    if (!saved || saved.draft.recipient !== invocation.sessionId) throw Error("assignment_review_unavailable");
    return structuredClone(saved);
  };
  const canonical = (saved: ReturnType<typeof review>) =>
    JSON.stringify([saved.display.canonical, saved.draft, saved.binding, saved.cadence]);
  return {
    prepare(id: string, invocation: ActivationArgs[2]) {
      const saved = review(id, invocation);
      return requestApproval(approvals, invocation, { ...saved.display, canonical: canonical(saved) });
    },
    execute(db: DatabaseSync, host: LiveHost, invocation: ActivationArgs[2], toolName: string,
      id: string, assertCurrent: () => void) {
      const current = review(id, invocation);
      const exact = canonical(current);
      return activate(db, host, invocation, toolName, { ...current, canonical: exact }, () => {
        assertCurrent();
        if (canonical(review(id, invocation)) !== exact) {
          throw Error("assignment_review_changed");
        }
      });
    },
  };
}

export const OUTLOOK_ASSIGNMENT_ACTIVATE_TOOL = "outlook_assignment_activate";

export function parseOutlookActivationToolInput(value: unknown): string {
  if (!value || Object.getPrototypeOf(value) !== Object.prototype ||
      Reflect.ownKeys(value).length !== 1 || !Object.hasOwn(value, "reviewId")) {
    throw Error("invalid_assignment_activation_input");
  }
  const id = (value as { reviewId: unknown }).reviewId;
  if (typeof id !== "string" || !/^[a-f0-9]{32}$/.test(id)) throw Error("invalid_assignment_activation_input");
  return id;
}

/** Hook/execution boundary: the only model input is a review selector.
 * The native caller context and current service own all other choices. */
export function createOutlookActivationToolHandlers(
  flow: ReturnType<typeof createReviewedOutlookActivationFlow>,
  getRuntime: () => { db: DatabaseSync; host: LiveHost; assertCurrent(): void } | undefined,
) {
  return {
    beforeCall(params: unknown, invocation: ActivationArgs[2]) {
      const runtime = getRuntime();
      if (!runtime) throw Error("assignment_activation_unavailable");
      runtime.assertCurrent();
      return flow.prepare(parseOutlookActivationToolInput(params), invocation);
    },
    execute(params: unknown, invocation: ActivationArgs[2]) {
      const id = parseOutlookActivationToolInput(params);
      const runtime = getRuntime();
      if (!runtime) throw Error("assignment_activation_unavailable");
      return flow.execute(runtime.db, runtime.host, invocation, OUTLOOK_ASSIGNMENT_ACTIVATE_TOOL, id, () => {
        if (getRuntime() !== runtime) throw Error("assignment_activation_runtime_changed");
        runtime.assertCurrent();
      });
    },
  };
}

/** Caller must verify ownership of the exact prior admission before calling.
 * Persist retirement and remove future due entries in the same transaction. */
export function retireOutlookAssignment(
  db: DatabaseSync, assignmentId: string, admissionId: string, assertCurrent: () => void,
): boolean {
  assertCurrent();
  const registry = createOutlookAdmissionRegistry(db);
  const due = createMailAssignmentDueStore(db);
  const ledger = createMailAssignmentLedger(db);
  createActivatedOutlookDraftStore(db);
  let retired: boolean;
  db.exec("BEGIN IMMEDIATE");
  try {
    assertCurrent();
    retired = registry.revoke(assignmentId, admissionId);
    if (retired) {
      due.remove(assignmentId);
      ledger.suspend(assignmentId, true);
      db.prepare("DELETE FROM assignment_activation_draft WHERE assignment_id=?").run(assignmentId);
      db.prepare("DELETE FROM assignment_pause WHERE assignment_id=?").run(assignmentId);
    }
    assertCurrent();
    db.exec("COMMIT");
  } catch (error) {
    db.exec("ROLLBACK");
    throw error;
  }
  if (retired) abortAssignmentWork(db, assignmentId);
  return retired;
}

function ownsAssignment(binding: AcquireArgs[1], current: AcquireArgs[1]["target"], live: LiveAssignmentControl) {
  const target = binding.target;
  if (target.agentId !== current.agentId || target.sessionKey !== current.sessionKey) return false;
  // A rotated DM session may manage only the same verified Telegram owner.
  // Legacy session-bound records still require the original incarnation.
  if (binding.standing) return !!live.recipient && isDeepStrictEqual(binding.recipient, live.recipient);
  return target.sessionId === current.sessionId && target.lifecycleRevision === current.lifecycleRevision;
}

type LiveAssignmentControl = {
  recipient?: AcquireArgs[1]["recipient"];
  agentId: string; sessionKey: string; sessionId: string; toolName: string; assertInvocationCurrent?: () => void;
};

/** Derive ownership from native execution. Protective operations remain
 * available when Graph access has already ended. */
function controlOwnedOutlookAssignment(
  db: DatabaseSync, host: Pick<LiveHost, "withCurrent">, live: LiveAssignmentControl,
  assignmentId: string, apply: (admissionId: string, assertCurrent: () => void, paused: boolean) => boolean,
) {
  return host.withCurrent({ agentId: live.agentId, sessionKey: live.sessionKey, toolName: live.toolName }, async current => {
    current.signal.throwIfAborted();
    current.assertCurrent();
    live.assertInvocationCurrent?.();
    const saved = createOutlookAdmissionRegistry(db).borrow(assignmentId, true);
    if (!saved) return false;
    const ownsTarget = () => current.target.agentId === live.agentId &&
      current.target.sessionKey === live.sessionKey && current.target.sessionId === live.sessionId &&
      ownsAssignment(saved.binding, current.target, live);
    const assert = () => {
      current.signal.throwIfAborted();
      current.assertCurrent();
      live.assertInvocationCurrent?.();
      if (!ownsTarget()) throw Error("assignment_control_not_owned");
    };
    if (!ownsTarget()) return false;
    assert();
    saved.assertCurrent();
    return apply(saved.binding.id, assert, saved.paused);
  });
}

export function retireOutlookAssignmentFromLiveTool(
  db: DatabaseSync, host: Pick<LiveHost, "withCurrent">, live: LiveAssignmentControl, assignmentId: string,
) {
  return controlOwnedOutlookAssignment(db, host, live, assignmentId,
    (id, assert) => retireOutlookAssignment(db, assignmentId, id, assert));
}

export function pauseOutlookAssignmentFromLiveTool(
  db: DatabaseSync, host: Pick<LiveHost, "withCurrent">, live: LiveAssignmentControl, assignmentId: string,
) {
  return controlOwnedOutlookAssignment(db, host, live, assignmentId, (id, assert, paused) => {
    assert();
    return paused || pauseOutlookAssignment(db, assignmentId, id, assert);
  });
}

export function pauseOutlookAssignment(db: DatabaseSync, assignmentId: string, id: string, assert: () => void) {
  const registry = createOutlookAdmissionRegistry(db);
  const ledger = createMailAssignmentLedger(db);
  let changed: boolean;
  db.exec("BEGIN IMMEDIATE");
  try {
    assert();
    changed = registry.setPaused(assignmentId, id, true);
    if (changed) ledger.suspend(assignmentId);
    assert();
    db.exec("COMMIT");
  } catch (error) {
    db.exec("ROLLBACK");
    throw error;
  }
  if (changed) abortAssignmentWork(db, assignmentId);
  return changed;
}

type ResumeHost = Pick<LiveHost, "withCurrent"> &
  Parameters<typeof import("./mail-assignment-wake.js").wakeMailAssignment>[0];

/** Internal resume boundary. The native caller must supply a confirmation
 * guard and a fresh policy check for the unchanged assignment and destination.
 * Never grant a new admission or unpause an assignment with unknown authority. */
export function resumeOutlookAssignmentFromLiveTool(
  db: DatabaseSync, host: ResumeHost,
  live: LiveAssignmentControl & { assertConfirmed(): void }, assignmentId: string,
  authorize: (binding: NonNullable<ReturnType<ReturnType<typeof createOutlookAdmissionRegistry>["borrow"]>>["binding"],
    signal: AbortSignal) => Promise<(() => void) | undefined>,
  edit?: { epoch: number; admissionId: string; draft: PreviewDraft },
) {
  return host.withCurrent({ agentId: live.agentId, sessionKey: live.sessionKey, toolName: live.toolName }, async current => {
    const assertLive = () => {
      current.signal.throwIfAborted();
      current.assertCurrent();
      live.assertInvocationCurrent?.();
      live.assertConfirmed();
    };
    assertLive();
    const registry = createOutlookAdmissionRegistry(db);
    const saved = registry.borrow(assignmentId, true);
    const exact = (a: AcquireArgs[1]["target"], b: AcquireArgs[1]["target"]) =>
      a.agentId === b.agentId && a.sessionKey === b.sessionKey && a.sessionId === b.sessionId &&
      a.lifecycleRevision === b.lifecycleRevision;
    if (!saved?.paused || !exact(saved.binding.target, current.target) ||
        current.target.agentId !== live.agentId || current.target.sessionKey !== live.sessionKey ||
        current.target.sessionId !== live.sessionId) return false;
    const result = await host.run(saved.binding.id, async background => {
      if (!exact(background.target, saved.binding.target)) return false;
      const assert = () => {
        assertLive();
        background.signal.throwIfAborted();
        background.assertCurrent();
        saved.assertCurrent();
      };
      assert();
      const policy = await authorize(saved.binding, AbortSignal.any([current.signal, background.signal]));
      assert();
      if (!policy) return false;
      policy();
      assert();
      if (!edit) return registry.setPaused(assignmentId, saved.binding.id, false);
      const { draft } = edit;
      if (saved.epoch !== edit.epoch || saved.binding.id !== edit.admissionId ||
          draft.agentId !== saved.binding.analysisAgentId || draft.recipient !== live.sessionId ||
          draft.folderId !== saved.binding.folderId || draft.connectionKey !== saved.binding.connectionKey) return false;
      db.exec("BEGIN IMMEDIATE");
      try {
        assert();
        policy();
        if (db.prepare("UPDATE assignment_activation_draft SET draft=? WHERE assignment_id=? AND admission_id=?")
          .run(JSON.stringify(draft), assignmentId, edit.admissionId).changes !== 1 ||
          !registry.setPaused(assignmentId, edit.admissionId, false)) throw Error("assignment_edit_stale");
        db.exec("COMMIT");
        return true;
      } catch (error) {
        db.exec("ROLLBACK");
        throw error;
      }
    });
    if (result.status !== "completed") return false;
    return result.value;
  });
}

/** Prepare an immutable review only after the caller has resolved the exact
 * source and private destination. This function performs no activation. */
export function prepareVerifiedOutlookActivationReview(
  draft: PreviewDraft,
  source: { connectionKey: string; folderId: string; connectionLabel: string; folderLabel: string },
  destination: { id: string; label: string },
  binding: LiveBinding,
  cadence: Parameters<typeof activateOutlookAssignment>[2],
) {
  if (source.connectionKey !== draft.connectionKey || source.folderId !== draft.folderId ||
      binding.connectionKey !== source.connectionKey || binding.folderId !== source.folderId ||
      binding.analysisAgentId !== draft.agentId) throw Error("assignment_review_source_changed");
  const display = bindOutlookActivationReview(draft, {
    connectionLabel: source.connectionLabel, folderLabel: source.folderLabel,
    destinationId: destination.id, destinationLabel: destination.label,
  }, cadence.intervalMs);
  return structuredClone({ display, draft, binding, cadence });
}

/** Destination evidence must come from the host, never from a chat label or
 * model-supplied recipient. V1 accepts the original private conversation only. */
export function bindOutlookPrivateReviewDestination(
  expected: { sessionKey: string; sessionId: string; personProfileId: string },
  observed: { sessionKey: string; sessionId: string; personProfileId?: string; visibility: "private" | "shared" | "unknown" },
) {
  if (!expected.sessionKey || !expected.sessionId || !expected.personProfileId ||
      observed.visibility !== "private" || observed.sessionKey !== expected.sessionKey ||
      observed.sessionId !== expected.sessionId || observed.personProfileId !== expected.personProfileId) {
    throw Error("assignment_private_destination_unverified");
  }
  return { id: expected.sessionId, label: "This private conversation" };
}

/** Discover only assignments belonging to this verified owner.
 * Do not enumerate messages, destinations, prompts or other sessions' IDs. */
export function listOutlookAssignmentsFromLiveTool(
  db: DatabaseSync, host: Pick<LiveHost, "withCurrent">, live: LiveAssignmentControl,
) {
  return host.withCurrent({ agentId: live.agentId, sessionKey: live.sessionKey, toolName: live.toolName }, async current => {
    const assert = () => {
      current.signal.throwIfAborted();
      current.assertCurrent();
      live.assertInvocationCurrent?.();
      if (current.target.agentId !== live.agentId || current.target.sessionKey !== live.sessionKey ||
          current.target.sessionId !== live.sessionId) throw Error("assignment_control_not_owned");
    };
    assert();
    const registry = createOutlookAdmissionRegistry(db);
    const assignments = [];
    for (const row of db.prepare("SELECT assignment_id FROM assignment_admission WHERE revoked=0").all()) {
      const assignmentId = String(row.assignment_id);
      const saved = registry.borrow(assignmentId, true);
      if (!saved || !ownsAssignment(saved.binding, current.target, live)) continue;
      assignments.push({ assignmentId, connectionKey: saved.binding.connectionKey, paused: saved.paused });
    }
    assert();
    return assignments;
  });
}

/** Content-free status only. A matching session key is insufficient after reset. */
export function readOutlookAssignmentHealthFromLiveTool(
  db: DatabaseSync, host: Pick<LiveHost, "withCurrent">,
  live: LiveAssignmentControl,
  assignmentId: string,
  inspectCron?: () => Promise<string>,
) {
  return host.withCurrent({ agentId: live.agentId, sessionKey: live.sessionKey, toolName: live.toolName }, async current => {
    current.signal.throwIfAborted();
    current.assertCurrent();
    const saved = createOutlookAdmissionRegistry(db).borrow(assignmentId, true);
    if (!saved) return undefined;
    if (current.target.agentId !== live.agentId || current.target.sessionKey !== live.sessionKey ||
        current.target.sessionId !== live.sessionId || !ownsAssignment(saved.binding, current.target, live)) return undefined;
    const cronStatus = await inspectCron?.();
    current.signal.throwIfAborted();
    current.assertCurrent();
    saved.assertCurrent();
    const result = createMailAssignmentLedger(db).health(assignmentId);
    if (!result) return undefined;
    // Observed health, not a promise that the next host or Graph check will pass.
    const monitoringObservation = saved.paused ? "paused"
      : cronStatus !== "matching" || result.checkInterrupted || (!result.baselineEstablished && result.possibleGap) ? "interrupted"
      : !result.baselineEstablished ? "initializing" : "tracking_last_observed";
    return { ...result, paused: saved.paused, monitoringObservation,
      ...(cronStatus === undefined ? {} : { cronStatus }) };
  });
}
