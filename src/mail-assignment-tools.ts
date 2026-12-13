import { standingConsent, assertStandingConsent, type StandingPolicy } from "./mail-assignment-standing.js";
import { randomBytes } from "node:crypto";
import type { DatabaseSync } from "node:sqlite";
import { previewMailAssignment } from "./mail-assignment-draft.js";
import { createOutlookAdmissionRegistry } from "./mail-assignment-admission.js";
import { previewAuthorizedMailSample } from "./mail-assignment-sample.js";
import { checkRecipient, confirmedReceipt, originalPrivateRecipient, type Delivery, type Recipient } from "./mail-assignment-delivery.js";
import { resolveOutlookAssignmentSource, type createOutlookAssignmentGraphPolicyLoader } from "./mail-assignment-graph-policy.js";
import {
  createActivatedOutlookDraftStore, commitAssignment,
  activateOutlookAssignmentFromLiveTool, parseOutlookActivationToolInput, retireOutlookAssignment,
  prepareVerifiedOutlookActivationReview, OUTLOOK_ASSIGNMENT_ACTIVATE_TOOL,
} from "./mail-assignment-activation.js";
import {
  createOutlookActivationApprovals, createOutlookActivationReviewStore, requireOutlookActivationApproval,
} from "./mail-assignment-activation-approval.js";
import type { createOutlookCronInspectionService } from "./mail-assignment-cron-service.js";

type Invocation = Parameters<ReturnType<typeof createOutlookActivationApprovals>["prepare"]>[0];
type Review = ReturnType<typeof prepareVerifiedOutlookActivationReview> & { epoch?: number; service: ReturnType<StandingPolicy> };
type Runtime = {
  db: DatabaseSync;
  host: Pick<Parameters<typeof activateOutlookAssignmentFromLiveTool>[1], "withCurrent">;
  standingPolicy: StandingPolicy;
  complete: Parameters<typeof previewAuthorizedMailSample>[2];
  policy: ReturnType<typeof createOutlookAssignmentGraphPolicyLoader>;
  delivery: Delivery;
  cron: ReturnType<typeof createOutlookCronInspectionService>;
  assertCurrent(): void;
};
type DraftInput = Pick<Review["draft"], "connectionKey" | "folderId" | "delivery" | "assignment" | "expectedOutput"> &
  Partial<Pick<Review["draft"], "sender" | "subjectContains">>;
type Context = Parameters<typeof originalPrivateRecipient>[0];
const id = () => randomBytes(16).toString("hex");
const intervalMs = 300_000;

type Test = "outlook_assignment_sample" | "outlook_assignment_notify";
function testInput(name: Test, params: unknown) {
  if (name === "outlook_assignment_notify") return { reviewId: parseOutlookActivationToolInput(params), messageId: undefined };
  if (!params || typeof params !== "object" || Reflect.ownKeys(params).length !== 2) throw Error("invalid_sample");
  const { reviewId, messageId } = params as Record<string, unknown>;
  if (typeof messageId !== "string" || !/^[a-zA-Z0-9_+=-]{1,512}$/.test(messageId)) throw Error("invalid_sample");
  return { reviewId: parseOutlookActivationToolInput({ reviewId }), messageId };
}

/** Veto only: never use this observation to grant or redirect delivery. */
export function retireConflictingProfiles(db: DatabaseSync, current: Recipient, assertCurrent: () => void) {
  if (!current.profileId) return;
  assertCurrent();
  const registry = createOutlookAdmissionRegistry(db);
  for (const row of db.prepare("SELECT assignment_id FROM assignment_admission WHERE revoked=0").all()) {
    const saved = registry.borrow(String(row.assignment_id), true)?.binding;
    const r = saved?.recipient;
    if (saved?.standing && r?.channel === current.channel && r.accountId === current.accountId &&
        r.chatId === current.chatId && r.senderId === current.senderId && r.profileId !== current.profileId)
      retireOutlookAssignment(db, saved.assignmentId, saved.id, assertCurrent);
  }
}

export function createAssignmentTools(runtime: Runtime) {
  const approvals = createOutlookActivationApprovals();
  const reviews = createOutlookActivationReviewStore<Review>();
  function read(params: unknown, invocation: Invocation) {
    runtime.assertCurrent();
    const review = reviews.read(parseOutlookActivationToolInput(params), invocation);
    if (!review) throw Error("assignment_review_unavailable");
    return review;
  }
  function route(review: Review, context: Context, guard: () => void, signal: AbortSignal) {
    guard();
    signal.throwIfAborted();
    runtime.assertCurrent();
    const { binding, epoch } = review;
    if (JSON.stringify(originalPrivateRecipient(context)) !== JSON.stringify(binding.recipient))
      throw Error("assignment_destination_changed");
    if (epoch !== undefined) {
      const current = createOutlookAdmissionRegistry(runtime.db).borrow(binding.assignmentId, true);
      if (!current?.paused || current.epoch !== epoch || current.binding.id !== binding.id) throw Error("assignment_edit_stale");
    }
    if (JSON.stringify(runtime.standingPolicy(binding)) !== JSON.stringify(review.service))
      throw Error("assignment_service_denied");
    return checkRecipient(runtime.delivery, binding.recipient);
  }
  return {
    clear(sessionId: string) { approvals.clearSession(sessionId); reviews.clearSession(sessionId); },
    async revise(input: { assignmentId: string; epoch?: number } & Partial<Omit<DraftInput, "connectionKey" | "folderId">>,
      invocation: Invocation, context: Context, guard: () => void, signal: AbortSignal) {
      guard();
      const saved = createOutlookAdmissionRegistry(runtime.db).borrow(input.assignmentId, true);
      if (!saved?.paused || (input.epoch !== undefined && saved.epoch !== input.epoch)) throw Error("assignment_pause_required");
      const { binding } = saved;
      if (binding.target.agentId !== invocation.agentId || binding.target.sessionKey !== invocation.sessionKey ||
          !binding.standing || !binding.mailboxKey ||
          JSON.stringify(binding.recipient) !== JSON.stringify(originalPrivateRecipient(context))) throw Error("assignment_not_owned");
      const draft = createActivatedOutlookDraftStore(runtime.db).read(input.assignmentId, binding.id);
      if (!draft) throw Error("assignment_not_owned");
      return this.review({ ...draft, sender: input.sender ?? draft.sender, subjectContains: input.subjectContains ?? draft.subjectContains,
        delivery: input.delivery ?? draft.delivery, assignment: input.assignment ?? draft.assignment,
        expectedOutput: input.expectedOutput ?? draft.expectedOutput }, invocation, context, () => {
        guard();
        saved.assertCurrent();
      }, signal, { id: binding.id, assignmentId: binding.assignmentId, epoch: saved.epoch, mailboxKey: binding.mailboxKey });
    },
    async review(input: DraftInput, invocation: Invocation, context: Context, guard: () => void, signal: AbortSignal,
      prior?: { id: string; assignmentId: string; epoch: number; mailboxKey: string }) {
      guard();
      const recipient = originalPrivateRecipient(context);
      const { connectionKey, folderId, assignment, expectedOutput, delivery, sender = "", subjectContains = "" } = input;
      const agentId = invocation.agentId;
      const preview = previewMailAssignment({ connectionKey, folderId, assignment, expectedOutput, delivery,
        sender, subjectContains, folderPath: folderId, agentId, recipient: invocation.sessionId },
        [{ key: connectionKey, label: connectionKey }], [agentId]);
      if (!preview.ok) throw Error("invalid_assignment_preview");
      const binding = { id: prior?.id ?? id(), assignmentId: prior?.assignmentId ?? id(), connectionKey, folderId, analysisAgentId: agentId, recipient };
      runtime.standingPolicy(binding);
      await runtime.delivery.load(checkRecipient(runtime.delivery, recipient));
      guard();
      const source = await resolveOutlookAssignmentSource(runtime.policy, binding, guard, signal);
      guard();
      if (prior && prior.mailboxKey !== source.mailboxKey) throw Error("assignment_source_changed");
      const snapshot = prepareVerifiedOutlookActivationReview({ ...preview.draft, folderPath: source.folderLabel },
        source,
        { id: invocation.sessionId, label: "Telegram DM " + recipient.chatId + " via " + recipient.accountId },
        { ...binding, mailboxKey: source.mailboxKey }, { dueMs: Date.now(), intervalMs });
      const reviewId = id();
      const service = runtime.standingPolicy(binding);
      reviews.save(reviewId, invocation, { ...snapshot, service, epoch: prior?.epoch });
      const { canonical: _, ...display } = snapshot.display;
      return { reviewId, ...display, monitoring: false,
        ...(prior ? { resumeId: prior.assignmentId, change: "Apply these settings and resume from a fresh baseline only on approval." } : {}),
        scope: "Existing mail is skipped. Direct delivery, rules and older messages moved in count; read changes do not. Sender is not authentication. Brief moves can be missed.",
        model: service.model, duration: "Until revoked, subject to current permissions. Use outlook_assignment_pause or outlook_assignment_revoke with the assignment ID in this DM.",
        limits: "Tool-free analysis only. No Outlook changes, links or attachments. Five-minute target, not real time.",
        privacy: "Selected subject and body go to the configured model. Private results expire after delivery or 24h; channel and model retention are separate." };
    },
    before(params: unknown, invocation: Invocation, test?: Test) {
      if (test) {
        const { reviewId, messageId } = testInput(test, params);
        const review = read({ reviewId }, invocation);
        return requireOutlookActivationApproval(approvals, invocation, {
          ...review.display, model: review.service.model, canonical: JSON.stringify([test, review, messageId]),
        }, { messageId });
      }
      const review = read(params, invocation);
      return requireOutlookActivationApproval(approvals, invocation, { ...review.display,
        model: review.service.model, resumeId: review.epoch === undefined ? undefined : review.binding.assignmentId, canonical: JSON.stringify(review) });
    },
    async test(name: Test, params: unknown, invocation: Invocation, context: Context, guard: () => void, signal: AbortSignal) {
      const { reviewId, messageId } = testInput(name, params);
      const review = read({ reviewId }, invocation);
      if (!approvals.consume(invocation, JSON.stringify([name, review, messageId]))) throw Error("assignment_test_approval_required");
      return runtime.host.withCurrent({ agentId: invocation.agentId, sessionKey: invocation.sessionKey, toolName: name }, async live => {
        const combined = AbortSignal.any([signal, live.signal]);
        const assert = () => {
          live.assertCurrent();
          if (live.target.agentId !== invocation.agentId || live.target.sessionId !== invocation.sessionId ||
              live.target.sessionKey !== invocation.sessionKey) throw Error("assignment_target_changed");
          return route(review, context, guard, combined);
        };
        const recipient = assert();
        const policy = await runtime.policy(review.binding);
        const current = () => { assert(); policy.assertCurrent(); };
        current();
        if (!messageId) {
          const adapter = await runtime.delivery.load(recipient);
          current();
          const receipt = await adapter.sendText("Outlook assignment test only — synthetic data. Monitoring was not started.", combined);
          return { synthetic: true, confirmed: confirmedReceipt(recipient, receipt) };
        }
        const { connectionKey, folderId, agentId } = review.draft;
        return previewAuthorizedMailSample(review.draft, {
          connectionKey, folderId, agentId, messageId, listedId: true, signal: combined, assertCurrent: current,
          tokenForExactBinding: signal => policy.tokenForExactBinding(signal, current),
        }, input => runtime.complete({ ...input, model: review.service.model }));
      });
    },
    async activate(params: unknown, invocation: Invocation, context: Context, guard: () => void, signal: AbortSignal) {
      const review = read(params, invocation);
      const { binding, cadence, draft } = review;
      if (!approvals.consume(invocation, JSON.stringify(review))) throw Error("assignment_activation_approval_required");
      const assert = () => { route(review, context, guard, signal); };
      assert();
      await runtime.delivery.load(binding.recipient!);
      const source = await resolveOutlookAssignmentSource(runtime.policy, binding, assert, signal);
      if (source.folderLabel !== review.display.folder || source.mailboxKey !== binding.mailboxKey) throw Error("assignment_folder_changed");
      const policy = await runtime.policy(binding);
      const current = () => { assert(); policy.assertCurrent(); };
      current();
      const activated = await runtime.host.withCurrent({ agentId: invocation.agentId,
        sessionKey: invocation.sessionKey, toolName: OUTLOOK_ASSIGNMENT_ACTIVATE_TOOL }, async live => {
        const { target } = live;
        const saved = { ...binding, target: { agentId: target.agentId, sessionKey: target.sessionKey,
          sessionId: target.sessionId, lifecycleRevision: target.lifecycleRevision } };
        const approved = { ...saved, standing: standingConsent(saved, draft, () => review.service) };
        const check = () => {
          current();
          live.signal.throwIfAborted();
          live.assertCurrent();
          if (target.agentId !== invocation.agentId || target.sessionKey !== invocation.sessionKey ||
              target.sessionId !== invocation.sessionId) throw Error("assignment_target_changed");
          assertStandingConsent(approved, draft, runtime.standingPolicy);
        };
        check();
        const status = await runtime.cron.inspect();
        check();
        if (status !== "matching" && (review.epoch !== undefined || status !== "not_configured" ||
            await runtime.cron.stage({ activate: true, agentId: invocation.agentId, intervalMs, assertCurrent: check }) !== "matching"))
          throw Error("assignment_cron_interrupted");
        check();
        return commitAssignment(runtime.db, approved, draft, cadence.dueMs, cadence.intervalMs, check, review.epoch);
      });
      if (!activated) throw Error("assignment_host_admission_denied");
      return { assignmentId: binding.assignmentId, monitoring: "initializing", pauseTool: "outlook_assignment_pause" };
    },
  };
}
