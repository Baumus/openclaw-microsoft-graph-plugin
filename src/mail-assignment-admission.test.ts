import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { DatabaseSync } from "node:sqlite";
import { expect, it, vi } from "vitest";
import { acquireOutlookAssignmentAdmission, createOutlookAdmissionRegistry } from "./mail-assignment-admission.js";

const target = { agentId: "owner", sessionKey: "chat", sessionId: "session", lifecycleRevision: "rev" };
const binding = { id: "host-id", assignmentId: "assignment", folderId: "folder", connectionKey: "account", analysisAgentId: "analysis", target };

it("requires a restart-recoverable host admission to the exact original target", async () => {
  const admit = vi.fn(async () => ({ recoverable: true, target }));
  expect(await acquireOutlookAssignmentAdmission({ admit }, binding, "activate", () => {})).toEqual(binding);
  expect(admit).toHaveBeenCalledExactlyOnceWith({ id: "host-id", agentId: "owner", sessionKey: "chat", toolName: "activate" });
  admit.mockResolvedValueOnce({ recoverable: false, target });
  expect(await acquireOutlookAssignmentAdmission({ admit }, binding, "activate", () => {})).toBeUndefined();
  admit.mockResolvedValueOnce({ recoverable: true, target: { ...target, sessionId: "reset" } });
  expect(await acquireOutlookAssignmentAdmission({ admit }, binding, "activate", () => {})).toBeUndefined();
});

it("refuses to return an admission if the activation was revoked while waiting", async () => {
  let current = true;
  await expect(acquireOutlookAssignmentAdmission({ async admit() {
    current = false;
    return { recoverable: true, target };
  } }, binding, "activate", () => { if (!current) throw Error("revoked"); })).rejects.toThrow("revoked");
});

it("retains the exact references and invalidates a live borrow on individual revocation", () => {
  using db = new DatabaseSync(":memory:");
  const registry = createOutlookAdmissionRegistry(db);
  registry.add(binding);
  registry.add({ ...binding, id: "another-host-id", assignmentId: "another" });
  const reopened = createOutlookAdmissionRegistry(db);
  const borrowed = reopened.borrow(binding.assignmentId)!;
  expect(borrowed.binding).toEqual(binding);
  expect(registry.revoke(binding.assignmentId, "wrong-admission")).toBe(false);
  expect(borrowed.assertCurrent).not.toThrow();
  expect(registry.revoke(binding.assignmentId, binding.id)).toBe(true);
  expect(borrowed.assertCurrent).toThrow("outlook_assignment_admission_retired");
  expect(reopened.borrow(binding.assignmentId)).toBeUndefined();
  expect(reopened.borrow("another")?.assertCurrent).not.toThrow();
  expect(() => registry.add(binding)).toThrow();
});

it("restores only non-revoked assignment references after closing the database", () => {
  const dir = mkdtempSync(join(tmpdir(), "outlook-admission-"));
  const file = join(dir, "assignments.sqlite");
  const other = { ...binding, id: "host-two", assignmentId: "two" };
  try {
    {
      using db = new DatabaseSync(file);
      const registry = createOutlookAdmissionRegistry(db);
      registry.add(binding);
      registry.add(other);
      expect(registry.revoke(binding.assignmentId, binding.id)).toBe(true);
    }
    {
      using db = new DatabaseSync(file);
      const registry = createOutlookAdmissionRegistry(db);
      expect(registry.borrow(binding.assignmentId)).toBeUndefined();
      expect(registry.borrow(other.assignmentId)?.binding).toEqual(other);
      expect(() => registry.add(binding)).toThrow();
    }
  } finally { rmSync(dir, { recursive: true, force: true }); }
});

it("commits admission and due state together and rolls back a failed cadence", async () => {
  using db = new DatabaseSync(":memory:");
  const { activateOutlookAssignment, createActivatedOutlookDraftStore } = await import("./mail-assignment-activation.js");
  const { createMailAssignmentDueStore } = await import("./mail-assignment-due.js");
  const { createMailAssignmentLedger } = await import("./mail-assignment-ledger.js");
  const draft = { connectionKey: "account", folderId: "folder", folderPath: "Inbox", agentId: "analysis", sender: "", subjectContains: "", assignment: "Find action", expectedOutput: "Next step", recipient: "fixture", delivery: "prompt" as const };
  const host = { async admit() { return { recoverable: true, target }; } };
  const registry = createOutlookAdmissionRegistry(db);
  await expect(activateOutlookAssignment(db, [host, binding, "activate", () => {}],
    { dueMs: 100, intervalMs: 0 }, draft)).rejects.toThrow("invalid_assignment_cadence");
  expect(registry.borrow(binding.assignmentId)).toBeUndefined();
  expect(createMailAssignmentLedger(db).read(binding.assignmentId)).toBeUndefined();
  expect(await activateOutlookAssignment(db, [host, binding, "activate", () => {}],
    { dueMs: 100, intervalMs: 60_000 }, draft)).toBe(true);
  expect(registry.borrow(binding.assignmentId)?.binding).toEqual(binding);
  const drafts = createActivatedOutlookDraftStore(db);
  expect(drafts.read(binding.assignmentId, "wrong-admission")).toBeUndefined();
  expect(drafts.read(binding.assignmentId, binding.id)).toEqual(draft);
  expect(createMailAssignmentDueStore(db).takeDue(100, 8)).toEqual([binding.assignmentId]);
});

it("derives the saved target from native execution and refuses a superseded approval", async () => {
  using db = new DatabaseSync(":memory:");
  const { activateOutlookAssignmentFromLiveTool } = await import("./mail-assignment-activation.js");
  type Host = Parameters<typeof activateOutlookAssignmentFromLiveTool>[1];
  const draft = { connectionKey: "account", folderId: "folder", folderPath: "Inbox", agentId: "analysis",
    sender: "", subjectContains: "", assignment: "Find action", expectedOutput: "Next step", recipient: "fixture", delivery: "prompt" as const };
  const { target: _target, ...intent } = binding;
  let observed = { ...target, sessionKey: "foreign" };
  let approved = true;
  const admit = vi.fn(async () => ({ recoverable: true, target }));
  const withCurrent: Host["withCurrent"] = async (input, run) => {
    expect(input).toEqual({ agentId: "owner", sessionKey: "chat", toolName: "activate" });
    return run({ target: observed, signal: new AbortController().signal, assertCurrent() {} });
  };
  const activate = () => activateOutlookAssignmentFromLiveTool(db, { admit, withCurrent },
    { agentId: "owner", sessionKey: "chat", sessionId: "session", toolName: "activate", assertApproved() {
      if (!approved) throw Error("approval_retired");
    } }, intent, { dueMs: 100, intervalMs: 60_000 }, draft);
  await expect(activate()).rejects.toThrow("outlook_assignment_activation_target_changed");
  expect(admit).not.toHaveBeenCalled();
  observed = { ...target, sessionId: "reset-session" };
  await expect(activate()).rejects.toThrow("outlook_assignment_activation_target_changed");
  expect(admit).not.toHaveBeenCalled();
  observed = target;
  admit.mockImplementationOnce(async () => { approved = false; return { recoverable: true, target }; });
  await expect(activate()).rejects.toThrow("approval_retired");
  const registry = createOutlookAdmissionRegistry(db);
  expect(registry.borrow(binding.assignmentId)).toBeUndefined();
  approved = true;
  expect(await activate()).toBe(true);
  expect(registry.borrow(binding.assignmentId)?.binding.target).toEqual(target);
});

it("commits only after the exact native decision and never replays it", async () => {
  using db = new DatabaseSync(":memory:");
  const { createOutlookAssignmentActivationController } = await import("./mail-assignment-activation.js");
  const { createOutlookActivationApprovals } = await import("./mail-assignment-activation-approval.js");
  const approvals = createOutlookActivationApprovals();
  const activate = createOutlookAssignmentActivationController(approvals);
  const invocation = { callId: "call", ...target };
  const draft = { connectionKey: "account", folderId: "folder", folderPath: "Inbox", agentId: "analysis",
    sender: "", subjectContains: "", assignment: "Find action", expectedOutput: "Next step", recipient: "fixture", delivery: "prompt" as const };
  const admit = vi.fn(async () => ({ recoverable: true, target }));
  type Host = Parameters<typeof activate>[1];
  const host: Host = { admit, async withCurrent(_input, run) {
    return run({ target, signal: new AbortController().signal, assertCurrent() {} });
  } };
  const { target: _target, ...intent } = binding;
  const review = { canonical: "exact", draft, binding: intent, cadence: { dueMs: 100, intervalMs: 60_000 } };
  const run = (canonical: string) => activate(db, host, invocation, "activate", { ...review, canonical }, () => {});
  const resolve = approvals.prepare(invocation, review.canonical);
  await expect(run("exact")).rejects.toThrow("assignment_activation_approval_required");
  resolve("allow-once");
  await expect(run("changed")).rejects.toThrow("assignment_activation_approval_required");
  expect(admit).not.toHaveBeenCalled();
  expect(await run("exact")).toBe(true);
  await expect(run("exact")).rejects.toThrow("assignment_activation_approval_required");
  expect(admit).toHaveBeenCalledTimes(1);
  expect(createOutlookAdmissionRegistry(db).borrow(binding.assignmentId)?.binding).toEqual(binding);
});

it("refuses a changed activation binding even when the display digest is unchanged", async () => {
  using db = new DatabaseSync(":memory:");
  const { createReviewedOutlookActivationFlow } = await import("./mail-assignment-activation.js");
  const { createOutlookActivationApprovals, requireOutlookActivationApproval } = await import("./mail-assignment-activation-approval.js");
  const { target: _target, ...intent } = binding;
  const draft = { connectionKey: "account", folderId: "folder", folderPath: "Inbox", agentId: "analysis",
    sender: "", subjectContains: "", assignment: "Find action", expectedOutput: "Next step", recipient: target.sessionId, delivery: "prompt" as const };
  const display = { canonical: "same", connection: "Fixture", folder: "Inbox", agent: "analysis",
    selection: "All additions", assignment: "Find action", expectedOutput: "Next step", destination: "Private chat" };
  let saved = { display, draft, binding: intent, cadence: { dueMs: 100, intervalMs: 60_000 } };
  const flow = createReviewedOutlookActivationFlow(createOutlookActivationApprovals(), () => saved, requireOutlookActivationApproval);
  const invocation = { callId: "call", ...target };
  const admit = vi.fn(async () => ({ recoverable: true, target }));
  type Host = Parameters<typeof flow.execute>[1];
  const host: Host = { admit, async withCurrent(_input, run) {
    return run({ target, signal: new AbortController().signal, assertCurrent() {} });
  } };
  expect(() => flow.prepare("review", { ...invocation, sessionId: "foreign" }))
    .toThrow("assignment_review_unavailable");
  flow.prepare("review", invocation).requireApproval.onResolution("allow-once");
  const original = saved;
  saved = { ...saved, draft: { ...draft, recipient: "foreign" } };
  expect(() => flow.execute(db, host, invocation, "activate", "review", () => {}))
    .toThrow("assignment_review_unavailable");
  saved = { ...original, binding: { ...intent, id: "changed" } };
  await expect(flow.execute(db, host, invocation, "activate", "review", () => {}))
    .rejects.toThrow("assignment_activation_approval_required");
  expect(admit).not.toHaveBeenCalled();
});

it("accepts only a review selector, not player-supplied activation details", async () => {
  const { parseOutlookActivationToolInput } = await import("./mail-assignment-activation.js");
  const reviewId = "a".repeat(32);
  expect(parseOutlookActivationToolInput({ reviewId })).toBe(reviewId);
  for (const value of [{ reviewId, accountId: "other" }, { reviewId, confirmed: true }, { reviewId: "../private" }, []]) {
    expect(() => parseOutlookActivationToolInput(value)).toThrow("invalid_assignment_activation_input");
  }
});

it("lists only active or paused assignments for the original session incarnation", async () => {
  using db = new DatabaseSync(":memory:");
  const { listOutlookAssignmentsFromLiveTool } = await import("./mail-assignment-activation.js");
  const registry = createOutlookAdmissionRegistry(db);
  registry.add(binding);
  registry.add({ ...binding, id: "host-two", assignmentId: "two" });
  registry.add({ ...binding, id: "old", assignmentId: "old", target: { ...binding.target, lifecycleRevision: "old" } });
  registry.setPaused("two", "host-two", true);
  const items = await listOutlookAssignmentsFromLiveTool(db, {
    async withCurrent(_, run) { return run({ target: binding.target, assertCurrent() {}, signal: new AbortController().signal }); },
  }, { ...binding.target, toolName: "outlook_assignment_status" });
  expect(items).toHaveLength(2);
  expect(items).toContainEqual({ assignmentId: "two", connectionKey: binding.connectionKey, paused: true });
});

it("retires the exact assignment and removes only its due entry", async () => {
  using db = new DatabaseSync(":memory:");
  const { retireOutlookAssignment } = await import("./mail-assignment-activation.js");
  const { createMailAssignmentDueStore } = await import("./mail-assignment-due.js");
  const registry = createOutlookAdmissionRegistry(db);
  const due = createMailAssignmentDueStore(db);
  registry.add(binding);
  registry.add({ ...binding, id: "host-two", assignmentId: "two" });
  due.add(binding.assignmentId, 0, 60_000);
  due.add("two", 0, 60_000);
  const running = registry.borrow(binding.assignmentId)!;
  expect(retireOutlookAssignment(db, binding.assignmentId, "wrong", () => {})).toBe(false);
  expect(running.assertCurrent).not.toThrow();
  expect(retireOutlookAssignment(db, binding.assignmentId, binding.id, () => {})).toBe(true);
  expect(running.assertCurrent).toThrow("outlook_assignment_admission_retired");
  expect(due.takeDue(0, 8)).toEqual(["two"]);
  expect(registry.borrow("two")).toBeDefined();
});

it("refuses retirement from a different incarnation of the same session key", async () => {
  using db = new DatabaseSync(":memory:");
  const { retireOutlookAssignmentFromLiveTool } = await import("./mail-assignment-activation.js");
  const registry = createOutlookAdmissionRegistry(db);
  registry.add(binding);
  type Host = Parameters<typeof retireOutlookAssignmentFromLiveTool>[1];
  const retire = (sessionId: string) => {
    const host: Host = { async withCurrent(_input, run) {
      return run({ target: { ...target, sessionId }, signal: new AbortController().signal, assertCurrent() {} });
    } };
    return retireOutlookAssignmentFromLiveTool(db, host, { ...target, sessionId, toolName: "retire" }, binding.assignmentId);
  };
  expect(await retire("foreign-session")).toBe(false);
  expect(registry.borrow(binding.assignmentId)).toBeDefined();
  expect(await retire(target.sessionId)).toBe(true);
  expect(registry.borrow(binding.assignmentId)).toBeUndefined();
});

it("prepares a review only for the verified source and private destination", async () => {
  const { prepareVerifiedOutlookActivationReview } = await import("./mail-assignment-activation.js");
  const draft = { connectionKey: "account", folderId: "folder", folderPath: "Inbox", agentId: "analysis",
    sender: "", subjectContains: "", assignment: "Find action", expectedOutput: "Next step", recipient: "fixture", delivery: "prompt" as const };
  const source = { connectionKey: "account", folderId: "folder", connectionLabel: "Work", folderLabel: "Inbox" };
  const dest = { id: "fixture", label: "Private chat" };
  const { target: _target, ...intent } = binding;
  const cadence = { dueMs: 100, intervalMs: 60_000 };
  expect(() => prepareVerifiedOutlookActivationReview(draft, { ...source, folderId: "wrong" }, dest, intent, cadence))
    .toThrow("assignment_review_source_changed");
  expect(() => prepareVerifiedOutlookActivationReview(draft, source, { ...dest, id: "wrong" }, intent, cadence))
    .toThrow("assignment_approval_binding_invalid");
  const reviewed = prepareVerifiedOutlookActivationReview(draft, source, dest, intent, cadence);
  draft.assignment = "Changed";
  expect(reviewed.draft.assignment).toBe("Find action");
  expect(reviewed.display.destination).toBe("Private chat (prompt)");
});

it("refuses shared, foreign and reset destinations before review", async () => {
  const { bindOutlookPrivateReviewDestination } = await import("./mail-assignment-activation.js");
  const expected = { sessionKey: "chat", sessionId: "session", personProfileId: "person" };
  const observed = { ...expected, visibility: "private" as const };
  expect(bindOutlookPrivateReviewDestination(expected, observed)).toEqual({ id: "session", label: "This private conversation" });
  for (const other of [{ ...observed, visibility: "shared" as const }, { ...observed, sessionId: "reset" },
    { ...observed, personProfileId: undefined }, { ...observed, personProfileId: "other" }]) {
    expect(() => bindOutlookPrivateReviewDestination(expected, other)).toThrow("assignment_private_destination_unverified");
  }
});

it("shows only content-free health to the owning session and hides revoked assignments", async () => {
  using db = new DatabaseSync(":memory:");
  const { readOutlookAssignmentHealthFromLiveTool } = await import("./mail-assignment-activation.js");
  const { createMailAssignmentLedger } = await import("./mail-assignment-ledger.js");
  const registry = createOutlookAdmissionRegistry(db);
  registry.add(binding);
  createMailAssignmentLedger(db).initialize(binding.assignmentId);
  type Host = Parameters<typeof readOutlookAssignmentHealthFromLiveTool>[1];
  const host: Host = { async withCurrent(_input, run) {
    return run({ target, signal: new AbortController().signal, assertCurrent() {} });
  } };
  let inspections = 0;
  const read = (sessionId: string, inspect = async () => { inspections++; return "disabled"; }) =>
    readOutlookAssignmentHealthFromLiveTool(db, host,
      { ...target, sessionId, toolName: "status" }, binding.assignmentId, inspect);
  expect(await read("foreign")).toBeUndefined();
  expect(await read(target.sessionId)).toMatchObject({ queued: 0, processed: 0, cronStatus: "disabled", monitoringObservation: "interrupted" });
  expect(await read(target.sessionId, async () => "matching")).toMatchObject({ monitoringObservation: "initializing" });
  registry.setPaused(binding.assignmentId, binding.id, true);
  expect(await read(target.sessionId, async () => "matching")).toMatchObject({ monitoringObservation: "paused" });
  await expect(read(target.sessionId, async () => {
    registry.revoke(binding.assignmentId, binding.id);
    return "matching";
  })).rejects.toThrow();
  expect(await read(target.sessionId)).toBeUndefined();
  expect(inspections).toBe(1);
});

it("persists an individual pause, excludes it from ticks, and never revives an old borrow on resume", async () => {
  const { createMailAssignmentDueStore } = await import("./mail-assignment-due.js");
  const dir = mkdtempSync(join(tmpdir(), "outlook-assignment-pause-"));
  const path = join(dir, "test.sqlite");
  try {
    {
      using db = new DatabaseSync(path);
      const registry = createOutlookAdmissionRegistry(db);
      const due = createMailAssignmentDueStore(db);
      registry.add(binding);
      registry.add({ ...binding, id: "other-admission", assignmentId: "other" });
      due.add(binding.assignmentId, 0, 100);
      due.add("other", 0, 100);
      const borrow = registry.borrow(binding.assignmentId)!;
      expect(registry.setPaused(binding.assignmentId, "wrong-admission", true)).toBe(false);
      expect(registry.setPaused(binding.assignmentId, binding.id, true)).toBe(true);
      expect(registry.borrow(binding.assignmentId)).toBeUndefined();
      expect(() => borrow.assertCurrent()).toThrow("outlook_assignment_intent_changed");
      expect(due.takeDue(0, 8)).toEqual(["other"]);
      expect(registry.setPaused(binding.assignmentId, binding.id, false)).toBe(true);
      expect(() => borrow.assertCurrent()).toThrow("outlook_assignment_intent_changed");
      expect(registry.setPaused(binding.assignmentId, binding.id, true)).toBe(true);
    }
    {
      using db = new DatabaseSync(path);
      const registry = createOutlookAdmissionRegistry(db);
      const due = createMailAssignmentDueStore(db);
      expect(registry.borrow(binding.assignmentId, true)?.paused).toBe(true);
      expect(due.takeDue(100, 8)).toEqual(["other"]);
      expect(registry.revoke(binding.assignmentId, binding.id)).toBe(true);
      expect(registry.setPaused(binding.assignmentId, binding.id, false)).toBe(false);
      expect(registry.borrow(binding.assignmentId, true)).toBeUndefined();
    }
  } finally { rmSync(dir, { recursive: true, force: true }); }
});

it("allows only the exact live assignment owner to pause, even without Graph access", async () => {
  using db = new DatabaseSync(":memory:");
  const { pauseOutlookAssignmentFromLiveTool } = await import("./mail-assignment-activation.js");
  const registry = createOutlookAdmissionRegistry(db);
  registry.add(binding);
  let liveTarget = { ...target, lifecycleRevision: "reset" };
  const host: Parameters<typeof pauseOutlookAssignmentFromLiveTool>[1] = {
    async withCurrent(_input, run) {
      return run({ target: liveTarget, signal: new AbortController().signal, assertCurrent() {} });
    },
  };
  const live = { ...target, toolName: "outlook_assignment_pause" };
  const pause = () => pauseOutlookAssignmentFromLiveTool(db, host, live, binding.assignmentId);
  expect(await pause()).toBe(false);
  expect(registry.borrow(binding.assignmentId)?.paused).toBe(false);
  liveTarget = target;
  await expect(pauseOutlookAssignmentFromLiveTool(db, host, { ...live,
    assertInvocationCurrent() { throw Error("stale invocation"); },
  }, binding.assignmentId)).rejects.toThrow("stale invocation");
  expect(registry.borrow(binding.assignmentId)?.paused).toBe(false);
  expect(await pause()).toBe(true);
  expect(await pause()).toBe(true);
  expect(registry.borrow(binding.assignmentId)).toBeUndefined();
});

it("resumes only a paused assignment with the exact still-recoverable host admission and current policy", async () => {
  using db = new DatabaseSync(":memory:");
  const { resumeOutlookAssignmentFromLiveTool } = await import("./mail-assignment-activation.js");
  const registry = createOutlookAdmissionRegistry(db);
  registry.add(binding);
  registry.setPaused(binding.assignmentId, binding.id, true);
  const scope = { target, signal: new AbortController().signal, assertCurrent() {} };
  let admitted = false;
  let confirmed = false;
  const host: Parameters<typeof resumeOutlookAssignmentFromLiveTool>[1] = {
    async withCurrent(_input, run) { return run(scope); },
    async run(id, work) {
      expect(id).toBe(binding.id);
      if (!admitted) return { status: "unavailable", reason: "expired" };
      return { status: "completed", value: await work(scope) };
    },
  };
  const live = { ...target, toolName: "outlook_assignment_resume", assertConfirmed() {
    if (!confirmed) throw Error("not confirmed");
  } };
  const verified = vi.fn(async () => () => {});
  const resume = (authorize: Parameters<typeof resumeOutlookAssignmentFromLiveTool>[4] = verified) =>
    resumeOutlookAssignmentFromLiveTool(db, host, live, binding.assignmentId, authorize);
  await expect(resume()).rejects.toThrow("not confirmed");
  confirmed = true;
  expect(await resume()).toBe(false);
  expect(verified).not.toHaveBeenCalled();
  admitted = true;
  expect(await resume(async () => undefined)).toBe(false);
  expect(registry.borrow(binding.assignmentId, true)?.paused).toBe(true);
  expect(await resume()).toBe(true);
  expect(registry.borrow(binding.assignmentId)?.paused).toBe(false);
  registry.setPaused(binding.assignmentId, binding.id, true);
  await expect(resume(async () => {
    registry.revoke(binding.assignmentId, binding.id);
    return () => {};
  })).rejects.toThrow("outlook_assignment_admission_retired");
  expect(registry.borrow(binding.assignmentId, true)).toBeUndefined();
});
