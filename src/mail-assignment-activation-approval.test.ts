import { expect, it } from "vitest";
import { createOutlookActivationReviewStore, bindOutlookActivationReview, createOutlookActivationApprovals, requireOutlookActivationApproval } from "./mail-assignment-activation-approval.js";

const call = { callId: "call", agentId: "agent", sessionKey: "chat", sessionId: "session" };
it("binds a one-time native decision to exact reviewed inputs and session", () => {
  const approvals = createOutlookActivationApprovals();
  const resolve = approvals.prepare(call, "exact-review");
  expect(approvals.consume(call, "exact-review")).toBe(false);
  resolve("allow-once");
  expect(approvals.consume({ ...call, sessionId: "other" }, "exact-review")).toBe(false);
  expect(approvals.consume(call, "changed-review")).toBe(false);
  expect(approvals.consume(call, "exact-review")).toBe(true);
  resolve("allow-once");
  expect(approvals.consume(call, "exact-review")).toBe(false);
});

it("refuses standing decisions and expired approvals", () => {
  let now = 0;
  const approvals = createOutlookActivationApprovals(() => now);
  approvals.prepare(call, "review")("allow-always");
  expect(approvals.consume(call, "review")).toBe(false);
  approvals.prepare(call, "review")("allow-once");
  now = 120_000;
  expect(approvals.consume(call, "review")).toBe(false);
});

it("describes the protected effect and binds the host's allow-once callback", () => {
  const approvals = createOutlookActivationApprovals();
  const result = requireOutlookActivationApproval(approvals, call, {
    canonical: "server-reviewed", connection: "Fixture", folder: "Inbox", agent: "analysis",
    selection: "All additions", assignment: "Find action", expectedOutput: "Next step", destination: "Private chat",
  });
  const approval = result.requireApproval;
  expect(approval.allowedDecisions).toEqual(["allow-once", "deny"]);
  expect(approval.description).toContain("All additions");
  expect(approval.description).toContain("No Outlook messages will be sent");
  expect(approvals.consume(call, "server-reviewed")).toBe(false);
  approval.onResolution("allow-once");
  expect(approvals.consume(call, "server-reviewed")).toBe(true);
});

it("does not reserve approval for an instruction that would not fit in the card", () => {
  const approvals = createOutlookActivationApprovals();
  const review = { canonical: "exact", connection: "Fixture", folder: "Inbox", agent: "analysis",
    selection: "All additions", assignment: "A".repeat(401), expectedOutput: "Next step", destination: "Private chat" };
  expect(() => requireOutlookActivationApproval(approvals, call, review)).toThrow("assignment_approval_review_not_displayable");
  expect(() => requireOutlookActivationApproval(approvals, call, { ...review, assignment: "Find action" })).not.toThrow();
});

it("derives display and digest from the same draft and refuses an unconfirmed destination", () => {
  const draft = { connectionKey: "named:work", folderId: "folder", folderPath: "Inbox", agentId: "analysis",
    sender: "", subjectContains: "Invoice", assignment: "Find action", expectedOutput: "Next step",
    recipient: "private-id", delivery: "digest" as const };
  const verified = { connectionLabel: "Work", folderLabel: "Inbox", destinationId: "private-id", destinationLabel: "Private chat" };
  const review = bindOutlookActivationReview(draft, verified, 300_000);
  expect(review.selection).toBe('subject contains "Invoice"');
  expect(review.destination).toBe("Private chat (digest)");
  expect(bindOutlookActivationReview({ ...draft, folderId: "other" }, verified, 300_000).canonical).not.toBe(review.canonical);
  expect(bindOutlookActivationReview(draft, verified, 600_000).canonical).not.toBe(review.canonical);
  expect(() => bindOutlookActivationReview(draft, { ...verified, destinationId: "other" }, 300_000)).toThrow("assignment_approval_binding_invalid");
});

it.each([
  ["Find deadlines", "setup and ongoing work", "every five minutes", "before filtering", "after analysis", "subject contains", "24 hours"],
  ["Finde Fristen", "Einrichtung und laufende Arbeit", "Alle fünf Minuten", "vor dem Filtern", "nach der Analyse", "Betreff enthält", "24 Stunden"],
])("shows the setup, filter and data boundary for %s", (assignment, ...terms) => {
  const review = bindOutlookActivationReview({ connectionKey: "named:work", folderId: "folder", folderPath: "Inbox",
    agentId: "analysis", sender: "alice@example.test", subjectContains: "Invoice", assignment,
    expectedOutput: "Next step", recipient: "private-id", delivery: "prompt" },
    { connectionLabel: "Work", folderLabel: "Inbox", destinationId: "private-id", destinationLabel: "Telegram DM 123 via work" }, 300_000);
  const { requireApproval } = requireOutlookActivationApproval(createOutlookActivationApprovals(), call,
    { ...review, model: "fixture/test", ownerSetup: true });
  for (const term of [...terms, assignment, "Work", "Inbox", "alice@example.test", "Invoice", "analysis", "fixture/test",
    "Telegram DM 123 via work", "outlook_assignment_pause", "outlook_assignment_revoke"]) {
    expect(requireApproval.description).toContain(term);
  }
  expect(requireApproval.allowedDecisions).toEqual(["allow-once", "deny"]);
});

it("keeps the review immutable and isolated to the original live session", () => {
  let now = 0;
  const store = createOutlookActivationReviewStore<{ folder: string }>(() => now);
  const review = { folder: "exact" };
  store.save("review", call, review);
  review.folder = "changed";
  expect(store.read("review", { ...call, sessionId: "other" })).toBeUndefined();
  store.read("review", call)!.folder = "also changed";
  expect(store.read("review", call)).toEqual({ folder: "exact" });
  expect(() => store.save("review", call, review)).toThrow("assignment_review_unavailable");
  expect(store.consume("review", { ...call, sessionId: "other" })).toBe(false);
  store.save("once", call, review);
  expect(store.consume("once", call)).toBe(true);
  expect(store.consume("once", call)).toBe(false);
  expect(store.read("once", call)).toBeUndefined();
  now = 300_000;
  expect(store.consume("review", call)).toBe(false);
  expect(store.read("review", call)).toBeUndefined();
  store.save("new", call, review);
  store.clearSession(call.sessionId);
  expect(store.read("new", call)).toBeUndefined();
});

it("invalidates both pending and approved attempts when a session ends", () => {
  const approvals = createOutlookActivationApprovals();
  const next = { ...call, callId: "next" };
  approvals.prepare(call, "exact")("allow-once");
  const late = approvals.prepare(next, "exact");
  const other = { ...call, callId: "other", sessionId: "unrelated" };
  approvals.prepare(other, "exact")("allow-once");
  approvals.clearSession(call.sessionId);
  late("allow-once");
  expect(approvals.consume(call, "exact")).toBe(false);
  expect(approvals.consume(next, "exact")).toBe(false);
  expect(approvals.consume(other, "exact")).toBe(true);
});
