import type { PreviewDraft } from "./mail-assignment-draft.js";
import { createHash } from "node:crypto";

type Invocation = { callId: string; agentId: string; sessionKey: string; sessionId: string };

export function createOutlookActivationApprovals(now = Date.now) {
  const pending = new Map<string, { invocation: string; sessionId: string; review: string; expires: number; approved: boolean }>();
  const hash = (review: string) => createHash("sha256").update(review).digest("hex");
  const key = (i: Invocation) => JSON.stringify([i.callId, i.agentId, i.sessionKey, i.sessionId]);
  return {
    prepare(invocation: Invocation, canonicalReview: string) {
      const current = now();
      for (const [id, value] of pending) if (value.expires <= current) pending.delete(id);
      if (!invocation.callId || !invocation.agentId || !invocation.sessionKey || !invocation.sessionId ||
          pending.size >= 128 || pending.has(invocation.callId)) throw Error("assignment_approval_unavailable");
      const id = invocation.callId;
      const record = { invocation: key(invocation), sessionId: invocation.sessionId, review: hash(canonicalReview), expires: current + 120_000, approved: false };
      pending.set(id, record);
      return (decision: string) => {
        if (pending.get(id) !== record || record.approved) return;
        if (decision === "allow-once" && now() < record.expires) record.approved = true;
        else pending.delete(id);
      };
    },
    clearSession(sessionId: string) {
      for (const [id, record] of pending) if (record.sessionId === sessionId) pending.delete(id);
    },
    consume(invocation: Invocation, canonicalReview: string) {
      const record = pending.get(invocation.callId);
      if (!record?.approved || record.invocation !== key(invocation) ||
          record.review !== hash(canonicalReview) || record.expires <= now()) return false;
      pending.delete(invocation.callId);
      return true;
    },
  };
}

/** Prepare an actual before_tool_call approval response. The caller must pass
 * the server-resolved review snapshot, never a confirmation ID from tool args. */
export function requireOutlookActivationApproval(
  approvals: ReturnType<typeof createOutlookActivationApprovals>,
  invocation: Invocation,
  review: { canonical: string; connection: string; folder: string; agent: string; assignment: string; expectedOutput: string; destination: string; selection: string; model?: string; resumeId?: string },
  test?: { messageId?: string },
) {
  const line = (value: string, limit: number) => {
    if (!value.trim() || value.length > limit || /[\u0000-\u001f\u007f\u202a-\u202e\u2066-\u2069]/.test(value)) {
      throw Error("assignment_approval_review_not_displayable");
    }
    return value;
  };
  const description = test ? [
    test.messageId ? `Read this one message and send its subject and body to the configured tool-free model for a private preview only. Message ID: ${line(test.messageId, 512)}.`
      : "Send one synthetic test notification only. No mail content will be sent.",
    `Private destination: ${line(review.destination, 200)}. No activation or Outlook changes.`,
    ...(test.messageId && review.model ? [`Model: ${line(review.model, 200)}.`] : []),
    ...(test.messageId ? [`Connection: ${line(review.connection, 160)}. Folder: ${line(review.folder, 2048)}.`,
      `Agent: ${line(review.agent, 100)}. Assignment: ${line(review.assignment, 400)}. Expected: ${line(review.expectedOutput, 200)}.`] : []),
  ].join(" ") : [
    review.resumeId ? `Replace the paused settings and resume ${review.resumeId} from a fresh baseline. Paused mail will be skipped.` : "",
    "Future matching folder additions may be read and analyzed without another prompt.",
    "Skip existing contents and read changes; include deliveries, rules and older mail moved in. Sender is not authentication.",
    "Provision a shared five-minute Core trigger if absent. Not real time. Tool-free; no links or attachments.",
    ...(review.model ? [`Model: ${line(review.model, 200)}. Monitor until revoked, subject to current permissions. In this DM use outlook_assignment_pause or outlook_assignment_revoke with the assignment ID.`] : []),
    "Subject and body go to the configured model. Pending private results kept up to 24h, removed on delivery. Model and channel retention are independent.",
    `Connection: ${line(review.connection, 160)}. Folder: ${line(review.folder, 2048)}.`,
    `Selection: ${line(review.selection, 250)}. Analysis agent: ${line(review.agent, 100)}.`,
    `Assignment: ${line(review.assignment, 400)}. Expected output: ${line(review.expectedOutput, 200)}.`,
    `Private destination: ${line(review.destination, 200)}. No Outlook messages will be sent.`,
  ].join(" ");
  const onResolution = approvals.prepare(invocation, review.canonical);
  return {
    requireApproval: {
      title: test ? test.messageId ? "Preview Outlook sample" : "Send synthetic private test"
        : review.resumeId ? "Confirm settings and resume Outlook assignment" : "Activate Outlook assignment",
      description,
      severity: "critical" as const,
      allowedDecisions: ["allow-once", "deny"] as Array<"allow-once" | "deny">,
      timeoutMs: 120_000,
      onResolution,
    },
  };
}

/** Folder and destination labels must come from server-side resolution. Bind
 * the stable destination identity as well as every displayed draft field. */
export function bindOutlookActivationReview(
  draft: PreviewDraft,
  verified: { connectionLabel: string; folderLabel: string; destinationId: string; destinationLabel: string },
  intervalMs: number,
) {
  const snapshot = { ...draft };
  if (!verified.destinationId || snapshot.recipient !== verified.destinationId ||
      !Number.isSafeInteger(intervalMs) || intervalMs < 60_000 || intervalMs > 86_400_000) {
    throw Error("assignment_approval_binding_invalid");
  }
  const selection = [
    snapshot.sender && `sender is ${snapshot.sender}`,
    snapshot.subjectContains && `subject contains ${snapshot.subjectContains}`,
  ].filter(Boolean).join(" and ") || "All detected folder additions";
  return {
    canonical: JSON.stringify([snapshot.connectionKey, snapshot.folderId, snapshot.folderPath,
      snapshot.agentId, snapshot.sender, snapshot.subjectContains, snapshot.assignment, snapshot.expectedOutput,
      snapshot.recipient, snapshot.delivery, intervalMs, verified.connectionLabel, verified.folderLabel,
      verified.destinationLabel]),
    connection: verified.connectionLabel,
    folder: verified.folderLabel,
    agent: snapshot.agentId,
    assignment: snapshot.assignment,
    expectedOutput: snapshot.expectedOutput,
    destination: `${verified.destinationLabel} (${snapshot.delivery})`,
    selection: `${selection}; check every ${intervalMs / 1000} seconds`,
  };
}

/** In-process review handles are selectors, never approval or authority.
 * Do not retain review data across plugin replacement or session reset. */
export function createOutlookActivationReviewStore<T>(now = Date.now) {
  type Owner = Omit<Invocation, "callId">;
  const ownerKey = (o: Owner) => JSON.stringify([o.agentId, o.sessionKey, o.sessionId]);
  const rows = new Map<string, { owner: string; snapshot: T; expires: number }>();
  return {
    save(id: string, owner: Owner, snapshot: T) {
      const current = now();
      for (const [key, row] of rows) if (row.expires <= current) rows.delete(key);
      if (!id || !owner.agentId || !owner.sessionKey || !owner.sessionId || rows.size >= 128 || rows.has(id)) {
        throw Error("assignment_review_unavailable");
      }
      rows.set(id, { owner: ownerKey(owner), snapshot: structuredClone(snapshot), expires: current + 300_000 });
    },
    read(id: string, owner: Owner) {
      const row = rows.get(id);
      if (!row || row.owner !== ownerKey(owner) || row.expires <= now()) return undefined;
      return structuredClone(row.snapshot);
    },
    clearSession(sessionId: string) {
      for (const [id, row] of rows) if (JSON.parse(row.owner)[2] === sessionId) rows.delete(id);
    },
  };
}
