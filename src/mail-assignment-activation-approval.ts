import type { PreviewDraft } from "./mail-assignment-draft.js";
import { createHash } from "node:crypto";

type Invocation = { callId: string; agentId: string; sessionKey: string; sessionId: string };

export function createOutlookActivationApprovals(now = Date.now) {
  const pending = new Map<string, { invocation: string; sessionId: string; review: string; reviewId?: string; expires: number; approved: boolean }>();
  const hash = (review: string) => createHash("sha256").update(review).digest("hex");
  const key = (i: Invocation) => JSON.stringify([i.callId, i.agentId, i.sessionKey, i.sessionId]);
  return {
    prepare(invocation: Invocation, canonicalReview: string, reviewId?: string) {
      const current = now();
      for (const [id, value] of pending) if (value.expires <= current) pending.delete(id);
      if (!invocation.callId || !invocation.agentId || !invocation.sessionKey || !invocation.sessionId ||
          pending.size >= 128 || pending.has(invocation.callId) ||
          (reviewId && [...pending.values()].some(record => record.reviewId === reviewId))) throw Error("assignment_approval_unavailable");
      const id = invocation.callId;
      const record = { reviewId, invocation: key(invocation), sessionId: invocation.sessionId, review: hash(canonicalReview), expires: current + 120_000, approved: false };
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

type ReviewDisplay = {
  canonical: string; connection: string; folder: string; agent: string; assignment: string;
  expectedOutput: string; destination: string; selection: string; intervalMs?: number;
  delivery?: PreviewDraft["delivery"]; filtered?: boolean;
};
type ActivationReview = ReviewDisplay & { reviewId?: string; model?: string; ownerSetup?: true; resumeId?: string };

// No request locale is available here. Use only the user's task, never mailbox content.
function germanTask(task: Pick<PreviewDraft, "assignment" | "expectedOutput">) {
  return /[äöüß]|\b(bitte|prüfe|pruefe|fasse|analysiere|finde|erkenne|melde|benachrichtige|zusammenfassung|fristen|rechnungen|und|oder|für|mit|den|die|das)\b/i
    .test(task.assignment + " " + task.expectedOutput);
}

/** Same terms in the read-only preview and the native decision. */
export function assignmentTerms(review: ActivationReview) {
  const de = germanTask(review);
  const resume = !!review.resumeId;
  const seconds = (review.intervalMs ?? 300_000) / 1000;
  const cadence = seconds === 300 ? (de ? "fünf Minuten" : "five minutes") : seconds + (de ? " Sekunden" : " seconds");
  const deliveryMode = review.delivery === "digest"
    ? (de ? "stündliche Zusammenfassung" : "hourly digest")
    : review.delivery === "prompt" ? (de ? "nach der Analyse" : "after analysis") : "";
  if (de) return {
    deliveryMode,
    setup: [
      review.ownerSetup ? "Die Freigabe erlaubt Einrichtung und laufende Arbeit nur für diesen Auftrag."
        : "Die Freigabe startet diesen Auftrag im bereits erlaubten Rahmen.",
      resume ? "Der gemeinsame Zeitplan muss bereits bestehen." : "Der gemeinsame Zeitplan wird bei Bedarf eingerichtet.",
      `Alle ${cadence} automatisch ohne weitere Nachfrage prüfen, nicht in Echtzeit.`,
    ].join(" "),
    ...(resume ? { change: "Einstellungen ersetzen und fortsetzen. Nachrichten aus der Pause werden übersprungen." } : {}),
    scope: "Nur neue Zugänge: Zustellungen, Regeln und verschobene ältere Mails. Bestand und Lesestatusänderungen zählen nicht. Kurze Zugänge können entgehen. Absender sind kein Identitätsnachweis.",
    privacy: (review.filtered === false ? "Betreff und Text aller erkannten Zugänge gehen ans Modell."
      : "Betreff und Text werden vor dem Filtern gelesen. Nur Treffer gehen ans Modell.") +
      " Offene Ergebnisse verfallen bei Zustellung oder nach 24 Stunden. Modell und Telegram speichern separat.",
    limits: "Analyse ohne Werkzeuge. Links und Anhänge bleiben ungeöffnet. Kein Versand und keine Änderungen in Outlook.",
    duration: "Bis zum Widerruf, solange erlaubt. In diesem Chat mit Auftrags-ID pausieren (outlook_assignment_pause) oder stoppen (outlook_assignment_revoke).",
  };
  return {
    deliveryMode,
    setup: [
      review.ownerSetup ? "Approval authorizes setup and ongoing work only for this assignment."
        : "Approval starts this assignment under existing permissions.",
      resume ? "The shared schedule must already exist." : "Create the shared schedule if needed.",
      `Check automatically every ${cadence} without further prompts, not in real time.`,
    ].join(" "),
    ...(resume ? { change: "Replace settings and resume. Skip mail added while paused." } : {}),
    scope: "Count deliveries, rules and older mail moved in. Skip existing mail and read-status changes. Brief moves can be missed. Sender is not proof of identity.",
    privacy: (review.filtered === false ? "Send the subject and body of every detected addition to the model."
      : "Read each candidate’s subject and body before filtering. Only matches go to the model.") +
      " Pending results expire on delivery or after 24 hours. Model and Telegram retention are separate.",
    limits: "No tools or Outlook changes. Links and attachments stay unopened. No Outlook messages will be sent.",
    duration: "Until revoked, while permitted. In this DM use the assignment ID to pause (outlook_assignment_pause) or stop (outlook_assignment_revoke).",
  };
}

/** Prepare an actual before_tool_call approval response. The caller must pass
 * the server-resolved review snapshot, never a confirmation ID from tool args. */
export function requireOutlookActivationApproval(
  approvals: ReturnType<typeof createOutlookActivationApprovals>,
  invocation: Invocation,
  review: ActivationReview,
  test?: { messageId?: string },
) {
  const line = (value: string, limit: number) => {
    if (!value.trim() || value.length > limit || /[\u0000-\u001f\u007f\u202a-\u202e\u2066-\u2069]/.test(value)) {
      throw Error("assignment_approval_review_not_displayable");
    }
    return value;
  };
  const de = germanTask(review);
  const terms = assignmentTerms(review);
  const description = test ? [
    test.messageId ? `Read this one message and send its subject and body to the configured tool-free model for a private preview only. Message ID: ${line(test.messageId, 512)}.`
      : "Send one synthetic test notification only. No mail content will be sent.",
    `Private destination: ${line(review.destination, 200)}. No activation or Outlook changes.`,
    ...(test.messageId && review.model ? [`Model: ${line(review.model, 200)}.`] : []),
    ...(test.messageId ? [`Connection: ${line(review.connection, 160)}. Folder: ${line(review.folder, 2048)}.`,
      `Agent: ${line(review.agent, 100)}. Assignment: ${line(review.assignment, 400)}. Expected: ${line(review.expectedOutput, 200)}.`] : []),
  ].join(" ") : [
    ...(review.resumeId ? [`${line(review.resumeId, 100)}: ${terms.change}`] : []),
    terms.setup,
    `${de ? "Postfach" : "Mailbox"}: ${line(review.connection, 160)} · ${de ? "Ordner" : "Folder"}: ${line(review.folder, 2048)}`,
    `${de ? "Auswahl" : "Selection"}: ${line(review.selection, 250)}`,
    `Agent: ${line(review.agent, 100)}` + (review.model ? ` · ${de ? "Modell" : "Model"}: ${line(review.model, 200)}` : ""),
    `${de ? "Auftrag" : "Task"}: ${line(review.assignment, 400)}`,
    `${de ? "Ergebnis" : "Output"}: ${line(review.expectedOutput, 200)}`,
    `${de ? "Privat" : "Private delivery"}: ${line(review.destination, 200)}` + (terms.deliveryMode ? ` · ${terms.deliveryMode}` : ""),
    terms.scope, terms.privacy, terms.limits, terms.duration,
  ].join("\n");
  const onResolution = approvals.prepare(invocation, review.canonical, test ? undefined : review.reviewId);
  return {
    requireApproval: {
      title: test ? test.messageId ? "Preview Outlook sample" : "Send synthetic private test"
        : de ? (review.resumeId ? "Outlook-Auftrag fortsetzen" : "Outlook-Auftrag einrichten und starten")
        : review.resumeId ? "Resume Outlook assignment" : "Set up and start Outlook assignment",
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
): ReviewDisplay {
  const snapshot = { ...draft };
  if (!verified.destinationId || snapshot.recipient !== verified.destinationId ||
      !Number.isSafeInteger(intervalMs) || intervalMs < 60_000 || intervalMs > 86_400_000) {
    throw Error("assignment_approval_binding_invalid");
  }
  const de = germanTask(snapshot);
  const selection = [
    snapshot.sender && `${de ? "Absender" : "sender is"} ${snapshot.sender}`,
    snapshot.subjectContains && `${de ? "Betreff enthält" : "subject contains"} "${snapshot.subjectContains}"`,
  ].filter(Boolean).join(de ? " und " : " and ") || (de ? "Alle erkannten Zugänge" : "All detected folder additions");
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
    selection, filtered: !!(snapshot.sender || snapshot.subjectContains), delivery: snapshot.delivery, intervalMs,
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
    consume(id: string, owner: Owner) {
      const row = rows.get(id);
      if (!row || row.owner !== ownerKey(owner) || row.expires <= now()) return false;
      return rows.delete(id);
    },
    clearSession(sessionId: string) {
      for (const [id, row] of rows) if (JSON.parse(row.owner)[2] === sessionId) rows.delete(id);
    },
  };
}
