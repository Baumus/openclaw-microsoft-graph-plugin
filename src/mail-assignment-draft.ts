/** Preview input only; never authorization to monitor or deliver. */
export type MailAssignmentDraft = {
  connectionKey: string;
  folderId: string;
  folderPath: string;
  agentId: string;
  sender: string;
  subjectContains: string;
  assignment: string;
  expectedOutput: string;
  recipient: string;
  delivery: "prompt" | "digest";
};
export type MailAssignmentConnection = { key: string; label: string };

export function previewMailAssignment(draft: MailAssignmentDraft, connections: readonly MailAssignmentConnection[], agentIds: readonly string[]) {
  const connection = connections.find(item => draft.connectionKey !== "" && item.key === draft.connectionKey);
  if (!connection) return { ok: false, error: "connection" } as const;
  if (!draft.agentId || !agentIds.includes(draft.agentId)) return { ok: false, error: "agent" } as const;
  if (!/^[A-Za-z0-9._~!$&'()*+,;=:@%-]{1,512}$/.test(draft.folderId)
    || draft.folderId === "." || draft.folderId === ".." || draft.folderId !== draft.folderId.trim()
    || !draft.folderPath.trim() || draft.folderPath.length > 8192) return { ok: false, error: "folder" } as const;
  const assignment = draft.assignment.trim(), expectedOutput = draft.expectedOutput.trim(), recipient = draft.recipient.trim();
  if (!assignment || !expectedOutput || assignment.length > 4000 || expectedOutput.length > 2000) return { ok: false, error: "assignment" } as const;
  if (!recipient || recipient.length > 512 || (draft.delivery !== "prompt" && draft.delivery !== "digest")) return { ok: false, error: "delivery" } as const;
  const sender = draft.sender.trim(), subjectContains = draft.subjectContains.trim();
  if ((sender && !/^[^\s@<>]+@[^\s@<>]+$/.test(sender)) || sender.length > 320 || subjectContains.length > 512) return { ok: false, error: "filters" } as const;
  return { ok: true, connection: { ...connection }, draft: { ...draft, folderPath: draft.folderPath.trim(), sender, subjectContains, assignment, expectedOutput, recipient }, analyzesEveryAddition: !sender && !subjectContains } as const;
}

export type PreviewDraft = Extract<ReturnType<typeof previewMailAssignment>, { ok: true }>["draft"];

export function explainMailSelection(draft: Pick<PreviewDraft, "sender" | "subjectContains">, sample: { sender: string | null; subject: string }) {
  const senderMatches = !draft.sender || draft.sender.toLowerCase() === sample.sender?.trim().toLowerCase();
  const subjectMatches = !draft.subjectContains || sample.subject.toLowerCase().includes(draft.subjectContains.toLowerCase());
  return { selected: senderMatches && subjectMatches, senderMatches, subjectMatches } as const;
}

/** Synthetic metadata only. Never consults a mailbox, runs an agent, or delivers. */
export function explainSyntheticMailSelection(draft: PreviewDraft, sample: { sender: string; subject: string }) {
  return { ...explainMailSelection(draft, sample), agentExecution: "pending" } as const;
}
