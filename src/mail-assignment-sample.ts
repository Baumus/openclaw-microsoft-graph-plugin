import { analyzeMailAssignment } from "./mail-assignment-analysis.js";
import { explainMailSelection, type PreviewDraft } from "./mail-assignment-draft.js";
import { readMailAssignmentMessage } from "./mail-assignment-message.js";

type AuthorizedSample = {
  connectionKey: string;
  folderId: string;
  agentId: string;
  messageId: string;
  listedId?: boolean;
  signal: AbortSignal;
  assertCurrent: () => void;
  tokenForExactBinding: (signal: AbortSignal) => Promise<string>;
};

/** Private preview only. The caller must resolve the explicitly selected sample
 * and authorize both the read and inference before creating the binding.
 */
export async function previewAuthorizedMailSample(
  draft: PreviewDraft, bound: AuthorizedSample, complete: Parameters<typeof analyzeMailAssignment>[0],
) {
  function guard() {
    bound.signal.throwIfAborted();
    bound.assertCurrent();
  }
  guard();
  if (draft.connectionKey !== bound.connectionKey || draft.folderId !== bound.folderId || draft.agentId !== bound.agentId) {
    return { kind: "binding_mismatch" } as const;
  }
  const token = await bound.tokenForExactBinding(bound.signal);
  guard();
  const mail = await readMailAssignmentMessage(bound.folderId, bound.messageId, token, bound.signal, guard, bound.listedId);
  guard();
  if (mail.kind !== "message") return mail;
  if (mail.clipped) return { kind: "sample_too_large" } as const;
  const selection = explainMailSelection(draft, mail);
  if (!selection.selected) return { kind: "not_selected", selection } as const;
  const analysis = await analyzeMailAssignment(complete, {
    agentId: bound.agentId, instructions: draft.assignment, expectedOutput: draft.expectedOutput,
  }, mail, bound.signal, guard);
  guard();
  return { kind: "preview", selection, analysis } as const;
}
