import type { createMailAssignmentLedger } from "./mail-assignment-ledger.js";
import type { PreviewDraft } from "./mail-assignment-draft.js";
import { previewAuthorizedMailSample } from "./mail-assignment-sample.js";

type Ledger = ReturnType<typeof createMailAssignmentLedger>;
type Binding = Omit<Parameters<typeof previewAuthorizedMailSample>[1], "messageId" | "listedId"> & { assignmentId: string };

/** Process at most one candidate inside an already-authorized host borrow.
 * The caller resolves the confirmed draft and binding together. No delivery.
 */
export async function processNextMailAssignment(
  ledger: Ledger, draft: PreviewDraft, bound: Binding, complete: Parameters<typeof previewAuthorizedMailSample>[2],
) {
  function guard() {
    bound.signal.throwIfAborted();
    bound.assertCurrent();
  }
  guard();
  if (draft.connectionKey !== bound.connectionKey || draft.folderId !== bound.folderId || draft.agentId !== bound.agentId) {
    return { kind: "binding_mismatch" } as const;
  }
  const claimed = ledger.claimNext(bound.assignmentId);
  if (!claimed) return { kind: "empty" } as const;
  const { messageId, claim } = claimed;
  const result = await previewAuthorizedMailSample(draft, { ...bound, messageId }, complete);
  guard();
  if (result.kind === "preview") {
    return { kind: ledger.recordAnalysis(bound.assignmentId, messageId, claim, JSON.stringify({
      ...result.analysis,
      source: { connectionKey: bound.connectionKey, immutableId: messageId },
    }))
      ? "processed" : "claim_lost" } as const;
  }
  const outcome = result.kind === "not_in_folder" || result.kind === "not_selected" ? "skipped" : "indeterminate";
  return { kind: ledger.finishProcessing(bound.assignmentId, messageId, claim, outcome) ? outcome : "claim_lost" } as const;
}
