import { graphRequest, graphHttpErrorStatus, safeId } from "./graph.js";

/** Only callable under current permission to read the exact mailbox and folder.
 * Returns no HTML, attachment metadata, or automatic link target.
 */
export async function readMailAssignmentMessage(
  folderId: string, messageId: string, token: string, signal: AbortSignal, assertCurrent: () => void,
  listedId = false,
) {
  const path = `/me/mailFolders/${safeId(folderId)}/messages/${safeId(messageId)}`;
  signal.throwIfAborted();
  assertCurrent();
  const response = await graphRequest(token, path + "?$select=id,parentFolderId,subject,from,body", {
    signal, redirect: "error", assertRequestCurrent: assertCurrent, maxBytes: 512 * 1024,
    headers: { Prefer: listedId ? 'outlook.body-content-type="text"' : 'IdType="ImmutableId", outlook.body-content-type="text"' },
  }).catch((error: unknown) => {
    if (graphHttpErrorStatus(error) === 404) return null;
    throw error;
  });
  signal.throwIfAborted();
  assertCurrent();
  if (response === null) return { kind: "not_in_folder" } as const;
  const { id, parentFolderId, subject, from, body } = response;
  if (id !== messageId || typeof parentFolderId !== "string") throw new Error("invalid_provider_response");
  if (parentFolderId !== folderId) return { kind: "not_in_folder" } as const;
  if (typeof subject !== "string" || body?.contentType?.toLowerCase?.() !== "text" || typeof body.content !== "string") {
    throw new Error("invalid_assignment_message");
  }
  const sender = from?.emailAddress?.address;
  const clipped = subject.length > 512 || body.content.length > 24_000;
  return { kind: "message", subject: subject.slice(0, 512), bodyText: body.content.slice(0, 24_000),
    sender: typeof sender === "string" && sender.length <= 320 ? sender : null, clipped } as const;
}
