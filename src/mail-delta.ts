import type { MailAssignmentDeltaRound } from "./mail-assignment-reconcile.js";
import { ContinuationStore, type ContinuationBinding } from "./continuation.js";
import { canonicalProviderContinuation, graphHttpErrorStatus, graphRequest, safeId } from "./graph.js";

const fields = "id,receivedDateTime,lastModifiedDateTime,isRead";
const pageStore = new ContinuationStore();
const checkpointStore = new ContinuationStore(24 * 60 * 60 * 1000);
export class InvalidMailDeltaState extends Error {
  constructor() { super("invalid_delta_state"); }
}

function record(value: unknown): Record<string, unknown> {
  if (!value || typeof value !== "object" || Array.isArray(value)) throw new Error("invalid_provider_response");
  return value as Record<string, unknown>;
}

function item(value: unknown) {
  const row = record(value);
  if (typeof row.id !== "string" || !row.id || row.id.length > 512 || /[\u0000-\u0020\u007f]/.test(row.id)) throw new Error("invalid_provider_response");
  if (Object.hasOwn(row, "@removed")) {
    record(row["@removed"]);
    return { id: row.id, kind: "removed" as const };
  }
  const metadata: Record<string, string | boolean> = {};
  for (const key of ["receivedDateTime", "lastModifiedDateTime"] as const) {
    const field = row[key];
    if (field == null) continue;
    if (typeof field !== "string" || !/^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(?:\.\d{1,7})?(?:Z|[+-]\d\d:\d\d)$/.test(field)) throw new Error("invalid_provider_response");
    metadata[key] = field;
  }
  if (row.isRead != null) {
    if (typeof row.isRead !== "boolean") throw new Error("invalid_provider_response");
    metadata.isRead = row.isRead;
  }
  return { id: row.id, kind: "present" as const, ...metadata };
}

function checkedLink(raw: unknown, path: string, tokenKey: "$skiptoken" | "$deltatoken", changeType: unknown): string {
  if (typeof raw !== "string" || !/^https:\/\/graph\.microsoft\.com\//i.test(raw)) throw new Error("invalid_provider_response");
  const canonical = canonicalProviderContinuation(raw, path, "invalid_provider_response");
  const params = new URLSearchParams(canonical.slice(path.length));
  if (params.getAll(tokenKey).length !== 1 || !params.get(tokenKey)
    || params.getAll("$select").length > 1 || (params.has("$select") && params.get("$select") !== fields)
    || params.getAll("changeType").length > 1 || (params.has("changeType") && params.get("changeType") !== changeType)
    || [...params.keys()].some(key => key !== tokenKey && key !== "$select" && key !== "changeType")) throw new Error("invalid_provider_response");
  return canonical;
}

export function prepareMailDelta(binding: ContinuationBinding, folderId: string, continuation: unknown, checkpoint: unknown, changeType?: unknown) {
  if (changeType !== undefined && changeType !== "created") throw new Error("invalid_read_parameter");
  if (changeType === "created") binding = { ...binding, criteria: binding.criteria + ":created" };
  if (continuation !== undefined && checkpoint !== undefined) throw new Error("invalid_continuation");
  const path = `/me/mailFolders/${safeId(folderId)}/messages/delta`;
  const request = continuation !== undefined ? pageStore.resolve(continuation, binding, path)
    : checkpoint !== undefined ? checkpointStore.resolve(checkpoint, binding, path)
    : `${path}?$select=${fields}${changeType === "created" ? "&changeType=created" : ""}`;

  return async (token: string, signal: AbortSignal) => {
    const page = await readPage(token, signal, request, path, changeType, checkpoint !== undefined || continuation !== undefined);
    const next = page.kind === "next"
      ? { continuation: pageStore.issue(binding, page.link, path) }
      : { checkpoint: checkpointStore.issue(binding, page.link, path) };
    return { ok: true, action: "delta_messages", items: page.items, truncated: page.kind === "next", ...next };
  };
}

async function readPage(token: string, signal: AbortSignal, request: string, path: string, changeType: unknown, resumed: boolean, assertRequestCurrent?: () => void) {
  let payload: unknown;
  try {
    payload = await graphRequest(token, request, {
      assertRequestCurrent,
      signal, redirect: "error", maxBytes: 512 * 1024,
      headers: { Prefer: 'IdType="ImmutableId", odata.maxpagesize=25' },
    });
  } catch (error) {
    if (resumed && graphHttpErrorStatus(error) === 410) throw new InvalidMailDeltaState();
    throw error;
  }
  const page = record(payload);
  const hasNext = Object.hasOwn(page, "@odata.nextLink");
  const hasDelta = Object.hasOwn(page, "@odata.deltaLink");
  if (hasNext === hasDelta || !Array.isArray(page.value) || page.value.length > 100) throw new Error("invalid_provider_response");
  const items = page.value.map(item);
  return hasNext
    ? { kind: "next" as const, link: checkedLink(page["@odata.nextLink"], path, "$skiptoken", changeType), items }
    : { kind: "delta" as const, link: checkedLink(page["@odata.deltaLink"], path, "$deltatoken", changeType), items };
}

/** Internal only. Bind the checkpoint to the authorized assignment before calling.
 * The current authority assertion must cover the exact account, folder and assignment.
 */
export async function collectMailAssignmentDeltaRound(
  folderId: string, from: string | null, token: string, signal: AbortSignal, assertCurrent: () => void,
): Promise<MailAssignmentDeltaRound> {
  const path = `/me/mailFolders/${safeId(folderId)}/messages/delta`;
  // Stored links are canonical Graph-relative paths; validate again before use.
  const resume = from === null ? null : checkedLink(`https://graph.microsoft.com/v1.0${from}`, path, "$deltatoken", "created");
  let request = resume ?? `${path}?$select=${fields}&changeType=created`;
  const visited = new Set<string>();
  const entries: Array<MailAssignmentDeltaRound["entries"][number]> = [];
  for (let count = 0; count < 100; count++) {
    signal.throwIfAborted();
    assertCurrent();
    if (visited.has(request)) throw new Error("invalid_provider_response");
    visited.add(request);
    const page = await readPage(token, signal, request, path, "created", resume !== null || count > 0, assertCurrent);
    signal.throwIfAborted();
    assertCurrent();
    if (from !== null) for (const { id, kind } of page.items) entries.push({ id, kind });
    if (page.kind === "delta") return { source: "created", from, next: page.link, entries };
    request = page.link;
  }
  throw new Error("assignment_delta_round_limit");
}
