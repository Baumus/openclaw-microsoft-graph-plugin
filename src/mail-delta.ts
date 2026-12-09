import { ContinuationStore, type ContinuationBinding } from "./continuation.js";
import { canonicalProviderContinuation, graphHttpErrorStatus, graphRequest, safeId } from "./graph.js";

const fields = "id,receivedDateTime,lastModifiedDateTime,isRead";
const pageStore = new ContinuationStore();
const checkpointStore = new ContinuationStore(24 * 60 * 60 * 1000);

function record(value: unknown): Record<string, unknown> {
  if (!value || typeof value !== "object" || Array.isArray(value)) throw new Error("invalid_provider_response");
  return value as Record<string, unknown>;
}

function item(value: unknown) {
  const row = record(value);
  if (typeof row.id !== "string" || !row.id || row.id.length > 512 || /[\u0000-\u0020\u007f]/.test(row.id)) throw new Error("invalid_provider_response");
  if (Object.hasOwn(row, "@removed")) {
    record(row["@removed"]);
    return { id: row.id, kind: "removed" };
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
  return { id: row.id, kind: "present", ...metadata };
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
    let payload: unknown;
    try {
      payload = await graphRequest(token, request, {
        signal, redirect: "error", maxBytes: 512 * 1024,
        headers: { Prefer: 'IdType="ImmutableId", odata.maxpagesize=25' },
      });
    } catch (error) {
      if ((checkpoint !== undefined || continuation !== undefined) && graphHttpErrorStatus(error) === 410) {
        throw new Error("invalid_delta_state");
      }
      throw error;
    }
    const page = record(payload);
    const hasNext = Object.hasOwn(page, "@odata.nextLink");
    const hasDelta = Object.hasOwn(page, "@odata.deltaLink");
    if (hasNext === hasDelta || !Array.isArray(page.value) || page.value.length > 100) throw new Error("invalid_provider_response");
    const items = page.value.map(item);
    const next = hasNext
      ? { continuation: pageStore.issue(binding, checkedLink(page["@odata.nextLink"], path, "$skiptoken", changeType), path) }
      : { checkpoint: checkpointStore.issue(binding, checkedLink(page["@odata.deltaLink"], path, "$deltatoken", changeType), path) };
    return { ok: true, action: "delta_messages", items, truncated: hasNext, ...next };
  };
}
