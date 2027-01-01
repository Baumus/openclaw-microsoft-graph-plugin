import { MAX_CONTINUATION_STATE_BYTES } from "./continuation.js";
import { graphHttpErrorStatus, graphOperationDeadlineReached } from "./graph.js";

type Batch = {
  items: unknown[]; scan_complete: boolean; truncated: boolean; match_satisfied: boolean;
  continuationState?: unknown; continuation_reason?: string; retry_after_ms?: number;
  coverage?: { terminal_reason?: string; status?: string; exhausted?: string };
};
export type SearchProgress = {
  batch?: unknown; slices: number; matched: boolean; retryAt?: number; stalls?: number;
};

// Project only public evidence. A finished snapshot or index says nothing
// about live inventory. Null means the source/count was not observed.
export function searchEvidence(record: Record<string, unknown>) {
  if (record.error === "onedrive_agents_instructions_required" ||
      (typeof record.error === "string" && record.error.startsWith("onedrive_agents_instructions_required:")) ||
      record.error === "instruction_acknowledgement_invalid")
    return { next_action: "acknowledge" };
  if (record.ok === false || typeof record.scan_complete !== "boolean") return {};
  const coverage = (record.coverage ?? {}) as Record<string, unknown>;
  const reason = coverage.terminal_reason;
  // Connection hints share the children snapshot source, but unlike a paged
  // catalog result they do not establish that the catalog was exhausted.
  const pagedSnapshot = record.freshness === "catalog_snapshot" || coverage.scope === "catalog_snapshot";
  const snapshot = pagedSnapshot || reason === "children_snapshot";
  const indexed = record.match_basis === "provider_index" || coverage.exhausted === "provider_index";
  const inconclusive = reason === "catalog_inconclusive";
  const live = !snapshot && !indexed && !inconclusive && reason !== "catalog_unavailable" && reason !== "catalog_changed";
  const done = record.scan_complete && !record.continuation;
  const shortcuts = coverage.shortcut_coverage;
  const inventory = live && done && coverage.exhausted === "enumeration" &&
    shortcuts !== "verified_partial" && shortcuts !== "excluded";
  const next_action = record.search_recovery === "verify_metadata" ? "verify_metadata"
    : record.search_recovery === "try_literal_filename" ? "literal_fallback"
    : record.continuation ? record.continuation_reason === "provider_throttled" ? "retry" : "resume"
    : inventory ? "complete" : "narrow";
  // Group by public source class, never by drive, path or number of mounts.
  const source = indexed ? "provider_index" : live ? "enumeration" : "catalog";
  const capped = ["slice_limit", "state_limit", "deadline_limit", "throttle_limit",
    "path_limit", "depth_limit", "queue_limit", "result_tracking_limit", "fallback_step_limit",
    "provider_page_limit", "search_budget_exhausted"].includes(String(reason));
  const sources = [{ source, next_action,
    reason: record.continuation ? record.continuation_reason === "provider_throttled" ? "throttled" : "pending"
      : capped ? "capped" : !live && !indexed && !snapshot ? "blocked"
      : indexed && done ? "index_only" : inventory ? "exhausted" : "incomplete" }];
  if (shortcuts === "verified_partial" || shortcuts === "excluded")
    sources.push({ source: "shortcuts", reason: shortcuts, next_action: "narrow" });
  return { next_action, coverage: { ...coverage, sources,
    index_freshness: indexed ? "unknown" : null,
    enumeration_exhausted: live ? inventory || reason === "live_page_ranking" : null,
    index_exhausted: indexed ? done : null,
    catalog_exhausted: pagedSnapshot ? !record.continuation && !record.truncated && reason !== "verification_timeout" : null,
    catalog_freshness: (snapshot || inconclusive) && coverage.catalog_status === "stale" ? "stale"
      : snapshot ? "snapshot" : reason === "catalog_changed" ? "changed"
      : inconclusive || reason === "catalog_unavailable" ? "unavailable" : null,
    inventory_complete: inventory, unresolved_count: inventory ? 0 : null, content_verified: false,
  } };
}

// A failed batch has no externally committed results. Retry from its immutable
// input, never from a partially shifted queue or a speculative child result.
export async function searchSlice(
  read: (batch: unknown) => Promise<Batch>, saved: SearchProgress | undefined,
  signal: AbortSignal, indexed: boolean, limit: number,
): Promise<Omit<Batch, "continuationState"> & { continuationState?: SearchProgress }> {
  const prior = saved ?? { slices: 0, matched: false };
  const partial = { items: [], truncated: false, scan_complete: false, match_satisfied: prior.matched };
  const terminal = (terminal_reason: string) => ({ ...partial, coverage: { status: "partial", terminal_reason } });
  const delay = (retryAt: number, state: SearchProgress) => ({
    ...partial, truncated: true, continuation_reason: "provider_throttled",
    retry_after_ms: Math.max(0, retryAt - Date.now()), continuationState: state,
  });
  let page: Batch;
  try {
    signal.throwIfAborted();
    if (prior.retryAt && prior.retryAt > Date.now()) {
      if (prior.slices >= 1023) return terminal("slice_limit");
      return delay(prior.retryAt, { ...prior, slices: prior.slices + 1 });
    }
    page = await read(structuredClone(prior.batch));
    if (!graphOperationDeadlineReached(signal)) signal.throwIfAborted();
  } catch (error) {
    if (signal.aborted && !graphOperationDeadlineReached(signal)) throw signal.reason;
    const throttled = graphHttpErrorStatus(error) === 429;
    if (throttled || graphOperationDeadlineReached(signal) || (error instanceof DOMException && error.name === "TimeoutError")) {
      const stalls = (prior.stalls ?? 0) + 1;
      if (stalls > 3) return terminal(throttled ? "throttle_limit" : "deadline_limit");
      if (!throttled) return { ...partial, truncated: true, continuation_reason: "deadline", continuationState: { ...prior, stalls } };
      const retryAt = Date.now() + ((error as { retryAfterMs?: number }).retryAfterMs ?? 1000);
      return delay(retryAt, { ...prior, stalls, retryAt });
    }
    if (error instanceof Error && ["provider_page_loop", "path_limit", "depth_limit", "queue_limit", "result_tracking_limit", "fallback_step_limit",
    "provider_page_limit", "search_budget_exhausted"].includes(error.message))
      return terminal(error.message);
    throw error;
  }
  const { continuationState: batch, continuation_reason, retry_after_ms, ...result } = page;
  const matched = prior.matched || page.match_satisfied;
  const slices = prior.slices + 1;
  const pending = batch !== undefined;
  const throttled = continuation_reason === "provider_throttled";
  const stalled = throttled || continuation_reason === "deadline";
  const stalls = stalled && !page.items.length ? (prior.stalls ?? 0) + 1 : 0;
  const progress: SearchProgress = { batch, matched, slices, stalls,
    ...(throttled ? { retryAt: Date.now() + (retry_after_ms ?? 1000) } : {}) };
  const reason = pending
    ? stalls > 3 ? (throttled ? "throttle_limit" : "deadline_limit")
    : slices >= 1024 ? "slice_limit" : Buffer.byteLength(JSON.stringify(progress)) > MAX_CONTINUATION_STATE_BYTES ? "state_limit" : undefined
    : page.scan_complete ? undefined : page.coverage?.terminal_reason ?? "coverage_gap";
  const coverage = { ...page.coverage, status: page.scan_complete ? "complete" : "partial",
    ...(reason ? { terminal_reason: reason } : {}),
    ...(page.scan_complete ? { exhausted: indexed ? "provider_index" : "enumeration" } : {}) };
  return { ...result, coverage, match_satisfied: matched, truncated: pending && !reason,
    ...(pending && !reason ? { continuationState: progress,
      ...(throttled ? { retry_after_ms: retry_after_ms ?? 1000 } : {}),
      continuation_reason: stalled ? continuation_reason : page.items.length >= limit ? "result_limit" : continuation_reason ?? "work_budget" } : {}) };
}
