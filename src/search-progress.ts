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
    if (error instanceof Error && ["provider_page_loop", "provider_page_limit", "search_budget_exhausted"].includes(error.message))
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
