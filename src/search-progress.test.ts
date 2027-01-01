import { afterEach, expect, it, vi } from "vitest";
import { driveSearchScoped, graphOperationSignal, normalizeDriveSearch } from "./graph.js";
import { searchOneDriveFolder } from "./onedrive-shortcuts.js";
import { searchSlice, type SearchProgress } from "./search-progress.js";

import { lifecycleResult } from "./index.js";

it("does not mistake an exhausted index for inventory or content evidence", () => {
  expect(lifecycleResult("onedrive_search", { ok: true, scan_complete: true, match_satisfied: false,
    items: [], completeness: "unknown", coverage: { exhausted: "provider_index" } })).toMatchObject({
    noResults: false, next_action: "narrow", coverage: { inventory_complete: false,
      index_exhausted: true, unresolved_count: null, content_verified: false },
  });
});

it.each([
  [{ scan_complete: true, coverage: { exhausted: "enumeration" } }, "complete", true, null, null],
  [{ continuation: "opaque", match_satisfied: true }, "resume", false, null, null],
  [{ continuation: "opaque", continuation_reason: "provider_throttled" }, "retry", false, null, null],
  [{ freshness: "catalog_snapshot", continuation: "opaque" }, "resume", false, false, "snapshot"],
  [{ freshness: "catalog_snapshot", match_satisfied: true }, "narrow", false, true, "snapshot"],
  [{ coverage: { terminal_reason: "catalog_changed" } }, "narrow", false, null, "changed"],
  [{ coverage: { terminal_reason: "catalog_unavailable" }, search_recovery: "try_literal_filename" },
    "literal_fallback", false, null, "unavailable"],
  [{ coverage: { terminal_reason: "deadline_limit" } }, "narrow", false, null, null],
] as const)("projects coverage and action for %j", (input, action, inventory, catalog, freshness) => {
  const page = { scan_complete: false, match_satisfied: false, ...input };
  expect(lifecycleResult("onedrive_search", page)).toMatchObject({ ...page, next_action: action,
    coverage: { catalog_exhausted: catalog, catalog_freshness: freshness, inventory_complete: inventory,
      unresolved_count: inventory ? 0 : null, content_verified: false } });
});

it("requires acknowledgement instead of unchanged retry", () => {
  expect(lifecycleResult("onedrive_search", { ok: false, error: "onedrive_agents_instructions_required" }))
    .toMatchObject({ next_action: "acknowledge", nextAction: expect.stringMatching(/acknowledge/) });
});

it("absorbs three empty index pages before a hit in one call", async () => {
  const fetchFn = vi.fn<typeof fetch>(async input => {
    const url = new URL(String(input));
    const id = url.pathname.split("/").at(-1)!;
    if (id === "root") return Response.json(folder("root", "parent"));
    if (["one", "two", "found"].includes(id)) return Response.json(file(id, "root"));
    const i = Number(url.searchParams.get("cursor"));
    return Response.json(i === 3 ? { value: [file("found", "root")] }
      : { value: [], "@odata.nextLink": url.origin + url.pathname + "?cursor=" + (i + 1) });
  });
  expect(await driveSearchScoped(root, "goal", "fixture", 1, undefined, undefined, fetchFn, {}, "full_text"))
    .toMatchObject({ items: [{ id: "found" }], scan_complete: true });
  expect(fetchFn.mock.calls.filter(([url]) => String(url).includes("/search("))).toHaveLength(4);
});

it("resumes empty provider pages without repeating an already returned id", async () => {
  const values = [[file("one", "root")], [], [], [], [file("one", "root")], [file("two", "root")]];
  const fetchFn = vi.fn<typeof fetch>(async input => {
    const url = new URL(String(input));
    const id = url.pathname.split("/").at(-1)!;
    if (id === "root") return Response.json(folder("root", "parent"));
    if (["one", "two", "found"].includes(id)) return Response.json(file(id, "root"));
    const i = Number(url.searchParams.get("cursor"));
    return Response.json({ value: values[i], ...(i + 1 < values.length
      ? { "@odata.nextLink": url.origin + url.pathname + "?cursor=" + (i + 1) } : {}) });
  });
  const read = (state?: unknown) => driveSearchScoped(root, "goal", "fixture", 1, state,
    undefined, fetchFn, { providerPages: 4 }, "full_text");
  const first = await read();
  expect(first.items).toMatchObject([{ id: "one" }]);
  const empty = await read(first.continuationState);
  expect(empty).toMatchObject({ items: [], scan_complete: false });
  expect(await read(empty.continuationState)).toMatchObject({ items: [{ id: "two" }], scan_complete: true });
  expect(fetchFn.mock.calls.filter(([url]) => String(url).includes("/search("))).toHaveLength(6);
});

const root = { label: "fixture", drive_id: "d", item_id: "root", path: "/", shortcut_bindings: [],
  include_descendants: true, permissions: { read: true, write: false, delete: false }, agents: {} };
const folder = (id: string, parent: string) => ({ id, name: id, folder: {}, parentReference: { driveId: "d", id: parent } });
const file = (id: string, parent: string) => ({ ...folder(id, parent), folder: undefined, file: {}, name: id + "-goal.txt" });
const query = normalizeDriveSearch("goal.txt", "filename_contains", true);
function run(fetchFn: typeof fetch, state?: SearchProgress, signal = new AbortController().signal) {
  return searchSlice(batch => searchOneDriveFolder(root, "", query, {}, "fixture", 1,
    batch as Record<string, unknown>, signal, fetchFn), state, signal, false, 1);
}
afterEach(() => { vi.useRealTimers(); vi.restoreAllMocks(); });

it("preserves the checkpoint on expiry before entry and prioritizes caller cancellation", async () => {
  const deadline = new AbortController();
  const caller = new AbortController();
  vi.spyOn(AbortSignal, "timeout").mockReturnValue(deadline.signal);
  const signal = graphOperationSignal(caller.signal, 100, 50);
  deadline.abort(new DOMException("deadline", "TimeoutError"));
  const read = vi.fn();
  const saved = { matched: true, slices: 2, batch: { offset: 7 } };
  expect(await searchSlice(read, saved, signal, false, 1)).toMatchObject({
    continuation_reason: "deadline", continuationState: { ...saved, stalls: 1 }, match_satisfied: true,
  });
  caller.abort();
  await expect(searchSlice(read, saved, signal, false, 1)).rejects.toBeDefined();
  expect(read).not.toHaveBeenCalled();
});

it("bounds repeated internal throttles without advertising a terminal cursor", async () => {
  vi.useFakeTimers();
  const read = async () => ({ items: [], truncated: true, match_satisfied: false, scan_complete: false,
    continuationState: {}, continuation_reason: "provider_throttled", retry_after_ms: 5000 });
  const signal = new AbortController().signal;
  let page = await searchSlice(read, undefined, signal, true, 1);
  for (let i = 0; i < 3; i++) {
    await vi.advanceTimersByTimeAsync(5000);
    page = await searchSlice(read, page.continuationState, signal, true, 1);
  }
  expect(page).toMatchObject({ truncated: false, scan_complete: false, coverage: { terminal_reason: "throttle_limit" } });
  expect(page.continuation_reason).toBeUndefined();
  expect(page.continuationState).toBeUndefined();
});

it("retains a validated empty-page next link through a 429 and resumes there", async () => {
  vi.useFakeTimers();
  const signal = new AbortController().signal;
  const fetchFn = vi.fn<typeof fetch>(async input => {
    const url = new URL(String(input));
    if (!url.searchParams.has("cursor")) return Response.json({ value: [], "@odata.nextLink": url.origin + url.pathname + "?cursor=2" });
    if (fetchFn.mock.calls.length === 2) return new Response(null, { status: 429, headers: { "Retry-After": "30" } });
    return Response.json({ value: [file("found", "root")] });
  });
  const read = (state: unknown) => driveSearchScoped(root, query.query, "fixture", 1, state, signal, fetchFn, {}, query.mode, true);
  const first = await searchSlice(read, undefined, signal, false, 1);
  const delayed = await searchSlice(read, first.continuationState, signal, false, 1);
  expect(delayed).toMatchObject({ continuation_reason: "provider_throttled", retry_after_ms: 30000 });
  await vi.advanceTimersByTimeAsync(30000);
  expect(await searchSlice(read, delayed.continuationState, signal, false, 1)).toMatchObject({
    items: [{ id: "found" }], coverage: { exhausted: "enumeration" },
  });
  expect(fetchFn).toHaveBeenCalledTimes(3);
});

it("rejects moved buffered results and queued folders before exposing their contents", async () => {
  const fetchFn = vi.fn<typeof fetch>(async input => {
    const url = new URL(String(input));
    if (url.pathname.endsWith("/root/children")) return Response.json({ value: [
      file("visible", "root"), file("gone", "root"), folder("moved", "root"),
    ] });
    return Response.json({ id: url.pathname.split("/").at(-1), parentReference: { driveId: "foreign", id: "other" } });
  });
  const read = (state?: unknown) => driveSearchScoped(root, query.query, "fixture", 1,
    state, undefined, fetchFn, { revalidateResume: true }, query.mode, true);
  const first = await read();
  expect(first.items.map(item => item.id)).toEqual(["visible"]);
  const last = await read(first.continuationState);
  expect(last).toMatchObject({ items: [], truncated: false, scan_complete: false, coverage: { terminal_reason: "coverage_gap" } });
  expect(JSON.stringify(last)).not.toMatch(/gone|moved/);
  expect(fetchFn.mock.calls.some(([input]) => String(input).includes("/moved/children"))).toBe(false);
});

it("ends oversized progress explicitly and never publishes partial state", async () => {
  const page = await searchSlice(async () => ({ items: [], match_satisfied: false, scan_complete: false,
    truncated: true, continuationState: { data: "x".repeat(4 * 1024 * 1024) } }), undefined, new AbortController().signal, false, 1);
  expect(page).toMatchObject({ truncated: false, scan_complete: false, coverage: { terminal_reason: "state_limit" } });
  expect(page.continuationState).toBeUndefined();
});

it("bounds transient retries and cancels a sleeping retry without another GET", async () => {
  vi.useFakeTimers();
  const fetchFn = vi.fn<typeof fetch>(async () => new Response(null, { status: 503 }));
  const failed = expect(run(fetchFn)).rejects.toThrow();
  await vi.advanceTimersByTimeAsync(500);
  await failed;
  expect(fetchFn).toHaveBeenCalledTimes(3);
  const controller = new AbortController();
  const cancelled = expect(run(fetchFn, undefined, controller.signal)).rejects.toMatchObject({ name: "AbortError" });
  await vi.advanceTimersByTimeAsync(10);
  controller.abort();
  await cancelled;
  await vi.advanceTimersByTimeAsync(500);
  expect(fetchFn).toHaveBeenCalledTimes(4);
});

it("drains 301 siblings across empty pages, result offsets and slices without increasing queue capacity", async () => {
  const fetchFn: typeof fetch = async input => {
    const url = new URL(String(input));
    const [parent, name] = url.pathname.split("/items/")[1].split(/:?\//);
    if (!name) return Response.json(folder("root", "drive"));
    if (name !== "children") return Response.json(folder(name.slice(0, -1), parent));
    if (parent !== "root") return Response.json({ value: parent === "f300" ? [file("a", parent), file("b", parent)] : [] });
    const n = Number(url.searchParams.get("p"));
    const value = n === 0 ? [] : Array.from({ length: n === 7 ? 1 : 50 }, (_, i) => folder("f" + ((n - 1) * 50 + i), "root"));
    return Response.json({ value, ...(n < 7 ? { "@odata.nextLink": url.origin + url.pathname + "?p=" + (n + 1) } : {}) });
  };
  const ids = [];
  let page = await run(fetchFn);
  for (let n = 0; n < 60; n++) {
    ids.push(...page.items.map((item: any) => item.id));
    if (!("continuationState" in page) || !page.continuationState) break;
    page = await run(fetchFn, page.continuationState);
  }
  expect(ids).toEqual(["a", "b"]);
  expect(page).toMatchObject({ scan_complete: true, coverage: { exhausted: "enumeration" } });
});

it("reserves room for the next page when expanding a wide frontier", async () => {
  const fetchFn: typeof fetch = async input => {
    const url = new URL(String(input));
    const [parent, name] = url.pathname.split("/items/")[1].split(/:?\//);
    if (!name) return Response.json(folder("root", "drive"));
    if (name !== "children") return Response.json(folder(name.slice(0, -1), parent));
    if (parent === "root") return Response.json({ value: Array.from({ length: 6 }, (_, i) => folder("p" + i, parent)) });
    if (parent.startsWith("p") && !url.searchParams.has("p")) return Response.json({
      value: Array.from({ length: 50 }, (_, i) => folder("f" + parent + i, parent)),
      "@odata.nextLink": url.origin + url.pathname + "?p=2",
    });
    return Response.json({ value: [] });
  };
  let page = await run(fetchFn);
  for (let n = 0; n < 40 && page.continuationState; n++) {
    expect((page.continuationState.batch as { queue: unknown[] }).queue.length).toBeLessThanOrEqual(256);
    page = await run(fetchFn, page.continuationState);
  }
  expect(page).toMatchObject({ scan_complete: false, truncated: false, coverage: { terminal_reason: "queue_limit" } });
});

it("reports the existing depth boundary instead of losing a short 50-level path", async () => {
  const fetchFn: typeof fetch = async input => {
    const [parent, name] = new URL(String(input)).pathname.split("/items/")[1].split(/:?\//);
    if (!name) return Response.json(folder("root", "drive"));
    if (name !== "children") return Response.json(folder(name.slice(0, -1), parent));
    const depth = parent === "root" ? 0 : Number(parent);
    return Response.json({ value: [depth === 50 ? file("end", parent) : folder(String(depth + 1), parent)] });
  };
  let page = await run(fetchFn);
  for (let n = 0; n < 10 && "continuationState" in page && page.continuationState; n++)
    page = await run(fetchFn, page.continuationState);
  expect(page).toMatchObject({ scan_complete: false, truncated: false, coverage: { terminal_reason: "depth_limit" } });
});

it("stops a looping empty page without exposing the link", async () => {
  const fetchFn = vi.fn<typeof fetch>(async input => {
    const url = new URL(String(input));
    return Response.json(url.pathname.endsWith("/children") ?
      { value: [], "@odata.nextLink": url.origin + url.pathname + "?private=cursor" } : folder("root", "drive"));
  });
  const result = await run(fetchFn);
  expect(result).toMatchObject({ scan_complete: false, truncated: false, coverage: { terminal_reason: "provider_page_loop" } });
  expect(JSON.stringify(result)).not.toContain("private");
  expect(fetchFn).toHaveBeenCalledTimes(5);
});

it("does not contact Graph during Retry-After or after caller cancellation", async () => {
  vi.useFakeTimers();
  const fetchFn = vi.fn<typeof fetch>(async () => new Response(null, { status: 429, headers: { "Retry-After": "30" } }));
  const first = await run(fetchFn);
  expect(first).toMatchObject({ retry_after_ms: 30000, scan_complete: false });
  if (!("continuationState" in first)) throw Error("missing retry");
  await vi.advanceTimersByTimeAsync(29000);
  expect(await run(fetchFn, first.continuationState)).toMatchObject({ retry_after_ms: 1000 });
  expect(fetchFn).toHaveBeenCalledTimes(1);
  await vi.advanceTimersByTimeAsync(1000);
  await run(fetchFn, first.continuationState);
  expect(fetchFn).toHaveBeenCalledTimes(2);
  await expect(run(fetchFn, undefined, AbortSignal.abort())).rejects.toMatchObject({ name: "AbortError" });
  expect(fetchFn).toHaveBeenCalledTimes(2);
});

it.each([
  [{ scan_complete: false, continuation: "cursor" }, "enumeration", "pending", "resume"],
  [{ scan_complete: false, continuation: "cursor", continuation_reason: "provider_throttled" }, "enumeration", "throttled", "retry"],
  [{ scan_complete: false, coverage: { terminal_reason: "slice_limit" } }, "enumeration", "capped", "narrow"],
  [{ scan_complete: false, match_satisfied: true, coverage: { terminal_reason: "coverage_gap" } }, "enumeration", "incomplete", "narrow"],
  [{ scan_complete: true, coverage: { exhausted: "provider_index" } }, "provider_index", "index_only", "narrow"],
  [{ scan_complete: true, coverage: { exhausted: "enumeration" } }, "enumeration", "exhausted", "complete"],
  [{ scan_complete: false, coverage: { terminal_reason: "catalog_unavailable" } }, "catalog", "blocked", "narrow"],
] as const)("404: projects bounded source evidence for %j", (input, source, reason, next_action) => {
  const page = lifecycleResult("onedrive_search", { ok: true, items: [], match_satisfied: false, ...input });
  expect(page).toMatchObject({ coverage: { sources: [{ source, reason, next_action }] } });
});

it.each(["path_limit", "depth_limit", "queue_limit", "result_tracking_limit", "fallback_step_limit"])(
  "404: reports %s as capped without a resume action", terminal_reason => {
    expect(lifecycleResult("onedrive_search", { ok: true, items: [], scan_complete: false,
      coverage: { terminal_reason } })).toMatchObject({
      coverage: { sources: [{ source: "enumeration", reason: "capped", next_action: "narrow" }] },
    });
  });

it("404: a verification timeout does not exhaust the catalog", () => {
  expect(lifecycleResult("onedrive_search", { ok: true, items: [], scan_complete: false,
    truncated: false, freshness: "catalog_snapshot", coverage: { terminal_reason: "verification_timeout" } }))
    .toMatchObject({ coverage: { catalog_exhausted: false, inventory_complete: false,
      sources: [{ source: "catalog", reason: "incomplete", next_action: "narrow" }] } });
});

it.each(["verified_partial","excluded"])("440: finished partial shortcut scope is not a negative result: %s", shortcut_coverage => {
  expect(lifecycleResult("onedrive_search", {ok:true, items:[], scan_complete:true, match_satisfied:false,
    coverage:{exhausted:"enumeration",shortcut_coverage}})).toMatchObject({
    noResults:false, next_action:"narrow", coverage:{inventory_complete:false}
  });
});
it("440: report a scoped negative only after exhaustive enumeration",()=>{
  expect(lifecycleResult("onedrive_search",{ok:true,items:[],scan_complete:true,match_satisfied:false,
    coverage:{exhausted:"enumeration"}})).toMatchObject({noResults:true,next_action:"complete",
      nextAction:expect.stringMatching(/enumerated scope/),coverage:{inventory_complete:true}});
});

it.each(["stale", "unavailable"])("446: reports an inconclusive %s catalog without implying enumeration", catalog_status => {
  expect(lifecycleResult("onedrive_search", { ok: true, scan_complete: false, match_satisfied: false,
    items: [], coverage: { status: "partial", terminal_reason: "catalog_inconclusive", catalog_status } }))
    .toMatchObject({ noResults: false, coverage: { sources: [{ source: "catalog", reason: "blocked" }],
      catalog_freshness: catalog_status, enumeration_exhausted: null, inventory_complete: false } });
});

it.each(["partial", "stale", "synced"])("530: attributes %s connection evidence without claiming exhaustion", catalog_status => {
  const coverage = { status: "partial", terminal_reason: "children_snapshot", catalog_status,
    ...(catalog_status === "synced" ? { catalog_no_match: true, catalog_as_of: "2026-12-29T12:00:00.000Z" } : {}) };
  expect(lifecycleResult("onedrive_search", { ok: true, items: [], scan_complete: false,
    match_satisfied: false, truncated: false, coverage })).toMatchObject({
    noResults: false, next_action: "narrow", coverage: { ...coverage,
      sources: [{ source: "catalog", reason: "incomplete", next_action: "narrow" }],
      catalog_freshness: catalog_status === "stale" ? "stale" : "snapshot",
      enumeration_exhausted: null, index_exhausted: null, catalog_exhausted: null,
      inventory_complete: false, unresolved_count: null, content_verified: false },
  });
});
