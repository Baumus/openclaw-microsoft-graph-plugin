import { linkedRecall } from "./fixtures/linked-recall.js";
import { afterEach, expect, it, vi } from "vitest";
import entry from "./index.js";
import { tokenForAuthorizedOperation } from "./credential.js";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";

vi.mock("./credential.js", async (actual) => ({
  ...await actual<typeof import("./credential.js")>(),
  tokenForAuthorizedOperation: vi.fn(async () => "synthetic-token"),
}));
afterEach(() => vi.unstubAllGlobals());

// Versioned deterministic permutation. IDs encode drive because tool projections
// drop parentReference. Never derive an observed drive from its logical path.
const seed = 21301;
const name = (i: number) => `Atlas-${(seed + 7 * i) % 20}.txt`;
type Row = { id: string; path: string };
const key = (row: Row) => JSON.stringify([row.id, row.path]);

// Authored logical manifest, not a walk of provider responses or policy pins.
function files(drive: string, prefix: string, count = 20): Row[] {
  return Array.from({ length: count }, (_, i) => ({ id: drive + "-" + i, path: prefix + "/" + name(i) }));
}
const expected = [
  ...files("home", "Local"), ...files("site", "Shared"), ...files("site", "Mirror"),
  ...files("deep", "Shared/Nested"), ...files("deep", "Mirror/Nested"),
  ...files("hidden", "Hidden", 1), ...files("facet", "Facet", 1), ...files("filtered", "Filtered", 1),
];
type PhysicalRow = Row & { drive: string };

// The public projection omits drive IDs. Decode only fixture-specific, unique
// IDs, independently of the returned path and of the expected scope.
function expectRecall(wanted: PhysicalRow[], actual: Row[], driveOf: (id: string) => string) {
  const identity = ({ drive, id }: PhysicalRow) => JSON.stringify([drive, id]);
  const observed = actual.map(row => ({ ...row, drive: driveOf(row.id) }));
  // Sort copies, not sets: an extra repeat must fail even across page boundaries.
  expect(observed.map(identity).sort()).toEqual(wanted.map(identity).sort());
  expect(actual.map(key).sort()).toEqual(wanted.map(key).sort());
}

function expectAtlas(wanted: Row[], actual: Row[]) {
  const manifest = wanted.map(row => ({
    ...row, drive: row.path.includes("/Nested/") ? "deep"
      : /^(Shared|Mirror)\//.test(row.path) ? "site"
      : row.path.startsWith("Local/") ? "home" : row.path.split("/")[0]!.toLowerCase(),
  }));
  expectRecall(manifest, actual, id => id.split("-")[0]!);
}

it("447: ignores rank but rejects a dropped page, repeated hit or same-name substitution", () => {
  const first = files("home", "Local", 1);
  const last = files("site", "Shared", 1);
  const wanted = [...first, ...last];
  expectAtlas(wanted, [...last, ...first]);
  expect(() => expectAtlas(wanted, first)).toThrow();
  expect(() => expectAtlas(wanted, [...wanted, ...last])).toThrow();
  expect(() => expectAtlas(wanted, [...first, { ...last[0]!, id: "deep-0" }])).toThrow();
});

function compare(wanted: Row[], actual: Row[]) {
  const valid = new Set(wanted.map(key));
  const ids = new Set(wanted.map(r => r.id));
  const seen = new Set<string>();
  const found = new Set<string>();
  let duplicate = 0, extra = 0, wrongPath = 0;
  for (const row of actual) {
    const pair = key(row);
    if (seen.has(pair)) duplicate++;
    if (valid.has(pair)) found.add(row.id);
    else if (ids.has(row.id)) wrongPath++;
    else extra++;
    seen.add(pair);
  }
  return { rows: actual.length, identities: found.size, missingIds: ids.size - found.size,
    missingPaths: wanted.filter(row => !seen.has(key(row))).length, duplicate, extra, wrongPath };
}

it("distinguishes physical omissions, missing aliases, wrong paths, unauthorized rows and raw repeats", () => {
  expect(compare(expected, expected)).toEqual({ rows: 103, identities: 63, missingIds: 0,
    missingPaths: 0, duplicate: 0, extra: 0, wrongPath: 0 });
  expect(compare(expected, expected.filter(r => !r.path.includes("/Nested/"))))
    .toMatchObject({ missingIds: 20, missingPaths: 40 });
  expect(compare(expected, expected.filter(r => !r.path.startsWith("Mirror/"))))
    .toMatchObject({ missingIds: 0, missingPaths: 40 });
  expect(compare(expected, [...expected, ...files("outside", "Sibling", 1)])).toMatchObject({ extra: 1 });
  expect(compare(expected, [...expected, expected[0]!])).toMatchObject({ duplicate: 1 });
  expect(compare(expected, [{ ...expected[0]!, path: "Shared/" + name(0) }, ...expected.slice(1)]))
    .toMatchObject({ wrongPath: 1, missingPaths: 1 });
});

function provider() {
  const base = (drive: string, id: string) => "/drives/" + drive + "/items/" + id;
  const metadata = new Map<string, object>();
  const pages = new Map<string, object[][]>();
  const pins: Array<{ path: string; alias_drive_id: string; alias_item_id: string; drive_id: string; item_id: string }> = [];
  function folder(drive: string, id: string, label: string, count: number) {
    const path = base(drive, id);
    const item = { id, name: label, folder: {}, parentReference: { driveId: drive, id: "parent", path: "/drives/" + drive + "/root:" } };
    metadata.set(path, item);
    const children = Array.from({ length: count }, (_, i) => {
      const file = { lastModifiedDateTime: "2026-03-01T00:00:00Z", id: drive + "-" + i, name: name(i), file: { mimeType: "text/plain" }, size: 1,
        parentReference: { driveId: drive, id, path: "/drives/" + drive + "/root:/" + label } };
      metadata.set(path + ":/" + file.name + ":", file);
      return file;
    });
    pages.set(path + "/children", [children]);
    return { path, item, children };
  }
  const root = folder("home", "root", "Root", 0);
  const local = folder("home", "local", "Local", 20);
  const site = folder("site", "library", "Library", 20);
  const deep = folder("deep", "release", "Release", 20);
  const outside = folder("outside", "sibling", "Sibling", 1);
  function edge(parent: typeof root, label: string, target: typeof root, paths: string[]) {
    const alias_drive_id = parent.item.parentReference.driveId;
    const alias_item_id = "alias-" + label;
    const alias = { id: alias_item_id, name: label, folder: {}, remoteItem: target.item,
      parentReference: { driveId: alias_drive_id, id: parent.item.id } };
    metadata.set(parent.path + ":/" + label + ":", alias);
    for (const path of paths) pins.push({ path, alias_drive_id, alias_item_id,
      drive_id: target.item.parentReference.driveId, item_id: target.item.id });
    return alias;
  }
  const localEntry = { ...local.item, parentReference: { driveId: "home", id: "root" } };
  metadata.set(root.path + ":/Local:", localEntry);
  edge(root, "Hidden", folder("hidden", "h", "Hidden", 1), ["Hidden"]); // direct only
  const facet = edge(root, "Facet", folder("facet", "f", "Facet", 1), ["Facet"]);
  const filtered = edge(root, "Filtered", folder("filtered", "p", "Filtered", 1), ["Filtered"]);
  pages.set(root.path + "/children", [
    [localEntry, edge(root, "Shared", site, ["Shared"])],
    [],
    [edge(root, "Mirror", site, ["Mirror"]), { ...facet, remoteItem: undefined },
      { ...filtered, parentReference: undefined }, edge(root, "Sibling", outside, [])],
  ]);
  pages.set(site.path + "/children", [[...site.children,
    edge(site, "Nested", deep, ["Shared/Nested", "Mirror/Nested"])]]);
  pages.set(deep.path + "/children", [[...deep.children, edge(deep, "Back", root, [])]]);

  const traffic: string[] = [];
  const rejected: string[] = [];
  let fresh = false;
  const fetcher: typeof fetch = async (input, init) => {
    const url = new URL(String(input));
    const path = decodeURIComponent(url.pathname.slice("/v1.0".length));
    traffic.push(path);
    if (url.origin === "https://graph.microsoft.com" && url.pathname.startsWith("/v1.0/") &&
        (init?.method ?? "GET") === "GET" && init?.body == null && !path.startsWith("/drives/outside/") && traffic.length < 2000) {
      if (metadata.has(path)) return Response.json(metadata.get(path));
      const sequence = pages.get(path);
      const n = Number(url.searchParams.get("$skiptoken") ?? 0);
      if (sequence?.[n]) {
        url.searchParams.set("$skiptoken", String(n + 1));
        return Response.json({ value: sequence[n], ...(sequence[n + 1] ? { "@odata.nextLink": url.href } : {}) });
      }
      if (path === deep.path + "/search(q='" + name(0) + "')")
        return Response.json({ value: fresh ? [deep.children[0]] : [] });
    }
    rejected.push(path);
    throw new Error("unexpected synthetic transport");
  };
  return { fetcher, traffic, rejected, pins,
    prependEmpty: (count: number) => pages.get(root.path + "/children")!.unshift(...Array.from({ length: count }, () => [])),
    refresh: () => { fresh = true; } };
}

it("rejects foreign transport, unknown routes, content and writes", async () => {
  const { fetcher } = provider();
  const url = "https://graph.microsoft.com/v1.0/drives/home/items/root";
  for (const request of [fetcher(url.replace("graph.microsoft.com", "example.invalid")), fetcher(url + "/unknown"),
    fetcher(url + "/content"), fetcher(url, { method: "POST" })]) await expect(request).rejects.toThrow();
});

function registered(named = false, duplicate = false, bound = false, pinned = true, plugin = entry) {
  const graph = provider();
  vi.stubGlobal("fetch", graph.fetcher);
  const policy = graphPolicyFixture();
  const root = policy.services.onedrive.allowed_roots[0]!;
  Object.assign(root, { drive_id: "home", item_id: "root", shortcut_bindings: graph.pins });
  if (!pinned) delete root.shortcut_bindings;
  delete root.agents_instructions;
  const context = { agentId: "fixture-reader", sessionId: "synthetic-search-oracle", sessionKey: "synthetic-key" };
  const registry = new Map<string, any>();
  let before: any;
  plugin.register({
    pluginConfig: { enabled: true, ...(named ? {
      accounts: { work: policy, ...(duplicate ? { other: policy } : {}) },
      ...(bound ? { sessionAccounts: [{ agentId: context.agentId, sessionKey: context.sessionKey, accountId: "work" }] } : {}),
    } : { policy }) },
    registerTool(factory: any) {
      const tool = (typeof factory === "function" ? factory : factory.create)(context);
      registry.set(tool.name, tool);
    },
    on(event: string, handler: any) { if (event === "before_tool_call") before = handler; },
    logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() },
  } as any);
  return { registry, graph, context, before, root };
}

it("rejects unknown, ambiguous and conflicting aliases before instructions or credentials", async () => {
  for (const [duplicate, selectors] of [
    [true, { location: "Documents", accountId: "work" }],
    [false, { location: "documents" }],
    [false, { location: "Documents", accountId: "other" }],
    [false, { location: "Documents", rootLabel: "other" }],
  ] as const) {
    const { registry, graph, before, context, root } = registered(true, duplicate);
    root.agents_instructions = "trusted";
    vi.mocked(tokenForAuthorizedOperation).mockClear();
    const params = { ...selectors, query: "Atlas" };
    expect(await before({ toolName: "onedrive_search", params }, context)).toEqual({ block: true, blockReason: "access_denied" });
    expect((await registry.get("onedrive_search").execute("invalid", params)).details)
      .toEqual({ ok: false, error: "access_denied" });
    expect(tokenForAuthorizedOperation).not.toHaveBeenCalled();
    expect(graph.traffic).toEqual([]);
  }
});

it("resolves only the session-visible location and reads the returned nested path", async () => {
  const { registry, before, context, graph, root } = registered(true, true, true);
  const capabilities = (await registry.get("microsoft_graph_capabilities").execute("caps", {})).details;
  expect(capabilities).toMatchObject({ accountId: "work", locations: [{ location: "Documents", rootLabel: root.label }] });
  expect(JSON.stringify(capabilities)).not.toContain("other");
  const params = { location: "Documents", query: name(0), mode: "filename_exact", relativePath: "Shared/Nested",
    fileExtension: "TXT", modifiedAfter: "2026-03-01T00:00:00Z", modifiedBefore: "2026-04-01T00:00:00Z" };
  expect((await before({ toolName: "onedrive_search", params }, context))?.block).toBeFalsy();
  const search = registry.get("onedrive_search");
  const { details } = await search.execute("nested", params);
  expect(details).toMatchObject({ accountId: "work", root_label: root.label, match_rule: "filename_exact",
    items: [{ relative_path: "Shared/Nested/" + name(0) }] });
  const result = await registry.get("onedrive_read").execute("reuse", {
    accountId: details.accountId, rootLabel: details.root_label, relativePath: details.items[0].relative_path, mode: "metadata",
  });
  expect(result.details.item.id).toBe("deep-0");
  expect((await search.execute("excluded", { ...params, modifiedAfter: undefined, modifiedBefore: params.modifiedAfter })).details)
    .toMatchObject({ scan_complete: true, items: [], noResults: true });
  expect(graph.rejected).toEqual([]);
});

it("returns a first page from location + query alone on an ordinary unpinned grant", async () => {
  const { registry, graph } = registered(false, false, false, false);
  const search = registry.get("onedrive_search");
  const params = { location: "Documents", query: "Atlas" };
  const { details } = await search.execute("first", params);
  expect(details).toMatchObject({ ok: true, match_satisfied: true, match_basis: "filename_and_path",
    match_rule: "filename_ranked", freshness: "live_not_snapshot" });
  expect(details.items).toHaveLength(5);
  expect(details.items.every((item: any) => item.relative_path.startsWith("Local/"))).toBe(true);
  expect(graph.traffic.every(path => path.startsWith("/drives/home/"))).toBe(true);
  const count = graph.traffic.length;
  expect((await search.execute("changed", { ...params, findAll: true, continuation: details.continuation })).details)
    .toMatchObject({ ok: false, error: "invalid_continuation" });
  expect(graph.traffic).toHaveLength(count);
});

it("advances through empty live ranking batches and stops at the first page with candidates", async () => {
  const { registry, graph } = registered(false, false, false, false);
  graph.prependEmpty(9);
  const { details } = await registry.get("onedrive_search").execute("empty", { location: "Documents", query: "Atlas" });
  expect(details).toMatchObject({ ok: true, match_satisfied: true, scan_complete: false, next_action: "resume" });
  expect(details.items).toHaveLength(5);
  expect(graph.rejected).toEqual([]);
});

it("separates a throttled empty location from a complete miss", async () => {
  const { registry, graph } = registered(true);
  const search = registry.get("onedrive_search");
  const params = { location: "Documents", query: "absent" };
  vi.stubGlobal("fetch", async () => new Response(null, { status: 429, headers: { "Retry-After": "30" } }));
  expect((await search.execute("slow", params)).details).toMatchObject({
    items: [], scan_complete: false, noResults: false, nextAction: expect.stringMatching(/wait/i),
  });
  vi.stubGlobal("fetch", graph.fetcher);
  expect((await search.execute("ranked-miss", params)).details).toMatchObject({
    items: [], scan_complete: false, noResults: false, coverage: { status: "partial" },
  });
  expect((await search.execute("miss", { ...params, mode: "filename_contains" })).details).toMatchObject({
    accountId: "work", items: [], scan_complete: true, noResults: true, coverage: { exhausted: "enumeration" },
  });
});

it("measures discovery, path lookup and search through the registered read tools", async () => {
  const { registry, graph, context, before, root } = registered();
  let sequence = 0;
  async function measure(label: string, params: Record<string, unknown>, wanted: Row[]) {
    const metadata = params.mode === "metadata";
    const toolName = metadata ? "onedrive_read" : "query" in params ? "onedrive_search" : "onedrive_list";
    const start = performance.now(), offset = graph.traffic.length;
    const rows: Row[] = [];
    const snapshots = [];
    let continuation: string | undefined;
    do {
      expect(snapshots.length).toBeLessThan(32);
      const toolCallId = "oracle-" + ++sequence;
      const input = { ...("location" in params ? {} : { rootLabel: root.label }), ...(metadata ? {} : { limit: 10 }), ...params, ...(continuation ? { continuation } : {}) };
      const gate = await before({ toolName, toolCallId, params: input }, context);
      expect(gate?.block || gate?.requireApproval, gate?.blockReason).toBeFalsy();
      const { details } = await registry.get(toolName).execute(toolCallId, gate?.params ?? input);
      expect(graph.rejected).toEqual([]);
      expect(details).toMatchObject({ ok: true });
      if (params.location) {
        expect(details).toMatchObject({ root_label: root.label, match_basis: "filename",
          freshness: "live_not_snapshot", match_rule: "filename_contains" });
        expect(JSON.stringify(details)).not.toMatch(/skiptoken|continuationState|providerNextLink/);
      }
      if (label === "delayed") expect(details).toMatchObject({ noResults: false, phase: "partial" });
      expect(JSON.stringify(details)).not.toMatch(/Sibling|outside-/);
      if (metadata) {
        expect(details.item).toMatchObject({ name: name(0), is_folder: false });
        expect(details.continuation).toBeUndefined();
      }
      for (const item of metadata ? [details.item] : details.items) rows.push({ id: item.id, path: item.relative_path });
      continuation = details.continuation;
      const score = compare(wanted, rows);
      if (params.mode !== "full_text" && details.scan_complete) expect(score.missingPaths).toBe(0);
      expect(score).toMatchObject({ extra: 0, wrongPath: 0, duplicate: 0 });
      snapshots.push({ ...score, calls: snapshots.length + 1, resumes: snapshots.length,
        graph: graph.traffic.length - offset, ms: +(performance.now() - start).toFixed(2),
        more: !!continuation, complete: details.scan_complete, matched: details.match_satisfied });
    } while (continuation);
    if (toolName === "onedrive_search") expectAtlas(label === "delayed" ? [] : wanted, rows);
    const first = snapshots[0]!, last = snapshots.at(-1)!;
    console.log(JSON.stringify({ seed, label, first, last }));
    return { first, last, rows, snapshots };
  }

  const listing = await measure("root-list", {}, [
    { id: "local", path: "Local" }, { id: "library", path: "Shared" }, { id: "library", path: "Mirror" },
    { id: "h", path: "Hidden" }, { id: "f", path: "Facet" }, { id: "p", path: "Filtered" },
  ]);
  expect(listing.last).toMatchObject({ rows: 6, identities: 5, missingPaths: 0 });
  expect(listing.snapshots[1]).toMatchObject({ more: true, rows: listing.first.rows });
  expect(listing.rows).toContainEqual({ id: "library", path: "Mirror" });
  for (const relativePath of ["Hidden", "Facet", "Filtered"]) {
    const direct = await measure("direct-" + relativePath, { relativePath }, files(relativePath.toLowerCase(), relativePath, 1));
    expect(direct.last.missingIds).toBe(0);
  }
  const exact = { mode: "filename_exact", query: name(0), exhaustive: true };
  // Both aliases are addressable; search emits the first verified route only.
  const canonical = expected.filter(row => !row.path.startsWith("Mirror/"));
  const matches = canonical.filter(row => row.path.endsWith("/" + name(0)));
  const nested = { relativePath: "Shared/Nested", query: name(0) };
  const one = files("deep", "Shared/Nested", 1);
  const start = graph.traffic.length;
  const lookup = await measure("metadata", { mode: "metadata", relativePath: "Shared/Nested/" + name(0) }, one);
  expect(lookup.rows).toEqual(one);
  expect(graph.traffic.slice(start)).toEqual([
    "/drives/home/items/root:/Shared:", "/drives/site/items/library",
    "/drives/site/items/library:/Nested:", "/drives/deep/items/release",
    "/drives/deep/items/release:/" + name(0) + ":",
  ]);
  expect((await measure("exact", { ...exact, ...nested }, one)).last.missingIds).toBe(0);
  const rootExact = await measure("root-exact", exact, matches);
  expect(rootExact.rows).toEqual(expect.arrayContaining(matches));
  expect(rootExact.last).toMatchObject({ missingPaths: 0, complete: true });
  const broad = { query: "Atlas", mode: "filename_contains", exhaustive: true };
  const scoped = await measure("scoped", { ...broad, relativePath: "Shared" }, expected.filter(r => r.path.startsWith("Shared/")));
  expect(scoped.last.missingPaths).toBe(0);
  const logical = await measure("location", { location: "Documents", query: "Atlas", fileExtension: "txt", findAll: true }, canonical);
  expect(logical.first).toMatchObject({ rows: 10, more: true, calls: 1 });
  expect(logical.last).toMatchObject({ rows: 63, complete: true, missingPaths: 0 });
  const all = await measure("root", broad, canonical);
  expect(all.rows).toEqual(expect.arrayContaining(canonical));
  expect(all.last).toMatchObject({ rows: 63, identities: 63, missingPaths: 0, complete: true });
  expect(all.first.more).toBe(true);
  expect(all.last.identities).toBeGreaterThan(all.first.identities);
  expect(all.last.graph).toBeGreaterThan(all.first.graph);
  const indexed = { ...nested, mode: "full_text" };
  expect((await measure("delayed", indexed, one)).last.rows).toBe(0);
  graph.refresh();
  expect((await measure("refreshed", indexed, one)).last.missingIds).toBe(0);
});

it("issues a search cursor, rejects it after expiry before transport and recovers on fresh lookup", async () => {
  // The module-level store captures Date.now at construction.
  vi.useFakeTimers({ toFake: ["Date"] });
  vi.resetModules();
  try {
    const plugin = (await import("./index.js")).default;
    const { registry, graph, root } = registered(false, false, false, true, plugin);
    const search = registry.get("onedrive_search");
    const params = { rootLabel: root.label, query: "Atlas", mode: "filename_contains", exhaustive: true, limit: 10 };
    const first = (await search.execute("issue", params)).details;
    expect(first.continuation).toEqual(expect.any(String));
    const calls = graph.traffic.length;
    vi.setSystemTime(Date.now() + 366000);
    const expired = await search.execute("expire", { ...params, continuation: first.continuation });
    expect(expired.details).toMatchObject({ ok: false, error: "invalid_continuation" });
    expect(graph.traffic).toHaveLength(calls);
    expect((await search.execute("recover", params)).details.items).toHaveLength(10);
  } finally { vi.useRealTimers(); vi.resetModules(); }
});

it("411: exact scoped recall through every eligible ancestor within transport caps", async () => {
  const { registry, graph, context, before, root } = registered();
  let calls = 0, maxGraph = 0;
  for (const relativePath of ["", "Local", "Shared", "Shared/Nested", "Mirror", "Mirror/Nested", "Hidden", "Facet", "Filtered"]) {
    const scope = expected.filter(row => relativePath ? row.path.startsWith(relativePath + "/") : !row.path.startsWith("Mirror/"));
    const found: Row[] = [];
    for (const query of new Set(scope.map(row => row.path.split("/").at(-1)!))) {
      const wanted = scope.filter(row => row.path.endsWith("/" + query));
      const rows: Row[] = [];
      const start = graph.traffic.length;
      let continuation: string | undefined, pages = 0;
      do {
        expect(++pages).toBeLessThanOrEqual(32);
        const toolName = "onedrive_search", toolCallId = "recall-" + ++calls;
        const params = {rootLabel:root.label, mode:"filename_exact", query, limit:2, search_strategy:"exhaustive",
          ...(relativePath && {relativePath}), ...(continuation && {continuation})};
        const gate = await before({toolName,toolCallId,params},context);
        expect(gate?.block || gate?.requireApproval).toBeFalsy();
        const {details} = await registry.get(toolName).execute(toolCallId,gate?.params ?? params);
        expect(details.ok).toBe(true);
        expect(JSON.stringify(details)).not.toMatch(/Sibling|outside-/);
        for (const item of details.items) rows.push({id:item.id,path:item.relative_path});
        continuation = details.continuation;
        if (continuation) expect(details.scan_complete).toBe(false);
        if (details.scan_complete) expect(compare(wanted,rows).missingIds).toBe(0);
      } while (continuation);
      expectAtlas(wanted, rows);
      found.push(...rows);
      maxGraph = Math.max(maxGraph,graph.traffic.length-start);
      expect(maxGraph).toBeLessThanOrEqual(256);
    }
    console.info({scope:relativePath || "root",hits:found.length,eligible:scope.length,maxGraph});
  }
  expect(graph.rejected).toEqual([]);
}, 30000);

async function inventory(f: Awaited<ReturnType<typeof linkedRecall>>) {
  const rows: PhysicalRow[] = [];
  let pages = 0;
  async function walk(drive: string, id: string, prefix: string) {
    let next = "https://graph.microsoft.com/v1.0/drives/" + drive + "/items/" + id + "/children";
    while (next) {
      expect(++pages).toBeLessThan(32);
      const page = await (await f.fetcher(next)).json();
      for (const item of page.value) {
        const path = prefix + item.name;
        const target = item.remoteItem ?? item;
        if (target.folder) await walk(target.parentReference.driveId, target.id, path + "/");
        else if (item.name.startsWith(f.query)) rows.push({ drive: target.parentReference.driveId, id: target.id, path });
      }
      next = page["@odata.nextLink"];
    }
  }
  await walk("h39", "r27", "");
  return rows;
}

function expectLinked(wanted: PhysicalRow[], rows: string[][]) {
  expectRecall(wanted, rows.map(([id, path]) => ({ id: id!, path: path! })), id => {
    if (id === "local") return "h39";
    if (id === "inner" || id.startsWith("hit-")) return "u8";
    if (id.startsWith("decoy-")) return id.slice("decoy-".length);
    throw new Error("Unmapped synthetic linked item");
  });
}

it.each([undefined, "B", "B/Parent", "A"].flatMap(relativePath =>
  [false, true].map(reverse => ({ relativePath, reverse, count: 2, account: "work", query: "Review-47" }))
).concat([1, 3].map(count => ({ relativePath: undefined, reverse: true, count,
  account: "archive", query: "Protokoll-93" }))))(
  "425: independent recall at $relativePath with $count sources (reverse=$reverse)", async options => {
    const f = await linkedRecall(options);
    try {
      const { relativePath } = options;
      const expected = (await inventory(f)).filter(({ path }) => !relativePath || path.startsWith(relativePath + "/"));
      expect(expected.length).toBeGreaterThan(0);
      for (const search_strategy of options.reverse ? ["reliable", undefined] : [undefined, "reliable"]) {
        const { rows, calls } = await f.search({ relativePath, search_strategy });
        console.info({ relativePath, calls });
        expectLinked(expected, rows);
      }
    } finally { await f.close(); }
  });

it.each([undefined, "A", "B", "B/Parent", "direct"].flatMap(scope =>
  [false, true].map(reverse => ({ scope, reverse }))))(
  "431: one chain per strategy at $scope reverse=$reverse", async ({scope, reverse}) => {
    const f = await linkedRecall({ reverse, prime: false });
    try {
      const directOnly = scope === "direct";
      const relativePath = directOnly ? f.parent : scope;
      const prefix = relativePath ? relativePath + "/" : "";
      const expected = (await inventory(f)).filter(({ path }) =>
        path.startsWith(prefix) && (!directOnly || !path.slice(prefix.length).includes("/")));
      expect(expected.length).toBeGreaterThan(0);
      for (const [phase, search_strategy] of [["cold", undefined], ["warm", undefined], ["catalog", "fast"], ["enumerate", "exhaustive"]] as const) {
        const params = { ...(search_strategy === "exhaustive" ? {mode:"filename_contains", findAll:true} : {}), relativePath, directOnly, search_strategy, limit: reverse ? 2 : 1 };
        const start = f.trace.length;
        const rows: string[][] = [];
        let first = 0, continuations = 0;
        let page = await f.run(params);
        for (;;) {
          expect(page.ok, JSON.stringify(page)).toBe(true);
          for (const row of page.items) {
            if (!first) first = continuations + 1;
            rows.push([row.id, row.relative_path]);
          }
          if (!page.continuation) break;
          expect(++continuations).toBeLessThan(32);
          page = await f.run({...params, continuation:page.continuation});
        }
        const calls = f.trace.length - start;
        console.info(JSON.stringify({scope, reverse, phase, first, continuations, calls, reason:page.coverage.terminal_reason, detail:page.coverage.catalog_reason}));
        const complete = phase === "enumerate";
        expect(page.scan_complete).toBe(complete);
        expect(page.coverage.inventory_complete).toBe(complete);
        if (!complete) expect(page.coverage.terminal_reason).toBeTruthy();
        expectLinked(expected, rows);
        expect(calls).toBeLessThanOrEqual(256);
      }
    } finally { await f.close(); }
  });

it("430: distinguish an empty catalog preview from an enumerated no-match", async () => {
  const f = await linkedRecall();
  try {
    const params = { relativePath: f.parent, query: "Absent-318", mode: "filename_contains" };
    const preview = await f.run({...params, search_strategy:"fast"});
    expect(preview).toMatchObject({ok:true, items:[], scan_complete:false, coverage:{inventory_complete:false}});
    const full = await f.run({...params, search_strategy:"exhaustive", findAll:true});
    expect(full).toMatchObject({ok:true, items:[], scan_complete:true, coverage:{inventory_complete:true}});
  } finally { await f.close(); }
});

it.each(["filename_ranked","auto","filename_exact"])("439: full name across refresh on third call (%s)", async mode => {
  const f = await linkedRecall({query:"ORBIT-2026-final", prime:false, reverse:true});
  try {
    const params = {mode,query:f.query+".pdf",limit:1};
    const rows:string[][]=[];
    let continuation:string|undefined;
    for(let i=1;i<=16;i++) {
      if(i===3) await f.search({query:f.query});
      const page=await f.run({...params,continuation});
      expect(page.coverage?.terminal_reason).not.toBe("catalog_changed");
      expect(page.ok).toBe(true);
      for(const row of page.items) rows.push([row.id,row.relative_path]);
      continuation=page.continuation;
      if(!continuation) break;
    }
    expect(continuation).toBeUndefined();
    expect(f.trace.length).toBeLessThanOrEqual(256);
    const reference=await inventory(f);
    const exact=reference.filter(({path})=>path.split("/").at(-1)===params.query);
    expect(exact).toHaveLength(3);
    expectLinked(exact, rows.filter(([,path])=>path.split("/").at(-1)===params.query));
    // Discovery also matches the token-equivalent notes file.
    expectLinked(mode === "filename_exact" ? exact : reference, rows);
  } finally {await f.close();}
});

it("439: never disclose a revoked linked target after concurrent refresh", async()=>{
  const f=await linkedRecall({prime:false,reverse:true});
  try {
    const params={query:f.query+".pdf",limit:1};
    const first=await f.run(params);
    const second=await f.run({...params,continuation:first.continuation});
    expect(second.continuation).toBeTruthy();
    await f.search({});
    f.revoke();
    const last=await f.run({...params,continuation:second.continuation});
    expect(JSON.stringify(last)).not.toMatch(/hit-work|notes.pdf/);
    expect(last.coverage?.inventory_complete).not.toBe(true);
    expect(last.noResults).not.toBe(true);
  } finally {await f.close();}
});

it("439: repeated catalog churn terminates without a false negative", async()=>{
  const f=await linkedRecall({prime:false,reverse:true});
  try {
    const params={query:f.query+".pdf",limit:1};
    const first=await f.run(params);
    const second=await f.run({...params,continuation:first.continuation});
    await f.search({});
    const third=await f.run({...params,continuation:second.continuation});
    expect(third.continuation).toBeTruthy();
    f.change();
    await vi.advanceTimersByTimeAsync(301000);
    await f.search({});
    const last=await f.run({...params,continuation:third.continuation});
    expect(last).toMatchObject({scan_complete:false,noResults:false,coverage:{inventory_complete:false,terminal_reason:"catalog_changed"}});
    expect(last.continuation).toBeUndefined();
    expect(last.nextAction).toMatch(/narrow|scope|folder/i);
  } finally {await f.close();}
});
