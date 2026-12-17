import { createHash, randomBytes } from "node:crypto";
import { spawnSync } from "node:child_process";
import { cpSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, realpathSync, rmSync, statSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, expect, it, vi } from "vitest";
import entry, { bindOneDriveCatalogSearch, manageOneDriveCatalog } from "./index.js";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";
import { embedLocal, type Embed } from "./onedrive-semantic.js";
import { catalogFreshMs } from "./onedrive-catalog.js";
import * as setup from "./onedrive-semantic-setup.js";

vi.mock("./credential.js", async actual => ({
  ...await actual<typeof import("./credential.js")>(),
  tokenForAuthorizedOperation: vi.fn(async () => "synthetic-token"),
}));
vi.mock("./onedrive-semantic.js", async actual => ({
  ...await actual<typeof import("./onedrive-semantic.js")>(),
  embedLocal: vi.fn(),
}));

const dirs: string[] = [];
const encode = vi.mocked(embedLocal);
afterEach(() => {
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
  encode.mockReset();
  for (const dir of dirs.splice(0)) rmSync(dir, { recursive: true });
});

// #213 v1: independent identity -> allowed logical paths, not derived from
// provider output. Search may choose either verified alias, never both.
const seed = 21301;
const name = (i: number) => "Atlas-" + (seed + 7 * i) % 20 + ".txt";
const oracle = new Map<string, string[]>();
for (const [drive, ...aliases] of [
  ["home", "Local"], ["site", "Shared", "Mirror"], ["deep", "Shared/Nested", "Mirror/Nested"],
  ["hidden", "Hidden"], ["facet", "Facet"], ["filtered", "Filtered"],
]) {
  const count = ["home", "site", "deep"].includes(drive) ? 20 : 1;
  for (let i = 0; i < count; i++) oracle.set(drive + "-" + i, aliases.map(a => a + "/" + name(i)));
}

type Anchor = { drive: string; item: string };
type Candidate = { id: string; filename: string; path: string; access: string };
type Mode = "live" | "catalog" | "semantic" | "disabled";
const base = (a: Anchor) => "/drives/" + a.drive + "/items/" + a.item;
const stamp = { eTag: "v1", lastModifiedDateTime: "2026-03-01T00:00:00Z" };
const parent = (a: Anchor) => ({ driveId: a.drive, id: a.item });

function graph(candidates?: Candidate[]) {
  const metadata = new Map<string, any>();
  const pages = new Map<string, any[][]>();
  const feeds = new Map<string, any[]>();
  const anchors: Anchor[] = [];
  const pins: Array<{ path: string; alias_drive_id: string; alias_item_id: string; drive_id: string; item_id: string }> = [];
  function folder(drive: string, item: string, label: string, parentFolder?: Anchor) {
    const a = { drive, item };
    const row = { ...stamp, id: item, name: label, folder: {}, parentReference: parent(parentFolder ?? { drive, item: "parent" }) };
    metadata.set(base(a), row);
    pages.set(base(a) + "/children", [[]]);
    if (parentFolder) {
      metadata.set(base(parentFolder) + ":/" + label + ":", row);
      feeds.get(drive)!.push(row);
      pages.get(base(parentFolder) + "/children")![0].push(row);
    } else {
      anchors.push(a);
      feeds.set(drive, []);
    }
    return a;
  }
  function file(a: Anchor, id: string, filename: string) {
    const row = { ...stamp, id, name: filename, file: { mimeType: "text/plain" }, size: 1, parentReference: parent(a) };
    metadata.set(base(a) + ":/" + filename + ":", row);
    feeds.get(a.drive)!.push(row);
    pages.get(base(a) + "/children")![0].push(row);
  }
  function edge(a: Anchor, label: string, target: Anchor, paths: string[]) {
    const row = { ...stamp, id: "alias-" + label, name: label, folder: {}, parentReference: parent(a),
      remoteItem: metadata.get(base(target)) ?? { id: target.item, folder: {}, parentReference: parent(target) } };
    if (paths.length) {
      metadata.set(base(a) + ":/" + label + ":", row);
      // The capable subtree feed includes complete approved edges, unlike
      // the lossy children projection; unbound links appear only in children.
      feeds.get(a.drive)!.push(row);
      for (const path of paths) pins.push({ path, alias_drive_id: a.drive, alias_item_id: row.id,
        drive_id: target.drive, item_id: target.item });
    }
    return row;
  }
  const root = folder("home", "root", "Root");
  const sibling = { drive: "outside", item: "sibling" };
  const top = pages.get(base(root) + "/children")!;
  if (candidates) {
    const folders = new Map<string, Anchor>();
    for (const c of candidates) {
      const label = c.path.split("/")[1];
      if (c.access !== "allowed") {
        top[0].push(edge(root, label, sibling, []));
        continue;
      }
      if (!folders.has(label)) folders.set(label, folder("home", "folder-" + folders.size, label, root));
      file(folders.get(label)!, c.id, c.filename);
    }
  } else {
    const local = folder("home", "local", "Local", root);
    const site = folder("site", "library", "Library");
    const deep = folder("deep", "release", "Release");
    for (const target of [local, site, deep]) for (let i = 0; i < 20; i++) file(target, target.drive + "-" + i, name(i));
    const single = (label: string, item: string) => {
      const a = folder(label.toLowerCase(), item, label);
      file(a, a.drive + "-0", name(0));
      return edge(root, label, a, [label]);
    };
    single("Hidden", "h");
    const facet = single("Facet", "f"), filtered = single("Filtered", "p");
    top[0].push(edge(root, "Shared", site, ["Shared"]));
    top.push([], [edge(root, "Mirror", site, ["Mirror"]), { ...facet, remoteItem: undefined },
      { ...filtered, parentReference: undefined }, edge(root, "Sibling", sibling, [])]);
    pages.get(base(site) + "/children")![0].push(edge(site, "Nested", deep, ["Shared/Nested", "Mirror/Nested"]));
    pages.get(base(deep) + "/children")![0].push(edge(deep, "Back", root, []));
  }
  const requests: string[] = [];
  const rejected: string[] = [];
  const fault = { delta: 0, outage: false, moved: false, delay: 0 };
  const fetcher: typeof fetch = async (input, init) => {
    const url = new URL(String(input));
    const path = decodeURIComponent(url.pathname.slice("/v1.0".length));
    requests.push(path);
    const anchor = anchors.find(a => path === base(a) + "/delta");
    const sequence = pages.get(path);
    const n = Number(url.searchParams.get("$skiptoken") ?? 0);
    if (url.origin !== "https://graph.microsoft.com" || !url.pathname.startsWith("/v1.0/") ||
        (init?.method ?? "GET") !== "GET" || init?.body != null || requests.length > 5000 ||
        (!anchor && !sequence?.[n] && !metadata.has(path))) {
      rejected.push(path);
      throw Error("unexpected synthetic transport");
    }
    if (fault.delay) await new Promise(resolve => setTimeout(resolve, fault.delay));
    if (fault.outage) return new Response(null, { status: 429, headers: { "Retry-After": "30" } });
    if (anchor) {
      if (fault.delta) return Response.json({}, { status: fault.delta });
      return Response.json({ value: url.searchParams.has("token") ? [] : feeds.get(anchor.drive),
        "@odata.deltaLink": url.origin + url.pathname + "?token=done" });
    }
    if (sequence) {
      url.searchParams.set("$skiptoken", String(n + 1));
      return Response.json({ value: sequence[n].filter(row => !fault.moved || row.id !== "deep-0"),
        ...(sequence[n + 1] ? { "@odata.nextLink": url.href } : {}) });
    }
    const row = metadata.get(path);
    return Response.json(fault.moved && row.id === "deep-0" ? { ...row, parentReference: { driveId: "deep", id: "outside" } } : row);
  };
  return { anchors, pins, fetcher, requests, rejected, fault, pages };
}

function fixture(mode: Mode, candidates?: Candidate[], installed?: Pick<typeof import("./index.js"), "default" | "manageOneDriveCatalog">, historical?: typeof entry, managedFixture?: string) {
  const mock = graph(candidates);
  vi.stubGlobal("fetch", mock.fetcher);
  const policy = graphPolicyFixture();
  const root = policy.services.onedrive.allowed_roots[0];
  Object.assign(root, { drive_id: "home", item_id: "root", shortcut_bindings: mock.pins.length ? mock.pins : undefined });
  delete root.agents_instructions;
  const directory = realpathSync(mkdtempSync(join(process.platform === "linux" ? "/tmp" : tmpdir(), "search-222-")));
  dirs.push(directory);
  const context = { agentId: "fixture-reader", sessionId: "fixture-session", sessionKey: "fixture-key" };
  const binding = { account: "work", agent: context.agentId, sessionId: context.sessionId, principal: "fixture",
    root: root.label, sessionGrant: "epoch", key: randomBytes(32), directory, subtreeFeeds: mock.anchors };
  let before: any, search: any, read: any, seq = 0;
  const api = {
    ...(installed ? { runtime: { state: { resolveStateDir: () => directory } } } : {}),
    pluginConfig: historical ? { enabled: true, policy } : { enabled: true, oneDriveSemanticSearch: mode === "semantic", accounts: { work: policy } },
    registerTool(factory: any) {
      const tool = (typeof factory === "function" ? factory : factory.create)(context);
      if (tool.name === "onedrive_search") search = tool;
      if (tool.name === "onedrive_read") read = tool;
    },
    on(event: string, handler: any) { if (event === "before_tool_call") before = handler; },
    logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() },
  };
  if (installed) {
    const hash = createHash("sha256").update(JSON.stringify([binding.account, binding.root, binding.agent])).digest("hex");
    binding.directory = join(directory, "onedrive-catalog-" + hash);
    mkdirSync(binding.directory, { mode: 0o700 });
    writeFileSync(binding.directory + ".key", binding.key, { mode: 0o600, flag: "wx" });
    expect(installed.manageOneDriveCatalog(binding, "enable")).toBe("enabled");
    if (managedFixture) {
      // Simulate already-enabled storage, not the setup RPC. The production
      // loader must verify this exact release on every document/query batch.
      const runtime = join(directory, "onedrive-semantic-runtime");
      mkdirSync(runtime, { mode: 0o700 });
      cpSync(managedFixture, join(runtime, "semantic-aae8e21d3037b17c7d8ac143a2ff4108e0b10d6bbc97f9ae0a7fd1966816a2af"),
        { recursive: true, verbatimSymlinks: true });
      writeFileSync(join(directory, "onedrive-search-" + hash), "managed", { mode: 0o600, flag: "wx" });
    }
  } else if (mode !== "live") {
    bindOneDriveCatalogSearch(api, [binding]);
    if (mode !== "disabled") expect(manageOneDriveCatalog(binding, "enable")).toBe("enabled");
  }
  (historical ?? installed?.default ?? entry).register(api as any);
  async function call(params: object, deny: boolean | "invalid_tool_parameters" | "invalid_search" | "invalid_continuation" = false, tool = search) {
    const toolCallId = "benchmark-" + ++seq;
    const input = { ...(tool === read ? {} : historical ? { rootLabel: root.label } : { location: "Documents" }), ...params };
    const gate = await before({ toolName: tool.name, toolCallId, params: input }, context);
    if (deny === "invalid_tool_parameters") {
      expect(gate).toMatchObject({ block: true, blockReason: expect.stringMatching(/^invalid_tool_parameters:.*query/) });
      return;
    }
    if (deny === true) expect(gate).toMatchObject({ block: true });
    else expect(gate?.block || gate?.requireApproval, gate?.blockReason).toBeFalsy();
    const response = await tool.execute(toolCallId, gate?.params ?? input);
    expect(mock.rejected).toEqual([]);
    expect(JSON.stringify(response)).not.toMatch(/Sibling|outside|Restricted|Gesperrt|skiptoken|continuationState|providerNextLink/);
    if (typeof deny === "string") expect(response.details.error).toBe(deny);
    expect(response.details.ok, response.details.error + ":" + seq).toBe(!deny);
    return response.details;
  }
  const metadata = (page: { accountId: string; root_label: string }, relativePath: string) =>
    call({ accountId: page.accountId, rootLabel: page.root_label, relativePath, mode: "metadata" }, false, read);
  return { ...mock, call, metadata, directory, root };
}

type Fixture = ReturnType<typeof fixture>;
type Hit = { id: string; relative_path: string; match_type?: string };
async function replay(f: Fixture, params: object, wanted?: Map<string, string[]>) {
  const start = performance.now(), offset = f.requests.length;
  const hits: Hit[] = [];
  let page: any, calls = 0, firstHit = 0, firstDeep19 = 0, firstPageGraph = 0;
  do {
    expect(++calls).toBeLessThanOrEqual(32);
    page = await f.call({ ...params, ...(page ? { continuation: page.continuation } : {}) });
    if (calls === 1) firstPageGraph = f.requests.length - offset;
    hits.push(...page.items);
    if (hits.length && !firstHit) firstHit = calls;
    if (!firstDeep19 && page.items.some((h: Hit) => h.id === "deep-19" &&
        oracle.get(h.id)?.includes(h.relative_path))) firstDeep19 = calls;
    expect(new Set(hits.map(h => h.id)).size).toBe(hits.length);
    if (wanted) {
      for (const hit of page.items) expect(wanted.get(hit.id)).toContain(hit.relative_path);
      if (page.scan_complete || page.noResults) expect(hits.length).toBe(wanted.size);
    }
    if (!page.scan_complete) expect(page.noResults).not.toBe(true);
  } while (page.continuation);
  if (wanted) {
    expect(page.scan_complete).toBe(true);
    expect(hits.length).toBe(wanted.size);
  }
  const traffic = f.requests.slice(offset);
  return { hits, page, calls, firstHit, firstDeep19, firstPageGraph, graph: traffic.length, delta: traffic.filter(p => p.endsWith("/delta")).length,
    ms: performance.now() - start };
}

// Root synchronization can revalidate all authorized shortcut anchors. Only
// the selected branch may be enumerated live or supply file verification.
function assertNested(f: Fixture, traffic: string[], catalog: boolean, refresh: boolean) {
  const branch = ["/drives/home/items/root:/Shared:", "/drives/site/items/library",
    "/drives/site/items/library:/Nested:", "/drives/deep/items/release"];
  const allowed = new Set(branch);
  if (catalog) {
    for (const anchor of f.anchors) allowed.add(base(anchor));
    for (const pin of f.pins) {
      const source = f.anchors.find(a => a.drive === pin.alias_drive_id)!;
      allowed.add(base(source) + ":/" + pin.path.split("/").at(-1) + ":");
    }
  }
  const deltas = refresh ? [branch[1] + "/delta", branch[3] + "/delta"] : [];
  expect(traffic.filter(p => p.endsWith("/delta")).sort()).toEqual(deltas.sort());
  for (const path of deltas) allowed.add(path);
  const verification = branch[3] + (catalog ? ":/" + name(0) + ":" : "/children");
  expect(traffic).toContain(verification);
  allowed.add(verification);
  expect(traffic.filter(p => !allowed.has(p))).toEqual([]);
}

const exact = { query: name(0), findAll: true, limit: 10 };
const nested = { ...exact, relativePath: "Shared/Nested" };
const wantedExact = new Map([...oracle].filter(([, paths]) => paths[0].endsWith("/" + name(0))));
const wantedDeep = new Map([["deep-0", ["Shared/Nested/" + name(0)]]]);
const vector = (n: number) => Array.from({ length: 1024 }, (_, i) => Number(i === n));

it.each(["live", "catalog", "semantic", "disabled"] as const)("replays the frozen oracle: %s", async mode => {
  const f = fixture(mode);
  const catalog = mode === "catalog" || mode === "semantic";
  const real = mode === "semantic" && process.env.SEARCH_222_REAL === "1";
  if (real) {
    const local = await vi.importActual<typeof import("./onedrive-semantic.js")>("./onedrive-semantic.js");
    encode.mockImplementation(local.embedLocal);
  } else encode.mockImplementation(async texts => texts.map(() => vector(0)));
  expect(oracle.size).toBe(63);
  expect([...oracle.values()].flat()).toHaveLength(103);
  const cold = await replay(f, exact, wantedExact);
  expect(cold.page.freshness).toBe("live_not_snapshot");
  expect(cold.delta).toBe(catalog ? 4 : 0);
  const refreshStart = f.requests.length;
  const deep = await replay(f, nested, wantedDeep);
  const warmStart = f.requests.length;
  await replay(f, nested, wantedDeep);
  assertNested(f, f.requests.slice(refreshStart, warmStart), catalog, catalog);
  assertNested(f, f.requests.slice(warmStart), catalog, false);
  const returned = deep.hits[0];
  expect((await f.metadata(deep.page, returned.relative_path)).item).toMatchObject({ id: returned.id, relative_path: returned.relative_path });
  expect(deep.delta).toBe(catalog ? 2 : 0);
  const warm = await replay(f, exact, wantedExact);
  expect(warm.delta).toBe(0);
  expect(warm.page.freshness).toBe(catalog ? "catalog_snapshot" : "live_not_snapshot");
  const root = await replay(f, { query: "Atlas", limit: 10, findAll: true }, oracle);
  expect(root.calls).toBeGreaterThan(1);
  const scoped = new Map([...oracle].filter(([, paths]) => paths[0].startsWith("Shared/"))
    .map(([id, paths]): [string, string[]] => [id, [paths[0]]]));
  expect((await replay(f, { query: "Atlas", limit: 10, relativePath: "Shared", findAll: true }, scoped)).hits).toHaveLength(40);
  expect(encode).not.toHaveBeenCalled();
  const first = await f.call({ query: "Atlas" });
  expect(first.items).toHaveLength(5);
  expect(first.match_satisfied).toBe(true);
  if (mode === "semantic") {
    expect(first).toMatchObject({ semantic_available: true, scan_complete: false });
    expect(encode.mock.calls[0][0]).toHaveLength(63);
    encode.mockClear();
    const params = { query: name(0), relativePath: "Shared/Nested" };
    for (let attempt = 0; attempt < 2; attempt++) {
      const start = f.requests.length;
      const result = await replay(f, params);
      expect(result.page).toMatchObject({ semantic_available: true, scan_complete: false });
      expect(result.hits.filter(h => h.match_type === "exact").map(h => h.id)).toEqual(["deep-0"]);
      for (const hit of result.hits) {
        expect(hit.id).toMatch(/^deep-/);
        expect(oracle.get(hit.id)?.[0]).toBe(hit.relative_path);
      }
      const traffic = f.requests.slice(start);
      expect(result.hits).toHaveLength(1);
      assertNested(f, traffic, true, false);
      expect(encode.mock.calls.at(-1)?.[0]).toEqual([params.query]);
    }
  } else expect(encode).not.toHaveBeenCalled();
}, 90000);

it("falls back on unsupported subtree Delta without probing a broader feed", async () => {
  const f = fixture("catalog");
  f.fault.delta = 400;
  const result = await replay(f, exact, wantedExact);
  expect(result.delta).toBe(1);
  expect(result.page.freshness).toBe("live_not_snapshot");
});

it("fails closed on denial, churn and throttling; model failure never proves absence", async () => {
  const f = fixture("semantic");
  await replay(f, exact, wantedExact);
  await replay(f, nested, wantedDeep);
  encode.mockRejectedValue(Error("unavailable"));
  expect(await f.call({ query: "unrelated" })).toMatchObject({ semantic_available: false, items: [],
    noResults: false, scan_complete: false, freshness: "catalog_snapshot" });
  f.fault.moved = true;
  expect(await f.call(nested)).toMatchObject({ items: [], freshness: "live_not_snapshot" });
  f.fault.outage = true;
  expect(await f.call(exact)).toMatchObject({ items: [], noResults: false, scan_complete: false });
  const start = f.requests.length;
  f.root.agents["fixture-reader"].permissions.read = false;
  expect(await f.call(exact, true)).toEqual({ ok: false, error: "access_denied" });
  expect(f.requests).toHaveLength(start);
});

it.each(["catalog", "semantic"] as const)("keeps automatic questions literal: %s", async mode => {
  const f = fixture(mode);
  await replay(f, exact, wantedExact);
  const query = "Wo ist der Bericht?";
  encode.mockImplementation(async texts => texts.map(() => vector(0)));
  const page = await f.call({ query });
  if (mode === "semantic") {
    expect(page.semantic_available).toBe(true);
    expect(encode.mock.calls.at(-1)?.[0]).toEqual([query]);
  } else {
    expect(page.items).toEqual([]);
    expect(encode).not.toHaveBeenCalled();
  }
  const count = f.requests.length;
  for (const explicit of ["filename_exact", "filename_stem", "filename_contains"])
    await f.call({ query, mode: explicit }, "invalid_search");
  await f.call({ query: "" }, true);
  for (const invalid of ["?", "??", "Atlas?", "What? now?", "Where * now?", "Where is/this?", "Where is this??"])
    await f.call({ query: invalid }, "invalid_search");
  await f.call({ query, findAll: true }, "invalid_search");
  expect(f.requests).toHaveLength(count);
});

it("avoids semantic fan-out for exact filenames but expands misses", async () => {
  const f = fixture("semantic");
  // Every document clears the similarity threshold, even unrelated filenames.
  encode.mockImplementation(async texts => texts.map(() => vector(0)));
  const query = name(19);
  await replay(f, { query }); // cold live fallback
  await replay(f, { query }); // refresh
  encode.mockClear();
  const ids = ["deep-19", "home-19", "site-19"];
  for (const params of [{ query }, { query, limit: 1 }]) {
    const result = await replay(f, params);
    expect(result.hits.map(hit => hit.id).sort()).toEqual(ids);
    expect(result.hits.every(hit => hit.match_type === "exact")).toBe(true);
    expect(result.page).toMatchObject({ semantic_available: true, scan_complete: false,
      coverage: { status: "partial" } });
    if ("limit" in params) expect(result.calls).toBe(3);
    else expect(result.graph).toBeLessThan(31);
  }
  expect(encode.mock.calls.map(([texts]) => texts)).toEqual([[query], [query]]);
  const miss = await replay(f, { query: "unrelated.txt", relativePath: "Shared/Nested" });
  expect(miss.hits.length).toBeGreaterThan(0);
  expect(miss.hits.every(hit => hit.match_type === "semantic_suggestion")).toBe(true);
});

it("limits exact-name suppression to the requested folder across pages", async () => {
  const f = fixture("semantic", [
    { id: "other-file", filename: "unique.txt", path: "/Other/unique.txt", access: "allowed" },
    { id: "inside", filename: "report.txt", path: "/Scope/report.txt", access: "allowed" },
    { id: "near", filename: "reports.txt", path: "/Scope/reports.txt", access: "allowed" },
    { id: "extra", filename: "unrelated.txt", path: "/Scope/unrelated.txt", access: "allowed" },
  ]);
  encode.mockImplementation(async texts => texts.map(() => vector(0)));
  const query = "unique.txt";
  await replay(f, { query });
  const root = await replay(f, { query });
  expect(root.hits.map(h => h.id)).toEqual(["other-file"]);
  const offset = f.requests.length;
  const scoped = { relativePath: "Scope", limit: 1 };
  const miss = await replay(f, { ...scoped, query });
  expect(miss.hits.map(h => h.id).sort()).toEqual(["extra", "inside", "near"]);
  expect(miss.hits.every(h => h.match_type === "semantic_suggestion")).toBe(true);
  const exact = await replay(f, { ...scoped, query: "report.txt" });
  expect(exact.calls).toBeGreaterThan(1);
  expect(exact.hits.map(h => h.id)).toEqual(["inside", "near"]);
  expect(exact.hits.every(h => h.match_type !== "semantic_suggestion")).toBe(true);
  expect(f.requests.slice(offset).some(p => p.includes("unique.txt"))).toBe(false);
});

it("accepts terminal punctuation in ranked location prose without permitting wildcards", async () => {
  const f = fixture("catalog");
  await replay(f, exact, wantedExact);
  const mode = "filename_ranked";
  const result = await f.call({ mode, query: "Where is the report?" });
  expect(result.items).toBeDefined();
  for (const query of ["rep?rt", "Atlas?", "What? now?", "Where * now?", "Where is/this?", "Where is this??"])
    await f.call({ mode, query }, "invalid_search");
});

it("limits ranked questions to non-exhaustive location searches and counts the final question mark", async () => {
  const f = fixture("catalog");
  const mode = "filename_ranked";
  const query = "Travel report?";
  const question = (size: number) => "Where " + "x".repeat(size - 7) + "?";
  const before = f.requests.length;
  await f.call({ mode, query, accountId: "work", location: undefined, rootLabel: f.root.label }, "invalid_search");
  await f.call({ mode, query, findAll: true }, "invalid_search");
  await f.call({ mode, query, exhaustive: true }, "invalid_search");
  for (const size of [201, 254, 255, 256])
    await f.call({ mode, query: question(size) }, "invalid_tool_parameters");
  expect(f.requests).toHaveLength(before);
  await replay(f, exact, wantedExact);
  for (const size of [199, 200])
    expect((await f.call({ mode, query: question(size) })).items).toBeDefined();
});

it.each([undefined, "filename_ranked"] as const)("binds question continuations to terminal punctuation: %s", async mode => {
  const f = mode ? fixture("catalog", [
    { id: "one", filename: "Travel report.txt", path: "/Scope/Travel report.txt", access: "allowed" },
    { id: "two", filename: "Travel reports.txt", path: "/Scope/Travel reports.txt", access: "allowed" },
  ]) : fixture("semantic");
  if (mode) await replay(f, { query: "Travel report.txt", findAll: true });
  else await replay(f, exact, wantedExact);
  encode.mockImplementation(async texts => texts.map(() => vector(0)));
  encode.mockClear();
  const params = { ...(mode ? { mode } : {}), query: mode ? "Travel report?" : "Where is the report?", limit: 1 };
  const first = await f.call(params);
  if (mode) {
    expect(first.ranking_available).toBe(true);
    expect(encode).not.toHaveBeenCalled();
  } else expect(first.semantic_available).toBe(true);
  expect(first.items).toHaveLength(1);
  expect(first.continuation).toBeTruthy();
  const next = { ...params, continuation: first.continuation };
  const offset = f.requests.length;
  await f.call({ ...next, query: params.query.slice(0, -1) }, "invalid_continuation");
  expect(f.requests).toHaveLength(offset);
  const second = await f.call(next);
  expect(second.items).toHaveLength(1);
  expect(second.items[0].id).not.toBe(first.items[0].id);
});

it.each(["live", "catalog", "semantic"] as const)("keeps counts and rankings invariant to denied siblings: %s", async mode => {
  const { candidates }: { candidates: Candidate[] } = JSON.parse(readFileSync("scripts/semantic-eval/heldout.json", "utf8"));
  const allowed = candidates.filter(c => c.path.startsWith("/Travel/") && c.access === "allowed");
  const denied = candidates.filter(c => c.access === "denied");
  expect(denied).toHaveLength(2);
  encode.mockImplementation(async texts => texts.map(() => vector(0)));
  async function observe(rows: Candidate[], query = "Rail") {
    // Children enumeration actually sees the unbound edges, unlike a prefiltered Delta feed.
    const f = fixture(mode, rows, mode === "live" ? undefined : { default: entry, manageOneDriveCatalog });
    f.root.shortcut_bindings = [];
    if (query === "Travel report?") await replay(f, { query: "Travel report.txt", findAll: true });
    const params = { query, limit: 1, ...(mode === "catalog" ? { mode: "filename_ranked" } : {}) };
    const pages = [];
    let continuation: string | undefined;
    do {
      expect(pages.length).toBeLessThan(8);
      const page = await f.call({ ...params, ...(continuation ? { continuation } : {}) });
      if (mode === "semantic") expect(page.semantic_available).toBe(true);
      if (mode === "catalog") expect(page.ranking_available).toBe(true);
      continuation = page.continuation;
      pages.push({ ...page, continuation: !!continuation });
    } while (continuation);
    expect(f.requests).toContain("/drives/home/items/root/children");
    expect(pages.flatMap(p => p.items.map((h: Hit) => h.id)).sort()).toEqual(allowed.map(c => c.id).sort());
    return pages;
  }
  const absent = await observe(allowed);
  expect(await observe([...denied, ...allowed])).toEqual(absent);
  if (mode === "catalog") {
    const query = "Travel report?";
    const reports = allowed.map((c, i) => {
      const filename = i ? "Travel reports.txt" : "Travel report.txt";
      return { ...c, filename, path: "/Travel/" + filename };
    });
    const clean = await observe(reports, query);
    expect(await observe([...denied, ...reports], query)).toEqual(clean);
  }
});

it("labels synthetic nonliteral suggestions and embeds only the selected branch", async () => {
  const f = fixture("semantic");
  await replay(f, exact, wantedExact);
  encode.mockImplementation(async texts => texts.map(t => vector(t === "summer" || t.startsWith("Atlas 1\0") ? 0 : 1)));
  const offset = f.requests.length;
  const result = await f.call({ query: "summer", relativePath: "Shared/Nested" });
  assertNested(f, f.requests.slice(offset), true, true);
  expect(result).toMatchObject({ semantic_available: true, scan_complete: false,
    items: [{ id: "deep-0", match_type: "semantic_suggestion" }] });
  expect(encode.mock.calls[0][0]).toHaveLength(20);
  expect(encode.mock.calls[0][0].every(t => t.endsWith("Nested Shared"))).toBe(true);
});

it.runIf(process.env.SEARCH_222_REAL === "1")("gates real offline public hybrid against public lexical", async () => {
  const scorer = "scripts/semantic-eval/score.mjs";
  const score = (arg: string) => spawnSync(process.execPath, [scorer, arg], { encoding: "utf8" });
  expect(score("--verify").status).toBe(0);
  const raw = readFileSync("scripts/semantic-eval/heldout.json");
  const { candidates, queries }: { candidates: Candidate[]; queries: { id: string; query: string }[] } = JSON.parse(raw.toString());
  const local = await vi.importActual<typeof import("./onedrive-semantic.js")>("./onedrive-semantic.js");
  // Exercise automatic ranked lexical fallback without relaxing explicit filename modes.
  encode.mockRejectedValue(Error("semantic_unavailable"));
  const f = fixture("semantic", candidates);
  const hybridMs: number[] = [];
  async function produce(hybrid: boolean) {
    const rows = [];
    for (const { id, query } of queries) {
      const result = await replay(f, { query, limit: 10 });
      if (hybrid) hybridMs.push(result.ms);
      expect(result.page.freshness).toBe("catalog_snapshot");
      expect(result.page).toMatchObject({ semantic_available: hybrid, scan_complete: false });
      for (const hit of result.hits) expect(candidates.find(c => c.id === hit.id)).toMatchObject({
        access: "allowed", path: "/" + hit.relative_path });
      rows.push({ id, hits: result.hits.map(h => h.id) });
    }
    return rows;
  }
  const lexical = await produce(false);
  expect(encode).toHaveBeenCalledTimes(queries.length);
  encode.mockReset().mockImplementation(local.embedLocal);
  const hybrid = await produce(true);
  // First query builds document vectors. Each subsequent query embeds only its own text.
  expect(encode.mock.calls.slice(1).map(([texts]) => texts)).toEqual(queries.map(q => [q.query]));
  console.log(JSON.stringify({ firstHybridMs: +hybridMs[0].toFixed(2), warmQueries: hybridMs.length - 1,
    warmHybridMs: distribution(hybridMs.slice(1)) }));
  expect(encode.mock.calls[0][0]).toHaveLength(20);
  expect(encode.mock.calls[0][0].join(" ")).not.toMatch(/Restricted|Gesperrt/);
  const output = join(f.directory, "scores.json");
  writeFileSync(output, JSON.stringify({ sha256: createHash("sha256").update(raw).digest("hex"), lexical, hybrid }),
    { flag: "wx", mode: 0o600 });
  const result = score(output);
  console.log(result.stdout);
  expect(result.status).toBe(0);
}, 180000);

it.runIf(process.env.SEARCH_222_REAL === "1")("runs real installed children discovery fresh and warm", async () => {
  // Reload the entry without the suite's inference mock. The credential mock remains active.
  vi.resetModules();
  vi.doUnmock("./onedrive-semantic.js");
  const installed = await import("./index.js");
  expect(vi.isMockFunction((await import("./onedrive-semantic.js")).embedLocal)).toBe(false);
  const { candidates }: { candidates: Candidate[] } = JSON.parse(readFileSync("scripts/semantic-eval/heldout.json", "utf8"));
  const sample = candidates.filter(c => c.access === "denied" || c.path.startsWith("/Travel/"));
  expect(sample.filter(c => c.access === "denied")).toHaveLength(2);
  const f = fixture("semantic", sample, installed);
  const metrics = [];
  for (const query of ["How do I claim money back for a cancelled train?", "/Restricted/Travel/Rail_Refund_Form.pdf"]) {
    const start = f.requests.length;
    const result = await replay(f, { query, limit: 10 });
    expect(result.page).toMatchObject({ freshness: "catalog_snapshot", semantic_available: true,
      scan_complete: false, coverage: { terminal_reason: "children_snapshot" } });
    expect(result.delta).toBe(0);
    for (const hit of result.hits) expect(sample.find(c => c.id === hit.id)).toMatchObject({
      access: "allowed", path: "/" + hit.relative_path });
    const children = f.requests.slice(start).filter(p => p.endsWith("/children")).length;
    if (!start) {
      expect(result.hits).toContainEqual(expect.objectContaining({ id: "c1", match_type: "semantic_suggestion" }));
      expect(children).toBeGreaterThan(0);
    } else expect(children).toBe(0);
    metrics.push({ children, graph: result.graph, ms: +result.ms.toFixed(2), hits: result.hits.length });
  }
  console.log(JSON.stringify({ installedFresh: metrics[0], installedWarm: metrics[1] }));
}, 60000);

const historicalRequests = 31; // v1, verified below before use in qualification

// Run the actual pre-reconciliation plugin with the same provider, not
// copied timing numbers. The old API uses rootLabel and can repeat aliases.
it.runIf(process.env.SEARCH_222_HISTORY === "1")("measures historical public deep-hit cost", async () => {
  const revision = "1ea88bdd812a2c7fd0994c725a544937f92e2220";
  const dir = mkdtempSync(join(process.cwd(), ".history-222-"));
  dirs.push(dir);
  const archive = spawnSync("git", ["archive", "--format=tar", revision, "src"], {
    env: { ...process.env, GIT_NO_LAZY_FETCH: "1" }, maxBuffer: 32 << 20,
  });
  expect(archive.status).toBe(0);
  expect(spawnSync("tar", ["-xf", "-", "-C", dir], { input: archive.stdout }).status).toBe(0);
  const credential = join(dir, "src/credential.ts");
  vi.doMock(credential, async () => ({
    ...await vi.importActual<object>(credential), tokenForAuthorizedOperation: async () => "synthetic-token",
  }));
  const historical = (await import(/* @vite-ignore */ join(dir, "src/index.ts"))).default;
  const repeats = process.env.SEARCH_222_BENCH === "1" ? 20 : 2;
  const delay = 1, query = name(19);
  const rows: Record<string, number>[] = [];
  for (let i = 0; i < repeats; i++) {
    const f = fixture("live", undefined, undefined, historical);
    f.fault.delay = delay;
    const start = performance.now();
    const ids = new Set<string>();
    let page: any, calls = 0, firstHit = 0, firstDeep19 = 0, firstPageGraph = 0, duplicates = 0;
    do {
      expect(++calls).toBeLessThanOrEqual(32);
      page = await f.call({ query, ...(page ? { continuation: page.continuation } : {}) });
      if (calls === 1) firstPageGraph = f.requests.length;
      for (const hit of page.items) {
        expect(oracle.get(hit.id)).toContain(hit.relative_path);
        expect(hit.relative_path.endsWith("/" + query)).toBe(true);
        if (ids.has(hit.id)) duplicates++;
        ids.add(hit.id);
        firstHit ||= calls;
        if (hit.id === "deep-19") firstDeep19 ||= calls;
      }
    } while (page.continuation);
    expect([...ids].sort()).toEqual(["deep-19", "home-19", "site-19"]);
    expect(firstDeep19).toBeGreaterThan(0);
    rows.push({ ms: performance.now() - start, calls, firstHit, firstDeep19, firstPageGraph, graph: f.requests.length,
      delta: f.requests.filter(p => p.endsWith("/delta")).length, bytes: 0,
      peakRssKiB: process.resourceUsage().maxRSS, distinct: ids.size, duplicates, complete: Number(page.scan_complete) });
  }
  const metrics = Object.fromEntries(Object.keys(rows[0]).map(k => [k, distribution(rows.map(row => row[k]))]));
  console.log(JSON.stringify({ revision, seed, repeats, delay, label: "historical", metrics }));
  for (const row of rows) expect(row.graph).toBe(historicalRequests);
}, 120000);

function distribution(values: number[]) {
  values.sort((a, b) => a - b);
  const at = (p: number) => +values[Math.ceil(values.length * p) - 1].toFixed(2);
  return { p50: at(0.5), p95: at(0.95) };
}

// Replay identical frozen root queries through the last page, including a
// nested physical hit. Warm-up calls are measured separately, never subtracted.
// RSS high water includes the Node test worker and previous stages. Group
// live runs first to measure a baseline before allocating any catalog.
it("compares public deep-hit cost against live traversal", async () => {
  const repeats = process.env.SEARCH_222_BENCH === "1" ? 20 : 2;
  const delay = 1;
  const samples = new Map<string, Array<Record<string, number>>>();
  const query = name(19);
  const wanted = new Map([...oracle].filter(([, paths]) => paths[0].endsWith("/" + query)));
  const real = process.env.SEARCH_222_REAL === "1";
  if (real) {
    const local = await vi.importActual<typeof import("./onedrive-semantic.js")>("./onedrive-semantic.js");
    encode.mockImplementation(local.embedLocal);
  } else encode.mockImplementation(async texts => texts.map(t => vector(t === query ? 0 : 1)));
  const modes = ["live", "catalog", "semantic"] as const;
  const filter = process.env.SEARCH_222_MODE;
  if (filter !== undefined) expect(modes).toContain(filter);
  for (const mode of modes) {
    if (filter !== undefined && filter !== mode && mode !== "live") continue;
    for (let i = 0; i < repeats; i++) {
      encode.mockClear();
      const f = fixture(mode);
      f.fault.delay = delay;
      const stages = mode === "live" ? ["live"] : ["cold", "refresh", "warm"];
      for (const stage of stages) {
        const semantic = mode === "semantic" && stage !== "cold";
        const r = await replay(f, { query }, semantic ? undefined : wanted);
        expect(r.page.freshness).toBe(stage === "live" || stage === "cold" ? "live_not_snapshot" : "catalog_snapshot");
        if (semantic) {
          expect(r.page).toMatchObject({ semantic_available: true, scan_complete: false });
          for (const hit of r.hits) expect(oracle.get(hit.id)).toContain(hit.relative_path);
          expect(r.hits.filter(h => h.match_type === "exact").map(h => h.id).sort()).toEqual([...wanted.keys()].sort());
        }
        expect(r.firstDeep19).toBeGreaterThanOrEqual(1);
        expect(r.firstDeep19).toBeLessThanOrEqual(r.calls);
        expect(r.firstHit).toBe(1);
        expect(r.delta).toBe(stage === "cold" ? 4 : stage === "refresh" ? 2 : 0);
        if (semantic) {
          expect(encode.mock.calls.map(([texts]) => texts.length)).toEqual(stage === "refresh" ? [63, 1] : [63, 1, 1]);
          expect(encode.mock.calls.at(-1)?.[0]).toEqual([query]);
        } else expect(encode).not.toHaveBeenCalled();
        const label = mode === "semantic" ? (real ? "realHybrid-" : "mockHybrid-") + stage : stage;
        const rows = samples.get(label) ?? [];
        rows.push({ ms: r.ms, calls: r.calls, firstHit: r.firstHit, firstDeep19: r.firstDeep19, firstPageGraph: r.firstPageGraph, graph: r.graph, delta: r.delta,
          bytes: readdirSync(f.directory).reduce((sum, p) => sum + statSync(join(f.directory, p)).size, 0),
          peakRssKiB: process.resourceUsage().maxRSS });
        samples.set(label, rows);
      }
    }
  }
  for (const [label, rows] of samples) {
    const metrics = Object.fromEntries(Object.keys(rows[0]).map(k => [k, distribution(rows.map(row => row[k]))]));
    console.log(JSON.stringify({ seed, repeats, delay, mode: filter ?? "combined", label, metrics }));
  }
  // Emit every metric before failing; suggestions can cost additional pages.
  for (const [label, rows] of samples) {
    if (label.endsWith("warm")) for (const row of rows) expect(row.graph, label).toBeLessThan(historicalRequests);
  }
  for (const label of [...samples.keys()].filter(key => key.endsWith("warm"))) {
    samples.get(label)!.forEach((row, i) => expect(row.graph).toBeLessThan(samples.get("live")![i].graph));
  }
}, 600000);

// Optional V8 samples only during warm replay. Inclusive counts overlap;
// keep names and counts only, never emit stack traces or host paths.
async function startWarmProfile() {
  const { Session } = await import("node:inspector/promises");
  const session = new Session();
  session.connect();
  await session.post("Profiler.enable");
  await session.post("Profiler.start");
  return async () => {
    const { profile } = await session.post("Profiler.stop");
    session.disconnect();
    const nodes = new Map(profile.nodes.map(node => [node.id, node]));
    const inclusive = new Map<string, number>();
    const self = new Map<string, number>();
    function visit(id: number, stack: Set<string>) {
      const node = nodes.get(id)!;
      const { functionName, url } = node.callFrame;
      const name = functionName || "(anonymous)";
      const chain = new Set(stack);
      if (functionName && /onedrive-.*\.[tj]s$/.test(url)) chain.add(name);
      const hits = node.hitCount ?? 0;
      self.set(name, (self.get(name) ?? 0) + hits);
      for (const frame of chain) inclusive.set(frame, (inclusive.get(frame) ?? 0) + hits);
      for (const child of node.children ?? []) visit(child, chain);
    }
    visit(profile.nodes[0].id, new Set());
    const top = (counts: Map<string, number>) =>
      Object.fromEntries([...counts].sort((a, b) => b[1] - a[1]).slice(0, 15));
    return { samples: profile.samples?.length, inclusive: top(inclusive), self: top(self) };
  };
}

// #247: source registration with the installed-style children feed. Time
// through the terminal response, not just the in-memory ranking step.
const pageCap = 32;
async function boundedDiscovery(call: Fixture["call"], query: string, snapshot: () => Record<string, number>,
  cap = pageCap, elapsedSinceSetup?: () => number) {
  const start = performance.now(), seen = new Set<string>();
  let continuation: string | undefined, rank: number | null = null;
  let accepted: ReturnType<typeof sample> | undefined;
  function sample(calls: number) {
    const endToEndMs = performance.now() - start;
    const costs = snapshot();
    const metrics: Record<string, number> = { ...costs, calls, hits: seen.size, endToEndMs,
      restMs: endToEndMs - costs.embedMs };
    return { rank, more: !!continuation, metrics };
  }
  for (let calls = 1; calls <= cap; calls++) {
    const page = await call({ query, ...(continuation ? { continuation } : {}) });
    // A cold build consumes the same freshness window as both warm workloads.
    // Elapsed setup time is an upper bound on snapshot age, not proof of cause.
    const elapsedMs = elapsedSinceSetup?.();
    if (elapsedMs !== undefined && elapsedMs >= catalogFreshMs &&
        (calls === 1 ? page.freshness === "live_not_snapshot" : page.coverage?.terminal_reason === "catalog_changed")) {
      expect(page).toMatchObject({ ok: true, scan_complete: false });
      expect(page.semantic_available).toBeUndefined();
      if (calls > 1) expect(page).toMatchObject({ items: [], truncated: false, coverage: { status: "partial" } });
      return { accepted, fallback: { reason: calls === 1 ? "live_not_snapshot" : "catalog_changed",
        elapsedMs, attempted: sample(calls).metrics } };
    }
    expect(page).toMatchObject({ freshness: "catalog_snapshot", semantic_available: true, scan_complete: false });
    expect(page.noResults).not.toBe(true);
    for (const hit of page.items as Hit[]) {
      expect(seen.has(hit.id)).toBe(false);
      seen.add(hit.id);
      if (hit.id === "doc-9999") {
        expect(hit).toMatchObject({ relative_path: "Shelf49/Readiness.xlsx", match_type: "semantic_suggestion" });
        rank = seen.size;
      }
    }
    continuation = page.continuation;
    accepted = sample(calls);
    if (!continuation || calls === cap) return { accepted, fallback: null };
  }
  throw Error("missing discovery page");
}

it.each([2, 33])("distinguishes terminal and capped discovery: %i pages", async pages => {
  let n = 0;
  const result = await boundedDiscovery(async params => {
    expect(params).toEqual({ query: "launch checklist", ...(n ? { continuation: String(n) } : {}) });
    n++;
    return { freshness: "catalog_snapshot", semantic_available: true, scan_complete: false,
      items: [n === pages ? { id: "doc-9999", relative_path: "Shelf49/Readiness.xlsx", match_type: "semantic_suggestion" }
        : { id: "other-" + n }], continuation: n < pages ? String(n) : undefined };
  }, "launch checklist", () => ({ embedMs: 0, graph: n }));
  expect(result.fallback).toBeNull();
  expect(result.accepted).toMatchObject({ rank: pages === 2 ? 2 : null, more: pages > 32,
    metrics: { graph: Math.min(32, pages), calls: Math.min(32, pages) } });
});

it("keeps expired discovery attempts out of completed samples", async () => {
  const snapshot = () => ({ embedMs: 0 });
  const live = async () => ({ ok: true, freshness: "live_not_snapshot", scan_complete: false, items: [] });
  const run = (elapsed: number) => boundedDiscovery(live, "launch checklist", snapshot, 1, () => elapsed);
  await expect(run(catalogFreshMs - 1)).rejects.toThrow();
  expect(await run(catalogFreshMs)).toMatchObject({ accepted: undefined,
    fallback: { reason: "live_not_snapshot", attempted: { calls: 1 } } });
  const interrupted = await boundedDiscovery(async params => "continuation" in params
    ? { ok: true, scan_complete: false, items: [], truncated: false,
      coverage: { status: "partial", terminal_reason: "catalog_changed" } }
    : { freshness: "catalog_snapshot", semantic_available: true, scan_complete: false,
      items: [{ id: "other" }], continuation: "next" }, "launch checklist", snapshot, pageCap, () => catalogFreshMs);
  expect(interrupted).toMatchObject({ accepted: { more: true, rank: null, metrics: { calls: 1, hits: 1 } },
    fallback: { reason: "catalog_changed", attempted: { calls: 2 } } });
  await expect(boundedDiscovery(async () => { throw Error("unexpected"); }, "launch checklist",
    snapshot, pageCap, () => catalogFreshMs)).rejects.toThrow("unexpected");
});

const managedFixture = process.env.SEARCH_222_MANAGED_FIXTURE;
const matches = ["exact", "semantic_suggestion"] as const;
it.runIf(process.env.SEARCH_222_BENCH === "1").each(managedFixture !== undefined ? ["managed"] as const : matches)(
  "measures 10k warm public hybrid search: %s", async scenario => {
  if (scenario === "managed") expect(managedFixture).toBeTruthy();
  const match = scenario === "managed" ? "exact" : scenario;
  const count = 10_000, repeats = 20, delay = 1;
  const target = "Readiness.xlsx";
  const query = match === "exact" ? target : "launch checklist";
  const candidates = Array.from({ length: count }, (_, i) => {
    const filename = i === count - 1 ? target : "Archive-" + i + ".txt";
    return { id: "doc-" + i, filename, path: "/Shelf" + Math.floor(i / 200) + "/" + filename, access: "allowed" };
  });
  const real = !!managedFixture || process.env.SEARCH_222_REAL === "1";
  let workerFailures = 0, abortedWorkerFailures = 0, otherWorkerFailures = 0, embedMs = 0;
  const timed = (embed: Embed): Embed => async (texts, signal) => {
    const start = performance.now();
    try { return await embed(texts, signal); }
    finally { embedMs += performance.now() - start; }
  };
  if (managedFixture) {
    // Time the real factory's returned function, including per-use verification.
    const managed = setup.managedSemanticEmbed;
    vi.spyOn(setup, "managedSemanticEmbed").mockImplementation((...args) => timed(managed(...args)));
  }
  if (real) {
    const local = await vi.importActual<typeof import("./onedrive-semantic.js")>("./onedrive-semantic.js");
    const infer = managedFixture ? local.embedLocal : timed(local.embedLocal);
    encode.mockImplementation(async (...args) => {
      if (managedFixture && !args[4]) throw Error("unexpected legacy worker");
      try { return await infer(...args); }
      catch (error) {
        workerFailures++;
        if (args[1]?.aborted) abortedWorkerFailures++;
        else otherWorkerFailures++;
        throw error;
      }
    });
  } else encode.mockImplementation(timed(async texts => texts.map(t =>
    vector(t === query || (match === "semantic_suggestion" && t === "Readiness\0Shelf49") ? 0 : 1))));
  const start = performance.now();
  const f = fixture("semantic", candidates, { default: entry, manageOneDriveCatalog }, undefined, managedFixture);
  f.fault.delay = delay;
  // Sum fetch wall times, not nominal delay or a subtraction of percentiles.
  // Includes root and ancestor metadata; excludes local validation and parsing.
  let transport: Pick<Fixture, "fetcher" | "requests" | "rejected" | "fault"> = f;
  let metadataMs = 0, metadataCalls = 0, fileCalls = 0, fileMs = 0, liveFiles = 0;
  vi.stubGlobal("fetch", (async (input, init) => {
    const t = performance.now();
    const response = await transport.fetcher(input, init);
    const path = decodeURIComponent(new URL(String(input)).pathname);
    if (!path.endsWith("/children") && !path.endsWith("/delta")) {
      const elapsed = performance.now() - t;
      metadataMs += elapsed;
      metadataCalls++;
      if (/\.(txt|xlsx):$/.test(path)) liveFiles++;
      if (path.endsWith(":/" + target + ":")) {
        fileCalls++;
        fileMs += elapsed;
      }
    }
    return response;
  }) satisfies typeof fetch);
  // A 12s deadline may interrupt a batch after earlier 96-row writes.
  const limit = managedFixture ? 2 * Math.ceil(count / 96) + 4 : 40;
  let attempts = 0;
  for (;;) {
    const page = await f.call({ query });
    attempts++;
    if (page.semantic_available) break;
    if (attempts >= limit) throw Error("10k semantic preparation incomplete: " + JSON.stringify({
      attempts, graph: f.requests.length, freshness: page.freshness, batches: encode.mock.calls.length }));
  }
  const cold = { ms: +(performance.now() - start).toFixed(2), attempts, graph: f.requests.length,
    workerCalls: encode.mock.calls.length, workerFailures, abortedWorkerFailures, otherWorkerFailures,
    embedMs, restMs: performance.now() - start - embedMs };
  if (managedFixture) {
    console.log(JSON.stringify({ managedPreparation: cold }));
    expect(encode.mock.calls.at(-1)?.[0]).toEqual([query]);
    expect(new Set(encode.mock.calls.flatMap(([texts]) => texts.filter(t => t !== query))).size).toBe(count);
  } else expect(encode.mock.calls.slice(0, -1).reduce((sum, [texts]) => sum + texts.length, 0)).toBe(count);
  // Both managed workloads use the same prepared catalog.
  async function measure(match: typeof matches[number]) {
    const query = match === "exact" ? target : "launch checklist";
    const stop = process.env.SEARCH_222_PROFILE === "1" ? await startWarmProfile() : undefined;
    const rows: Record<string, number>[] = [];
    const snapshot = () => ({ graph: transport.requests.length, metadataCalls, liveFiles, fileCalls, metadataMs, fileMs, embedMs });
    const summary = (samples: Record<string, number>[]) => Object.fromEntries(
      Object.keys(samples[0]).map(k => [k, distribution(samples.map(row => row[k]))]));
    const common = { match, managed: !!managedFixture, files: count, repeats,
      mockGraphDelayMs: delay, realInference: real, cold, targetMs: 1000 };
    function reset() {
      encode.mockClear();
      metadataMs = metadataCalls = fileCalls = fileMs = liveFiles = embedMs = 0;
    }
    function checkEmbedding() {
      expect(encode.mock.calls.map(([texts]) => texts)).toEqual([[query]]);
      if (real) expect(embedMs).toBeGreaterThan(0);
    }
    if (real && match === "semantic_suggestion") {
      type Sample = NonNullable<Awaited<ReturnType<typeof boundedDiscovery>>["accepted"]>;
      const stage = (samples: Sample[]) => ({ count: samples.length,
        metrics: samples.length ? summary(samples.map(s => s.metrics)) : null,
        targetRanks: samples.map(s => s.rank), misses: samples.filter(s => s.rank === null).length,
        continuations: samples.filter(s => s.more).length });
      for (const cap of [1, pageCap]) {
        const samples: Sample[] = [];
        for (let i = 0; i < repeats; i++) {
          reset();
          // Independent provider per sample; retain the 5000-request guard.
          transport = graph(candidates);
          transport.fault.delay = delay;
          const failures = workerFailures;
          const { accepted, fallback } = await boundedDiscovery(f.call, query, snapshot, cap, () => performance.now() - start);
          expect(transport.rejected).toEqual([]);
          expect(workerFailures).toBe(failures);
          if (accepted) {
            checkEmbedding();
            expect(accepted.metrics.metadataCalls).toBe(accepted.metrics.graph);
            expect(accepted.metrics.liveFiles).toBeGreaterThanOrEqual(accepted.metrics.hits);
            if (accepted.rank !== null) expect(accepted.metrics.fileCalls).toBeGreaterThan(0);
            samples.push(accepted);
          }
          if (fallback || i === repeats - 1) {
            const report = cap === 1 ? { firstPage: stage(samples) } : {
              pageCap, partial: stage(samples.filter(s => s.more)), completed: stage(samples.filter(s => !s.more)) };
            const done = !!fallback || cap === pageCap;
            console.log(JSON.stringify({ ...common, ...report, catalogFreshMs, fallback,
              profile: done ? await stop?.() : undefined }));
            if (done) return;
          }
        }
      }
      return;
    }
    for (let i = 0; i < repeats; i++) {
      reset();
      const r = await replay(f, { query });
      expect(r.page).toMatchObject({ freshness: "catalog_snapshot", semantic_available: true });
      expect(r.hits).toMatchObject([{ id: "doc-9999", relative_path: "Shelf49/" + target, match_type: match }]);
      expect(fileCalls).toBeGreaterThan(0);
      expect(metadataCalls).toBe(r.graph);
      expect(r.calls).toBe(1);
      rows.push({ ...snapshot(), graph: r.graph, endToEndMs: r.ms, restMs: r.ms - embedMs });
      checkEmbedding();
    }
    const warm = summary(rows);
    console.log(JSON.stringify({ ...common, profile: await stop?.(), warm, belowTarget: warm.endToEndMs.p95 < 1000 }));
  }
  for (const workload of scenario === "managed" ? matches : [match]) await measure(workload);
}, managedFixture ? 3600000 : 600000);
