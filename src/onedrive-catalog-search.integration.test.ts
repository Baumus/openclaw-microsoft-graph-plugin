import { createHash, createHmac, randomBytes } from "node:crypto";
import { DatabaseSync } from "node:sqlite";
import { readFileSync, readdirSync, chmodSync, mkdirSync, symlinkSync, writeFileSync, mkdtempSync, realpathSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, expect, it, vi } from "vitest";
import entry, { bindOneDriveCatalogSearch, manageOneDriveCatalog } from "./index.js";
import { tokenForAuthorizedOperation } from "./credential.js";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";

vi.mock("./credential.js", async actual => ({
  ...await actual<typeof import("./credential.js")>(),
  tokenForAuthorizedOperation: vi.fn(async () => "test-only"),
}));
const vector = (index = 0) => Array.from({ length: 384 }, (_, i) => Number(i === index));
const encode = vi.hoisted(() => vi.fn(async (texts: string[]) => texts.map(() => vector())));
vi.mock("./onedrive-semantic.js", async actual => {
  const local = await actual<typeof import("./onedrive-semantic.js")>();
  return { ...local, embedLocal: encode };
});
const dirs: string[] = [];
afterEach(() => {
  encode.mockReset();
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
  for (const dir of dirs.splice(0)) rmSync(dir, { recursive: true });
});

function fixture(enabled = true, aliases = false, installed = false, semantic = false,
  legacy?: { label: string; storageAccount?: string; unpinned?: boolean }) {
  const policy = graphPolicyFixture();
  const root = policy.services.onedrive.allowed_roots[0];
  delete root.agents_instructions;
  const paths = aliases ? ["Shared", "Mirror"] : [];
  Object.assign(root, { drive_id: "A", item_id: "a", shortcut_bindings: paths.map(path => ({
    path, alias_drive_id: "A", alias_item_id: path, drive_id: "B", item_id: "b",
  })) });
  if (legacy) root.label = legacy.label;
  if (legacy?.unpinned) {
    root.path = "/";
    delete root.shortcut_bindings;
  }
  const directory = realpathSync(mkdtempSync(join(tmpdir(), "catalog-search-")));
  dirs.push(directory);
  const binding = { account: legacy ? legacy.storageAccount ?? "@legacy" : "work", agent: "fixture-reader", sessionId: "test-session",
    principal: "fixture", root: root.label, sessionGrant: "epoch", key: randomBytes(32), directory,
    subtreeFeeds: [{ drive: "A", item: "a" }, { drive: "B", item: "b" }] };
  const stateDir = directory;
  if (installed && enabled) {
    const hash = createHash("sha256").update(JSON.stringify([binding.account, binding.root, binding.agent])).digest("hex");
    binding.directory = join(stateDir, "onedrive-catalog-" + hash);
    mkdirSync(binding.directory, { mode: 0o700 });
    writeFileSync(binding.directory + ".key", binding.key, { mode: 0o600 });
  }
  if (enabled) expect(manageOneDriveCatalog(binding, "enable")).toBe("enabled");
  const calls: string[] = [];
  const deltaQueries: string[] = [];
  const stamp = { eTag: "v1", lastModifiedDateTime: "2026-03-01T00:00:00Z" };
  const folder = (driveId: string) => ({ id: driveId.toLowerCase(), folder: {}, name: "Library",
    parentReference: { driveId, id: "parent" }, ...stamp });
  const files = ["Müller-007.txt", "Mueller 007.txt", "Muller_007.txt", "007 Müller.txt",
    "Müllre-007.txt", "Müller-7.txt", "Müller-007.csv", "Müller-008.txt"].map((name, i) => ({
      ...stamp, id: "f" + i, name, file: {}, parentReference: aliases ? { driveId: "B", id: "b" } : { driveId: "A", id: "a" },
    }));
  const edges = paths.map(name => ({ ...stamp, id: name, name, folder: {}, remoteItem: folder("B"),
    parentReference: { driveId: "A", id: "a" } }));
  let moved = false, failDelta = false, revoke = false, delay = 0;
  vi.stubGlobal("fetch", async (input: string) => {
    const url = new URL(input);
    const path = decodeURIComponent(url.pathname.slice("/v1.0".length));
    calls.push(path);
    if (path.endsWith("/delta")) deltaQueries.push(url.search);
    if (delay) await new Promise(resolve => setTimeout(resolve, delay));
    if (revoke && path.includes(":/")) root.agents["fixture-reader"].permissions.read = false;
    for (const drive of ["A", "B"]) {
      const base = "/drives/" + drive + "/items/" + drive.toLowerCase();
      const rows = aliases && drive === "A" ? edges : files;
      if (path === base) return Response.json(folder(drive));
      if (path === base + "/delta" && failDelta) return Response.json({}, { status: 410 });
      if (path === base + "/delta") return Response.json({ value: rows, "@odata.deltaLink": url.origin + url.pathname + "?token=done" });
      if (path === base + "/children") return Response.json({ value: moved ? [] : rows });
      for (const row of rows) if (path === base + ":/" + row.name + ":")
        return Response.json(moved ? { ...row, parentReference: { driveId: drive, id: "outside" } } : row);
    }
    throw Error("unexpected request");
  });
  let tool: any;
  const context = { agentId: binding.agent, sessionId: binding.sessionId, sessionKey: "fixture-key" };
  const api = {
    ...(installed ? { runtime: { state: { resolveStateDir: () => stateDir } } } : {}),
    pluginConfig: { enabled: true, oneDriveSemanticSearch: semantic, ...(legacy
      ? { policy, accounts: { legacy: policy } } : { accounts: { work: policy } }) },
    registerTool(factory: any) {
      const t = (typeof factory === "function" ? factory : factory.create)(context);
      if (t.name === "onedrive_search") tool = t;
    },
    on: vi.fn(), logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() },
  };
  if (!installed) bindOneDriveCatalogSearch(api, [binding]);
  entry.register(api as any);
  const run = async (params: object = {}) => (await tool.execute("search", {
    ...(legacy ? { rootLabel: root.label } : { location: "Documents" }),
    query: "MU\u0308LLER-007.txt", findAll: true, ...params,
  })).details;
  return { run, calls, deltaQueries, restart: () => entry.register({ ...api } as any), root, binding, files, context, slow: () => { delay = 5; }, revokeOnHit: () => { revoke = true; }, move: () => { moved = true; }, expire: () => { failDelta = true; } };
}

it("scopes default discovery before inference and bypasses it for deterministic modes", async () => {
  const { run } = fixture(true, true, true, true);
  const params = { findAll: false, query: "travel", relativePath: "Shared", fileExtension: "csv" };
  expect(await run(params)).toMatchObject({ semantic_available: true, scan_complete: false,
    items: [{ id: "f6", match_type: "semantic_suggestion" }] });
  expect(encode.mock.calls.map(([texts]) => texts)).toEqual([["Müller 007 Shared"], ["travel"]]);
  await run({ ...params, findAll: true });
  await run({ ...params, mode: "filename_ranked" });
  expect(encode).toHaveBeenCalledTimes(2);
});

it("discards moved hits and rechecks access after inference", async () => {
  const { run, move, root } = fixture(true, false, true, true);
  const params = { findAll: false, query: "travel" };
  expect((await run(params)).semantic_available).toBe(true);
  move();
  expect((await run(params)).items).toEqual([]);
  expect(encode).toHaveBeenCalledTimes(3);
  const next = fixture(true, false, true, true);
  encode.mockImplementationOnce(async texts => {
    next.root.agents["fixture-reader"].permissions.read = false;
    return texts.map(() => vector());
  });
  expect(await next.run(params)).toMatchObject({ ok: false });
  expect(encode).toHaveBeenCalledTimes(4);
});

it("resumes a semantic cursor without any further inference", async () => {
  const { run } = fixture(true, false, true, true);
  const params = { findAll: false, limit: 1 };
  const page = await run(params);
  expect(page.items[0].match_type).toBe("exact");
  expect(page.continuation).toBeTruthy();
  encode.mockRejectedValueOnce(Error("offline"));
  expect(await run({ ...params, continuation: page.continuation })).toMatchObject({
    semantic_available: true, items: [{ id: expect.any(String) }] });
  expect(encode).toHaveBeenCalledTimes(2);
});

it.each([96, 97, 1000])("finds late semantic hits in %i nested files with bounded Graph cost", async count => {
  const { files, run, calls, slow } = fixture(true, true, true, true);
  const sample = files[0];
  files.length = 0;
  for (let i = 0; i < count; i++) files.push({ ...sample, id: "doc" + i, name: "record" + String(i).padStart(4, "0") + ".pdf" });
  const last = files[count - 1].name.slice(0, -4);
  encode.mockImplementation(async texts => texts.map(t => vector(t === "summer" || t.startsWith(last) ? 0 : 1)));
  const params = { findAll: false, relativePath: "Shared", query: "summer", limit: 1 };
  slow();
  const start = performance.now();
  expect(await run(params)).toMatchObject({ semantic_available: true,
    items: [{ id: "doc" + (count - 1), match_type: "semantic_suggestion" }] });
  expect(performance.now() - start).toBeLessThan(4000);
  expect(calls.length).toBeLessThanOrEqual(32);
  expect(encode.mock.calls.flatMap(([texts]) => texts)).toHaveLength(count + 1);
  calls.length = 0;
  encode.mockClear();
  expect((await run(params)).semantic_available).toBe(true);
  expect(encode.mock.calls.map(([texts]) => texts)).toEqual([["summer"]]);
  expect(calls.length).toBeLessThanOrEqual(20);
}, 10000);

it.each(["SHARED/MÜLLER-007.txt", "/SHARED/MU\u0308LLER-007.txt"])("compares %s without resolving the raw query", async query => {
  const { run, calls } = fixture(true, true, true, true);
  const params = { findAll: false, query, limit: 1 };
  encode.mockRejectedValueOnce(Error("busy"));
  expect(await run(params)).toMatchObject({ semantic_available: false,
    items: [{ relative_path: "Shared/Müller-007.txt", match_type: "exact" }] });
  expect(await run({ ...params, mode: "filename_ranked" })).toMatchObject({
    items: [{ relative_path: "Shared/Müller-007.txt" }] });
  expect(await run(params)).toMatchObject({ semantic_available: true,
    items: [{ relative_path: "Shared/Müller-007.txt", match_type: "exact" }] });
  expect(calls.some(p => p.includes("SHARED") || p.includes("/search("))).toBe(false);
});

it("does not use a leading slash to escape the selected folder or bypass filename validation", async () => {
  const { run, calls } = fixture(true, true, true, true);
  const params = { findAll: false, query: "/Shared/Müller-007.txt" };
  for (const query of ["/", "//Shared/file.txt", "/Shared//file.txt", "/Shared/../file.txt", "/Shared/"])
    expect(await run({ ...params, query })).toMatchObject({ error: "invalid_search" });
  for (const mode of ["filename_exact", "filename_stem", "filename_contains"])
    expect(await run({ ...params, mode })).toMatchObject({ error: "invalid_search" });
  expect(await run({ ...params, findAll: true })).toMatchObject({ error: "invalid_search" });
  expect(calls).toEqual([]);
  expect(await run({ ...params, relativePath: "Mirror", mode: "filename_ranked" })).toMatchObject({ items: [] });
  const result = await run({ ...params, relativePath: "Mirror", limit: 1 });
  expect(result).toMatchObject({ semantic_available: true,
    items: [{ relative_path: expect.stringMatching(/^Mirror\//), match_type: "semantic_suggestion" }] });
});

it.each(["purge", "rebuild"] as const)("rejects an in-flight vector batch after %s", async operation => {
  const { run, binding } = fixture(true, false, true, true);
  encode.mockImplementationOnce(async texts => {
    manageOneDriveCatalog(binding, operation);
    return texts.map(() => vector());
  });
  expect((await run({ findAll: false, query: "summer" })).semantic_available).not.toBe(true);
  expect(encode).toHaveBeenCalledTimes(1);
});

it("seals only document vectors, rejects tampering and removes them on rebuild", async () => {
  const { run, binding, files } = fixture(true, false, true, true);
  const params = { findAll: false, query: "private synthetic query" };
  expect((await run(params)).semantic_available).toBe(true);
  const file = join(binding.directory, readdirSync(binding.directory).find(f => f.endsWith(".sqlite"))!);
  const bytes = readFileSync(file);
  expect(bytes.includes(params.query)).toBe(false);
  expect(bytes.includes(files[0].name)).toBe(false);
  const db = new DatabaseSync(file);
  try {
    const count = () => db.prepare("SELECT count(*) AS n FROM semantic_rows").get()?.n;
    expect(count()).toBe(files.length);
    db.exec("UPDATE semantic_rows SET payload=zeroblob(1564)");
    expect((await run(params)).semantic_available).toBe(false);
    expect(manageOneDriveCatalog(binding, "rebuild")).toBe("enabled");
    expect(count()).toBe(0);
  } finally { db.close(); }
});

it("does not publish partial vectors and resumes only the missing batch", async () => {
  const { run, files } = fixture(true, false, true, true);
  for (let i = files.length; i < 97; i++) files.push({ ...files[0], id: "n" + i, name: "note" + i + ".txt" });
  encode.mockImplementationOnce(async texts => texts.map(() => vector())).mockRejectedValueOnce(Error("busy"));
  const params = { findAll: false, query: "summer" };
  expect(await run(params)).toMatchObject({ semantic_available: false, items: [] });
  encode.mockClear();
  expect((await run(params)).semantic_available).toBe(true);
  expect(encode.mock.calls.map(([texts]) => texts.length)).toEqual([1, 1]);
});

it("discards the entire semantic page when the live lookahead changes", async () => {
  const { run, files } = fixture(true, false, true, true);
  const params = { findAll: false, query: "summer", limit: 1 };
  const page = await run(params);
  const second = await run({ ...params, continuation: page.continuation });
  files.find(f => f.id === second.items[0].id)!.eTag = "changed";
  const result = await run(params);
  expect(result.items).toEqual([]);
  expect(result.continuation).toBeUndefined();
  expect(result.semantic_available).not.toBe(true);
});

it("does not reuse vectors across session grants, credentials or rebuilt snapshots", async () => {
  const { run, context, binding } = fixture(true, false, true, true);
  const params = { findAll: false, query: "summer" };
  for (const change of [() => {}, () => { context.sessionKey = "other-session"; },
    () => { vi.mocked(tokenForAuthorizedOperation).mockResolvedValueOnce("other-token"); },
    () => { manageOneDriveCatalog(binding, "rebuild"); }]) {
    change();
    encode.mockClear();
    expect((await run(params)).semantic_available).toBe(true);
    expect(encode.mock.calls.map(([texts]) => texts.length)).toEqual([8, 1]);
  }
});

it("rejects stale semantic continuation without inference", async () => {
  const { run } = fixture(true, false, true, true);
  const params = { findAll: false, query: "summer", limit: 1 };
  const page = await run(params);
  expect(page.continuation).toBeTruthy();
  vi.spyOn(Date, "now").mockReturnValue(Date.now() + 301000);
  const next = await run({ ...params, continuation: page.continuation });
  expect(next.items ?? []).toEqual([]);
  expect(encode).toHaveBeenCalledTimes(2);
});

const ranked = { mode: "filename_ranked", findAll: false, limit: 1 };

function provision({ binding }: ReturnType<typeof fixture>, drives: string[],
  signedAs: Partial<Record<"account" | "root" | "agent" | "anchorDrive" | "anchorItem", string>> = {}) {
  const { account, root, agent, anchorDrive, anchorItem } = { ...binding, anchorDrive: "A", anchorItem: "a", ...signedAs };
  const path = binding.directory + ".subtree-v1";
  const lines = drives.map(drive => createHmac("sha256", binding.key).update(JSON.stringify([
    "subtree-v1", account, root, agent, anchorDrive, anchorItem, drive, drive.toLowerCase(),
  ])).digest("hex") + "\n");
  writeFileSync(path, lines.join(""), { mode: 0o600 });
  return path;
}

it.each(["A", "B"])("resumes only the confirmed %s item feed across installed restart", async drive => {
  const f = fixture(true, true, true);
  provision(f, [drive]);
  const pages = () => f.calls.filter(p => /\/(children|delta)$/.test(p));
  const expected = drive === "A" ? ["/drives/A/items/a/delta", "/drives/B/items/b/children"]
    : ["/drives/A/items/a/children", "/drives/B/items/b/delta"];
  expect(await f.run(ranked)).toMatchObject({ freshness: "catalog_snapshot", items: [{ id: "f0" }] });
  expect(pages()).toEqual(expected);
  f.restart();
  vi.spyOn(Date, "now").mockReturnValue(Date.now() + 301000);
  expect(await f.run(ranked)).toMatchObject({ freshness: "catalog_snapshot" });
  expect(pages()).toEqual([...expected, ...expected]);
  expect(f.deltaQueries).toEqual([expect.stringContaining("$select"), "?token=done"]);
  expect(f.calls.every(p => /^\/drives\/(A\/items\/a|B\/items\/b)($|:|\/)/.test(p))).toBe(true);
});

it.each(["account", "root", "agent", "anchorDrive", "anchorItem"] as const)(
  "rejects a linked feed confirmation replayed after changing %s", async field => {
    const f = fixture(true, true, true);
    // Keep the installed key, destination and linked target identical; only the signed scope differs.
    provision(f, ["B"], { [field]: "previous" });
    expect(await f.run(ranked)).toMatchObject({ freshness: "catalog_snapshot", items: [{ id: "f0" }] });
    expect(f.calls.filter(p => p.endsWith("/children"))).toEqual([
      "/drives/A/items/a/children", "/drives/B/items/b/children",
    ]);
    expect(f.deltaQueries).toEqual([]);
  });

it("shares one confirmed physical feed across aliases while preserving both logical paths", async () => {
  const f = fixture(true, true, true);
  provision(f, ["B"]);
  for (const relativePath of ["Shared", "Mirror"]) {
    expect(await f.run({ ...ranked, relativePath })).toMatchObject({ freshness: "catalog_snapshot",
      items: [{ id: "f0", relative_path: relativePath + "/Müller-007.txt" }] });
  }
  expect(f.calls.filter(p => /\/(children|delta)$/.test(p))).toEqual([
    "/drives/A/items/a/children", "/drives/B/items/b/delta",
  ]);
});

it.each(["unknown", "duplicate", "url", "mode", "link", "wrong key"])("ignores %s installed feed provisioning", async fault => {
  const f = fixture(true, false, true);
  const path = provision(f, fault === "unknown" ? ["A", "X"] : fault === "duplicate" ? ["A", "A"] : ["A"]);
  if (fault === "url") writeFileSync(path, "https://example.invalid/root/delta\n", { flag: "a" });
  if (fault === "mode") chmodSync(path, 0o640);
  if (fault === "link") {
    writeFileSync(path + ".other", readFileSync(path), { mode: 0o600 });
    rmSync(path);
    symlinkSync(path + ".other", path);
  }
  if (fault === "wrong key") provision({ ...f, binding: { ...f.binding, key: randomBytes(32) } }, ["A"]);
  expect(await f.run(ranked)).toMatchObject({ freshness: "catalog_snapshot" });
  expect(f.calls.filter(p => p.endsWith("/children"))).toEqual(["/drives/A/items/a/children"]);
  expect(f.deltaQueries).toEqual([]);
});

it("stops a mixed refresh if confirmation disappears before the linked feed", async () => {
  const f = fixture(true, true, true);
  const path = provision(f, ["B"]);
  const original = globalThis.fetch;
  vi.stubGlobal("fetch", async (input: string, init?: RequestInit) => {
    if (new URL(input).pathname.endsWith("/a/children") && !f.calls.some(p => p.endsWith("/children"))) rmSync(path);
    return original(input, init);
  });
  expect((await f.run(ranked)).freshness).not.toBe("catalog_snapshot");
  expect(f.deltaQueries).toEqual([]);
});

it("drops installed checkpoints and cursors when confirmations are withdrawn", async () => {
  const f = fixture(true, false, true);
  const path = provision(f, ["A"]);
  const page = await f.run(ranked);
  expect(page.continuation).toBeTruthy();
  rmSync(path);
  expect((await f.run({ ...ranked, continuation: page.continuation })).items ?? []).toEqual([]);
  expect(await f.run(ranked)).toMatchObject({ freshness: "catalog_snapshot" });
  expect(f.calls).toContain("/drives/A/items/a/children");
  provision(f, ["A"]);
  expect(await f.run(ranked)).toMatchObject({ freshness: "catalog_snapshot" });
  expect(f.deltaQueries).toEqual([expect.stringContaining("$select"), expect.stringContaining("$select")]);
  f.revokeOnHit();
  expect(await f.run(ranked)).toMatchObject({ ok: false });
});

it("uses installed children discovery without Delta and keeps exhaustive lookup live", async () => {
  const { run, calls } = fixture(true, false, true);
  const first = await run(ranked);
  expect(first).toMatchObject({ ranking_available: true, scan_complete: false, items: [{ id: "f0" }] });
  expect(first.continuation).toBeTruthy();
  expect(calls.filter(p => p.endsWith("/children"))).toHaveLength(1);
  calls.length = 0;
  expect(await run({ ...ranked, continuation: first.continuation, mode: "filename_contains" })).toMatchObject({ ok: false });
  expect(calls).toEqual([]);
  expect(await run({ ...ranked, continuation: first.continuation })).toMatchObject({ match_satisfied: true, scan_complete: false });
  expect(calls.some(p => p.endsWith("/children"))).toBe(false);
  expect(await run({ ...ranked, query: "absent" })).toMatchObject({ items: [], noResults: false,
    coverage: { status: "partial", terminal_reason: "children_snapshot" } });
  expect(await run()).toMatchObject({ freshness: "live_not_snapshot", scan_complete: true });
  expect(await run({ ...ranked, findAll: true })).toMatchObject({ ranking_available: false, scan_complete: false });
  expect(calls.some(p => p.endsWith("/delta"))).toBe(false);
});

it("isolates installed sessions and keeps legacy rootLabel searches live", async () => {
  const { run, calls, root, context } = fixture(true, false, true);
  const { continuation } = await run(ranked);
  expect(continuation).toBeTruthy();
  context.sessionKey = "another-session";
  calls.length = 0;
  expect(await run({ ...ranked, continuation })).toMatchObject({ ok: false });
  expect(calls).toEqual([]);
  expect(await run(ranked)).toMatchObject({ ranking_available: true });
  expect(calls.some(p => p.endsWith("/children"))).toBe(true);
  const legacy = await run({ location: undefined, findAll: undefined, rootLabel: root.label,
    accountId: "work", mode: "filename_exact" });
  expect(legacy.ok).toBe(true);
  expect(legacy.freshness).not.toBe("catalog_snapshot");
});

it.each(["legacy_a", "legacy_b", "legacy_c", "legacy_d", "legacy_e"])(
  "uses an independently provisioned installed legacy root %s", async label => {
    const { run } = fixture(true, false, true, false, { label });
    const first = await run(ranked);
    expect(first).toMatchObject({ ok: true, freshness: "catalog_snapshot", items: [{ id: "f0" }] });
    expect(first).not.toHaveProperty("accountId");
    expect(first.continuation).toBeTruthy();
    expect(await run({ ...ranked, accountId: "legacy", continuation: first.continuation })).toMatchObject({ ok: false });
    expect(await run({ ...ranked, continuation: first.continuation })).toMatchObject({ freshness: "catalog_snapshot" });
    expect(await run({ mode: "filename_exact" })).toMatchObject({ freshness: "live_not_snapshot" });
  },
);

it("does not share installed provisioning with a named account called legacy", async () => {
  const { run } = fixture(true, false, true, false, { label: "legacy_root", storageAccount: "legacy" });
  expect(await run(ranked)).toMatchObject({ freshness: "live_not_snapshot" });
  expect(await run({ ...ranked, accountId: "legacy" })).toMatchObject({ freshness: "catalog_snapshot" });
});

it("keeps a provisioned legacy dynamic drive root out of the catalog", async () => {
  const { run } = fixture(true, false, true, false, { label: "legacy_root", unpinned: true });
  expect(await run(ranked)).toMatchObject({ freshness: "live_not_snapshot" });
});

it("invalidates installed cursors on credential rotation", async () => {
  const { run, calls } = fixture(true, false, true);
  const { continuation } = await run(ranked);
  expect(continuation).toBeTruthy();
  vi.mocked(tokenForAuthorizedOperation).mockResolvedValueOnce("other-principal");
  expect(await run({ ...ranked, continuation })).toMatchObject({ ok: false });
  calls.length = 0;
  vi.mocked(tokenForAuthorizedOperation).mockResolvedValueOnce("other-principal");
  await run(ranked);
  expect(calls.some(p => p.endsWith("/children"))).toBe(true);
});

it.each(["missing", "mode", "directory", "symlink", "marker"])("keeps installed lookup live on %s binding failure", async fault => {
  const { run, binding } = fixture(fault !== "missing", false, true);
  const key = binding.directory + ".key";
  if (fault === "mode") chmodSync(key, 0o644);
  if (fault === "directory") chmodSync(binding.directory, 0o755);
  if (fault === "symlink") {
    rmSync(key);
    writeFileSync(join(binding.directory, "other"), binding.key, { mode: 0o600 });
    symlinkSync("other", key);
  }
  if (fault === "marker") writeFileSync(key, randomBytes(32));
  expect(await run(ranked)).toMatchObject({ ranking_available: false, freshness: "live_not_snapshot" });
});

it("keeps pinned paths case-sensitive and filters before installed alias deduplication", async () => {
  const { run } = fixture(true, true, true);
  expect(await run({ ...ranked, relativePath: "Shared" })).toMatchObject({
    ranking_available: true, items: [{ relative_path: "Shared/Müller-007.txt" }] });
  expect((await run({ ...ranked, relativePath: "shared" })).ranking_available).not.toBe(true);
});

it("uses the registered tool and verifies hits live on cold and warm exact queries", async () => {
  const { run, calls, move } = fixture();
  expect(await run()).toMatchObject({ freshness: "catalog_snapshot", items: [{ id: "f0" }], scan_complete: true });
  expect(calls).toHaveLength(3);
  calls.length = 0;
  expect(await run()).toMatchObject({ items: [{ id: "f0" }] });
  expect(calls).toHaveLength(2);
  expect(calls.some(p => p.endsWith("/delta"))).toBe(false);
  move();
  expect(await run()).toMatchObject({ items: [], freshness: "live_not_snapshot" });
});

it("ranks only explicitly, preserves numeric runs and pages without duplicates", async () => {
  const { run } = fixture();
  const params = { mode: "filename_ranked", limit: 1 };
  let page = await run(params);
  const ids = [];
  for (let i = 0; i < 10; i++) {
    ids.push(...page.items.map((row: any) => row.id));
    if (!page.continuation) break;
    page = await run({ ...params, continuation: page.continuation });
  }
  expect(ids).toEqual(["f0", "f1", "f2", "f3", "f4"]);
  expect(page.scan_complete).toBe(true);
  expect((await run({ mode: "filename_stem" })).items.map((r: any) => r.id)).toEqual(["f0", "f6"]);
  expect((await run({ mode: "filename_contains", query: "LLER-007", fileExtension: "csv" })).items)
    .toMatchObject([{ id: "f6" }]);
});

it("filters logical aliases before physical deduplication and pagination", async () => {
  const { run } = fixture(true, true);
  expect((await run()).items).toMatchObject([{ relative_path: "Mirror/Müller-007.txt" }]);
  expect((await run({ relativePath: "Shared", directOnly: true })).items)
    .toMatchObject([{ relative_path: "Shared/Müller-007.txt" }]);
  expect((await run({ directOnly: true })).items).toEqual([]);
  expect((await run({ modifiedBefore: "2026-03-01T00:00:00Z" })).items).toEqual([]);
});

it("does not consult the catalog on denial and never exposes a revoked cursor", async () => {
  const { run, root, calls } = fixture();
  const params = { query: "007", limit: 1 };
  const { continuation } = await run(params);
  expect(continuation).toBeTruthy();
  calls.length = 0;
  root.agents["fixture-reader"].permissions.read = false;
  expect(await run({ ...params, continuation })).toMatchObject({ ok: false });
  expect(calls).toEqual([]);
});

it("does not accept grant callbacks or physical routes from tool arguments", async () => {
  const { run, calls } = fixture();
  const result = await run({ catalog: { authorized: true, anchor: { drive: "outside", item: "x" } } });
  expect(result.ok).toBe(false);
  expect(calls).toEqual([]);
});

it("fails closed if the runtime grant changes while verifying a hit", async () => {
  const { run, revokeOnHit } = fixture();
  revokeOnHit();
  const result = await run();
  expect(result.ok).toBe(false);
  expect(JSON.stringify(result)).not.toContain("Müller");
});

it("does not serve stale hits when a delta has expired", async () => {
  const { run, calls, expire } = fixture();
  expect(await run()).toMatchObject({ freshness: "catalog_snapshot" });
  expire();
  vi.spyOn(Date, "now").mockReturnValue(Date.now() + 301_000);
  expect(await run()).toMatchObject({ freshness: "live_not_snapshot", items: [{ id: "f0" }] });
  expect(calls.filter(p => p.endsWith("/delta"))).toHaveLength(2);
});

it("terminates rather than mixing a catalog cursor with live results after purge", async () => {
  const { run, binding } = fixture();
  const params = { query: "007", limit: 1 };
  const page = await run(params);
  expect(page.continuation).toBeTruthy();
  expect(manageOneDriveCatalog(binding, "purge")).toBe("disabled");
  expect(await run({ ...params, continuation: page.continuation })).toMatchObject({
    items: [], scan_complete: false, match_satisfied: true, noResults: false, coverage: { terminal_reason: "catalog_changed" },
  });
});

it("recalls all literal substrings across pages without a ranked shortlist", async () => {
  const { run, files } = fixture();
  const expected = Array.from({ length: 103 }, (_, i) => "literal-" + i);
  for (const id of expected) files.push({ ...files[0], id, name: id + ".txt" });
  const params = { mode: "filename_contains", query: "LITERAL-", limit: 10 };
  let page = await run(params);
  const ids = [];
  for (let i = 0; i < 12; i++) {
    ids.push(...page.items.map((row: any) => row.id));
    if (!page.continuation) break;
    page = await run({ ...params, continuation: page.continuation });
  }
  expect(page.scan_complete).toBe(true);
  expect(ids.sort()).toEqual(expected.sort());
});

it("keeps live fallback when disabled and does not claim complete ranking", async () => {
  const { run, calls } = fixture(false);
  expect(await run()).toMatchObject({ freshness: "live_not_snapshot", items: [{ id: "f0" }] });
  expect(await run({ mode: "filename_ranked" })).toMatchObject({ scan_complete: false, ranking_available: false });
  expect(calls.some(p => p.endsWith("/delta"))).toBe(false);
});
