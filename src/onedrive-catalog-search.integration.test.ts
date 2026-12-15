import { createHash, randomBytes } from "node:crypto";
import { chmodSync, mkdirSync, symlinkSync, writeFileSync, mkdtempSync, realpathSync, rmSync } from "node:fs";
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
const dirs: string[] = [];
afterEach(() => {
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
  for (const dir of dirs.splice(0)) rmSync(dir, { recursive: true });
});

function fixture(enabled = true, aliases = false, installed = false) {
  const policy = graphPolicyFixture();
  const root = policy.services.onedrive.allowed_roots[0];
  delete root.agents_instructions;
  const paths = aliases ? ["Shared", "Mirror"] : [];
  Object.assign(root, { drive_id: "A", item_id: "a", shortcut_bindings: paths.map(path => ({
    path, alias_drive_id: "A", alias_item_id: path, drive_id: "B", item_id: "b",
  })) });
  const directory = realpathSync(mkdtempSync(join(tmpdir(), "catalog-search-")));
  dirs.push(directory);
  const binding = { account: "work", agent: "fixture-reader", sessionId: "test-session",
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
  const stamp = { eTag: "v1", lastModifiedDateTime: "2026-03-01T00:00:00Z" };
  const folder = (driveId: string) => ({ id: driveId.toLowerCase(), folder: {}, name: "Library",
    parentReference: { driveId, id: "parent" }, ...stamp });
  const files = ["Müller-007.txt", "Mueller 007.txt", "Muller_007.txt", "007 Müller.txt",
    "Müllre-007.txt", "Müller-7.txt", "Müller-007.csv", "Müller-008.txt"].map((name, i) => ({
      ...stamp, id: "f" + i, name, file: {}, parentReference: aliases ? { driveId: "B", id: "b" } : { driveId: "A", id: "a" },
    }));
  const edges = paths.map(name => ({ ...stamp, id: name, name, folder: {}, remoteItem: folder("B"),
    parentReference: { driveId: "A", id: "a" } }));
  let moved = false, failDelta = false, revoke = false;
  vi.stubGlobal("fetch", async (input: string) => {
    const url = new URL(input);
    const path = decodeURIComponent(url.pathname.slice("/v1.0".length));
    calls.push(path);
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
    pluginConfig: { enabled: true, accounts: { work: policy } },
    registerTool(factory: any) {
      const t = (typeof factory === "function" ? factory : factory.create)(context);
      if (t.name === "onedrive_search") tool = t;
    },
    on: vi.fn(), logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() },
  };
  if (!installed) bindOneDriveCatalogSearch(api, [binding]);
  entry.register(api as any);
  const run = async (params: object = {}) => (await tool.execute("search", {
    location: "Documents", query: "MU\u0308LLER-007.txt", findAll: true, ...params,
  })).details;
  return { run, calls, root, binding, files, context, revokeOnHit: () => { revoke = true; }, move: () => { moved = true; }, expire: () => { failDelta = true; } };
}

const ranked = { mode: "filename_ranked", findAll: false, limit: 1 };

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
