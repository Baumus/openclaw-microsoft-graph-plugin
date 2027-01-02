import {checkpointToken} from "./connection-token.js";
import {generationStore} from "./connection-store.js";
import { getEventListeners } from "node:events";
import { openConnectionStorage } from "./connection-storage.js";
import * as credentialProof from "./credential.js";
import { accountStateDir } from "./accounts.js";
import { vaultCredentialDirectory } from "./credential-vault.js";
import { effectiveLinks, recordLinks } from "./shortcut-upgrade.js";
import { searchMode } from "./onedrive-search-setup.js";
import { createHash, createHmac, randomBytes } from "node:crypto";
import { readFileSync, readdirSync, chmodSync, mkdirSync, symlinkSync, writeFileSync, mkdtempSync, realpathSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { linkedRecall } from "./fixtures/linked-recall.js";
import { afterEach, expect, it, vi } from "vitest";
import entry, { bindOneDriveCatalogSearch, manageOneDriveCatalog, manageOneDriveSearchStorage as storage } from "./index.js";
import { tokenForAuthorizedOperation } from "./credential.js";
import { normalizedCriteria } from "./continuation.js";
import { oneDriveAgentsSessionCache as instructions, ONEDRIVE_AGENTS_CONTENT_MAX_AGE_MS } from "./onedrive-agents-instructions.js";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";

const publishedFeed = vi.hoisted(()=>vi.fn());
vi.mock(import("./connection-feed.js"),async importOriginal=>{
  const original=await importOriginal();
  return {...original,stageFeed:(host,base)=>original.stageFeed({...host,commit:(...args)=>{
    const accepted=host.commit(...args);
    if(accepted) publishedFeed();
    return accepted;
  }},base)};
});
import { DatabaseSync } from "node:sqlite";
const isolated = vi.hoisted(()=>vi.fn<typeof import("./connection-host.js").isolatedGeneration>());
function syntheticLease(){
  vi.spyOn(credentialProof,"catalogPrincipal").mockImplementation((_signal,token)=>token==="test-only" ? "fixture" : undefined);
  const db=new DatabaseSync(":memory:");
  isolated.mockReturnValue(Object.freeze({account:"work",tenant:"demo",principal:"fixture",epoch:"one",db,key:randomBytes(32)}));
  return db;
}
vi.mock("./connection-host.js",()=>({isolatedGeneration:isolated}));
const tpm = vi.hoisted(() => vi.fn<(action: string, id: string, input: Buffer) => Buffer | undefined>());
vi.mock("./onedrive-search-tpm.js", () => ({ tpmCredential: tpm }));
vi.mock("./credential.js", async actual => ({
  ...await actual<typeof import("./credential.js")>(),
  tokenForAuthorizedOperation: vi.fn(async () => "test-only"),
}));
const dirs: string[] = [];
afterEach(() => {
  instructions.clear();
  tpm.mockReset();
  isolated.mockReset();
  vi.unstubAllGlobals();
  vi.unstubAllEnvs();
  vi.restoreAllMocks();
  for (const dir of dirs.splice(0)) rmSync(dir, { recursive: true });
});

function fixture(enabled = true, aliases = false, installed = false,
  legacy?: { label: string; storageAccount?: string; unpinned?: boolean; policyOnly?: boolean }, automatic = false) {
  const policy = graphPolicyFixture();
  const root = policy.services.onedrive.allowed_roots[0];
  delete root.agents_instructions;
  if (installed && !enabled) {
    for (const service of ["calendar", "mail", "todo"] as const) policy.services[service].agents = {};
    delete root.agents.main;
    root.permissions.write = false;
  }
  const paths = aliases ? ["Shared", "Mirror"] : [];
  Object.assign(root, { drive_id: "A", item_id: "a", shortcut_bindings: paths.map(path => ({
    path, alias_drive_id: "A", alias_item_id: path, drive_id: "B", item_id: "b",
  })) });
  if (legacy) root.label = legacy.label;
  if (legacy?.unpinned) {
    root.path = "/";
    delete root.shortcut_bindings;
  }
  const outer = realpathSync(mkdtempSync(join(process.platform === "linux" ? "/tmp" : tmpdir(), "catalog-search-")));
  const directory = join(outer, "private");
  mkdirSync(directory, { mode: 0o700 });
  dirs.push(outer);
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
    if (path === "/drives/B/items/f0/content") return new Response("hello");
    if (path === "/drives/A/items/f0/children") return Response.json({ value: [] });
    if (path === "/drives/A/items/a:/Local:/children") return Response.json({ value: [] });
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
  let otherFactory:any;
  let tool: any, downloadTool: any, listTool: any, instructionTool: any;
  const context = { agentId: binding.agent, sessionId: binding.sessionId, sessionKey: "fixture-key" };
  let setup: any;
  const rpc = async (action: string, extra = {}) => {
    const respond = vi.fn();
    await setup({ params: { action, accountId: binding.account, rootLabel: binding.root, agentId: binding.agent, ...extra }, respond });
    return respond.mock.calls[0];
  };
  let service: any;
  const api = {
    ...(automatic ? {registerService(value: any) {service = value;}} : {}),
    registerGatewayMethod(name: string, handler: unknown) {
      if (name === "microsoft-graph.search.setup") setup = handler;
    },
    ...(installed ? { runtime: { state: { resolveStateDir: () => stateDir } } } : {}),
    pluginConfig: { enabled: true, ...(legacy
      ? { policy, ...(!legacy.policyOnly && { accounts: { legacy: policy } }) } : { accounts: { work: policy } }) },
    registerTool(factory: any) {
      const t = (typeof factory === "function" ? factory : factory.create)(context);
      if (t.name === "onedrive_search") {tool = t; otherFactory=factory;}
      if (t.name === "onedrive_list") listTool = t;
      if (t.name === "onedrive_agents_instructions") instructionTool = t;
      if (t.name === "onedrive_download") downloadTool = t;
    },
    on: vi.fn(), logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() },
  };
  if (!installed) bindOneDriveCatalogSearch(api, [binding]);
  entry.register(api as any);
  const run = async (params: object = {}, signal?: AbortSignal) => (await tool.execute("search", {
    ...(legacy ? { rootLabel: root.label } : { location: "Documents" }),
    query: "MU\u0308LLER-007.txt", findAll: true, ...params,
  }, signal)).details;
  const download = async (hit: any) => (await downloadTool.execute("download", {
    accountId: hit.accountId, rootLabel: hit.root_label, relativePath: hit.relative_path,
  })).details;
  const list = async (params: object) => (await listTool.execute("list", { rootLabel: root.label, ...params })).details;
  const acknowledge = async (params: object) => (await instructionTool.execute("instructions", { rootLabel: root.label, ...params })).details;
  const otherSearch=async(params:object)=>{
    const ctx={agentId:"other",sessionId:"second-session",sessionKey:"second-key"};
    const other=typeof otherFactory==="function"?otherFactory(ctx):otherFactory.create(ctx);
    return (await other.execute("search",params)).details;
  };
  const endSession = () => api.on.mock.calls.find(([name]) => name === "session_end")![1](
    {sessionId:context.sessionId, messageCount:1}, context);
  return { endSession, replaceRegistration: () => entry.register(api as any), otherSearch, list, acknowledge, logger: api.logger, service: () => service, config: api.pluginConfig, run, download, rpc, stateDir, calls, deltaQueries, edges, restart: () => entry.register({ ...api } as any), root, binding, files, context, slow: () => { delay = 5; }, revokeOnHit: () => { revoke = true; }, move: () => { moved = true; }, expire: () => { failDelta = true; } };
}

function upgradedFolder(aliases: boolean) {
  const f = fixture(true, aliases, true);
  vi.stubEnv("OPENCLAW_STATE_DIR", f.stateDir);
  const dir = accountStateDir(f.stateDir, f.binding.account);
  mkdirSync(vaultCredentialDirectory(dir), { recursive: true, mode: 0o700 });
  const credentialVaultKey = randomBytes(32).toString("base64url");
  Object.assign(f.config, { credentialVaultKey });
  f.root.agents[f.binding.agent].permissions.write = true;
  const pins = f.root.shortcut_bindings!;
  delete f.root.shortcut_bindings;
  recordLinks(dir, credentialVaultKey, f.root, []);
  let revision = "";
  effectiveLinks({ policy: f.config.accounts!.work, credentialVaultKey }, dir, f.root.label,
    suffix => { revision = suffix; });
  expect(revision).toMatch(/^\.direct-/);
  recordLinks(dir, credentialVaultKey, f.root, pins, revision, 2);
  return f;
}

it.each([false, true])("#327 exact folder search with authenticated pins: %s", async aliases => {
  const f = upgradedFolder(aliases);
  for (const selector of [{ location: "Documents" }, { location: undefined, rootLabel: f.root.label, accountId: "work" }]) {
    const page = await f.run({ ...selector, mode: "filename_exact" });
    expect(page).toMatchObject({ ok: true, items: expect.arrayContaining([
      expect.objectContaining({ relative_path: aliases ? "Shared/Müller-007.txt" : "Müller-007.txt" }),
    ]) });
  }
  expect(f.root.shortcut_bindings).toBeUndefined();
});

it("#327 managed setup and search use the same effective folder policy", async () => {
  const f = upgradedFolder(false);
  provision(f, ["A"]);
  expect((await f.rpc("enable"))[1].status).toBe("preparing");
  expect(await f.run({ findAll: false, query: "Müller" })).toMatchObject({ ranking_available: true });
  expect((await f.rpc("status"))[1].status).toBe("ready");
});

it.each(["read", "pins"])("#327 rejects in-flight folder drift: %s", async drift => {
  const f = upgradedFolder(true);
  vi.mocked(tokenForAuthorizedOperation).mockImplementationOnce(async () => {
    if (drift === "read") f.root.agents[f.binding.agent].permissions.read = false;
    else f.root.shortcut_bindings = [];
    return "test-only";
  });
  expect(await f.run({ mode: "filename_exact" })).toMatchObject({ ok: false, error: "access_denied" });
});

it.each(["filename_exact", "filename_contains", "filename_stem", "filename_ranked", undefined])(
  "round-trips the named account hit for %s without another search", async mode => {
    const f = fixture(true, true, true);
    vi.stubEnv("OPENCLAW_STATE_DIR", f.stateDir);
    Object.assign(f.files[0], { size: 5, file: { mimeType: "text/plain" } });
    const query = mode === "filename_stem" ? "Müller-007" : "Müller-007.txt";
    const deterministic = !!mode && mode !== "filename_ranked";
    const result = await f.run({ query, mode, limit: 1, findAll: deterministic });
    const hit = result.items[0];
    expect(hit).toMatchObject({ accountId: "work", root_label: f.root.label,
      relative_path: deterministic ? "Shared/Müller-007.txt" : "Mirror/Müller-007.txt",
      downloadable: true, source: deterministic ? "live" : "catalog", verification: "live_metadata" });
    f.calls.length = 0;
    const downloaded = await f.download(hit);
    expect(downloaded, JSON.stringify([downloaded.error, f.calls])).toMatchObject({ ok: true, bytes: 5 });
    expect(f.calls.some(path => /search\(|children|delta/.test(path))).toBe(false);
    f.root.agents["fixture-reader"].permissions.read = false;
    f.calls.length = 0;
    expect(await f.download(hit)).toMatchObject({ ok: false });
    expect(f.calls).toEqual([]);
  });

it("does not claim a running build before the first authorized search", async () => {
  const f = fixture(true, false, true);
  provision(f, ["A"]);
  await f.rpc("enable");
  expect((await f.rpc("status"))[1]).toMatchObject({
    status: "degraded", catalog: { state: "awaiting-session" },
  });
});

it("enables scoped managed search without a config flag and requires live complete coverage", async () => {
  const f = fixture(true, false, true);
  provision(f, ["A"]);
  expect(await f.rpc("status")).toEqual([true, { status: "disabled" }]);
  expect((await f.rpc("enable", { path: "/synthetic" }))[0]).toBe(false);
  expect((await f.rpc("enable", { agentId: "other" }))[1].status).toBe("degraded");
  const params = { findAll: false, query: "Müller" };
  expect((await f.rpc("enable"))[1].status).toBe("preparing");
  expect((await f.rpc("status"))[1].status).toBe("degraded");
  expect(await f.run(params)).toMatchObject({ ranking_available: true, scan_complete: false });
  expect(await f.rpc("status")).toEqual([true, { status: "ready", protection: "private-key",
    catalog: { state: "ready", freshness: "fresh", lastSync: expect.any(Number), files: 8, complete: true } }]);
  vi.spyOn(Date, "now").mockReturnValue(Date.now() + 301000);
  expect((await f.rpc("status"))[1].status).toBe("degraded");
  f.root.agents["fixture-reader"].permissions.read = false;
  expect((await f.rpc("status"))[1].status).toBe("degraded");
  expect(await f.rpc("disable")).toEqual([true, { status: "disabled" }]);
  f.root.agents["fixture-reader"].permissions.read = true;
  expect(await f.run(params)).toMatchObject({ freshness: "live_not_snapshot", ranking_scope: "children_page" });
  expect(await f.rpc("purge")).toEqual([true, { status: "disabled" }]);
  expect(searchMode({ ...f.binding, stateDir: f.stateDir })).toBe("disabled");
  expect(readdirSync(f.stateDir).some(name => name.startsWith("onedrive-catalog-"))).toBe(false);
});

it("rejects a writable ancestor before storage creation", async () => {
  const f = fixture(false, false, true);
  chmodSync(join(f.stateDir, ".."), 0o770);
  expect((await f.rpc("enable"))[1].reason).toBe("unsafe_storage");
});

it("refuses a previously pinned store with a raw key and never claims failed cleanup", async () => {
  const f = fixture(true, false, true);
  const pin = join(f.binding.directory, "protection");
  writeFileSync(pin, "tpm2", { mode: 0o600 });
  expect((await f.rpc("enable"))[1]).toEqual({ status: "degraded", reason: "storage_unavailable" });
  writeFileSync(join(f.binding.directory, "unexpected"), "synthetic");
  expect((await f.rpc("purge"))[1]).toEqual({ status: "degraded", reason: "purge_failed" });
});

it("creates private storage and never treats partial children as complete", async () => {
  const f = fixture(false, false, true);
  expect((await f.rpc("enable"))[1].status).toBe("preparing");
  expect((await f.run({ findAll: false, query: "travel" })).ranking_available).toBe(true);
  expect((await f.rpc("status"))[1].reason).toBe("catalog_not_ready");
  f.restart();
  expect((await f.run({ findAll: false, query: "travel" })).ranking_available).toBe(true);
});

it.each(["SHARED/MÜLLER-007.txt", "/SHARED/MU\u0308LLER-007.txt"])("compares %s without resolving the raw query", async query => {
  const { run, calls } = fixture(true, true, true);
  const params = { findAll: false, query, limit: 1 };
  expect(await run(params)).toMatchObject({ ranking_available: true,
    items: [{ relative_path: "Shared/Müller-007.txt", match_type: "exact" }] });
  expect(await run({ ...params, mode: "filename_ranked" })).toMatchObject({
    items: [{ relative_path: "Shared/Müller-007.txt" }] });
  expect(await run(params)).toMatchObject({ ranking_available: true,
    items: [{ relative_path: "Shared/Müller-007.txt", match_type: "exact" }] });
  expect(calls.some(p => p.includes("SHARED") || p.includes("/search("))).toBe(false);
});

it("does not use a leading slash to escape the selected folder or bypass filename validation", async () => {
  const { run, calls } = fixture(true, true, true);
  const params = { findAll: false, query: "/Shared/Müller-007.txt" };
  for (const query of ["/", "//Shared/file.txt", "/Shared//file.txt", "/Shared/../file.txt", "/Shared/"])
    expect(await run({ ...params, query })).toMatchObject({ error: "invalid_search" });
  for (const mode of ["filename_exact", "filename_stem", "filename_contains"])
    expect(await run({ ...params, mode })).toMatchObject({ error: "invalid_search" });
  expect(await run({ ...params, findAll: true })).toMatchObject({ error: "invalid_search" });
  expect(calls).toEqual([]);
  expect(await run({ ...params, relativePath: "Mirror", mode: "filename_ranked" })).toMatchObject({ items: [] });
  expect(await run({ ...params, relativePath: "Mirror", limit: 1 })).toMatchObject({ items: [] });
});

it("discards the entire ranked page when the live lookahead changes", async () => {
  const { run, files } = fixture(true, false, true);
  const params = { findAll: false, query: "txt", variants: ["csv"], limit: 1 };
  const page = await run(params);
  const second = await run({ ...params, continuation: page.continuation });
  files.find(f => f.id === second.items[0].id)!.eTag = "changed";
  const result = await run(params);
  expect(result.items).toEqual([]);
  expect(result.continuation).toBeUndefined();
  expect(result.ranking_available).not.toBe(true);
});

it("rejects a warm cursor after a same-time rebuild with changed metadata", async () => {
  const { run, files, binding } = fixture(true, false, true);
  vi.spyOn(Date, "now").mockReturnValue(Date.now());
  const params = { findAll: false, limit: 1 };
  await run(params);
  const page = await run(params);
  expect(page.continuation).toBeTruthy();
  files[7].eTag = "v2";
  expect(manageOneDriveCatalog(binding, "rebuild")).toBe("enabled");
  expect((await run(params)).ranking_available).toBe(true);
  const next = await run({ ...params, continuation: page.continuation });
  expect(next.items ?? []).toEqual([]);
  expect(next.continuation).toBeUndefined();
});

it("rejects stale ranked continuation", async () => {
  const { run } = fixture(true, false, true);
  const params = { findAll: false, query: "txt", variants: ["csv"], limit: 1 };
  const page = await run(params);
  expect(page.continuation).toBeTruthy();
  vi.spyOn(Date, "now").mockReturnValue(Date.now() + 301000);
  const next = await run({ ...params, continuation: page.continuation });
  expect(next.items ?? []).toEqual([]);
});

it("unions variants once, prioritizes exact names, and binds order, filters and page size", async () => {
  const f = fixture(true, true, true);
  const params = { findAll: false, query: "Müller", variants: ["Müller-008.txt", "Müller", "Mueller"],
    relativePath: "Shared", fileExtension: "txt", limit: 1 };
  let page = await f.run(params);
  expect(page).toMatchObject({ items: [{ id: "f7", match_type: "exact" }], scan_complete: false });
  expect(page.continuation).toBeTruthy();
  for (const change of [{ variants: [...params.variants].reverse() }, { variants: ["Müller"] },
    { limit: 2 }, { fileExtension: "csv" }, { relativePath: "Mirror" }])
    expect(await f.run({ ...params, ...change, continuation: page.continuation })).toMatchObject({ ok: false });
  const ids = new Set<string>();
  for (let i = 0; i < 10; i++) {
    expect(page.items[0].relative_path).toMatch(/^Shared\/.*\.txt$/);
    expect(ids.has(page.items[0].id)).toBe(false);
    ids.add(page.items[0].id);
    if (!page.continuation) break;
    page = await f.run({ ...params, continuation: page.continuation });
  }
  expect(ids.size).toBeGreaterThan(2);
  expect(page.continuation).toBeUndefined();
  expect(f.calls.some(path => path.includes("/search("))).toBe(false);
});

it("rejects malformed or incompatible variants before Graph and never silently drops terms", async () => {
  const f = fixture(false, false, true);
  const params = { findAll: false, variants: ["alias"] };
  for (const change of [{ variants: [] }, { variants: Array(5).fill("a") }, { variants: [" "] },
    { variants: [123] }, { variants: ["../x"] }, { variants: ["a".repeat(201)] }, { limit: 0 },
    { mode: "provider" }, { mode: "full_text" }, { mode: "filename_exact" }, { findAll: true }])
    expect(await f.run({ ...params, ...change })).toMatchObject({ ok: false });
  expect(f.calls).toEqual([]);
  expect(await f.run({ ...params, query: "absent", variants: ["Müller-008.txt"], limit: 1 })).toMatchObject({
    items: [{ id: "f7", match_type: "exact" }], scan_complete: false, verification: "live_metadata",
    ranking_scope: "children_page", coverage: { terminal_reason: "live_page_ranking" } });
  expect(f.calls.some(p => p.includes("/search(") || p.endsWith("/delta"))).toBe(false);
});

const ranked = { mode: "filename_ranked", findAll: false, limit: 1 };

function managedFixture() {
  const fixtureState = fixture(true, true, true);
  const { root, context } = fixtureState;
  root.agents_instructions = "trusted";
  const discover = async (directory: string, acknowledge = true) => {
    const params = {
      ...context, rootLabel: root.label, relativeDirectory: directory,
      rootPin: normalizedCriteria(["A", "a", "work", root.shortcut_bindings]),
      load: async (path: string) => path.includes("/") && path !== "Local/AGENTS.md" ? null : Buffer.from("synthetic"),
    };
    const result = await instructions.discover(params);
    if (acknowledge && result.acknowledgement)
      await instructions.discover({ ...params, acknowledgement: result.acknowledgement });
  };
  return { ...fixtureState, discover };
}

function trustedLegacyFixture(enabled = true, policyOnly = false) {
  const f = fixture(enabled, false, true, { label: "legacy_root", policyOnly });
  delete f.root.shortcut_bindings;
  f.root.path = "/Library";
  f.root.agents_instructions = "trusted";
  const discover = async (relativeDirectory: string, acknowledge = true) => {
    const params = { ...f.context, rootLabel: f.root.label, relativeDirectory,
      rootPin: JSON.stringify(["A", "a"]), load: async () => Buffer.from("synthetic") };
    const result = await instructions.discover(params);
    if (acknowledge && result.acknowledgement)
      await instructions.discover({ ...params, acknowledgement: result.acknowledgement });
  };
  return { ...f, discover };
}

it("allows a unique policy-only scope beside a named account, never through an exclusive session list", async () => {
  const f = trustedLegacyFixture(false, true);
  await f.discover("");
  const other = graphPolicyFixture();
  other.services.onedrive.allowed_roots[0].path = "/Separate";
  Object.assign(f.config, { accounts: { other } });
  for (const sessionAccounts of [[], [{ agentId: "another-agent", sessionKey: "another-session", accountId: "other" }]]) {
    Object.assign(f.config, { sessionAccounts });
    f.restart();
    expect((await f.rpc("enable"))[1].reason).toBe("access_denied");
    expect((await f.run(ranked)).ok).toBe(false);
    expect(readdirSync(f.stateDir)).toEqual([]);
    expect(f.calls).toEqual([]);
  }
  Reflect.deleteProperty(f.config, "sessionAccounts");
  f.restart();
  expect((await f.rpc("enable"))[1].status).toBe("preparing");
  expect(await f.run(ranked)).toMatchObject({ ranking_available: true, freshness: "catalog_snapshot" });
});

it("reports protected partial ranking after trusted policy-only opt-in and restart", async () => {
  const f = trustedLegacyFixture(false, true);
  await f.discover("");
  expect((await f.rpc("enable"))[1]).toMatchObject({ status: "preparing" });
  for (const restart of [false, true]) {
    if (restart) f.restart();
    expect(await f.run(ranked)).toMatchObject({ ranking_available: true, freshness: "catalog_snapshot" });
    expect((await f.rpc("status"))[1]).toMatchObject({
      status: "degraded", catalog: { state: "ready", freshness: "fresh", files: 8, lastSync: expect.any(Number) },
    });
  }
  expect(f.calls.filter(p => p.endsWith("/children"))).toHaveLength(1);
});

it("guides trusted discovery without storage to a separate literal request", async () => {
  const f = trustedLegacyFixture(false);
  await f.discover("");
  const page = await f.run({ ...ranked, variants: ["008"] });
  expect(page).toMatchObject({ nextAction: expect.stringContaining("filename_contains"), items: [], scan_complete: false });
  expect(f.calls).toEqual([]);
  expect(await f.run({ mode: "filename_contains", findAll: false, query: "008" }))
    .toMatchObject({ items: [{ id: "f7" }] });
});

it("gates unbound legacy children and resumed hits on every session instruction chain", async () => {
  const f = trustedLegacyFixture();
  provision(f, ["A"]);
  Object.assign(f.files[0], { file: undefined, folder: {}, name: "Local" });
  await f.discover("");
  await f.discover("Local", false);
  expect(await f.run({ findAll: false, mode: "filename_exact" })).toMatchObject({ items: [], scan_complete: false,
    coverage: { terminal_reason: "catalog_unavailable" } });
  expect(f.calls).toContain("/drives/A/items/a/children");
  expect(f.calls).not.toContain("/drives/A/items/f0/children");
  await f.discover("Local");
  const page = await f.run(ranked);
  expect(page).toMatchObject({ freshness: "catalog_snapshot" });
  expect(page.continuation).toBeTruthy();
  expect(f.calls).toContain("/drives/A/items/f0/children");
  expect(f.deltaQueries).toEqual([]);
  instructions.clearSession(f.context.sessionId);
  await f.discover("");
  f.calls.length = 0;
  expect(await f.run({ ...ranked, continuation: page.continuation })).toMatchObject({
    items: [], coverage: { terminal_reason: "catalog_changed" } });
  expect(f.calls.some(p => p.includes(":/") || p.endsWith("/children"))).toBe(false);
});

it("does not grant legacy trusted catalogs implicit shortcuts", async () => {
  const f = trustedLegacyFixture();
  Object.assign(f.files[0], { file: undefined, folder: {}, name: "Link",
    remoteItem: { id: "b", folder: {}, parentReference: { driveId: "B" } } });
  await f.discover("Link");
  await f.run(ranked);
  expect(f.calls).toContain("/drives/A/items/a/children");
  expect(f.calls.some(p => p.includes("/drives/B/") || p.includes("/f0/children"))).toBe(false);
});

it("keeps an unbound trusted drive root out of the installed catalog", async () => {
  const f = trustedLegacyFixture();
  f.root.path = "/";
  await f.discover("");
  expect(await f.run(ranked)).toMatchObject({ items: [], coverage: { terminal_reason: "catalog_unavailable" } });
  expect(f.calls).toEqual([]);
});

it("serves a pinned folder only with fresh confirmed root absence", async () => {
  const f = managedFixture();
  const scope = { ...f.context, rootPin: normalizedCriteria(["A", "a", "work", f.root.shortcut_bindings]) };
  const cached = (now = Date.now()) => instructions.cachedAcknowledgement({
    ...scope, relativeDirectories: ["Shared"], now,
  });
  const params = { ...scope, rootLabel: f.root.label, relativeDirectory: "Shared" };
  expect(cached()).toBe("discover");
  await expect(instructions.discover({ ...params, load: async () => { throw Error("unavailable"); } }))
    .rejects.toThrow("unavailable");
  expect(cached()).toBe("discover");
  const load = vi.fn(async (_path: string) => null);
  expect(await instructions.discover({ ...params, load })).toMatchObject({ managed: false });
  expect(load.mock.calls.map(([path]) => path)).toEqual(["AGENTS.md"]);
  const search = { ...ranked, relativePath: "Shared" };
  expect(await f.run(search)).toMatchObject({
    freshness: "catalog_snapshot", items: [{ relative_path: "Shared/Müller-007.txt" }],
  });
  expect(cached()).toBe("ready");
  const expired = Date.now() + ONEDRIVE_AGENTS_CONTENT_MAX_AGE_MS + 1;
  expect(cached(expired)).toBe("discover");
  vi.spyOn(Date, "now").mockReturnValue(expired);
  f.calls.length = 0;
  expect(await f.run(search)).toMatchObject({ ok: false });
  expect(f.calls.some(path => path.endsWith("/children"))).toBe(false);
});

it("requires execution acknowledgement even for ranked rootLabel without location", async () => {
  const { discover, run, calls, root } = managedFixture();
  await discover("", false);
  const params = { ...ranked, location: undefined, rootLabel: root.label, accountId: "work" };
  expect(JSON.stringify(await run(params))).toContain("onedrive_agents_instructions_required");
  expect(calls).toEqual([]);
});

it("keeps operator opt-in subordinate to trusted session preflight", async () => {
  const f = managedFixture();
  expect((await f.rpc("enable"))[1].status).toBe("preparing");
  await f.discover("Shared");
  const params = { findAll: false, relativePath: "Shared", query: "travel" };
  expect((await f.run(params)).coverage.terminal_reason).toBe("catalog_unavailable");
  await f.discover("Mirror");
  expect((await f.run(params)).ranking_available).toBe(true);
  instructions.clearSession(f.context.sessionId);
  f.calls.length = 0;
  expect((await f.rpc("status"))[1].status).toBe("degraded");
  expect(f.calls.some(path => path.endsWith("/children"))).toBe(false);
  expect((await f.run(params)).ok).toBe(false);
});

it("checks both logical aliases before shared children sync, even with confirmed feeds", async () => {
  const f = managedFixture();
  provision(f, ["A", "B"]);
  await f.discover("Shared");
  const params = { findAll: false, relativePath: "Shared", limit: 1 };
  expect(await f.run(params)).toMatchObject({ items: [], scan_complete: false,
    coverage: { terminal_reason: "catalog_unavailable" } });
  expect(f.calls).toEqual([]);
  await f.discover("Mirror");
  expect(await f.run(params)).toMatchObject({ freshness: "catalog_snapshot", ranking_available: true });
  expect(f.calls.filter(p => p === "/drives/B/items/b/children")).toHaveLength(1);
  expect(f.deltaQueries).toEqual([]);
  expect(await f.run({ ...ranked, relativePath: "Mirror" })).toMatchObject({
    freshness: "catalog_snapshot", items: [{ relative_path: "Mirror/Müller-007.txt" }] });
});

it("blocks a nested folder missing on the second alias before listing it", async () => {
  const f = managedFixture();
  await f.discover("Shared/Nested");
  await f.discover("Mirror");
  Object.assign(f.files[0], { file: undefined, folder: {}, name: "Nested" });
  expect(await f.run({ findAll: false })).toMatchObject({ items: [], scan_complete: false });
  expect(f.calls).toContain("/drives/B/items/b/children");
  expect(f.calls.some(p => p.includes("Nested") || p.includes("/f0/children"))).toBe(false);
});

it("rechecks alias chains on continuation after session cache loss", async () => {
  const f = managedFixture();
  await f.discover("Shared");
  await f.discover("Mirror");
  const page = await f.run(ranked);
  expect(page.continuation).toBeTruthy();
  instructions.clearSession(f.context.sessionId);
  await f.discover("Shared");
  expect(await f.run({ ...ranked, continuation: page.continuation })).toMatchObject({
    items: [], coverage: { terminal_reason: "catalog_changed" } });
});

it("blocks stale instructions before disclosure", async () => {
  const f = managedFixture();
  await f.discover("Shared");
  await f.discover("Mirror");
  vi.spyOn(Date, "now").mockReturnValue(Date.now() + ONEDRIVE_AGENTS_CONTENT_MAX_AGE_MS + 1);
  expect(await f.run({ findAll: false })).toMatchObject({ ok: false });
  expect(f.calls.some(p => p.endsWith("/children"))).toBe(false);
});

it("does not treat root acknowledgement as acceptance of a local nested instruction", async () => {
  const f = managedFixture();
  await f.discover("Shared");
  await f.discover("Mirror");
  await f.discover("Local", false);
  const local = { ...f.edges[0], id: "local", name: "Local" };
  Reflect.deleteProperty(local, "remoteItem");
  f.edges.push(local);
  expect(await f.run({ findAll: false })).toMatchObject({ items: [], scan_complete: false });
  expect(f.calls).toContain("/drives/A/items/a/children");
  expect(f.calls.some(p => p.includes("Local") || p.includes("/local/children"))).toBe(false);
});

it("joins only in-flight ancestors and restores input order after reversed replies", async () => {
  const f = managedFixture();
  await f.discover("Shared");
  await f.discover("Mirror");
  const params = { findAll: false, query: "txt", variants: ["csv"], limit: 5 };
  const expected = await f.run(params);
  expect(expected.items).toHaveLength(5);
  const original = fetch;
  const releases: (() => void)[] = [];
  f.calls.length = 0;
  vi.stubGlobal("fetch", async (input: string) => {
    const response = await original(input);
    if (input.includes("/drives/B/items/b:/")) await new Promise<void>(resolve => {
      releases.push(resolve);
      if (releases.length === 6) for (const release of [...releases].reverse()) release();
    });
    return response;
  });
  const result = await f.run(params);
  expect(result.items).toEqual(expected.items);
  expect(result.continuation).toBeTruthy();
  expect(releases).toHaveLength(6);
  // Two ordered pin preflights plus ONE fresh wave target. Never reuse
  // a preflight or a previous call's observed target.
  expect(f.calls.filter(path => path === "/drives/B/items/b")).toHaveLength(3);
  vi.stubGlobal("fetch", original);
  expect((await f.run({ ...params, continuation: result.continuation })).items)
    .toEqual((await f.run({ ...params, continuation: expected.continuation })).items);
});

it.each(["missing", "duplicate", "malformed", "mixed", "throttle", "retry", "abort", "session", "revoke"])(
  "drains the wave and fails closed on %s", async fault => {
    const f = managedFixture();
    await f.discover("Shared");
    await f.discover("Mirror");
    const params = { findAll: false, query: "txt", variants: ["csv"], limit: 7 };
    const first = await f.run(params);
    expect(first.items).toHaveLength(7);
    const original = fetch;
    const controller = new AbortController();
    let hits = 0, pending = 0, aborted = false;
    vi.stubGlobal("fetch", async (input: string, init?: RequestInit) => {
      if (!input.includes("/drives/B/items/b:/")) return original(input, init);
      const n = ++hits;
      pending++;
      try {
        await new Promise(resolve => setTimeout(resolve, n === 1 ? 8 : 1));
        if (fault === "mixed") return Response.json({}, { status: [403, 404, 429, 500, 502, 503][n - 1],
          headers: { "Retry-After": "60" } });
        if (fault === "retry") return Response.json({}, { status: 429, headers: { "Retry-After": "0" } });
        if (n === 1) {
          if (fault === "missing") return new Response(null, { status: 204 });
          if (fault === "duplicate") return Response.json(f.files.find(row => row.id === first.items[1].id));
          if (fault === "malformed") return new Response("{");
          if (fault === "throttle") return Response.json({}, { status: 429, headers: { "Retry-After": "60" } });
          if (fault === "session") instructions.clearSession(f.context.sessionId);
          if (fault === "revoke") f.root.agents["fixture-reader"].permissions.read = false;
          if (fault === "abort") {
            controller.abort(new DOMException("deadline", "TimeoutError"));
            aborted = init?.signal?.aborted === true;
          }
        }
        return original(input, init);
      } finally { pending--; }
    });
    const page = await f.run(params, controller.signal);
    expect(pending).toBe(0);
    if (fault === "abort") expect(aborted).toBe(true);
    expect(hits).toBeGreaterThanOrEqual(6);
    expect(hits).toBeLessThanOrEqual(fault === "retry" ? 18 : 6);
    expect(page.items ?? []).toEqual([]);
    expect(page.scan_complete).not.toBe(true);
    expect(page.continuation).toBeUndefined();
  });

it("retries only the throttled GET and retains deterministic ranking", async () => {
  const f = managedFixture();
  await f.discover("Shared");
  await f.discover("Mirror");
  const expected = await f.run(ranked);
  const original = fetch;
  const requests: string[] = [];
  vi.stubGlobal("fetch", async (input: string) => {
    if (input.includes("/drives/B/items/b:/") && requests.push(input) === 1)
      return Response.json({}, { status: 429, headers: { "Retry-After": "0" } });
    return original(input);
  });
  const result = await f.run(ranked);
  expect(requests).toEqual([expect.any(String), expect.any(String), requests[0]]);
  expect(requests[0]).not.toBe(requests[1]);
  expect(result.items).toEqual(expected.items);
  expect(result.continuation).toBeTruthy();
});

it("does not bypass failed pin preflight with an unmanaged live walk", async () => {
  const f = fixture(true, true, true);
  const original = fetch;
  const paths: string[] = [];
  vi.stubGlobal("fetch", async (input: string) => {
    paths.push(new URL(input).pathname);
    if (paths.length === 2) return Response.json({}, { status: 403 });
    return original(input);
  });
  expect(await f.run(ranked)).toMatchObject({ items: [], scan_complete: false,
    coverage: { terminal_reason: "catalog_unavailable" } });
  expect(paths).toHaveLength(2);
});

it.each(["403", "loss", "revoke"])("halts during pin preflight on %s", async fault => {
  const f = managedFixture();
  await f.discover("Shared");
  await f.discover("Mirror");
  const original = fetch;
  const paths: string[] = [];
  vi.stubGlobal("fetch", async (input: string) => {
    paths.push(new URL(input).pathname);
    if (input.includes(":/Shared:")) {
      if (fault === "403") return Response.json({}, { status: 403 });
      if (fault === "loss") instructions.clearSession(f.context.sessionId);
      if (fault === "revoke") f.root.agents["fixture-reader"].permissions.read = false;
    }
    return original(input);
  });
  const result = await f.run(ranked);
  expect(result.scan_complete).not.toBe(true);
  expect(result.items ?? []).toEqual([]);
  expect(paths).toEqual(["/v1.0/drives/A/items/a", "/v1.0/drives/A/items/a:/Shared:"]);
});

it("discards the first result and cursor if readiness expires on lookahead", async () => {
  const f = managedFixture();
  await f.discover("Shared");
  await f.discover("Mirror");
  const fetchFixture = fetch;
  let hits = 0;
  vi.stubGlobal("fetch", async (input: string) => {
    const response = await fetchFixture(input);
    if (decodeURIComponent(input).includes("/drives/B/items/b:/") && ++hits === 2)
      instructions.clearSession(f.context.sessionId);
    return response;
  });
  const result = await f.run(ranked);
  expect(hits).toBe(2);
  expect(result).toMatchObject({ items: [], scan_complete: false });
  expect(result.continuation).toBeUndefined();
});

it("stops after policy revocation on a trusted alias", async () => {
  const f = managedFixture();
  await f.discover("Shared");
  await f.discover("Mirror");
  f.revokeOnHit();
  expect(await f.run({ findAll: false })).toMatchObject({ ok: false });
});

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

it("recovers an expired confirmed checkpoint once within the same page budget", async () => {
  const f = fixture(true, false, true);
  provision(f, ["A"]);
  expect((await f.rpc("enable"))[1].status).toBe("preparing");
  expect(await f.run(ranked)).toMatchObject({ freshness: "catalog_snapshot" });
  vi.spyOn(Date, "now").mockReturnValue(Date.now() + 301000);
  const stale = (await f.rpc("status"))[1].catalog;
  expect(stale).toEqual({ state: "stale", freshness: "stale", lastSync: expect.any(Number) });
  f.restart();
  const original = globalThis.fetch;
  let expired = 0;
  vi.stubGlobal("fetch", (input: string, init?: RequestInit) => {
    if (input.endsWith("?token=done")) {
      expired++;
      return Response.json({}, { status: 410, headers: { Location: "https://example.invalid/" } });
    }
    return original(input, init);
  });
  expect(await f.run(ranked)).toMatchObject({ freshness: "catalog_snapshot", ranking_available: true });
  expect(expired).toBe(1);
  expect(f.deltaQueries).toEqual([expect.stringContaining("$select"), expect.stringContaining("$select")]);
  expect(f.calls.some(p => p.endsWith("/children"))).toBe(false);
});

it("does not bypass provider denial with a live walk", async () => {
  const f = fixture(true, false, true);
  provision(f, ["A"]);
  expect((await f.rpc("enable"))[1].status).toBe("preparing");
  const original = globalThis.fetch;
  vi.stubGlobal("fetch", (input: string, init?: RequestInit) =>
    input.includes("/delta?") ? Response.json({}, { status: 403 }) : original(input, init));
  expect(await f.run(ranked)).toMatchObject({ ranking_available: false, items: [],
    coverage: { status: "partial", terminal_reason: "catalog_unavailable" } });
  expect(f.calls.some(p => p.endsWith("/children"))).toBe(false);
});

it("rejects unsupported scope and denied setup without creating a catalog", async () => {
  const f = trustedLegacyFixture(false, true);
  f.root.path = "/";
  expect((await f.rpc("enable"))[1].reason).toBe("unsupported_scope");
  f.root.agents["fixture-reader"].permissions.read = false;
  expect((await f.rpc("enable"))[1].reason).toBe("access_denied");
  expect(readdirSync(f.stateDir)).toEqual([]);
  expect(f.calls).toEqual([]);
});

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

it.each([
  ["filename_exact", "MU\u0308LLER-007.txt"],
  ["filename_stem", "Müller-007"],
  ["filename_contains", "ller-007"],
])("uses installed %s only for a verified positive", async (mode, query) => {
  const { run, calls, move } = fixture(true, false, true);
  const params = { mode, query, findAll: false, fileExtension: "txt", limit: 1 };
  for (const cold of [true, false]) {
    calls.length = 0;
    const page = await run(params);
    expect(page).toMatchObject({ freshness: "catalog_snapshot", match_rule: mode,
      items: [{ id: "f0", relative_path: "Müller-007.txt" }], match_satisfied: true,
      scan_complete: false, truncated: false, coverage: { status: "partial", terminal_reason: "children_snapshot" } });
    expect(page.continuation).toBeUndefined();
    expect(calls.filter(p => p.endsWith("/children"))).toHaveLength(Number(cold));
    expect(calls.filter(p => p.includes(":/"))).toHaveLength(1);
    expect(calls).toHaveLength(cold ? 5 : 2);
  }
  expect(await run({ ...params, findAll: true })).toMatchObject({ freshness: "live_not_snapshot" });
  move();
  expect(await run(params)).toMatchObject({ freshness: "live_not_snapshot", items: [] });
});

it("supplements a ranked snapshot miss once, without searching a second alias", async () => {
  const f = fixture(true, true, true);
  expect(await f.run(ranked)).toMatchObject({ freshness: "catalog_snapshot" });
  f.files.push({ ...f.files[0], id: "new", name: "novel.txt" });
  f.calls.length = 0;
  const params = { ...ranked, query: "absent", variants: ["novel.txt"] };
  const page = await f.run(params);
  expect(page).toMatchObject({ verification: "live_metadata", freshness: "live_not_snapshot",
    match_satisfied: true, scan_complete: false, items: [{ id: "new", relative_path: "Shared/novel.txt" }] });
  expect(f.calls.filter(p => p.endsWith("/children"))).toEqual(["/drives/A/items/a/children", "/drives/B/items/b/children"]);
  expect(page.continuation).toBeTruthy();
  expect(await f.run({ ...params, continuation: page.continuation })).toMatchObject({
    items: [], match_satisfied: true, scan_complete: false, truncated: false });
});

it("resumes a throttled live hit without bypassing Retry-After or exposing its metadata", async () => {
  const f = fixture(false);
  const original = fetch;
  let attempts = 0;
  vi.stubGlobal("fetch", async (input: string) => {
    if (input.includes(":/") && ++attempts === 1)
      return Response.json({}, { status: 429, headers: { "Retry-After": "120" } });
    return original(input);
  });
  const first = await f.run(ranked);
  expect(first).toMatchObject({ items: [], continuation_reason: "provider_throttled",
    match_satisfied: false, scan_complete: false });
  expect(first.retry_after_ms).toBeGreaterThan(0);
  const calls = f.calls.length;
  const next = await f.run({ ...ranked, continuation: first.continuation });
  expect(next).toMatchObject({ items: [], continuation_reason: "provider_throttled" });
  expect(f.calls).toHaveLength(calls);
  expect(attempts).toBe(1);
});

it("rejects a changed live page before returning a stale offset", async () => {
  const f = fixture(false);
  const page = await f.run(ranked);
  expect(page.continuation).toBeTruthy();
  f.files.reverse();
  expect(await f.run({ ...ranked, continuation: page.continuation })).toMatchObject({ ok: false });
});

it("discards live results when a grant is revoked during verification", async () => {
  const f = fixture(false);
  f.revokeOnHit();
  const result = await f.run(ranked);
  expect(result.ok).toBe(false);
  expect(JSON.stringify(result)).not.toContain("Müller");
});

it("finds a post-snapshot addition live and checks the grant again on indexed hits", async () => {
  const { run, files, revokeOnHit } = fixture(true, false, true);
  const params = { findAll: false };
  expect(await run(params)).toMatchObject({ freshness: "catalog_snapshot" });
  files.push({ ...files[0], id: "new", name: "new.txt" });
  expect(await run({ ...params, query: "new.txt" })).toMatchObject({
    freshness: "live_not_snapshot", items: [{ id: "new" }] });
  revokeOnHit();
  expect(await run(params)).toMatchObject({ ok: false });
});

it("pages every filtered literal match and binds the cursor to filters", async () => {
  const f = fixture(true, true, true);
  const params = { findAll: false, mode: "filename_contains", query: "Müller-", relativePath: "Shared",
    fileExtension: "txt", directOnly: true, modifiedAfter: "2026-03-01T00:00:00Z",
    modifiedBefore: "2026-03-02T00:00:00Z", limit: 1 };
  let page = await f.run(params);
  expect(page.continuation).toBeTruthy();
  expect(await f.run({ ...params, fileExtension: "csv", continuation: page.continuation })).toMatchObject({ ok: false });
  const ids = [];
  for (let i = 0; i < 3; i++) {
    expect(page).toMatchObject({ freshness: "catalog_snapshot", scan_complete: false,
      items: [{ relative_path: expect.stringMatching(/^Shared\//) }] });
    ids.push(page.items[0].id);
    if (!page.continuation) break;
    page = await f.run({ ...params, continuation: page.continuation });
  }
  expect(ids.sort()).toEqual(["f0", "f5", "f7"]);
  expect(page.continuation).toBeUndefined();
  expect(await f.run({ ...params, findAll: true, limit: 10 })).toMatchObject({
    freshness: "live_not_snapshot", scan_complete: true, items: [{ id: "f0" }, { id: "f5" }, { id: "f7" }] });
});

it("keeps installed exact hits partial on confirmed Delta and live when disabled", async () => {
  const f = fixture(true, false, true);
  provision(f, ["A"]);
  const params = { findAll: false, mode: "filename_exact" };
  expect(await f.run(params)).toMatchObject({ freshness: "catalog_snapshot", scan_complete: false,
    coverage: { terminal_reason: "filename_snapshot" }, items: [{ id: "f0" }] });
  expect(f.deltaQueries).toHaveLength(1);
  expect(await fixture(false, false, true).run(params)).toMatchObject({
    freshness: "live_not_snapshot", items: [{ id: "f0" }] });
});

it("isolates installed trusted direct searches and rechecks cached hits live", async () => {
  const f = managedFixture();
  await f.discover("Shared");
  await f.discover("Mirror");
  await f.discover("Local");
  const parentReference = { driveId: "A", id: "local" };
  const hit = { ...f.files[0], parentReference };
  const local = { ...f.edges[0], id: "local", name: "Local", remoteItem: undefined };
  const child = { ...local, id: "child", name: "Unacknowledged", parentReference };
  const original = fetch;
  const lists: string[] = [];
  vi.stubGlobal("fetch", async (input: string) => {
    const path = decodeURIComponent(new URL(input).pathname.slice("/v1.0".length));
    if (path.endsWith("/children")) lists.push(path);
    if (path === "/drives/A/items/a:/Local:" || path === "/drives/A/items/local") return Response.json(local);
    if (path === "/drives/A/items/local/children") return Response.json({ value: [hit, child] });
    if (path === "/drives/A/items/local:/" + hit.name + ":") return Response.json(hit);
    return original(input);
  });
  const params = { findAll: false, mode: "filename_exact", relativePath: "Local", directOnly: true };
  expect(await f.run(params)).toMatchObject({ freshness: "catalog_snapshot",
    items: [{ id: hit.id, relative_path: "Local/" + hit.name, verification: "live_metadata" }] });
  hit.eTag = "changed";
  expect(await f.run(params)).toMatchObject({ items: [], scan_complete: false });
  expect(lists).toEqual(["/drives/A/items/local/children"]);
});

it("does not restart a blocked nested deterministic round as live recursion", async () => {
  const f = managedFixture();
  await f.discover("Shared/Nested");
  await f.discover("Mirror");
  Object.assign(f.files[0], { file: undefined, folder: {}, name: "Nested" });
  expect(await f.run({ findAll: false, mode: "filename_exact" })).toMatchObject({
    items: [], coverage: { terminal_reason: "catalog_unavailable" } });
  expect(f.calls.filter(p => p === "/drives/B/items/b/children")).toHaveLength(1);
  expect(f.calls.some(p => p.includes("Nested") || p.includes("/f0/children"))).toBe(false);
});

it.each([false, true])("discards a deterministic page on changed lookahead (resume=%s)", async resume => {
  const f = managedFixture();
  await f.discover("Shared");
  await f.discover("Mirror");
  const params = { findAll: false, mode: "filename_contains", query: "Müller-", relativePath: "Shared",
    fileExtension: "txt", limit: 1 };
  // Sorted matches: 007.txt, 008.txt, 7.txt. Change only the next unseen file.
  const first = await f.run(params);
  expect(first).toMatchObject({ freshness: "catalog_snapshot", items: [{ id: "f0" }] });
  expect(first.continuation).toBeTruthy();
  const next = resume ? f.files[5] : f.files[7];
  next.eTag = "changed";
  f.calls.length = 0;
  const page = await f.run(resume ? { ...params, continuation: first.continuation } : params);
  expect(f.calls.filter(p => p.startsWith("/drives/B/items/b:/"))).toEqual([
    "/drives/B/items/b:/" + f.files[resume ? 7 : 0].name + ":",
    "/drives/B/items/b:/" + next.name + ":",
  ]);
  expect(page).toMatchObject({ items: [], truncated: false, scan_complete: false, match_satisfied: resume,
    coverage: { terminal_reason: resume ? "catalog_changed" : "catalog_unavailable" } });
  expect(page.continuation).toBeUndefined();
  expect(f.calls.some(p => p.endsWith("/children"))).toBe(false);
});

it("blocks a concurrent managed literal search without recursive fallback and releases the lock", async () => {
  const f = managedFixture();
  await f.discover("Shared");
  await f.discover("Mirror");
  const params = { findAll: false, mode: "filename_exact", relativePath: "Shared" };
  const original = fetch;
  const contenders: unknown[] = [];
  const duringLock: string[] = [];
  let entered = false;
  // Hold the owner inside live verification until the competing alias finishes.
  vi.stubGlobal("fetch", async (input: string) => {
    if (!entered && decodeURIComponent(input).includes("/drives/B/items/b:/")) {
      entered = true;
      const start = f.calls.length;
      contenders.push(await f.run({ ...params, relativePath: "Mirror" }));
      duringLock.push(...f.calls.slice(start));
    }
    return original(input);
  });
  expect(await f.run(params)).toMatchObject({ freshness: "catalog_snapshot", items: [{ id: "f0" }] });
  expect(contenders).toMatchObject([{ items: [], truncated: false, scan_complete: false,
    match_satisfied: false, coverage: { terminal_reason: "catalog_unavailable" } }]);
  expect(contenders[0]).not.toHaveProperty("continuation");
  expect(duringLock).toEqual([]);
  expect(await f.run({ ...params, relativePath: "Mirror" })).toMatchObject({
    freshness: "catalog_snapshot", items: [{ relative_path: "Mirror/Müller-007.txt" }] });
});

it("requires both managed aliases for deterministic lookup and resume", async () => {
  const f = managedFixture();
  const params = { findAll: false, mode: "filename_stem", query: "Müller-007", relativePath: "Shared", limit: 1 };
  await f.discover("Shared");
  expect(await f.run(params)).toMatchObject({ items: [], coverage: { terminal_reason: "catalog_unavailable" } });
  expect(f.calls).toEqual([]);
  await f.discover("Mirror");
  const page = await f.run(params);
  expect(page).toMatchObject({ freshness: "catalog_snapshot", items: [{ id: "f6" }] });
  expect(page.continuation).toBeTruthy();
  expect(f.deltaQueries).toEqual([]);
  instructions.clearSession(f.context.sessionId);
  await f.discover("Shared");
  f.calls.length = 0;
  expect(await f.run({ ...params, continuation: page.continuation })).toMatchObject({
    items: [], coverage: { terminal_reason: "catalog_changed" } });
  expect(f.calls).toEqual([]);
  vi.spyOn(Date, "now").mockReturnValue(Date.now() + ONEDRIVE_AGENTS_CONTENT_MAX_AGE_MS + 1);
  expect(await f.run(params)).toMatchObject({ ok: false });
  expect(f.calls).toEqual(["/drives/A/items/a:/AGENTS.md:"]);
});

it("never walks recursively after a managed deterministic miss or loss of readiness", async () => {
  const f = managedFixture();
  await f.discover("Shared");
  await f.discover("Mirror");
  const params = { findAll: false, mode: "filename_exact" };
  expect(await f.run(params)).toMatchObject({ freshness: "catalog_snapshot", items: [{ id: "f0" }] });
  f.calls.length = 0;
  const blocked = { items: [], scan_complete: false, coverage: { terminal_reason: "catalog_unavailable" } };
  expect(await f.run({ ...params, query: "missing.txt" })).toMatchObject(blocked);
  const original = fetch;
  vi.stubGlobal("fetch", async (input: string) => {
    const response = await original(input);
    if (decodeURIComponent(input).includes("/drives/B/items/b:/")) instructions.clearSession(f.context.sessionId);
    return response;
  });
  expect(await f.run(params)).toMatchObject(blocked);
  expect(f.calls.some(p => p.endsWith("/children"))).toBe(false);
});

it("retains the original installed key and refuses unsafe or incomplete state", () => {
  const { binding } = fixture(true, false, true);
  const scope = { stateDir: join(binding.directory, ".."), account: binding.account, root: binding.root, agent: binding.agent };
  const sibling = binding.directory + ".key";
  expect(storage(scope, "enable")).toEqual({ status: "enabled", protection: "private-key" });
  chmodSync(sibling, 0o644);
  expect(storage(scope, "enable")).toEqual({ status: "unavailable" });
  expect(readFileSync(sibling).equals(binding.key)).toBe(true);
  chmodSync(sibling, 0o600);
  rmSync(binding.directory, { recursive: true });
  expect(storage(scope, "enable")).toEqual({ status: "unavailable" });
  expect(tpm).not.toHaveBeenCalled();
  expect(storage(scope, "purge")).toEqual({ status: "disabled" });
});

it("chooses private protection only on first setup when TPM verification fails", () => {
  const { binding } = fixture(false, false, true);
  const scope = { stateDir: binding.directory, account: binding.account, root: binding.root, agent: binding.agent };
  chmodSync(scope.stateDir, 0o755);
  expect(storage(scope, "enable")).toEqual({ status: "unavailable" });
  expect(tpm).not.toHaveBeenCalled();
  chmodSync(scope.stateDir, 0o700);
  tpm.mockImplementation(action => Buffer.alloc(action === "encrypt" ? 64 : 32));
  expect(storage(scope, "enable")).toEqual({ status: "enabled", protection: "private-key" });
  expect(tpm).toHaveBeenCalledTimes(2);
  expect(storage(scope, "purge")).toEqual({ status: "disabled" });
});

it.each(["private-key", "system-bound"])("provisions %s for read-only search and fails closed on loss", async protection => {
  const { binding, calls, run, restart, root } = fixture(false, false, true);
  const scope = { stateDir: binding.directory, account: binding.account, root: binding.root, agent: binding.agent };
  let key: Buffer | undefined;
  if (protection === "system-bound") tpm.mockImplementation((action, _, input) => {
    if (action === "decrypt") return key;
    key = input;
    return Buffer.alloc(64, 9);
  });
  const enabled = { status: "enabled", protection };
  expect(storage(scope, "status")).toEqual({ status: "disabled" });
  expect(storage(scope, "enable")).toEqual(enabled);
  expect(storage({ ...scope, agent: "other" }, "status")).toEqual({ status: "disabled" });
  expect(await run(ranked)).toMatchObject({ freshness: "catalog_snapshot" });
  calls.length = 0;
  restart();
  expect(storage(scope, "enable")).toEqual(enabled);
  expect(await run(ranked)).toMatchObject({ freshness: "catalog_snapshot" });
  expect(calls.some(p => p.endsWith("/children"))).toBe(false);
  root.agents["fixture-reader"].permissions.read = false;
  expect(await run(ranked)).toMatchObject({ ok: false });
  root.agents["fixture-reader"].permissions.read = true;
  const siblings = () => readdirSync(scope.stateDir).filter(name => name.startsWith("onedrive-catalog-"));
  const raw = () => siblings().find(name => name.endsWith(".key"));
  if (key) tpm.mockReset();
  else rmSync(join(scope.stateDir, raw()!));
  expect(storage(scope, "enable")).toEqual({ status: "unavailable" });
  expect(await run(ranked)).toMatchObject({ ranking_scope: "children_page", freshness: "live_not_snapshot" });
  expect(raw()).toBeUndefined();
  if (key) {
    const wrapped = join(scope.stateDir, siblings().find(name => name.endsWith(".tpm2"))!);
    rmSync(wrapped);
    writeFileSync(wrapped.slice(0, -5) + ".key", key, { mode: 0o600 });
    expect(storage(scope, "enable")).toEqual({ status: "unavailable" });
    expect(await run(ranked)).toMatchObject({ freshness: "live_not_snapshot" });
  }
  expect(storage(scope, "purge")).toEqual({ status: "disabled" });
  expect(siblings()).toEqual([]);
  expect(await run()).toMatchObject({ freshness: "live_not_snapshot" });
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
    coverage: { status: "partial", terminal_reason: "live_page_ranking" } });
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
    const { run } = fixture(true, false, true, { label });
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
  const { run } = fixture(true, false, true, { label: "legacy_root", storageAccount: "legacy" });
  expect(await run(ranked)).toMatchObject({ freshness: "live_not_snapshot" });
  expect(await run({ ...ranked, accountId: "legacy" })).toMatchObject({ freshness: "catalog_snapshot" });
});

it("keeps a provisioned legacy dynamic drive root out of the catalog", async () => {
  const { run } = fixture(true, false, true, { label: "legacy_root", unpinned: true });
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
  expect(await run(ranked)).toMatchObject({ ranking_scope: "children_page", freshness: "live_not_snapshot" });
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

it("refreshes near expiry for new discovery only, preserving the existing cursor", async () => {
  const state = fixture(true, false, true);
  provision(state, ["A"]);
  const { run, deltaQueries } = state;
  const now = Date.now();
  const clock = vi.spyOn(Date, "now").mockReturnValue(now);
  const params = { findAll: false, query: "txt", variants: ["csv"], limit: 1 };
  const page = await run(params);
  expect(page.continuation).toBeTruthy();
  expect(deltaQueries).toHaveLength(1);
  clock.mockReturnValue(now + 284_999);
  expect((await run(params)).ranking_available).toBe(true);
  expect(deltaQueries).toHaveLength(1);
  clock.mockReturnValue(now + 285_000);
  const next = await run({ ...params, continuation: page.continuation });
  expect(next.freshness).toBe("catalog_snapshot");
  expect(next.items).toHaveLength(1);
  expect(deltaQueries).toHaveLength(1);
  expect((await run(params)).ranking_available).toBe(true);
  expect(deltaQueries.slice(1)).toEqual(["?token=done"]);
});

it("routes explicit auto with variants and multiple extensions through one installed lookup", async () => {
  const f = fixture(true, false, true);
  const params = { mode: "auto", findAll: false, query: "Müller", variants: ["Mueller"],
    fileExtensions: ["TXT","csv"], sortBy: "modified_desc", limit: 2 };
  const page = await f.run(params);
  expect(page).toMatchObject({ ok: true, document_date_verified: false,
    ordering_scope: "catalog_snapshot", items: [expect.objectContaining({requires_content_verification:true}), expect.anything()] });
  expect(page.continuation).toBeTruthy();
  expect(await f.run({...params, fileExtensions: ["pdf"], continuation: page.continuation})).toMatchObject({ok:false});
});
it("rejects conflicting discovery parameters before fetching", async () => {
  const f = fixture(true, false, true);
  for (const extra of [{fileExtensions:[]},{fileExtensions:["pdf"],fileExtension:"jpg"},
    {strategy:"latest_candidates", includeRecentUnmatched:true}, {includeRecentUnmatched:true}, {findAll:true}]) {
    expect(await f.run({mode:"auto",findAll:false,...extra})).toMatchObject({ok:false});
  }
  expect(f.calls).toEqual([]);
});

it("returns a generic December image without treating late uploads as document evidence", async () => {
  const f = fixture(true, true, true);
  const documents = ["Parking October.pdf","Garage November.JPG","IMG_4837.jpg","scan.pdf","unrelated.png","ignore.txt"];
  f.files.splice(documents.length);
  f.files.forEach((v,i) => Object.assign(v, {name:documents[i],lastModifiedDateTime:
    new Date(Date.UTC(2026,11,[1,2,12,15,3,18][i])).toISOString()}));
  const args = { findAll:false, mode:"auto", relativePath:"Shared", query:"parking", variants:["garage"],
    strategy:"latest_candidates", fileExtensions:["pdf","jpg","png"], includeRecentUnmatched:true, limit:4 };
  const page = await f.run(args);
  expect(page).toMatchObject({ok:true, document_date_verified:false,
    groups:{matches:[0,1],recent_unmatched:[2,3]}, items:[
      {id:"f1"},{id:"f0"},{id:"f3",match_type:"recent_unmatched"},{id:"f2",relative_path:"Shared/IMG_4837.jpg"}]});
  expect(f.calls.some(call => call.includes("/content"))).toBe(false);
  expect(await f.run({...args,continuation:page.continuation})).toMatchObject({items:[{id:"f4"}],match_satisfied:false});
});

it("requires both aliases and separates direct from recursive managed snapshots", async () => {
  const f = managedFixture();
  const params = { findAll: false, mode: "filename_exact", relativePath: "Shared", directOnly: true };
  await f.discover("Shared");
  expect(await f.run(params)).toMatchObject({ items: [], coverage: { terminal_reason: "catalog_unavailable" } });
  expect(f.calls).toEqual([]);
  await f.discover("Mirror");
  expect(await f.run(params)).toMatchObject({ freshness: "catalog_snapshot", items: [{ id: "f0" }] });
  expect(f.calls.filter(p => p.endsWith("/children"))).toEqual(["/drives/B/items/b/children"]);
  f.calls.length = 0;
  expect(await f.run({ ...params, directOnly: false })).toMatchObject({ freshness: "catalog_snapshot", items: [{ id: "f0" }] });
  expect(f.calls).toContain("/drives/A/items/a/children");
  expect(f.deltaQueries).toEqual([]);
});

it.each([false,true])("indexes before first search, respects opt-out and restart (legacy=%s)", async legacy => {
  vi.useFakeTimers();
  const f = fixture(false,false,true,legacy ? {label:"library",policyOnly:true} : undefined,true);
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(5000);
    expect(f.calls.some(p=>p.endsWith("/children"))).toBe(true);
    expect((await f.rpc("status"))[1]).toMatchObject({status:"ready",catalog:{files:8}});
    f.calls.length = 0;
    expect(await f.run({mode:"filename_ranked",findAll:false,limit:1})).toMatchObject({ranking_available:true});
    expect(f.calls.some(p=>p.endsWith("/children"))).toBe(false);
    expect((await f.rpc("disable"))[1].status).toBe("disabled");
    await f.service().stop();
    f.restart();
    f.calls.length = 0;
    f.service().start();
    await vi.advanceTimersByTimeAsync(6000);
    expect(f.calls).toEqual([]);
    expect((await f.rpc("enable"))[1].status).toBe("preparing");
    await vi.advanceTimersByTimeAsync(5000);
    expect((await f.rpc("status"))[1].status).toBe("ready");
  } finally { await f.service()?.stop(); vi.useRealTimers(); }
});

it("reports live verification failure rather than a ready worker or a definitive miss", async () => {
  vi.useFakeTimers();
  const f = fixture(false, false, true, undefined, true);
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(5000);
    expect((await f.rpc("status"))[1].catalog.state).toBe("ready");
    f.move();
    expect(await f.run(ranked)).toMatchObject({
      items: [], ranking_available: false, scan_complete: false,
      coverage: { status: "partial", terminal_reason: "catalog_unavailable", catalog_reason: "verification_failed" },
    });
  } finally { await f.service().stop(); vi.useRealTimers(); }
});

it("retains the last good sync during refresh and failure only within the revision", async () => {
  vi.useFakeTimers();
  const f = fixture(false, false, true, undefined, true);
  const original = globalThis.fetch;
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(5000);
    const { lastSync } = (await f.rpc("status"))[1].catalog;
    expect(lastSync).toEqual(expect.any(Number));
    globalThis.fetch = async () => {
      await new Promise(resolve => setTimeout(resolve, 2000));
      return Response.json({}, { status: 400 });
    };
    await vi.advanceTimersByTimeAsync(56500);
    expect((await f.rpc("status"))[1].catalog).toEqual({ state: "refreshing", lastSync });
    await vi.advanceTimersByTimeAsync(2000);
    expect((await f.rpc("status"))[1].catalog).toMatchObject({ state: "failed", lastSync });
    f.root.item_id = "replacement";
    expect((await f.rpc("status"))[1].catalog).toEqual({ state: "queued" });
  } finally { globalThis.fetch = original; await f.service().stop(); vi.useRealTimers(); }
});

it("builds a trusted tree unattended and checks four parents before disclosure", async () => {
  vi.useFakeTimers();
  const f = fixture(false,false,true,{label:"library",policyOnly:true},true);
  delete f.root.shortcut_bindings;
  f.root.agents_instructions="trusted";
  const folders = f.files.slice(0,4).map((file,i)=>({...file,id:"dir"+i,name:"Folder"+i,file:undefined,folder:{}}));
  const rows = folders.map((dir,i)=>({...f.files[i],name:"report"+i+".txt",parentReference:{driveId:"A",id:dir.id}}));
  const base="/drives/A/items/a";
  const visited = new Set<string>();
  vi.stubGlobal("fetch",async (input:string)=>{
    const path=decodeURIComponent(new URL(input).pathname.slice(5));
    if (path===base) return Response.json({...folders[0],id:"a",name:"Documents"});
    if (path===base+"/children") return Response.json({value:folders});
    for (const [i,d] of folders.entries()) {
      if (path===base+":/"+d.name+":") return Response.json(d);
      if (path==="/drives/A/items/"+d.id+"/children") {visited.add(d.id);return Response.json({value:[rows[i]]});}
      if (path===base+":/"+d.name+"/"+rows[i].name+":" || path==="/drives/A/items/"+d.id+":/"+rows[i].name+":") return Response.json(rows[i]);
    }
    if (path.endsWith("AGENTS.md:") || path.endsWith("AGENTS.md:/content")) return Response.json({error:{code:"itemNotFound"}},{status:404});
    throw Error("unexpected request "+path);
  });
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(8000);
    expect(visited.size).toBe(4);
    expect((await f.rpc("status"))[1]).toMatchObject({status:"ready",catalog:{files:4}});
    const params={...f.context,rootLabel:f.root.label,rootPin:JSON.stringify(["A","a"]),load:async()=>null};
    await instructions.discover({...params,relativeDirectory:""});
    const result=await f.run({query:"report",mode:"filename_ranked",findAll:false,limit:5});
    expect(result.freshness).toBe("catalog_snapshot");
    expect(result.items).toHaveLength(4);
  } finally {await f.service().stop();vi.useRealTimers();}
});

it("reports expired unattended builds as stale, not failed or rankable", async () => {
  vi.useFakeTimers();
  const f = fixture(false, false, true, {label:"library",policyOnly:true}, true);
  delete f.root.shortcut_bindings;
  f.root.agents_instructions = "trusted";
  try {
    const original = globalThis.fetch;
    let advanced = false;
    globalThis.fetch = async (...args) => {
      const response = await original(...args);
      if (!advanced && String(args[0]).includes("/children")) {
        advanced = true;
        vi.setSystemTime(Date.now() + 301000);
      }
      return response;
    };
    try {
      f.service().start();
      await vi.advanceTimersByTimeAsync(1700);
      expect(advanced).toBe(true);
      expect((await f.rpc("status"))[1]).toMatchObject({ status: "degraded", catalog: { state: "stale" } });
      await instructions.discover({...f.context,rootLabel:f.root.label,rootPin:JSON.stringify(["A","a"]),load:async()=>null,relativeDirectory:""});
      expect((await f.run({mode:"filename_ranked",findAll:false,limit:1}))).toMatchObject({ranking_available:false,items:[],coverage:{catalog_reason:"stale"}});
    } finally { globalThis.fetch = original; }
  } finally { await f.service()?.stop(); vi.useRealTimers(); }
});

it("reports an explicit maintenance denial without exposing provider text", async () => {
  vi.useFakeTimers();
  const f = fixture(false, false, true, undefined, true);
  const original = globalThis.fetch;
  try {
    globalThis.fetch = async (...args) => String(args[0]).includes("/children")
      ? Response.json({ error: { code: "accessDenied", message: "private-fixture" } }, { status: 403 })
      : original(...args);
    f.service().start();
    await vi.advanceTimersByTimeAsync(1700);
    const status = (await f.rpc("status"))[1];
    expect(status).toMatchObject({ status: "degraded", catalog: { state: "policy-blocked" } });
    expect(JSON.stringify(status)).not.toContain("private-fixture");
  } finally { globalThis.fetch = original; await f.service()?.stop(); vi.useRealTimers(); }
});

it("keeps earlier local files across fresh maintenance slices", async () => {
  vi.useFakeTimers();
  const f = fixture(false, false, true, {label:"library",policyOnly:true}, true);
  delete f.root.shortcut_bindings;
  f.root.agents_instructions = "trusted";
  const original = globalThis.fetch;
  let pages = 0;
  try {
    globalThis.fetch = async (...args) => {
      const url = new URL(String(args[0]));
      if (!url.pathname.endsWith("/children")) return original(...args);
      pages++;
      if (pages > 1 && url.searchParams.get("$skiptoken") !== "page"+pages) throw Error("wrong cursor");
      return Response.json({value: pages === 1 ? [f.files[0]] : pages === 17 ? [f.files[1]] : [],
        ...(pages < 33 ? {"@odata.nextLink":url.origin+url.pathname+"?$skiptoken=page"+(pages+1)} : {})});
    };
    f.service().start();
    await vi.advanceTimersByTimeAsync(1500);
    expect(pages).toBe(16);
    expect((await f.rpc("status"))[1]).toMatchObject({status:"ready",catalog:{complete:false,continuing:true}});
    await instructions.discover({...f.context,rootLabel:f.root.label,rootPin:JSON.stringify(["A","a"]),load:async()=>null,relativeDirectory:""});
    const hit=await f.run({query:f.files[0].name,mode:"filename_ranked",findAll:false,limit:1});
    expect(hit).toMatchObject({freshness:"catalog_snapshot",scan_complete:false,items:[{id:f.files[0].id}]});
    expect(pages).toBe(16);
    await vi.advanceTimersByTimeAsync(1000);
    expect(pages).toBe(32);
    expect((await f.rpc("status"))[1].catalog).toMatchObject({complete:false,continuing:true,files:2});
    const again=await f.run({query:f.files[0].name,mode:"filename_ranked",findAll:false,limit:1});
    expect(again).toMatchObject({freshness:"catalog_snapshot",scan_complete:false,items:[{id:f.files[0].id}]});
  } finally { globalThis.fetch=original; await f.service()?.stop(); vi.useRealTimers(); }
});
it("excludes expired local files when a new maintenance slice observes only B", async () => {
  vi.useFakeTimers();
  const f = fixture(false, false, true, {label:"library",policyOnly:true}, true);
  delete f.root.shortcut_bindings;
  f.root.agents_instructions = "trusted";
  const original = globalThis.fetch;
  let pages = 0;
  try {
    globalThis.fetch = async (...args) => {
      const url = new URL(String(args[0]));
      if (!url.pathname.endsWith("/children")) return original(...args);
      pages++;
      if (pages > 1 && url.searchParams.get("$skiptoken") !== "page"+pages) throw Error("wrong cursor");
      return Response.json({value: pages === 1 ? [f.files[0]] : pages === 17 ? [f.files[1]] : [],
        ...(pages < 33 ? {"@odata.nextLink":url.origin+url.pathname+"?$skiptoken=page"+(pages+1)} : {})});
    };
    f.service().start();
    await vi.advanceTimersByTimeAsync(1500);
    expect(pages).toBe(16);
    expect((await f.rpc("status"))[1]).toMatchObject({status:"ready",catalog:{complete:false,continuing:true}});
    await instructions.discover({...f.context,rootLabel:f.root.label,rootPin:JSON.stringify(["A","a"]),load:async()=>null,relativeDirectory:""});
    const hit=await f.run({query:f.files[0].name,mode:"filename_ranked",findAll:false,limit:1});
    expect(hit).toMatchObject({freshness:"catalog_snapshot",scan_complete:false,items:[{id:f.files[0].id}]});
    expect(pages).toBe(16);
    vi.setSystemTime(Date.now() + 301_000);
    await vi.advanceTimersByTimeAsync(1000);
    expect(pages).toBe(32);
    expect((await f.rpc("status"))[1].catalog).toMatchObject({complete:false,continuing:true,files:1});
    const again=await f.run({query:f.files[1].name,mode:"filename_ranked",findAll:false,limit:1});
    expect(again).toMatchObject({freshness:"catalog_snapshot",scan_complete:false,items:[{id:f.files[1].id}]});
  } finally { globalThis.fetch=original; await f.service()?.stop(); vi.useRealTimers(); }
});

it("ranks a fresh partial children slice before completion and resumes past five minutes", async () => {
  vi.useFakeTimers();
  const f = fixture(false, false, true, {label:"library",policyOnly:true}, true);
  delete f.root.shortcut_bindings;
  f.root.agents_instructions = "trusted";
  const original = globalThis.fetch;
  let pages = 0;
  try {
    globalThis.fetch = async (...args) => {
      const url = new URL(String(args[0]));
      if (!url.pathname.endsWith("/children")) return original(...args);
      pages++;
      if (pages > 1 && url.searchParams.get("$skiptoken") !== "page"+pages) throw Error("wrong cursor");
      return Response.json({value: pages === 1 || pages === 17 ? [f.files[0]] : [],
        ...(pages < 17 ? {"@odata.nextLink":url.origin+url.pathname+"?$skiptoken=page"+(pages+1)} : {})});
    };
    f.service().start();
    await vi.advanceTimersByTimeAsync(1500);
    expect(pages).toBe(16);
    expect((await f.rpc("status"))[1]).toMatchObject({status:"ready",catalog:{complete:false,continuing:true}});
    await instructions.discover({...f.context,rootLabel:f.root.label,rootPin:JSON.stringify(["A","a"]),load:async()=>null,relativeDirectory:""});
    const hit=await f.run({query:f.files[0].name,mode:"filename_ranked",findAll:false,limit:1});
    expect(hit).toMatchObject({freshness:"catalog_snapshot",scan_complete:false,items:[{id:f.files[0].id}]});
    expect(pages).toBe(16);
    await f.service().stop();
    vi.setSystemTime(Date.now()+301000);
    f.restart();
    f.service().start();
    await vi.advanceTimersByTimeAsync(1500);
    expect(pages).toBe(17);
    expect((await f.rpc("status"))[1]).toMatchObject({status:"ready",catalog:{complete:false,files:1}});
  } finally { globalThis.fetch=original; await f.service()?.stop(); vi.useRealTimers(); }
});

it("reports an expired pending checkpoint with no recent files as stale", async () => {
  vi.useFakeTimers();
  const f = fixture(false, false, true, undefined, true);
  let pages = 0;
  const original = globalThis.fetch;
  try {
    globalThis.fetch = async (...args) => {
      const url = new URL(String(args[0]));
      if (!url.pathname.endsWith("/children")) return original(...args);
      if (++pages === 2) vi.setSystemTime(Date.now()+301000);
      return Response.json({value:[], "@odata.nextLink":url.origin+url.pathname+"?$skiptoken=p"+pages});
    };
    f.service().start();
    await vi.advanceTimersByTimeAsync(1500);
    expect(pages).toBe(16);
    expect((await f.rpc("status"))[1]).toMatchObject({status:"degraded",catalog:{state:"stale"}});
    await vi.advanceTimersByTimeAsync(1000);
    expect(pages).toBe(32);
  } finally { globalThis.fetch=original; await f.service()?.stop(); vi.useRealTimers(); }
});

it.each([[500, "request"], [200, "page"]] as const)("limits maintenance diagnostics to a safe stage for HTTP %i", async (code, stage) => {
  vi.useFakeTimers();
  const f = fixture(false, false, true, undefined, true);
  const original = globalThis.fetch;
  try {
    globalThis.fetch = async (...args) => String(args[0]).includes("/children")
      ? Response.json({ error: "private-fixture" }, { status: code })
      : original(...args);
    f.service().start();
    await vi.advanceTimersByTimeAsync(1700);
    const status = (await f.rpc("status"))[1];
    expect(status.catalog).toEqual({state: "failed", stage});
    expect(JSON.stringify(status)).not.toContain("private-fixture");
  } finally { globalThis.fetch = original; await f.service()?.stop(); vi.useRealTimers(); }
});

it("yields slow maintenance at a saved page and resumes without another search", async () => {
  vi.useFakeTimers();
  const f = fixture(false, false, true, {label:"library",policyOnly:true}, true);
  delete f.root.shortcut_bindings;
  f.root.agents_instructions = "trusted";
  const original = globalThis.fetch;
  const clock = vi.spyOn(performance, "now").mockReturnValue(0);
  const pages: (string | null)[] = [];
  try {
    globalThis.fetch = async (...args) => {
      const url = new URL(String(args[0]));
      if (!url.pathname.endsWith("/children")) return original(...args);
      pages.push(url.searchParams.get("$skiptoken"));
      clock.mockReturnValue(20000);
      return Response.json(pages.length === 1
        ? {value:[f.files[0]], "@odata.nextLink":url.origin+url.pathname+"?$skiptoken=next"}
        : {value:[]});
    };
    f.service().start();
    await vi.advanceTimersByTimeAsync(1500);
    expect(pages).toEqual([null]);
    expect((await f.rpc("status"))[1]).toMatchObject({status:"ready",catalog:{continuing:true}});
    await vi.advanceTimersByTimeAsync(1100);
    expect(pages).toEqual([null,"next"]);
    expect((await f.rpc("status"))[1]).toMatchObject({status:"ready",catalog:{files:1}});
  } finally { globalThis.fetch=original; await f.service()?.stop(); clock.mockRestore(); vi.useRealTimers(); }
});

it("retains only the verified ranked prefix and releases the busy lock on timeout", async () => {
  const f = fixture(true, false, true);
  Object.assign(f.config, { requestTimeoutMs: 1000 });
  const params = { findAll: false, mode: "filename_ranked", query: "txt", limit: 3 };
  const normal = await f.run(params);
  expect(normal.items).toHaveLength(3);
  const original = fetch;
  const slow = normal.items[2].relative_path;
  let entered!: () => void;
  const held = new Promise<void>(resolve => { entered = resolve; });
  vi.stubGlobal("fetch", async (input: string, init: RequestInit) => {
    if (!decodeURIComponent(input).includes(":/" + slow + ":")) return original(input, init);
    entered();
    return new Promise<Response>((_, reject) => {
      const signal = init.signal!;
      signal.addEventListener("abort", () => reject(signal.reason), { once: true });
    });
  });
  const owner = f.run(params);
  await held;
  expect(await f.run(params)).toMatchObject({items: [], coverage: {catalog_reason: "busy"}});
  const result = await owner;
  expect(result).toMatchObject({scan_complete: false, coverage: {status: "partial", terminal_reason: "verification_timeout"}});
  expect(result.items).toEqual(normal.items.slice(0,2));
  expect(result.continuation).toBeUndefined();
  vi.stubGlobal("fetch", original);
  expect((await f.run(params)).items).toEqual(normal.items);
}, 15000);

it("reuses a verified principal across rotation but not another tenant or user", async () => {
  const f = fixture(true, false, true);
  const auth = await import("./credential.js");
  const original = vi.mocked(auth.tokenForAuthorizedOperation);
  let sequence = 0;
  let uid = "11111111-1111-4111-8111-111111111111";
  const utid = "22222222-2222-4222-8222-222222222222";
  const {createVaultCredential} = await import("./credential-vault.js");
  const stateDir = join(f.stateDir, "synthetic-vault");
  mkdirSync(stateDir,{mode:0o700});
  const key = randomBytes(32).toString("base64url");
  await createVaultCredential(stateDir,{tenant:"common",clientId:"test",refreshToken:"fixture",scopes:["Files.Read","offline_access"]},key);
  const actual = await vi.importActual<typeof auth>("./credential.js");
  const useToken = () => original.mockImplementationOnce(params => actual.tokenForAuthorizedOperation({
    ...params, stateDir, config:{credentialVaultKey:key}, fetchFn: async () => Response.json({
      access_token:"synthetic-"+(++sequence),expires_in:30,scope:"Files.Read",
      client_info:Buffer.from(JSON.stringify({uid,utid})).toString("base64url"),
    }),
  }));
  useToken();
  expect((await f.run(ranked)).items.length).toBeGreaterThan(0);
  f.calls.length=0;
  useToken();
  expect((await f.run(ranked)).items.length).toBeGreaterThan(0);
  expect(sequence).toBe(2);
  expect(f.calls.filter(p=>p.endsWith("/children"))).toHaveLength(0);
  uid="33333333-3333-4333-8333-333333333333";
  useToken();
  await f.run(ranked);
  expect(f.calls.some(p=>p.endsWith("/children"))).toBe(true);
});
it.each(["user", "tenant", "narrow", "missing", "legacy", "cache"])(
  "reuses verified Delta across rotation and isolates %s", async change => {
  const f = fixture(true, false, true);
  provision(f, ["A"]);
  const now = Date.now();
  const clock = vi.spyOn(Date, "now").mockReturnValue(now);
  const auth = await import("./credential.js");
  const original = vi.mocked(auth.tokenForAuthorizedOperation);
  let sequence = 0;
  let uid = "11111111-1111-4111-8111-111111111111";
  let utid = "22222222-2222-4222-8222-222222222222";
  const {createVaultCredential} = await import("./credential-vault.js");
  const stateDir = join(f.stateDir, "synthetic-vault");
  mkdirSync(stateDir,{mode:0o700});
  const key = randomBytes(32).toString("base64url");
  await createVaultCredential(stateDir,{tenant:"common",clientId:"test",refreshToken:"fixture",scopes:["Files.Read","offline_access"]},key);
  const actual = await vi.importActual<typeof auth>("./credential.js");
  let scope = "Files.Read Files.ReadWrite";
  let identified = change !== "legacy";
  const useToken = () => original.mockImplementationOnce(params => actual.tokenForAuthorizedOperation({
    ...params, stateDir, config:{credentialVaultKey:key}, fetchFn: async () => Response.json({
      access_token:"synthetic-"+(++sequence),expires_in:change === "cache" ? 3600 : 30,scope,
      client_info:!identified ? undefined : Buffer.from(JSON.stringify({uid,utid})).toString("base64url"),
    }),
  }));
  useToken();
  expect((await f.run({ findAll: false, query: "txt", variants: ["csv"], limit: 1 })).items.length).toBeGreaterThan(0);
  f.calls.length = 0;
  if (change === "cache") {
    useToken();
    expect((await f.run({ findAll: false, query: "txt", variants: ["csv"], limit: 1 })).freshness).toBe("catalog_snapshot");
    expect(sequence).toBe(1);
    expect(f.calls.some(p => p.endsWith("/children"))).toBe(false);
    return;
  }
  clock.mockReturnValue(now + 285_000);
  useToken();
  expect((await f.run({ findAll: false, query: "txt", variants: ["csv"], limit: 1 })).freshness).toBe("catalog_snapshot");
  expect(sequence).toBe(2);
  expect(f.deltaQueries[1]).toEqual(change === "legacy" ? expect.stringContaining("$select") : "?token=done");
  if (change === "user") uid = "33333333-3333-4333-8333-333333333333";
  if (change === "tenant") utid = "44444444-4444-4444-8444-444444444444";
  if (change === "narrow") scope = "Files.Read";
  identified = change !== "missing";
  useToken();
  await f.run({ findAll: false, query: "txt", variants: ["csv"], limit: 1 });
  expect(f.deltaQueries[2]).toContain("$select");
});

it.each(["before","deadline","offline","enable","legacy"])("retains opt-out at 168h: %s", async scenario => {
  vi.useFakeTimers();
  const f = fixture(false,false,true,undefined,true);
  const scope = {...f.binding,stateDir:f.stateDir};
  const {installedStorage} = await import("./onedrive-search-storage.js");
  const {utimesSync} = await import("node:fs");
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(5000);
    const old = installedStorage(scope);
    const start = Date.now(), deadline = start + 168*3600000;
    await f.rpc("disable");
    await f.service().stop();
    if (scenario === "legacy") {
      const file = join(f.stateDir,readdirSync(f.stateDir).find(n => /^onedrive-search-[a-f0-9]{64}$/.test(n))!);
      writeFileSync(file,"disabled");
      utimesSync(file,new Date(start),new Date(start));
    } else {
      vi.setSystemTime(start + 3600000);
      await f.rpc("disable");
    }
    f.restart();
    f.calls.length = 0;
    vi.setSystemTime(deadline + (scenario === "offline" ? 60000 : scenario === "before" ? -1001 : -1000));
    if (scenario !== "enable") {
      f.service().start();
      await vi.advanceTimersByTimeAsync(1000);
      expect(f.calls).toEqual([]);
      expect(searchMode(scope)).toBe("disabled");
      expect(old.current()).toBe(scenario === "before");
    }
    vi.setSystemTime(scenario === "before" ? deadline - 1 : deadline + 60001);
    expect((await f.rpc("enable"))[1].status).toBe("preparing");
    expect(installedStorage(scope).key.equals(old.key)).toBe(scenario === "before");
  } finally { await f.service()?.stop(); vi.useRealTimers(); }
});

it("does not expire a replaced opt-out generation", async () => {
  vi.useFakeTimers();
  const f = fixture(true,false,true);
  const scope = {...f.binding,stateDir:f.stateDir};
  const {expireDisabled} = await import("./onedrive-search-setup.js");
  const {renameSync} = await import("node:fs");
  try {
    await f.rpc("disable");
    const file = join(f.stateDir,readdirSync(f.stateDir).find(n => /^onedrive-search-[a-f0-9]{64}$/.test(n))!);
    vi.setSystemTime(Date.now()+168*3600000);
    expect(expireDisabled(scope, () => {
      writeFileSync(file+".replacement","managed",{mode:0o600});
      renameSync(file+".replacement",file);
      return true;
    })).toBe(false);
    expect(searchMode(scope)).toBe("managed");
    expect(storage(scope,"status").status).toBe("enabled");
  } finally { vi.useRealTimers(); }
});

it("routes explicit auto rootLabel examples like location and rejects conflicts before I/O", async () => {
  const f = fixture(true, true, true);
  const example = {"rootLabel":"reports","mode":"auto","query":"invoice","variants":["bill"]};
  for (const rootLabel of ["ungranted", undefined]) {
    expect(await f.run({ ...example, location: undefined, rootLabel })).toMatchObject({ok:false, hint:expect.stringContaining("microsoft_graph_capabilities")});
  }
  expect(await f.run({...example,location:"Documents",rootLabel:"other"})).toMatchObject({ok:false,error:"access_denied"});
  expect(f.calls).toEqual([]);
  for (const extra of [{}, {strategy:"latest_candidates", relativePath:"Shared", fileExtensions:["pdf"]}]) {
    const params = {...example,...extra,accountId:"work",findAll:undefined};
    const byRoot = await f.run({...params,location:undefined,rootLabel:f.root.label});
    const byLocation = await f.run({...params,location:"Documents",rootLabel:undefined});
    expect(byRoot).toMatchObject({ok:true});
    expect(byLocation).toMatchObject({ok:true,items:byRoot.items});
  }
});

it("refuses ambiguous auto roots even with an account hint or a previously valid cursor", async () => {
  const f = fixture(true, false, true);
  const params = { mode:"auto", location:undefined, rootLabel:f.root.label, accountId:"work",
    findAll:undefined, query:"Müller", limit:2 };
  const page = await f.run(params);
  expect(page.continuation).toBeTruthy();
  const before = f.calls.length;
  Object.assign(f.config.accounts!, { another: structuredClone(Reflect.get(f.config.accounts!, "work")) });
  for (const continuation of [undefined, page.continuation]) {
    expect(await f.run({...params, continuation})).toMatchObject({ok:false, error:"access_denied"});
  }
  expect(f.calls).toHaveLength(before);
});

it("accepts a unique auto label across duplicate location basenames without accepting the ambiguous location", async () => {
  const f = fixture(true, false, true);
  const another = structuredClone(Reflect.get(f.config.accounts!, "work"));
  if (!another) throw new Error("Missing synthetic work policy");
  another.services.onedrive.allowed_roots[0].label = "archive";
  Object.assign(f.config.accounts!, { another });
  const params = { mode:"auto", findAll:undefined, query:"Müller", limit:2 };
  expect(await f.run(params)).toMatchObject({ok:false,error:"access_denied"});
  expect(f.calls).toEqual([]);
  const scoped = {...params, location:undefined, rootLabel:f.root.label};
  const page = await f.run(scoped);
  expect(page).toMatchObject({ok:true,root_label:f.root.label});
  expect(page.continuation).toBeTruthy();
  expect(await f.run({...scoped,continuation:page.continuation})).toMatchObject({ok:true});
});

it("rejects ambiguous auto fallback before provider access", async () => {
  const f = trustedLegacyFixture(false);
  await f.discover("");
  expect(await f.run({ ...ranked, mode: "auto", query: "Müller" })).toMatchObject({ error: "access_denied" });
  expect(f.calls).toEqual([]);
});

it.each(["auto", "filename_ranked"])("uses a single scoped literal pass for %s without a catalog", async mode => {
  const f = trustedLegacyFixture(false, true);
  await f.discover("");
  const params = { ...ranked, mode, query: "Müller", fileExtension: "txt", directOnly: true };
  const page = await f.run(params);
  expect(page).toMatchObject({ result_source: "literal_fallback", ranking_available: false,
    scan_complete: false, items: [{ id: "f0" }], continuation: expect.any(String) });
  expect(f.calls.filter(path => path.endsWith("/children"))).toHaveLength(1);
  const next = await f.run({ ...params, continuation: page.continuation });
  expect(next.items).toHaveLength(1);
  expect(next.items[0].id).not.toBe("f0");
  expect(next.items[0].name).toMatch(/\.txt$/);
  expect(f.calls.some(path => path.endsWith("/content"))).toBe(false);
});

it("does not claim absence after a literal fallback miss", async () => {
  const f = trustedLegacyFixture(false);
  await f.discover("");
  expect(await f.run({ ...ranked, query: "absent" })).toMatchObject({
    result_source: "literal_fallback", items: [], scan_complete: false,
    coverage: { status: "partial", inventory_complete: false }, next_action: "narrow" });
});

it("requires the nested list chain and accepts explicit dedicated acknowledgement", async () => {
  const f = trustedLegacyFixture(false, true);
  await f.discover("Local", false);
  const params = { relativePath: "Local", limit: 1 };
  const denial = await f.list(params);
  const challenge = JSON.parse(denial.error.slice("onedrive_agents_instructions_required:".length));
  expect(challenge.instructions).toHaveLength(2);
  expect(denial.retry.tool).toBe("onedrive_list");
  expect(denial.retry.patch).toEqual({ agentsInstructionAck: challenge.acknowledgement });
  expect(await f.list({ ...params, agentsInstructionAck: "x".repeat(32) })).toMatchObject({ ok: false, error: "instruction_acknowledgement_invalid" });
  expect(f.calls).toEqual([]);
  expect(await f.acknowledge({ relativeDirectory: "Local", acknowledgement: challenge.acknowledgement }))
    .toMatchObject({ acknowledgementRequired: false });
  expect(await f.list(params)).toMatchObject({ ok: true });
  expect(f.calls).toEqual(["/drives/A/items/a:/Local:/children"]);
});

it.each(["revoked", "stale", "foreign"])("rejects a %s search patch before ordinary access", async fault => {
  const f = trustedLegacyFixture(false, true);
  await f.discover("", false);
  const params = { ...ranked, query: "Müller" };
  const denial = await f.run(params);
  const { retry } = denial;
  if (fault === "revoked") f.root.agents["fixture-reader"].permissions.read = false;
  else {
    if (fault === "foreign") { f.context.sessionId = "other-session"; f.restart(); }
    else instructions.clearSession(f.context.sessionId);
    await f.discover("", false);
  }
  expect(await f.run({ ...params, ...retry.patch })).toMatchObject({ ok: false,
    error: fault === "revoked" ? "access_denied" : "instruction_acknowledgement_invalid" });
  expect(f.calls).toEqual([]);
});

it("offers only a receipt patch for an explicitly accepted search retry", async () => {
  const f = trustedLegacyFixture(false, true);
  await f.discover("", false);
  const params = { ...ranked, query: "Müller" };
  const denial = await f.run(params);
  const challenge = JSON.parse(denial.error.slice("onedrive_agents_instructions_required:".length));
  expect(challenge.instructions).toBeTruthy();
  expect(JSON.stringify(f.logger.info.mock.calls)).not.toContain(challenge.acknowledgement);
  expect(denial.retry).toEqual({ tool: "onedrive_search", after: "read_chain_and_explicitly_accept",
    preserveOriginalArguments: true, patch: { agentsInstructionAck: challenge.acknowledgement } });
  expect(f.calls).toEqual([]);
  expect((await f.run({ ...params, ...denial.retry.patch })).continuation).toEqual(expect.any(String));
});

it("requires acknowledgement before the literal pass and rechecks permission on resume", async () => {
  const f = trustedLegacyFixture(false, true);
  const params = { ...ranked, query: "Müller" };
  await f.discover("", false);
  const refusal = await f.run(params);
  expect(refusal.ok).toBe(false);
  const prefix = "onedrive_agents_instructions_required:";
  expect(refusal.error.startsWith(prefix)).toBe(true);
  expect(JSON.parse(refusal.error.slice(prefix.length))).toMatchObject({
    rootLabel: "legacy_root", relativeDirectories: [""], acknowledgement: expect.any(String) });
  expect(f.calls).toEqual([]);
  await f.discover("");
  const first = await f.run(params);
  expect(first.continuation).toEqual(expect.any(String));
  const before = f.calls.length;
  f.root.agents["fixture-reader"].permissions.read = false;
  expect(await f.run({ ...params, continuation: first.continuation })).toMatchObject({ ok: false });
  expect(f.calls).toHaveLength(before);
});

it("uses no more provider trips than the manual literal pass with the same filters", async () => {
  const f = trustedLegacyFixture(false, true);
  await f.discover("");
  const params = { ...ranked, query: "Müller", directOnly: true, fileExtension: "csv" };
  const manual = await f.run({ ...params, mode: "filename_contains" });
  const baseline = f.calls.length;
  expect(baseline).toBeGreaterThan(0);
  const page = await f.run({ ...params, variants: ["Muller", "Mueller"] });
  expect(page.items.map((row: any) => row.id)).toEqual(["f6"]);
  expect(page.items).toEqual(manual.items);
  expect(f.calls.length - baseline).toBeLessThanOrEqual(baseline);
});

it("retains Retry-After across literal fallback cursors without restarting discovery", async () => {
  const f = trustedLegacyFixture(false, true);
  await f.discover("");
  const original = fetch;
  let trips = 0;
  vi.stubGlobal("fetch", async (input: string) => {
    trips++;
    if (input.includes("/children"))
      return Response.json({}, { status: 429, headers: { "Retry-After": "120" } });
    return original(input);
  });
  const params = { ...ranked, query: "Müller" };
  const page = await f.run(params);
  expect(page).toMatchObject({ result_source: "literal_fallback", items: [],
    continuation_reason: "provider_throttled", next_action: "retry", continuation: expect.any(String) });
  const before = trips;
  expect(await f.run({ ...params, continuation: page.continuation })).toMatchObject({
    items: [], continuation_reason: "provider_throttled", next_action: "retry" });
  expect(trips).toBe(before);
});

it("does not start a trusted automatic literal pass after explicit opt-out", async () => {
  const f = trustedLegacyFixture(false, true);
  await f.discover("");
  expect((await f.rpc("disable"))[1].status).toBe("disabled");
  f.calls.length = 0;
  expect(await f.run({ ...ranked, query: "Müller" })).toMatchObject({
    items: [], scan_complete: false, coverage: { catalog_reason: "disabled" } });
  expect(f.calls).toEqual([]);
});

it.each(["auto", "filename_ranked"])("routes exact paths to a separate metadata check without guessing in %s", async mode => {
  const f = trustedLegacyFixture(false, true);
  await f.discover("");
  const params = { ...ranked, mode, query: "Local/Müller-007.txt" };
  expect(await f.run(params)).toMatchObject({ next_action: "verify_metadata",
    nextAction: expect.stringContaining("onedrive_read"), items: [], scan_complete: false });
  expect(await f.run({ ...params, directOnly: true })).not.toHaveProperty("search_recovery");
  expect(f.calls).toEqual([]);
});

it("never lists a nested instruction boundary during trusted literal fallback", async () => {
  const f = trustedLegacyFixture(false, true);
  Object.assign(f.files[0], { file: undefined, folder: {}, name: "Local" });
  await f.discover("");
  await f.discover("Local", false);
  const page = await f.run({ ...ranked, query: "absent", directOnly: false });
  expect(page).toMatchObject({ result_source: "literal_fallback", items: [],
    coverage: { includes_descendants: false, inventory_complete: false } });
  expect(f.calls.filter(path => path.endsWith("/children"))).toEqual(["/drives/A/items/a/children"]);
});

it("applies plural extensions before paginating a trusted auto fallback", async () => {
  const f = trustedLegacyFixture(false, true);
  await f.discover("");
  f.files[3].name = "Müller-first.pdf";
  const params = { ...ranked, mode: "auto", query: "Müller", fileExtensions: ["PDF", "csv"] };
  const page = await f.run(params);
  expect(page).toMatchObject({ items: [{ id: "f3" }], continuation: expect.any(String) });
  expect(await f.run({ ...params, continuation: page.continuation })).toMatchObject({ items: [{ id: "f6" }] });
});

it("indexes local children of a named trusted dynamic drive root without following remote aliases", async () => {
  const f = fixture(false, true, true, undefined, true);
  f.edges.push({ ...f.files[0], parentReference: {driveId: "A", id: "a"} } as any);
  f.root.path = "/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions = "trusted";
  const params = { ...f.context, rootLabel: f.root.label, relativeDirectory: "",
    rootPin: JSON.stringify(["A", "a", "work"]), load: async () => Buffer.from("synthetic") };
  const result = await instructions.discover(params);
  await instructions.discover({ ...params, acknowledgement: result.acknowledgement });
  vi.useFakeTimers();
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(3000);
    expect((await f.rpc("status"))[1].catalog.state).toBe("ready");
    const reply = await f.run({ ...ranked, accountId: "work", rootLabel: f.root.label, location: undefined });
    expect(reply).toMatchObject({ ranking_available: true, scan_complete: false,
      coverage: { shortcut_coverage: "excluded" }, items: [{relative_path: f.files[0].name}] });
    expect(f.calls.some(url => url.includes("/drives/B/"))).toBe(false);
  } finally { await f.service().stop(); vi.useRealTimers(); }
});

it.each([[true, false], [false, false], [false, true]] as const)("finds an exact regular root filename despite a recursive partial catalog and dynamic alias (directOnly=%s, expired=%s)", async (directOnly, expired) => {
  const f = fixture(false, true, true, undefined, true);
  f.root.path = "/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions = "trusted";
  f.edges.pop();
  const parentReference = { driveId: "A", id: "a" };
  const file = { ...f.files[0], id: "regular", name: "Budget-2031.txt", parentReference };
  const folders = Array.from({ length: 24 }, (_, i) => ({
    id: "dir" + i, name: "Local" + i, folder: {}, parentReference,
    eTag: "local", lastModifiedDateTime: file.lastModifiedDateTime,
  }));
  const original = globalThis.fetch;
  const listed: string[] = [];
  let visible = false;
  vi.stubGlobal("fetch", async (input: string, init?: RequestInit) => {
    const path = decodeURIComponent(new URL(input).pathname.slice("/v1.0".length));
    if (path.endsWith("/children")) listed.push(path);
    if (path === "/drives/A/items/a/children")
      return Response.json({ value: [...f.edges, { ...file, id: "other", name: "Other.csv" }, ...folders, ...(visible ? [file] : [])] });
    if (visible && path === "/drives/A/items/a:/" + file.name + ":") return Response.json(file);
    for (const dir of folders) {
      if (path === "/drives/A/items/a:/" + dir.name + ":") return Response.json(dir);
      if (path === "/drives/A/items/" + dir.id + "/children") return Response.json({ value: [] });
    }
    return original(input, init);
  });
  const query = { ...ranked, accountId: "work", rootLabel: f.root.label, location: undefined, query: file.name, directOnly };
  const discover = (relativeDirectory: string) => ({ ...f.context, rootLabel: f.root.label, relativeDirectory,
    rootPin: JSON.stringify(["A", "a", "work"]), load: async () => Buffer.from("synthetic") });
  vi.useFakeTimers();
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(1500);
    expect((await f.rpc("status"))[1], listed.join(",")).toMatchObject({ status: "ready", catalog: { complete: false, continuing: true } });
    expect(listed.some(path => path.startsWith("/drives/A/items/dir"))).toBe(true);
    if (expired) vi.setSystemTime(Date.now() + 301_000);
    visible = true;
    listed.length = 0;
    await instructions.discover(discover(""));
    expect(JSON.stringify(await f.run(query))).toContain("onedrive_agents_instructions_required");
    expect(listed).toEqual([]);
    for (const path of ["", "Shared"]) {
      const params = discover(path);
      const result = await instructions.discover(params);
      if (result.acknowledgement) await instructions.discover({ ...params, acknowledgement: result.acknowledgement });
    }
    const result = await f.run(query);
    if (directOnly) expect.soft(listed).toEqual(["/drives/A/items/a/children"]);
    expect(result).toMatchObject({ ranking_available: true, items: [{ id: file.id, relative_path: file.name }] });
  } finally { await f.service().stop(); vi.useRealTimers(); }
});

it("finds live dynamic folder aliases in a named trusted automatic catalog and rejects retargeting", async () => {
  const f = fixture(false, true, true, undefined, true);
  f.edges.push({ id: "local", name: "Local", folder: {}, parentReference: { driveId: "A", id: "a" },
    eTag: "local", lastModifiedDateTime: "2026-03-01T00:00:00Z" } as any);
  f.root.path = "/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions = "trusted";
  for (const relativeDirectory of ["", "Shared", "Mirror"]) {
    const params = { ...f.context, rootLabel: f.root.label, relativeDirectory,
      rootPin: JSON.stringify(["A", "a", "work"]), load: async () => Buffer.from("synthetic") };
    const result = await instructions.discover(params);
    if (result.acknowledgement) await instructions.discover({ ...params, acknowledgement: result.acknowledgement });
  }
  vi.useFakeTimers();
  try {
    f.service().start();
    const cold = await f.run({accountId:"work", rootLabel:f.root.label, location:undefined,
      mode:"filename_exact", query:"Absent446.pdf", findAll:false});
    expect(cold.coverage.catalog_status).toBe("unavailable");
    expect(cold.coverage.catalog_no_match).toBeUndefined();
    expect(f.calls.filter(p => p.endsWith("/children"))).toEqual([]);
    await vi.advanceTimersByTimeAsync(3000);
    const query = { ...ranked, accountId: "work", rootLabel: f.root.label, location: undefined, relativePath: "Shared" };
    expect(await f.run(query)).toMatchObject({ ranking_available: true, freshness: "catalog_snapshot",
      items: [{relative_path: "Shared/" + f.files[0].name}] });
    expect(f.root.shortcut_bindings).toBeUndefined();
    expect(await f.run({ ...query, relativePath: undefined })).toMatchObject({ ranking_available: true,
      coverage: { shortcut_coverage: "verified_partial" }, items: [{relative_path: "Mirror/" + f.files[0].name}] });
    f.calls.length = 0;
    const miss = await f.run({accountId:"work", rootLabel:f.root.label, location:undefined, mode:"filename_exact", query:"Absent446.pdf", findAll:false});
    expect(miss.coverage.catalog_status).toBe("partial");
    expect(miss.coverage.catalog_no_match).toBeUndefined();
    expect(f.calls.filter(p => p.endsWith("/children"))).toEqual([]);
    f.edges[0].remoteItem.id = "changed";
    expect((await f.run(query)).items ?? []).toHaveLength(0);
  } finally { await f.service().stop(); vi.useRealTimers(); }
});

it("isolates dynamic aliases from a forbidden sibling and resumes fresh linked slices after five minutes", async () => {
  const f = fixture(false, true, true, undefined, true);
  f.edges.push({ id: "local", name: "Local", folder: {}, parentReference: { driveId: "A", id: "a" },
    eTag: "local", lastModifiedDateTime: "2026-03-01T00:00:00Z" } as any);
  f.root.path = "/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions = "trusted";
  for (const relativeDirectory of ["", "Shared", "Mirror"]) {
    const params = { ...f.context, rootLabel: f.root.label, relativeDirectory,
      rootPin: JSON.stringify(["A", "a", "work"]), load: async () => Buffer.from("synthetic") };
    const result = await instructions.discover(params);
    if (result.acknowledgement) await instructions.discover({ ...params, acknowledgement: result.acknowledgement });
  }
  vi.useFakeTimers();
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(3000);
    const query = { ...ranked, accountId: "work", rootLabel: f.root.label, location: undefined, relativePath: "Shared" };
    f.edges.push({...f.edges[0], id:"Other", name:"Other", remoteItem:{...f.edges[0].remoteItem, id:"forbidden"}});
    const original = globalThis.fetch;
    let pages = 0, forbidden = 0;
    vi.stubGlobal("fetch", async (input: string, init?: RequestInit) => {
      const url = new URL(input);
      if (url.pathname.includes("forbidden")) { forbidden++; return new Response(null,{status:403}); }
      if (url.pathname.endsWith("/B/items/b/children")) {
        pages++;
        expect(url.searchParams.get("$skiptoken")).toBe(pages === 1 ? null : "p"+pages);
        return Response.json({value: pages === 1 ? [f.files[0]] : pages === 8 ? [f.files[1]] : [],
          ...(pages < 9 ? {"@odata.nextLink":url.origin+url.pathname+"?$skiptoken=p"+(pages+1)} : {})});
      }
      return original(input,init);
    });
    expect(await f.run(query)).toMatchObject({ freshness:"catalog_snapshot", items:[{relative_path:"Shared/"+f.files[0].name}] });
    expect(pages).toBe(7);
    vi.setSystemTime(Date.now()+301000);
    expect(await f.run({...query,query:f.files[1].name})).toMatchObject({ freshness:"catalog_snapshot", items:[{relative_path:"Shared/"+f.files[1].name}] });
    expect(pages).toBe(9);
    expect(forbidden).toBe(0);
  } finally { await f.service().stop(); vi.useRealTimers(); }
});

it("retains a fresh first-slice filename_ranked hit through dynamic alias and root checkpoint advances", async () => {
  const f = fixture(false, true, true, undefined, true);
  f.edges.push({ id: "local", name: "Local", folder: {}, parentReference: { driveId: "A", id: "a" },
    eTag: "local", lastModifiedDateTime: "2026-03-01T00:00:00Z" } as any);
  f.root.path = "/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions = "trusted";
  const folders = Array.from({ length: 32 }, (_, i) => ({
    id: "dir" + i, name: "Folder" + String(i).padStart(2, "0"), folder: {},
    parentReference: { driveId: "B", id: "b" }, eTag: "dir" + i, lastModifiedDateTime: "2026-03-01T00:00:00Z",
  }));
  const aliases = ["Shared", "Mirror"];
  for (const relativeDirectory of ["", ...aliases, ...aliases.flatMap(alias => folders.map(d => alias + "/" + d.name))]) {
    const params = { ...f.context, rootLabel: f.root.label, relativeDirectory,
      rootPin: JSON.stringify(["A", "a", "work"]), load: async () => Buffer.from("synthetic") };
    const result = await instructions.discover(params);
    if (result.acknowledgement) await instructions.discover({ ...params, acknowledgement: result.acknowledgement });
  }
  vi.useFakeTimers();
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(3000);
    const original = globalThis.fetch;
    const file = { ...f.files[0], parentReference: { driveId: "B", id: folders[0].id } };
    const listed: string[] = [];
    vi.stubGlobal("fetch", async (input: string, init?: RequestInit) => {
      const path = decodeURIComponent(new URL(input).pathname);
      if (path.endsWith("/B/items/b/children")) {
        listed.push("b");
        return Response.json({ value: folders });
      }
      if (path.endsWith("/B/items/dir0:/" + file.name + ":")) return Response.json(file);
      for (const folder of folders) {
        if (path.endsWith("/B/items/b:/" + folder.name + ":")) return Response.json(folder);
        if (path.endsWith("/B/items/" + folder.id + "/children")) {
          listed.push(folder.id);
          return Response.json({ value: [folder === folders[0] ? file : {
            ...file, id: "other-" + folder.id, name: folder.id + ".txt", parentReference: { driveId: "B", id: folder.id },
          }] });
        }
      }
      return original(input, init);
    });
    const query = { ...ranked, accountId: "work", rootLabel: f.root.label, location: undefined, query: f.files[0].name };
    for (const relativePath of ["Shared", "Shared", undefined]) {
      const before = listed.length;
      const result = await f.run({ ...query, relativePath });
      expect(listed.length).toBeGreaterThan(before);
      expect(listed).toEqual(["b", ...folders.map(d => d.id)].slice(0, listed.length));
      expect.soft(result, relativePath ?? "root").toMatchObject({
        freshness: "catalog_snapshot", ranking_available: true,
        items: [{ relative_path: (relativePath ?? "Mirror") + "/Folder00/" + file.name, source: "catalog" }],
      });
    }
  } finally { await f.service().stop(); vi.useRealTimers(); }
});

it("retains dynamic progress when alternating two targets", async () => {
  const f = fixture(false, true, true, undefined, true);
  f.edges.push({ id: "local", name: "Local", folder: {}, parentReference: { driveId: "A", id: "a" },
    eTag: "local", lastModifiedDateTime: "2026-03-01T00:00:00Z" } as any);
  f.root.path = "/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions = "trusted";
  for (const relativeDirectory of ["", "Shared", "Mirror", "Other"]) {
    const params = { ...f.context, rootLabel: f.root.label, relativeDirectory,
      rootPin: JSON.stringify(["A", "a", "work"]), load: async () => Buffer.from("synthetic") };
    const result = await instructions.discover(params);
    if (result.acknowledgement) await instructions.discover({ ...params, acknowledgement: result.acknowledgement });
  }
  vi.useFakeTimers();
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(3000);
    const query = { ...ranked, accountId: "work", rootLabel: f.root.label, location: undefined, relativePath: "Shared" };
    f.edges.push({...f.edges[0], id:"Other", name:"Other", remoteItem:{...f.edges[0].remoteItem, id:"forbidden"}});
    const original = globalThis.fetch;
    let pages = 0, other = 0;
    vi.stubGlobal("fetch", async (input: string, init?: RequestInit) => {
      const url = new URL(input);
      if (url.pathname.endsWith("/items/forbidden")) return Response.json(f.edges[3].remoteItem);
      if (url.pathname.endsWith("/items/forbidden/children")) { other++; return Response.json({value:[]}); }
      if (url.pathname.endsWith("/B/items/b/children")) {
        pages++;
        expect(url.searchParams.get("$skiptoken")).toBe(pages === 1 ? null : "p"+pages);
        return Response.json({value: pages === 1 ? [f.files[0]] : pages === 8 ? [f.files[1]] : [],
          ...(pages < 9 ? {"@odata.nextLink":url.origin+url.pathname+"?$skiptoken=p"+(pages+1)} : {})});
      }
      return original(input,init);
    });
    expect(await f.run(query)).toMatchObject({ freshness:"catalog_snapshot", items:[{relative_path:"Shared/"+f.files[0].name}] });
    expect(pages).toBe(7);
    await f.run({...query,relativePath:"Other"});
    expect(other).toBe(1);
    expect(await f.run({...query,query:f.files[1].name})).toMatchObject({ freshness:"catalog_snapshot", items:[{relative_path:"Shared/"+f.files[1].name}] });
    expect(pages).toBe(9);

  } finally { await f.service().stop(); vi.useRealTimers(); }
});

it.each(["ready","pending","transport","revoke","retarget"])("prepares unseen linked siblings before listing them (scenario: %s)", async scenario => {
  const f = fixture(false, true, true, undefined, true);
  for (const name of ["Extra","Fourth"]) f.edges.push({...f.edges[0],name,id:name});
  f.edges.push({ id: "local", name: "Local", folder: {}, parentReference: { driveId: "A", id: "a" },
    eTag: "local", lastModifiedDateTime: "2026-03-01T00:00:00Z" } as any);
  f.root.path = "/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions = "trusted";
  for (const relativeDirectory of ["", "Shared", "Mirror","Extra","Fourth"]) {
    const params = { ...f.context, rootLabel: f.root.label, relativeDirectory,
      rootPin: JSON.stringify(["A", "a", "work"]), load: async () => Buffer.from("synthetic") };
    const result = await instructions.discover(params);
    if (result.acknowledgement) await instructions.discover({ ...params, acknowledgement: result.acknowledgement });
  }
  vi.useFakeTimers();
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(3000);
    const query = { ...ranked, accountId: "work", rootLabel: f.root.label, location: undefined, relativePath: "Shared" };
    const original = globalThis.fetch;
    const sibling = { id:"s", name:"Sibling", folder:{}, parentReference:{driveId:"B",id:"b"},
      eTag:"s1", lastModifiedDateTime:"2026-03-01T00:00:00Z" };
    const events: string[] = [];
    vi.stubGlobal("fetch", async (input: string, init?: RequestInit) => {
      const path = decodeURIComponent(new URL(input).pathname);
      if (path.endsWith("/B/items/b/children")) return Response.json({value:[f.files[0], sibling]});
      if (path.endsWith("/B/items/b:/Sibling:")) return Response.json(sibling);
      if (path.includes("AGENTS.md")) {
        events.push("instructions");
        if (scenario === "transport") return new Response(null,{status:403});
        if (scenario === "revoke") f.root.agents["fixture-reader"].permissions.read = false;
        if (scenario === "retarget") f.edges.forEach(edge=>{if(edge.remoteItem) edge.remoteItem.id="changed";});
        if (scenario === "pending" && path.includes("Mirror")) return new Response("synthetic pending instruction");
        return Response.json({ error:{code:"itemNotFound"} }, {status:404});
      }
      if (path.endsWith("/B/items/s/children")) {
        events.push("children");
        return Response.json({value:[]});
      }
      return original(input,init);
    });
    expect(await f.run({...query,directOnly:true})).toMatchObject({items:[{relative_path:"Shared/"+f.files[0].name}]});
    const result = await f.run(query);
    if (scenario !== "ready") {
      expect(result.items ?? []).toEqual([]);
      expect(result.continuation).toBeUndefined();
      expect(events).toContain("instructions");
      expect(events).not.toContain("children");
      return;
    }
    expect(result).toMatchObject({freshness:"catalog_snapshot",items:[{relative_path:"Shared/"+f.files[0].name}]});
    expect(events[0]).toBe("instructions");
    expect(events).toContain("children");
  } finally { await f.service().stop(); vi.useRealTimers(); }
});

it("pages local and linked matches together without losing or duplicating either", async () => {
  const f = fixture(false, true, true, undefined, true);
  f.edges.push({ ...f.files[0], parentReference: {driveId: "A", id: "a"} } as any);
  f.root.path = "/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions = "trusted";
  for (const relativeDirectory of ["", "Shared", "Mirror"]) {
    const params = { ...f.context, rootLabel: f.root.label, relativeDirectory,
      rootPin: JSON.stringify(["A", "a", "work"]), load: async () => Buffer.from("synthetic") };
    const result = await instructions.discover(params);
    if (result.acknowledgement) await instructions.discover({ ...params, acknowledgement: result.acknowledgement });
  }
  vi.useFakeTimers();
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(3000);
    const query = { ...ranked, accountId: "work", rootLabel: f.root.label, location: undefined, relativePath: undefined };
    const first = await f.run(query);
    expect(first).toMatchObject({coverage:{shortcut_coverage:"verified_partial"},continuation:expect.any(String)});
    expect(first.coverage.sources).toEqual([
      { source: "catalog", reason: "pending", next_action: "resume" },
      { source: "shortcuts", reason: "verified_partial", next_action: "narrow" },
    ]);
    const next = await f.run({...query,continuation:first.continuation});
    expect([...first.items,...next.items].map(x=>x.relative_path).sort()).toEqual(["Mirror/"+f.files[0].name,f.files[0].name].sort());
    expect(next.continuation).toBeTruthy();
    f.edges[0].remoteItem.id="changed";
    const stale = await f.run({...query,continuation:next.continuation});
    expect(stale.items).toEqual([]);
    expect(stale.continuation).toBeUndefined();
  } finally { await f.service().stop(); vi.useRealTimers(); }
});

it.each([undefined, "Mirror", "Mirror/Deep"].flatMap(relativePath =>
  [false, true].map(denied => ({relativePath, denied})))
)("403: compares cold ranked pages at $relativePath (denied: $denied)", async ({relativePath, denied}) => {
  const f = fixture(false, true, true, undefined, true);
  f.edges[0].remoteItem = {...f.edges[0].remoteItem,id:"c",parentReference:{driveId:"C",id:"parent"}};
  f.edges.push({ ...f.files[0], parentReference: {driveId: "A", id: "a"} } as any);
  f.root.path = "/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions = "trusted";
  for (const relativeDirectory of ["", "Shared", "Mirror", "Shared/Deep", "Mirror/Deep"]) {
    const params = { ...f.context, rootLabel: f.root.label, relativeDirectory,
      rootPin: JSON.stringify(["A", "a", "work"]), load: async () => Buffer.from("synthetic") };
    const result = await instructions.discover(params);
    if (result.acknowledgement) await instructions.discover({ ...params, acknowledgement: result.acknowledgement });
  }
  vi.useFakeTimers();
  try {
    const original = globalThis.fetch;
    const deep = {...f.files[0],file:undefined,folder:{},id:"d",name:"Deep"};
    const file = {...f.files[1],id:"target",parentReference:{driveId:"B",id:"d"}};
    const duplicate = {...file,parentReference:{driveId:"C",id:"c"}};
    const trace:string[] = [];
    vi.stubGlobal("fetch", async (input:string, init?:RequestInit) => {
      const url = new URL(input);
      const path = decodeURIComponent(url.pathname).split("/drives/")[1];
      trace.push(path+url.search);
      if (denied && path==="B/items/d/children" && url.searchParams.has("$skiptoken"))
        return new Response(null,{status:403});
      if (path==="C/items/c") return Response.json(f.edges[0].remoteItem);
      if (path==="C/items/c/children") return Response.json({value:[duplicate]});
      if (path==="C/items/c:/"+file.name+":" || path==="C/items/target") return Response.json(duplicate);
      if (path==="B/items/b/children") return Response.json({value:[deep]});
      if (path==="B/items/b:/Deep:" || path==="B/items/d") return Response.json(deep);
      if (path==="B/items/d/children") return Response.json(url.searchParams.has("$skiptoken")
        ? {value:[file]} : {value:[], "@odata.nextLink":url.origin+url.pathname+"?$skiptoken=second"});
      if (path==="B/items/d:/"+file.name+":" || path==="B/items/target") return Response.json(file);
      return original(input,init);
    });
    f.service().start();
    await vi.advanceTimersByTimeAsync(3000);
    const query = {...ranked,accountId:"work",rootLabel:f.root.label,location:undefined,relativePath};
    const items = [];
    let page = await f.run(query);
    for (let i=0;i<12;i++) {
      expect(page.items?.length ?? 0).toBeLessThanOrEqual(query.limit);
      if (!relativePath && !denied && i < 2) expect(page.continuation).toEqual(expect.any(String));
      items.push(...(page.items ?? []));
      if (!page.continuation) break;
      page = await f.run({...query,continuation:page.continuation});
    }
    expect(page.continuation).toBeUndefined();
    expect(page.coverage).toMatchObject({status:"partial",inventory_complete:false});
    expect(trace).toContain("B/items/d/children?$skiptoken=second");
    if (denied) {
      expect(items.map(x=>x.id)).toEqual(relativePath ? [] : ["f0"]);
      expect(trace.filter(path => path.startsWith("B/items/d/children"))).toHaveLength(2);
      return;
    }
    const paths = items.map(x=>[x.relative_path,x.id,x.verification]);
    const target = ["Mirror/Deep/"+file.name,"target","live_metadata"];
    if (relativePath) expect(paths).toEqual([target]);
    else {
      expect(paths[0]).toEqual([f.files[0].name,"f0","live_metadata"]);
      expect(paths.slice(1)).toHaveLength(2);
      expect(paths.slice(1)).toEqual(expect.arrayContaining([target,
        ["Shared/"+file.name,"target","live_metadata"]]));
    }
  } finally { await f.service().stop(); vi.useRealTimers(); }
});

it("finds a nested linked file by parent and by mount", async () => {
  const f = fixture(false, true, true, undefined, true);
  f.edges.push({ ...f.files[0], parentReference: {driveId: "A", id: "a"} } as any);
  f.root.path = "/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions = "trusted";
  for (const relativeDirectory of ["", "Shared", "Mirror", "Shared/Deep", "Mirror/Deep"]) {
    const params = { ...f.context, rootLabel: f.root.label, relativeDirectory,
      rootPin: JSON.stringify(["A", "a", "work"]), load: async () => Buffer.from("synthetic") };
    const result = await instructions.discover(params);
    if (result.acknowledgement) await instructions.discover({ ...params, acknowledgement: result.acknowledgement });
  }
  vi.useFakeTimers();
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(3000);
    const query = { ...ranked, accountId: "work", rootLabel: f.root.label, location: undefined, relativePath: "Shared/Deep" };
    const original = globalThis.fetch;
    const deep = {id:"d",name:"Deep",folder:{},parentReference:{driveId:"B",id:"b"},
      eTag:"d1",lastModifiedDateTime:"2026-03-01T00:00:00Z"};
    const file = {...f.files[0],parentReference:{driveId:"B",id:"d"}};
    vi.stubGlobal("fetch", async (input:string, init?:RequestInit) => {
      const path = decodeURIComponent(new URL(input).pathname);
      if (path.endsWith("/B/items/b/children")) return Response.json({value:[deep]});
      if (path.endsWith("/B/items/b:/Deep:")) return Response.json(deep);
      if (path.endsWith("/B/items/d/children")) return Response.json({value:[file]});
      if (path.endsWith("/B/items/d:/"+file.name+":")) return Response.json(file);
      return original(input,init);
    });
    for (const relativePath of ["Shared/Deep","Shared"]) {
      expect(await f.run({...query,relativePath})).toMatchObject({freshness:"catalog_snapshot",
        items:[{relative_path:"Shared/Deep/"+file.name}]});
    }
  } finally { await f.service().stop(); vi.useRealTimers(); }
});

it("453: fast reports a busy folder without waiting for maintenance",async()=>{
 vi.useFakeTimers();
 const f=fixture(false,false,true,{label:"library",policyOnly:true},true);
 delete f.root.shortcut_bindings;
 f.root.agents_instructions="trusted";
 const provider=globalThis.fetch;
 let release!:()=>void;
 const gate=new Promise<void>(r=>release=r);
 let held=0;
 vi.stubGlobal("fetch",async(input:string)=>{
  if(input.includes("AGENTS.md")) return Response.json({error:{code:"itemNotFound"}},{status:404});
  if(new URL(input).pathname.endsWith("/children")) {held++;await gate;return Response.json({value:[f.files[0]]});}
  return provider(input);
 });
 try{
 f.service().start();
 await vi.advanceTimersByTimeAsync(1500);
 expect(held).toBe(1);
 const start=Date.now();
 const result=f.run({mode:"filename_ranked",search_strategy:"fast",findAll:false,limit:1}).then(r=>({elapsed:Date.now()-start,reason:r.coverage?.catalog_reason,held,items:r.items?.length}));
 await vi.advanceTimersByTimeAsync(31000);
 const observation=await result;
 expect(observation.elapsed).toBeLessThan(100);
 expect(observation.items).toBe(0);
 expect(observation.reason).toBe("busy");
 }finally{release();await vi.advanceTimersByTimeAsync(100);await f.service().stop();vi.useRealTimers();}
});

const foregroundCases = [
  {mode:"filename_ranked"}, {mode:"filename_ranked", search_strategy:"reliable"},
  {mode:"auto"}, {mode:"auto", search_strategy:"reliable"},
];

const coldScopes: {relativePath?:string; directOnly?:boolean}[] = [
  {}, {relativePath:"Shared"}, {directOnly:true}, {relativePath:"Shared",directOnly:true},
];
it.each(foregroundCases.flatMap(base => coldScopes.flatMap(scope =>
  (Object.keys(scope).length ? [true] : [true,false]).map(enabled => ({enabled, params:{...base,...scope}})))))(
  "451: prompt cold lookup without acquisition %j", async ({enabled, params}) => {
  vi.useFakeTimers();
  const f = fixture(enabled, false, true, undefined, true);
  delete f.root.shortcut_bindings;
  f.root.path = "/";
  f.root.agents_instructions = "trusted";
  const pin = {...f.context, rootLabel:f.root.label, relativeDirectory:"",
    rootPin:JSON.stringify(["A", "a", "work"]), load:async () => Buffer.from("synthetic")};
  const receipt = await instructions.discover(pin);
  if (receipt.acknowledgement) await instructions.discover({...pin, acknowledgement:receipt.acknowledgement});
  if (params.relativePath) {
    const dir = {...pin, relativeDirectory:params.relativePath};
    const ack = await instructions.discover(dir);
    if (ack.acknowledgement) await instructions.discover({...dir, acknowledgement:ack.acknowledgement});
  }
  try {
    f.service().start();
    const result = await f.run({accountId:"work", rootLabel:f.root.label, location:undefined, ...params, findAll:false, limit:1});
    expect(f.calls.filter(p => p.endsWith("/children") || p.endsWith("/delta"))).toEqual([]);
    expect(result).toMatchObject({items:[], scan_complete:false, coverage:{
      status:"partial", catalog_reason:enabled ? "snapshot_missing" : "queued", terminal_reason:"catalog_unavailable",
    }});
    expect(result.coverage.catalog_no_match).toBeUndefined();
    expect(result.next_action).toBe(enabled ? "narrow" : "literal_fallback");
  } finally { await f.service().stop(); vi.useRealTimers(); }
});

it.each(foregroundCases)("451: prompt busy lookup then live verified warm hit %j", async params => {
  vi.useFakeTimers();
  const f = fixture(false, false, true, {label:"library",policyOnly:true}, true);
  delete f.root.shortcut_bindings;
  f.root.agents_instructions = "trusted";
  const original = globalThis.fetch;
  let release!: () => void;
  const gate = new Promise<void>(resolve => { release = resolve; });
  let pages = 0;
  try {
    globalThis.fetch = async (...args) => {
      if (String(args[0]).includes("AGENTS.md")) return Response.json({error:{code:"itemNotFound"}},{status:404});
      if (!new URL(String(args[0])).pathname.endsWith("/children")) return original(...args);
      pages++;
      await gate;
      return Response.json({value:[f.files[0]]});
    };
    expect(pages).toBe(0);
    f.service().start();
    await vi.advanceTimersByTimeAsync(1500);
    expect(pages).toBe(1);
    const lookup = () => f.run({...params, findAll:false, limit:1});
    let result: Awaited<ReturnType<typeof lookup>> | undefined;
    const search = lookup().then(value => { result = value; });
    await vi.advanceTimersByTimeAsync(50);
    expect(pages).toBe(1);
    expect(result).toMatchObject({items:[], scan_complete:false, coverage:{
      status:"partial", catalog_reason:"busy", terminal_reason:"catalog_unavailable",
    }});
    await search;
    expect(result!.coverage.catalog_no_match).toBeUndefined();
    expect(result!.next_action).toBe("narrow");
    release();
    await vi.advanceTimersByTimeAsync(100);
    expect(await lookup()).toMatchObject({freshness:"catalog_snapshot",items:[{id:"f0"}]});
  } finally { release(); globalThis.fetch=original; await f.service()?.stop(); vi.useRealTimers(); }
});

type Physical = { id: string; parentReference: { driveId: string } };
async function inventory392(next: (cursor?: string) => Promise<{value: Physical[]; cursor?: string}>, cap = 4) {
  const keys = new Set<string>();
  let cursor: string | undefined;
  try {
    for (let pages = 1; pages <= cap; pages++) {
      const page = await next(cursor);
      for (const row of page.value) keys.add(JSON.stringify([row.parentReference.driveId, row.id]));
      cursor = page.cursor;
      if (!cursor) return { keys, pages, complete: true };
    }
  } catch { /* No comparison on partial inventory. */ }
  return { complete: false };
}

it("392 independent inventory detects same-name omissions without fallback", async () => {
  const f = fixture();
  const result = await f.run({ ...ranked, query: "Müller", limit: 50 });
  expect(result.freshness).toBe("catalog_snapshot");
  expect(result.continuation).toBeFalsy();
  // One fixed drive, no links. Snapshot precedes an independently listed replacement.
  const catalog = new Set<string>(result.items.map((row: any) => {
    expect(row.source).toBe("catalog");
    return JSON.stringify(["A", row.id]);
  }));
  const live = f.files.map(row => ({ ...row }));
  live[0].id = "replacement";
  const pages = [live.slice(0, 3), [], live.slice(3)];
  const endpoint = "https://graph.microsoft.com/v1.0/drives/A/items/a/children";
  vi.stubGlobal("fetch", async (input: string) => {
    const n = Number(new URL(input).searchParams.get("page"));
    return Response.json({ value: pages[n], ...(n < 2 && { "@odata.nextLink": endpoint + "?page=" + (n+1) }) });
  });
  const inventory = await inventory392(async cursor => {
    const page = await (await fetch(cursor ?? endpoint)).json();
    return { value: page.value, cursor: page["@odata.nextLink"] };
  });
  expect(inventory.complete).toBe(true);
  const matched = [...inventory.keys!].filter(k => catalog.has(k)).length;
  expect({ pages: inventory.pages, matched, inventoryOnly: inventory.keys!.size - matched,
    catalogOnly: catalog.size - matched }).toEqual({ pages: 3, matched: 7, inventoryOnly: 1, catalogOnly: 1 });
});

it.each(["denied","throttled","interrupted","capped"])("392 inconclusive listing: %s", async reason => {
  expect(await inventory392(async cursor => {
    if (cursor && reason !== "capped") throw Error(reason);
    return { value: [], cursor: "more" };
  })).toEqual({ complete: false });
});

it("392 summarizes authorized worker state on demand without Graph traffic", async () => {
  vi.useFakeTimers();
  const f = fixture(false, false, true, undefined, true);
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(5000);
    const calls = f.calls.length;
    const snapshot = { version: 1, source: "synthetic", sampledAt: Date.now(), hits: 7, eligible: 8, regressions: 1 };
    const response = (await f.rpc("summary", { snapshot }))[1];
    expect(response.summary).toEqual({ lastSuccessfulSync: expect.any(Number), lastAttempt: expect.any(Number),
      traversal: expect.stringMatching(/^(complete|partial)$/), indexedFiles: 8, inventoryComplete: null,
      measurement: { status: "current", source: "synthetic", sampledAt: snapshot.sampledAt, hits: 7, eligible: 8, regressions: 1 } });
    expect((await f.rpc("status"))[1].summary).toBeUndefined();
    f.root.agents["fixture-reader"].permissions.read = false;
    expect((await f.rpc("summary", { snapshot }))[1].summary).toBeUndefined();
    expect(f.calls).toHaveLength(calls);
  } finally { await f.service().stop(); vi.useRealTimers(); }
});

it("406: serves local and completed sibling hits during another pin's Retry-After", async () => {
  const f = fixture(false, true, true, undefined, true);
  Object.assign(f.root.shortcut_bindings![1], {drive_id:"C", item_id:"c"});
  Object.assign(f.edges[1].remoteItem, {id:"c", parentReference:{driveId:"C", id:"parent"}});
  f.edges.push({...f.files[0], name:"Local.txt", parentReference:{driveId:"A",id:"a"}} as any);
  const original = globalThis.fetch;
  let attempts = 0;
  vi.stubGlobal("fetch", async (input: string, init?: RequestInit) => {
    const path = new URL(input).pathname;
    if (path.endsWith("/C/items/c")) return Response.json(f.edges[1].remoteItem);
    if (path.endsWith("/C/items/c/children")) {
      attempts++;
      return new Response(null, {status:429, headers:{"Retry-After":"90"}});
    }
    return original(input, init);
  });
  vi.useFakeTimers();
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(3000);
    expect(attempts).toBe(1);
    for (const [query, relative_path] of [["Local.txt","Local.txt"], [f.files[0].name,"Shared/"+f.files[0].name]]) {
      expect(await f.run({...ranked, query})).toMatchObject({
        freshness:"catalog_snapshot", scan_complete:false, items:[{relative_path}],
      });
    }
    expect(attempts).toBe(1);
  } finally { f.service().stop(); vi.useRealTimers(); }
});

it.each(["filename_exact","filename_ranked"])("408: recovers an unindexed addition after a snapshot miss (%s)", async mode => {
  const f = fixture(true, false, true);
  expect(await f.run({mode, findAll:false})).toMatchObject({items:expect.arrayContaining([expect.objectContaining({id:"f0"})])});
  f.calls.length = 0;
  const query = "Zephyr99173.pdf";
  f.files.push({...f.files[0], id:"late", name:query});
  const original = fetch;
  const probe = vi.fn(() => Response.json({value:[]}));
  vi.stubGlobal("fetch", async (input:string, init?:RequestInit) =>
    decodeURIComponent(input).includes("/search(") ? probe() : original(input,init));
  expect(await f.run({mode, query, findAll:false})).toMatchObject({items:[{id:"late"}]});
  expect(f.calls.some(p=>p.endsWith("/children"))).toBe(true);
  expect(probe).toHaveBeenCalledTimes(1);
});

it("408: pauses on index throttling and resumes only the scoped walk", async () => {
  const f = fixture(true, false, true);
  const params = {mode:"filename_exact", findAll:false};
  expect(await f.run(params)).toMatchObject({items:[{id:"f0"}]});
  f.calls.length = 0;
  const query = "Zephyr99173.pdf";
  f.files.push({...f.files[0], id:"late", name:query});
  const original = fetch;
  const probe = vi.fn(() => Response.json({}, {status:429,headers:{"Retry-After":"30"}}));
  vi.stubGlobal("fetch", async (input:string, init?:RequestInit) =>
    decodeURIComponent(input).includes("/search(") ? probe() : original(input,init));
  vi.useFakeTimers({toFake:["Date"]});
  try {
  const first = await f.run({...params,query});
  expect(first).toMatchObject({items:[], scan_complete:false, continuation_reason:"provider_throttled",
    continuation:expect.any(String),retry_after_ms:30000});
  expect(f.calls.some(p=>p.endsWith("/children"))).toBe(false);
  vi.setSystemTime(Date.now()+29999);
  const early = await f.run({...params,query,continuation:first.continuation});
  expect(early).toMatchObject({items:[],continuation_reason:"provider_throttled",retry_after_ms:1,continuation:expect.any(String)});
  expect(f.calls.some(p=>p.endsWith("/children"))).toBe(false);
  vi.setSystemTime(Date.now()+1);
  expect(await f.run({...params,query,continuation:early.continuation})).toMatchObject({items:[{id:"late"}]});
  expect(probe).toHaveBeenCalledTimes(1);
  } finally { vi.useRealTimers(); }
});

it.each(["forbidden", "foreign", "verified"])("408: scoped index hint %s", async outcome => {
  const f = fixture(true, false, true);
  const params = {mode:"filename_exact", findAll:false};
  expect(await f.run(params)).toMatchObject({items:[{id:"f0"}]});
  f.calls.length = 0;
  const query = "Zephyr99173.pdf";
  const late = {...f.files[0], id:"late", name:query};
  f.files.push(late);
  const original = fetch;
  const probe = vi.fn(() => outcome === "forbidden" ? Response.json({}, {status:403}) :
    Response.json({value:[outcome === "foreign" ? {...late,id:"foreign",parentReference:{driveId:"Z",id:"z"}} : late]}));
  vi.stubGlobal("fetch", async (input:string, init?:RequestInit) =>
    decodeURIComponent(input).includes("/search(") ? probe() : original(input,init));
  expect(await f.run({...params,query})).toMatchObject({items:[{id:"late"}]});
  expect(probe).toHaveBeenCalledTimes(1);
  expect(f.calls.some(p=>p.includes("/drives/Z/"))).toBe(false);
  expect(f.calls.some(p=>p.endsWith("/children"))).toBe(outcome !== "verified");
});

it.each(["filename_exact", "filename_ranked"])("408: stops verification at sufficient %s hint", async mode => {
  const f = fixture(true, false, true);
  const params = { mode, findAll: false };
  expect(await f.run(params)).toMatchObject({ items: expect.any(Array) });
  f.calls.length = 0;
  const late = { ...f.files[0], id: "late", name: "Zephyr99173.pdf" };
  f.files.push(late);
  const original = fetch;
  const second = vi.fn(() => Response.json({}, { status: 429, headers: { "Retry-After": "30" } }));
  let reads = 0;
  vi.stubGlobal("fetch", async (input: string, init?: RequestInit) => {
    const url = decodeURIComponent(String(input));
    if (url.includes("/search(")) return Response.json({ value: mode === "filename_exact"
      ? [late, { ...late, id: "other", parentReference: { driveId: "A", id: "other-parent" } }] : [late] });
    if (url.includes("/items/other-parent")) return second();
    if (url.includes(":/Zephyr99173.pdf:")) reads++;
    return original(input, init);
  });
  const query = mode === "filename_exact" ? late.name : "Zephyr99173";
  expect(await f.run({ ...params, query })).toMatchObject({ items: [{ id: "late" }] });
  expect(reads).toBe(2); // Physical identity and pinned alias binding.
  expect(second).not.toHaveBeenCalled();
  expect(f.calls.some(p => p.endsWith("/children"))).toBe(false);
});

it("409: fast verifies catalog hits and reliable recovers missing files", async () => {
  const f = fixture(true, false, true);
  const params = { mode: "filename_exact", findAll: false };
  await f.run(params);
  f.calls.length = 0;
  expect(await f.run({ ...params, search_strategy: "fast" })).toMatchObject({ items: [{ id: "f0" }] });
  expect(f.calls.some(p => p.includes(":/"))).toBe(true);
  const query = "Zephyr99173.pdf";
  f.files.push({ ...f.files[0], id: "late", name: query });
  f.calls.length = 0;
  expect(await f.run({ ...params, query, search_strategy: "fast" })).toMatchObject({ items: [], scan_complete: false });
  expect(f.calls.some(p => p.endsWith("/children") || p.includes("/search("))).toBe(false);
  const original = fetch;
  vi.stubGlobal("fetch", async (input: string, init?: RequestInit) =>
    decodeURIComponent(String(input)).includes("/search(") ? Response.json({value:[]}) : original(input, init));
  expect(await f.run({ ...params, query, search_strategy: "reliable" })).toMatchObject({ items: [{ id: "late" }] });
});

it("409: exhaustive pages bind strategy", async () => {
  const f = fixture(true, false, true);
  const params = { mode: "filename_contains", query: "007", limit: 1, search_strategy: "exhaustive" };
  const page = await f.run(params);
  expect(page).toMatchObject({ items: [{ id: "f0" }], continuation: expect.any(String), scan_complete: false });
  expect(await f.run({ ...params, search_strategy: undefined, continuation: page.continuation })).toMatchObject({ ok: false });
});

it("409: invalid strategies fail before provider calls", async () => {
  const f = fixture(true, false, true);
  for (const params of [{search_strategy:"unknown"}, {search_strategy:"fast"}, {search_strategy:"reliable", mode:"provider",findAll:false},
    {search_strategy:"exhaustive",findAll:false}]) expect(await f.run(params)).toMatchObject({ok:false});
  expect(f.calls).toEqual([]);
});

it("409: cold fast never builds a catalog", async () => {
  const f = fixture(true, false, true);
  expect(await f.run({ mode: "auto", findAll: false, search_strategy: "fast" }))
    .toMatchObject({ items: [], scan_complete: false });
  expect(f.calls.some(p => /children|delta|search\(/.test(p))).toBe(false);
});

it("409: exhaustive returns identical names across pages and reports a denied sibling", async () => {
  const f = fixture(true, false, true);
  const original = fetch;
  const file = f.files[0];
  const folders = ["Open", "Denied"].map(name => ({ ...file, name, id: name, folder: {}, file: undefined }));
  vi.stubGlobal("fetch", async (input: string, init?: RequestInit) => {
    const path = decodeURIComponent(new URL(input).pathname);
    if (path.endsWith("/items/a/children")) return Response.json({ value: [file, ...folders] });
    for (const folder of folders) {
      if (path.endsWith(":/" + folder.name + ":") || path.endsWith("/items/" + folder.id)) return Response.json(folder);
      if (path.endsWith("/" + folder.id + "/children") || path.endsWith("/" + folder.name + ":/children"))
        return folder.name === "Denied" ? Response.json({}, {status:403}) :
          Response.json({ value: [{ ...file, id:"copy", parentReference:{driveId:"A",id:folder.id} }] });
    }
    return original(input, init);
  });
  const params = {mode:"filename_exact", search_strategy:"exhaustive", limit:1};
  let page = await f.run(params);
  const ids = page.items.map((item:any) => item.id);
  for (let i=0; page.continuation && i<6; i++) {
    page = await f.run({...params, continuation:page.continuation});
    ids.push(...page.items.map((item:any) => item.id));
  }
  expect(ids).toEqual(["f0","copy"]);
  expect(page.scan_complete).toBe(false);
  expect(page.continuation).toBeUndefined();
});

it.each([false, true])("409: trusted descendants require acknowledgment before listing (resume=%s)", async resume => {
  const f = trustedLegacyFixture(false);
  Object.assign(f.config, { maxConcurrent: 1 });
  await f.discover("");
  await f.discover("Local", false);
  const original = fetch;
  const file = f.files[0];
  const folder = { ...file, name:"Local", id:"local", folder:{}, file:undefined };
  let nested = 0;
  vi.stubGlobal("fetch", async (input: string, init?: RequestInit) => {
    const path = decodeURIComponent(new URL(input).pathname);
    if (path.endsWith("/items/a/children")) return Response.json({value:resume ? [file, folder] : [folder]});
    if (path.endsWith(":/Local:") || path.endsWith("/items/local")) return Response.json(folder);
    if (path.endsWith("/local/children") || path.endsWith("/Local:/children")) {
      nested++;
      return Response.json({value:[]});
    }
    return original(input, init);
  });
  const params = {mode:"filename_exact", search_strategy:"exhaustive", limit:1};
  let page = await f.run(params);
  const firstCursor = page.continuation;
  if (resume) {
    expect(page.continuation).toBeTruthy();
    page = await f.run({...params, continuation:page.continuation});
  }
  expect(nested).toBe(0);
  expect(page.ok).toBe(false);
  expect(page.error).toContain("instructions_required");
  const challenge = JSON.parse(page.error.slice("onedrive_agents_instructions_required:".length));
  expect(page.retry.prerequisite).toMatchObject({ tool:"onedrive_agents_instructions",
    arguments: { relativeDirectory:"Local", acknowledgement:challenge.acknowledgement } });
  if (resume) {
    expect(page.retry.patch.continuation).toBeTruthy();
    expect(page.retry.patch.continuation).not.toBe(firstCursor);
    expect(await f.run({...params, continuation:firstCursor})).toMatchObject({error:"invalid_continuation"});
  }
  expect(await f.acknowledge(page.retry.prerequisite.arguments))
    .toMatchObject({ acknowledgementRequired: false });
  const retry = await f.run({...params, ...page.retry.patch});
  expect(retry).toMatchObject({ok:true, items:[]});
  expect(nested).toBe(1);
});

it("409: exhaustive waits for equivalent mount acknowledgment with a single slot", async () => {
  const f = managedFixture();
  Object.assign(f.config, { maxConcurrent: 1 });
  await f.discover("Shared");
  await instructions.discover({ ...f.context, rootLabel:f.root.label, relativeDirectory:"Mirror",
    rootPin:normalizedCriteria(["A","a","work",f.root.shortcut_bindings]), load:async () => Buffer.from("synthetic") });
  const params = {mode:"filename_exact", search_strategy:"exhaustive", limit:1};
  const page = await f.run(params);
  expect(f.calls.some(path => path.endsWith("/B/items/b/children"))).toBe(false);
  expect(page.retry?.prerequisite).toMatchObject({tool:"onedrive_agents_instructions",
    arguments:{relativeDirectory:"Mirror",accountId:"work"}});
  expect(await f.acknowledge(page.retry.prerequisite.arguments)).toMatchObject({acknowledgementRequired:false});
  expect(await f.run({...params,...page.retry.patch})).toMatchObject({ok:true,items:[{id:"f0"}]});
  expect(f.calls.some(path => path.endsWith("/B/items/b/children"))).toBe(true);
});

it("410: repairs a missing file once without rebuilding the root", async () => {
  vi.useFakeTimers();
  const f = fixture(false,false,true,undefined,true);
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(5000);
    const query = "Zephyr99173.pdf";
    f.files.push({...f.files[0],id:"missing",name:query});
    const params = {mode:"filename_exact",query,findAll:false};
    const original = fetch;
    vi.stubGlobal("fetch", async (input:string, init?:RequestInit) =>
      decodeURIComponent(String(input)).includes("/search(") ? Response.json({value:[]}) : original(input,init));
    expect(await f.run({...params,search_strategy:"fast"})).toMatchObject({items:[]});
    const hit = await f.run({...params,search_strategy:"reliable"});
    expect(hit.items).toMatchObject([{id:"missing"}]);
    f.calls.length = 0;
    await vi.advanceTimersByTimeAsync(15000);
    expect(f.calls.filter(p=>p.endsWith(":/"+query+":"))).toHaveLength(1);
    expect(f.calls.some(p=>p.endsWith("/children") || p.endsWith("/delta"))).toBe(false);
    expect(await f.run({...params,search_strategy:"fast"})).toMatchObject({items:[{id:"missing"}],freshness:"catalog_snapshot"});
  } finally { await f.service().stop(); vi.useRealTimers(); }
});

it("410: preflight Retry-After blocks repairs and ordinary maintenance", async () => {
  vi.useFakeTimers();
  const f = fixture(false,false,true,undefined,true);
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(5000);
    const query = "Zephyr99173.pdf";
    f.files.push({...f.files[0],id:"missing",name:query});
    const original = fetch;
    vi.stubGlobal("fetch", async (input:string, init?:RequestInit) =>
      decodeURIComponent(String(input)).includes("/search(") ? Response.json({value:[]}) : original(input,init));
    expect((await f.run({mode:"filename_exact",query,findAll:false,search_strategy:"reliable"})).items)
      .toMatchObject([{id:"missing"}]);
    const attempts: number[] = [];
    vi.stubGlobal("fetch",async () => {
      attempts.push(Date.now());
      return Response.json({}, {status:429,headers:{"Retry-After":"120"}});
    });
    await vi.advanceTimersByTimeAsync(120000);
    expect(attempts).toHaveLength(1);
    await vi.advanceTimersByTimeAsync(2000);
    expect(attempts[1]-attempts[0]).toBeGreaterThanOrEqual(120000);
  } finally { await f.service().stop(); vi.useRealTimers(); }
});

it("411: warm exact catalog timing with fixed five millisecond mock latency", async () => {
  const f = fixture(true,false,true);
  const params = {mode:"filename_exact",findAll:false,limit:1};
  await f.run(params);
  f.slow();
  const times:number[] = [];
  let maxGraph = 0;
  for (let i=0; i<110; i++) {
    f.calls.length = 0;
    const start = performance.now();
    const page = await f.run({...params,search_strategy:"fast"});
    const elapsed = performance.now()-start;
    expect(page).toMatchObject({freshness:"catalog_snapshot",items:[{id:"f0"}]});
    expect(f.calls.some(p=>p.endsWith("/children") || p.includes("/search("))).toBe(false);
    maxGraph = Math.max(maxGraph,f.calls.length);
    if (i>=10) times.push(elapsed);
  }
  expect(maxGraph).toBeLessThanOrEqual(8);
  console.info(JSON.stringify({node:process.version,platform:process.platform,arch:process.arch,
    samples:times.length,p95:times.sort((a,b)=>a-b)[94],maxGraph}));
}, 30000);

it("411: unchanged files stay searchable while a second children page is throttled", async () => {
  vi.useFakeTimers();
  const f = fixture(false,false,true,undefined,true);
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(5000);
    const original = fetch;
    let paused = false;
    vi.stubGlobal("fetch",async (input:string, init?:RequestInit) => {
      const url = new URL(input);
      if (url.pathname.endsWith("/children")) {
        if (url.searchParams.has("$skiptoken")) {
          paused = true;
          return Response.json({}, {status:429,headers:{"Retry-After":"120"}});
        }
        return Response.json({value:[f.files[0]],"@odata.nextLink":url.origin+url.pathname+"?$skiptoken=second"});
      }
      return original(input,init);
    });
    await vi.advanceTimersByTimeAsync(305000);
    expect(paused).toBe(true);
    let requests = 0;
    vi.stubGlobal("fetch",async (input:string, init?:RequestInit) => {
      requests++;
      return decodeURIComponent(String(input)).includes("/search(") ? Response.json({value:[]}) : original(input,init);
    });
    for (const file of f.files) {
      requests = 0;
      const page = await f.run({mode:"filename_exact",query:file.name,findAll:false,search_strategy:"reliable"});
      expect(page).toMatchObject({freshness:file.id === "f0" ? "catalog_snapshot" : "live_not_snapshot",items:[{id:file.id}]});
      expect(requests).toBeLessThanOrEqual(8);
    }
  } finally { await f.service().stop(); vi.useRealTimers(); }
});

it.each([true, undefined, false].flatMap(first => [undefined, "reliable"].map(search_strategy =>
  ({ first, search_strategy }))))("424: later parent page with directOnly=$first, strategy=$search_strategy", async ({ first, search_strategy }) => {
  const f = await linkedRecall();
  try {
    for (const directOnly of [first, false, true, undefined]) {
      const { rows, calls } = await f.search({ relativePath: f.parent, directOnly, search_strategy });
      console.info({ directOnly, calls });
      expect(rows).toEqual([["hit-work", "B/Parent/Review-47.pdf"],
        ...(!directOnly ? [["inner", "B/Parent/Nested/Review-47 notes.pdf"]] : [])]);
    }
  } finally { await f.close(); }
});

it.each(["empty","blocked","throttle","sibling","revoked","changed","accounts","fast"])(
  "424: linked checkpoint boundary %s", async fault => {
    const f = await linkedRecall({ fault });
    try {
      const params = { relativePath: f.parent };
      if (fault === "fast") {
        const { rows, page } = await f.search({ ...params, search_strategy: "fast" });
        expect(rows).toEqual([]);
        expect(page.nextAction).toContain("does not prove absence");
        expect(f.trace.some(path => path.includes("/p4/children"))).toBe(false);
      } else if (fault === "accounts") {
        for (const accountId of ["work", "other", "work"]) {
          const { rows } = await f.search({ ...params, accountId });
          expect(rows.map(row => row[0])).toEqual(["hit-" + accountId, "inner"]);
        }
      } else if (fault === "empty") {
        expect((await f.search(params)).rows.map(row => row[0])).toEqual(["hit-work", "inner"]);
      } else if (fault === "sibling" || fault === "throttle") {
        const { rows, page } = await f.search({});
        expect(rows.map(row => row[0])).toContain("local");
        expect(page.next_action).toBe("narrow");
        expect(page.nextAction).toContain("Stop if a verified match answers the request");
        if (fault === "sibling") expect(rows.map(row => row[0])).toContain("hit-work");
        else expect(f.trace.filter(p => p.endsWith("/p4/children#1"))).toHaveLength(1);
      } else {
        const first = await f.run(params);
        expect(first).toMatchObject({ items: [], continuation: expect.any(String),
          coverage: { shortcut_coverage: "verified_partial", inventory_complete: false } });
        const { continuation } = first;
        const before = f.trace.length;
        expect(await f.run({ relativePath: f.target, continuation })).toMatchObject({ ok: false });
        expect(f.trace).toHaveLength(before);
        if (fault === "revoked") f.revoke();
        if (fault === "changed") await f.search(params);
        const resumed = await f.run({ ...params, continuation });
        expect(resumed.items ?? []).toEqual([]);
        expect(JSON.stringify(resumed)).not.toMatch(/hit-work|notes.pdf/);
        if (fault === "blocked") expect(f.trace.some(p => p.includes("/n3/children"))).toBe(false);
        if (fault === "changed") expect(resumed.coverage.terminal_reason).toBe("catalog_changed");
      }
    } finally { await f.close(); }
  });

it.each([false, true])("446: dates a deterministic fast miss without listing folders (linked=%s)", async linked => {
  const f = fixture(true, linked, true);
  provision(f, linked ? ["A", "B"] : ["A"]);
  const params = { mode: "filename_exact", findAll: false };
  await f.run(params);
  f.calls.length = 0;
  const result = await f.run({ ...params, query: "Absent446.pdf", search_strategy: "fast" });
  expect(result).toMatchObject({ items: [], scan_complete: false, coverage: {
    inventory_complete: false, catalog_status: "synced", catalog_as_of: expect.any(String),
    catalog_no_match: true,
  } });
  expect(f.calls.some(p => p.endsWith("/children") || p.includes("/search("))).toBe(false);
});

it("446: children-only search never certifies absence", async () => {
  const f = fixture(true, false, true);
  const params = { mode: "filename_exact", findAll: false };
  await f.run(params);
  const result = await f.run({ ...params, query: "Absent446.pdf", search_strategy: "fast" });
  expect(result.coverage.catalog_status).toBe("partial");
  expect(result.coverage.catalog_no_match).toBeUndefined();
});

it("446: expired checkpoint is stale, never a dated negative", async () => {
  const f = fixture(true, false, true);
  provision(f, ["A"]);
  const params = { mode: "filename_exact", findAll: false };
  await f.run(params);
  vi.spyOn(Date, "now").mockReturnValue(Date.now() + 300000);
  const result = await f.run({ ...params, query: "Absent446.pdf", search_strategy: "fast" });
  expect(result.coverage.catalog_status).toBe("stale");
  expect(result.coverage.catalog_no_match).toBeUndefined();
});

it("446: worker-backed ordinary cold miss does not enumerate", async () => {
  vi.useFakeTimers();
  const f = fixture(false, false, true, undefined, true);
  try {
    f.service().start();
    const result = await f.run({mode:"filename_exact",query:"Absent446.pdf",findAll:false});
    expect(f.calls.filter(p => p.endsWith("/children") || p.endsWith("/delta"))).toEqual([]);
    expect(result.coverage.catalog_status).toBe("unavailable");
    expect(result.coverage.catalog_no_match).toBeUndefined();
  } finally { await f.service().stop(); vi.useRealTimers(); }
});

it("446: worker-backed synchronized miss agrees across strategies", async () => {
  vi.useFakeTimers();
  const f = fixture(true, true, true, undefined, true);
  provision(f, ["A","B"]);
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(5000);
    for (const search_strategy of [undefined,"fast","reliable"]) {
      f.calls.length = 0;
      const result = await f.run({mode:"filename_exact",query:"Absent446.pdf",findAll:false,search_strategy});
      expect(result.coverage).toMatchObject({catalog_status:"synced",catalog_no_match:true});
      expect(f.calls.filter(p => p.endsWith("/children") || p.endsWith("/delta") || p.includes("/search("))).toEqual([]);
    }
  } finally { await f.service().stop(); vi.useRealTimers(); }
});

it.runIf(process.env.GRAPH_SCOPED_BENCH === "1")("453: mixed worker catalog benchmark", async () => {
  const {setTimeout: delay} = await import("node:timers/promises");
  const {performance: clock} = await import("node:perf_hooks");
  vi.useFakeTimers({toFake:["Date","setTimeout","clearTimeout","setInterval","clearInterval"]});
  const f = fixture(true, false, true, undefined, true);
  provision(f, ["A"]);
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(5000);
    const original = globalThis.fetch;
    let calls = 0;
    vi.stubGlobal("fetch", async (input: any, init: any) => {
      calls++;
      await delay(5);
      if (decodeURIComponent(String(input)).includes("/search(")) return Response.json({value:[]});
      return original(input,init);
    });
    const samples = {hit: [] as number[], miss: [] as number[]};
    const totals = {hit: 0, miss: 0};
    const timers = vi.getTimerCount();
    for (let i=0;i<100;i++) for (const kind of ["hit","miss"] as const) {
      calls=0;
      const start = clock.now();
      const page = await f.run({mode:"filename_exact",query:kind==="hit" ? f.files[0].name : "Absent446.pdf",findAll:false});
      samples[kind].push(clock.now()-start);
      totals[kind]+=calls;
      expect(page.items.map((row:any)=>row.id)).toEqual(kind==="hit"?["f0"]:[]);
      if (kind==="miss" && process.env.GRAPH_SCOPED_BASE !== "1") expect(page.coverage.catalog_no_match).toBe(true);
    }
    for (const kind of ["hit","miss"] as const) console.log("SCOPED",kind,JSON.stringify({
      files:f.files.length, delayMs:5, n:100, p95:samples[kind].sort((a,b)=>a-b)[94], calls:totals[kind], timerDelta:vi.getTimerCount()-timers
    }));
  } finally { await f.service().stop(); vi.useRealTimers(); }
},120000);

it.each(["hit", "synced-miss", "overdue", "inaccessible-link", "missing-catalog"] as const)(
  "447/453 foreground: %s", async kind => {
    const budget = { hit: 2, "synced-miss": 1, overdue: 1, "inaccessible-link": 3, "missing-catalog": 1 }[kind];
    const linked = kind === "inaccessible-link";
    const cold = kind === "missing-catalog";
    const measure = async (width: number) => {
      vi.useFakeTimers({ toFake: ["Date", "setTimeout", "clearTimeout", "setInterval", "clearInterval"] });
      let service: ReturnType<typeof fixture>["service"] | undefined;
      const requests: string[] = [];
      let registeredTimers = 0;
      try {
        const f = fixture(true, linked, true, undefined, true);
        service = f.service;
        provision(f, linked ? ["A", "B"] : ["A"]);
        const original = globalThis.fetch;
        const root = "/drives/A/items/a";
        const unrelated = Array.from({ length: width }, (_, i) => ({
          id: "extra" + i, name: "Archive" + i, folder: {}, eTag: "v1",
          lastModifiedDateTime: f.files[0].lastModifiedDateTime, parentReference: { driveId: "A", id: "a" },
        }));

        let foreground = false, denied = 0;
        vi.stubGlobal("fetch", async (input: Parameters<typeof fetch>[0], init?: RequestInit) => {
          const url = new URL(input instanceof Request ? input.url : String(input));
          const path = decodeURIComponent(url.pathname.slice("/v1.0".length));
          // Count before dispatch, including rejected requests and automatic fallback.
          if (foreground) requests.push(path);
          if (foreground && linked && path.startsWith("/drives/B/")) {
            denied++;
            return Response.json({ error: { code: "accessDenied", message: "private-447" } }, { status: 403 });
          }
          if (path.includes("/search(")) return Response.json({ value: [] });
          if (path === root + "/delta" || path === root + "/children") {
            const response = await original(input, init);
            const page = await response.json();
            return Response.json({ ...page, value: [...page.value, ...unrelated] });
          }
          for (const dir of unrelated) {
            if (path === root + ":/" + dir.name + ":" || path === "/drives/A/items/" + dir.id)
              return Response.json(dir);
            if (path === "/drives/A/items/" + dir.id + "/children" || path === root + ":/" + dir.name + ":/children")
              return Response.json({ value: [] });
          }
          return original(input, init);
        });
        // Registration owns a staging interval, independent of the catalog worker.
        registeredTimers = vi.getTimerCount();
        service().start();
        if (!cold) {
          await vi.advanceTimersByTimeAsync(5000);
          expect((await f.rpc("status"))[1]).toMatchObject({ status: "ready", catalog: { files: f.files.length } });
          expect(f.calls).toContain(root + "/delta");
          if (linked) expect(f.calls).toContain("/drives/B/items/b/delta");
        } else expect(f.calls).toEqual([]);
        if (kind === "overdue") {
          // Advance wall time without giving the scheduled worker a refresh.
          vi.setSystemTime(Date.now() + 900_000);
          expect((await f.rpc("status"))[1].activity.liveness).toBe("overdue");
        }
        const timers = vi.getTimerCount();
        foreground = true;
        const result = await f.run({ mode: "filename_exact", findAll: false,
          query: linked || kind === "hit" ? f.files[0].name : "Absent447.pdf" });
        const timerDelta = vi.getTimerCount() - timers;
        const listings = requests.filter(p => /\/(?:children|delta|search)(?:$|\/|\()/i.test(p));
        const stats = { requests: requests.length, listings: listings.length, denied, timerDelta };
        expect(requests.length).toBeLessThanOrEqual(budget);
        // Only a usable, fresh index schedules eviction.
        expect(timerDelta).toBe(kind === "hit" || kind === "synced-miss" ? 1 : 0);
        expect(JSON.stringify(result)).not.toContain("private-447");
        if (kind === "hit") {
          expect(result.items).toMatchObject([{ id: "f0", relative_path: f.files[0].name }]);
          expect(requests).toContain(root + ":/" + f.files[0].name + ":");
        } else {
          expect(result.items ?? []).toEqual([]);
          if (linked) expect(denied).toBeGreaterThan(0);
        }
        {
          expect(listings).toEqual([]);
          if (kind !== "hit") expect(result.noResults).toBe(false);
          expect(requests.filter(p => /\/(?:content|extra\d+)(?:$|\/)|:\/Archive\d+/.test(p))).toEqual([]);
          expect(result).toMatchObject({ ok: true, scan_complete: false, match_satisfied: kind === "hit",
            coverage: { status: "partial", inventory_complete: false } });
          if (kind === "synced-miss") {
            expect(result.coverage).toMatchObject({ catalog_status: "synced", catalog_no_match: true,
              catalog_as_of: expect.any(String) });
            const asOf = Date.parse(result.coverage.catalog_as_of);
            expect(asOf).toBeGreaterThanOrEqual(Date.now() - 5000);
            expect(asOf).toBeLessThanOrEqual(Date.now());
          } else {
            expect(result.coverage.catalog_no_match).toBeUndefined();
            if (kind === "hit") expect(result).toMatchObject({ verification: "live_metadata", freshness: "catalog_snapshot" });
            else expect(result.coverage).toMatchObject({ terminal_reason: "catalog_inconclusive",
              catalog_reason: expect.any(String),
              catalog_status: kind === "overdue" ? "stale" : "unavailable" });
          }
        }
        return stats;
      } finally {
        try {
          await service?.()?.stop();
          const count = requests.length;
          await vi.advanceTimersByTimeAsync(600_000);
          expect(requests.length).toBe(count);
          expect(vi.getTimerCount()).toBe(registeredTimers);
        } finally {
          vi.useRealTimers();
          vi.unstubAllGlobals();
        }
      }
    };
    const small = await measure(0);
    const wide = await measure(32);
    expect(wide).toEqual(small);
  }, 30_000);

it("449: sessionless connection sync discovers unpinned aliases before the first search", async () => {
  vi.useFakeTimers();
  const f = fixture(false, true, true, undefined, true);
  f.root.path = "/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions = "trusted";
  const db=syntheticLease();
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(5000);
    expect(publishedFeed).toHaveBeenCalled();
    expect(db.prepare("SELECT rev FROM connection_v1").get()?.rev).toBeGreaterThanOrEqual(2);
    const feeds = f.calls.filter(path => path.endsWith("/delta"));
    expect(feeds.some(path => path.startsWith("/drives/A/"))).toBe(true);
    expect(feeds.some(path => path.startsWith("/drives/B/"))).toBe(true);
    expect(f.calls.some(path => path.endsWith("/content"))).toBe(false);
  } finally {
    await f.service().stop();
    db.close();
    vi.useRealTimers();
  }
});

it("449: opt-in alone cannot start acquisition without host isolation", async () => {
  vi.useFakeTimers();
  const f = fixture(false,true,true,undefined,true);
  f.root.path="/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions="trusted";
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(5000);
    expect(isolated).toHaveBeenCalled();
    expect(f.calls.filter(path=>path.endsWith("/delta"))).toEqual([]);
  } finally {
    await f.service().stop();
    vi.useRealTimers();
  }
});

it.each(["token","response"])("449: revocation during %s fences in-flight work",async phase=>{
  vi.useFakeTimers();
  const f=fixture(false,true,true,undefined,true);
  f.root.path="/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions="trusted";
  const db=syntheticLease();
  const account=f.config.accounts!.work!;
  const original=fetch;
  publishedFeed.mockClear();
  let revoked=false;
  const revoke=()=>{ revoked=true; account.services.onedrive.allowed_roots.forEach(root=>{root.agents={};}); };
  if(phase==="token") vi.mocked(tokenForAuthorizedOperation).mockImplementationOnce(async()=>{
    await Promise.resolve(); revoke(); return "test-only";
  });
  else vi.stubGlobal("fetch",async(input:string)=>{
    const result=await original(input);
    if(input.includes("/delta")) revoke();
    return result;
  });
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(5000);
    expect(revoked).toBe(true);
    expect(publishedFeed).not.toHaveBeenCalled();
    expect(f.deltaQueries).toHaveLength(phase==="token"?0:1);
  } finally {
    await f.service().stop();
    db.close();
    vi.useRealTimers();
    vi.unstubAllGlobals();
  }
});

it.each(["wrong-account","replaced"])("449: fences a %s host lease before publication",async fault=>{
  vi.useFakeTimers();
  const f=fixture(false,true,true,undefined,true);
  f.root.path="/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions="trusted";
  const db=syntheticLease();
  const lease=isolated("synthetic","work")!;
  publishedFeed.mockClear();
  let changed=false;
  if(fault==="wrong-account") isolated.mockReturnValue({...lease,account:"other"});
  else vi.mocked(tokenForAuthorizedOperation).mockImplementationOnce(async()=>{
    changed=true;
    isolated.mockReturnValue(undefined);
    return "test-only";
  });
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(5000);
    expect(changed).toBe(fault==="replaced");
    expect(f.deltaQueries).toHaveLength(0);
    expect(publishedFeed).not.toHaveBeenCalled();
    if(changed) expect(db.prepare("SELECT count(*) AS n FROM connection_v1").get()?.n).toBe(0);
    else expect(db.prepare("SELECT name FROM sqlite_master WHERE name='connection_v1'").get()).toBeUndefined();
  } finally {
    await f.service().stop();
    db.close();
    vi.useRealTimers();
  }
});
it.each([false,true])("449: registered exact miss changes from partial to synced without fixed mounts (policyOnly=%s)",async(policyOnly)=>{
  vi.useFakeTimers();
  const f=fixture(false,true,true,policyOnly?{label:"documents",policyOnly:true,unpinned:true}:undefined,true);
  f.root.path="/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions="trusted";
  const db=syntheticLease();
  if(policyOnly) isolated.mockReturnValue(Object.freeze({account:"@legacy",tenant:"demo",principal:"fixture",epoch:"one",db,key:randomBytes(32)}));
  const selector=policyOnly?{}:{location:undefined,accountId:"work",rootLabel:f.root.label};
  const original=globalThis.fetch;
  let release!:()=>void;
  const paused=new Promise<void>(resolve=>{release=resolve;});
  let waiting=false;
  let rootTerminal: number | undefined;
  vi.stubGlobal("fetch",async(input:string)=>{
    if(input.includes("AGENTS.md")) return Response.json({error:{code:"itemNotFound"}},{status:404});
    if(input.includes("/drives/B/items/b/delta")){
      waiting=true;
      await paused;
    }
    const response=await original(input);
    if(input.includes("/drives/A/items/a/delta") && (await response.clone().json())["@odata.deltaLink"]) {
      rootTerminal=Date.now();
    }
    return response;
  });
  const search=async(fast=false)=>{
    f.calls.length=0;
    const result=await f.run({...selector,mode:"filename_exact",query:"Absent446.pdf",findAll:false,...(fast?{search_strategy:"fast"}:{})});
    expect.soft(f.calls.filter(p=>p.endsWith("/children")||p.endsWith("/delta")||p.includes("/search("))).toEqual([]);
    expect(result.error).toBeUndefined();
    return result.coverage;
  };
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(5000);
    expect(waiting).toBe(true);
    const fastRequest=search(true);
    await vi.advanceTimersByTimeAsync(5000);
    const fastPartial=await fastRequest;
    expect.soft(fastPartial?.catalog_status).toBe("partial");
    expect.soft(fastPartial?.catalog_no_match).not.toBe(true);
    expect.soft(fastPartial?.catalog_as_of).toBeUndefined();
    expect.soft(fastPartial).toMatchObject({catalog_reason:"incomplete_coverage",
      catalog_oldest_contribution:new Date(rootTerminal!).toISOString()});
    const before=await search();
    expect.soft(before?.catalog_status).toBe("partial");
    expect.soft(before?.catalog_no_match).not.toBe(true);
    expect(rootTerminal).toBeDefined();
    expect(rootTerminal!).toBeLessThan(Date.now());
    release();
    await vi.advanceTimersByTimeAsync(5000);
    expect(db.prepare("SELECT rev FROM connection_v1").get()?.rev).toBeGreaterThanOrEqual(2);
    const synced=await search();
    expect(synced).toMatchObject({catalog_status:"synced",catalog_no_match:true,catalog_as_of:new Date(rootTerminal!).toISOString()});
    expect(await search(true)).toMatchObject({catalog_status:"synced",catalog_no_match:true,catalog_as_of:synced.catalog_as_of});
    const hit=await f.run({...selector,
      mode:"filename_exact",query:"MÜLLER-007.txt",findAll:false});
    expect(hit.error).toBeUndefined();
    expect(hit.coverage?.catalog_no_match).not.toBe(true);
    vi.setSystemTime(Date.parse(synced.catalog_as_of)+300000);
    const expired=await search();
    expect(expired?.catalog_status).toBe("stale");
    expect(expired?.catalog_no_match).not.toBe(true);
    expect(expired?.catalog_as_of).toBeUndefined();
    expect(expired).toMatchObject({catalog_reason:"overdue",catalog_oldest_contribution:synced.catalog_as_of});
  } finally {
    release();
    await f.service().stop();
    db.close();
    vi.useRealTimers();
  }
});

it("451: revoking one reader preserves another session's dated miss",async()=>{
  vi.useFakeTimers();
  const f=fixture(false,true,true,undefined,true);
  f.root.path="/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions="trusted";
  f.root.agents.other=structuredClone(f.root.agents["fixture-reader"]);
  const db=syntheticLease();
  const original=globalThis.fetch;
  vi.stubGlobal("fetch",async(input:string)=>input.includes("AGENTS.md")
    ? Response.json({error:{code:"itemNotFound"}},{status:404}) : original(input));
  const params={location:undefined,accountId:"work",rootLabel:f.root.label,mode:"filename_exact",query:"Absent446.pdf",findAll:false};
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(10000);
    const before=await f.run(params);
    expect(before.coverage).toMatchObject({catalog_status:"synced",catalog_no_match:true,catalog_as_of:expect.any(String)});
    expect((await f.otherSearch(params)).error).toBeUndefined();
    const rev=db.prepare("SELECT rev FROM connection_v1").get()?.rev;
    f.calls.length=0;
    delete f.root.agents.other;
    expect(await f.otherSearch(params)).toMatchObject({ok:false,error:"access_denied"});
    expect(f.calls).toEqual([]);
    const after=await f.run(params);
    expect(after.coverage).toMatchObject({catalog_status:"synced",catalog_no_match:true,catalog_as_of:before.coverage.catalog_as_of});
    expect(db.prepare("SELECT rev FROM connection_v1").get()?.rev).toBe(rev);
    expect(f.calls.filter(p=>p.endsWith("/delta")||p.endsWith("/children"))).toEqual([]);
  } finally {await f.service().stop(); db.close(); vi.useRealTimers();}
});
it("451: positive dynamic alias search",async()=>{
  vi.useFakeTimers();
  const f=fixture(false,true,true,undefined,true);
  f.root.path="/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions="trusted";
  f.root.agents.other=structuredClone(f.root.agents["fixture-reader"]);
  const db=syntheticLease();
  const original=globalThis.fetch;
  vi.stubGlobal("fetch",async(input:string)=>input.includes("AGENTS.md")
    ? Response.json({error:{code:"itemNotFound"}},{status:404}) : original(input));
  const params={location:undefined,accountId:"work",rootLabel:f.root.label,mode:"filename_exact",query:"MÜLLER-007.txt",findAll:false};
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(10000);
    f.calls.length=0;
    const before=await f.run(params);
    expect(before.error).toBeUndefined();
    expect(before.coverage?.catalog_no_match).not.toBe(true);
    expect(f.calls.filter(p=>p.endsWith("/delta")||p.endsWith("/children"))).toEqual([]);
    expect(before.items.map((row:any)=>row.relative_path)).toEqual(expect.arrayContaining([expect.stringMatching(/^(Shared|Mirror)\/Müller-007\.txt$/)]));
    f.move();
    const moved=await f.run(params);
    expect(moved.items).toEqual([]);
    expect(moved.coverage?.catalog_no_match).not.toBe(true);
  } finally {await f.service().stop(); db.close(); vi.useRealTimers();}
});
it("451: physical pages",async()=>{
  vi.useFakeTimers();
  const f=fixture(false,true,true,undefined,true);
  f.root.path="/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions="trusted";
  f.root.agents.other=structuredClone(f.root.agents["fixture-reader"]);
  const db=syntheticLease();
  const original=globalThis.fetch;
  const local={id:"local",name:"Müller-007.txt",file:{},eTag:"v1",
    lastModifiedDateTime:"2026-03-01T00:00:00Z",parentReference:{driveId:"A",id:"a"}};
  vi.stubGlobal("fetch",async(input:string)=>{
    const path=decodeURIComponent(new URL(input).pathname);
    if(path.includes("AGENTS.md")) return Response.json({error:{code:"itemNotFound"}},{status:404});
    if(path.endsWith("/drives/A/items/a:/"+local.name+":")) return Response.json(local);
    const response=await original(input);
    if(!path.match(/\/drives\/A\/items\/a\/delta$/)) return response;
    const body=await response.json();
    return Response.json({...body,value:[...body.value,local]});
  });
  const params={location:undefined,accountId:"work",rootLabel:f.root.label,mode:"filename_exact",query:"MÜLLER-007.txt",findAll:false,limit:1};
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(10000);
    f.calls.length=0;
    const first=await f.run(params);
    expect(first.truncated).toBe(true);
    expect(first.continuation).toEqual(expect.any(String));
    const second=await f.run({...params,continuation:first.continuation});
    expect(second.truncated).toBe(false);
    expect(second.continuation).toBeUndefined();
    expect([first.items.length,second.items.length]).toEqual([1,1]);
    expect([...first.items,...second.items].flatMap(row=>row.alias_paths).sort())
      .toEqual(["Mirror/Müller-007.txt","Müller-007.txt","Shared/Müller-007.txt"]);
    const next=await f.run(params);
    expect(next.continuation).toEqual(expect.any(String));
    const other=await f.otherSearch(params);
    expect(other.continuation).toEqual(expect.any(String));
    expect(other.items).toHaveLength(1);
    f.root.agents["fixture-reader"].permissions.read=false;
    f.calls.length=0;
    const denied=await f.run({...params,continuation:next.continuation});
    expect(denied.error).toBeTruthy();
    expect(denied.items).toBeUndefined();
    expect(denied.continuation).toBeUndefined();
    expect(f.calls).toEqual([]);
    const remaining=await f.otherSearch({...params,continuation:other.continuation});
    expect(remaining.error).toBeUndefined();
    expect(remaining.continuation).toBeUndefined();
    expect(remaining.items).toHaveLength(1);
    expect([...other.items,...remaining.items].flatMap(row=>row.alias_paths).sort())
      .toEqual(["Mirror/Müller-007.txt","Müller-007.txt","Shared/Müller-007.txt"]);
  } finally {await f.service().stop(); db.close(); vi.useRealTimers();}
});

it("451: limit one",async()=>{
  vi.useFakeTimers();
  const f=fixture(false,true,true,undefined,true);
  f.root.path="/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions="trusted";
  f.root.agents.other=structuredClone(f.root.agents["fixture-reader"]);
  const db=syntheticLease();
  const original=globalThis.fetch;
  vi.stubGlobal("fetch",async(input:string)=>input.includes("AGENTS.md")
    ? Response.json({error:{code:"itemNotFound"}},{status:404}) : original(input));
  const params={location:undefined,accountId:"work",rootLabel:f.root.label,mode:"filename_exact",query:"MÜLLER-007.txt",findAll:false,limit:1};
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(10000);
    f.calls.length=0;
    const before=await f.run(params);
    expect(before.error).toBeUndefined();
    expect(before.coverage?.catalog_no_match).not.toBe(true);
    expect(f.calls.filter(p=>p.endsWith("/delta")||p.endsWith("/children"))).toEqual([]);
    expect(before.items).toHaveLength(1);
    const paths = ["Mirror/Müller-007.txt", "Shared/Müller-007.txt"];
    expect(before.items[0].alias_paths).toEqual(paths);
    expect(paths).toContain(before.items[0].relative_path);
    expect(before.truncated).toBe(false);
    expect(before.scan_complete).toBe(false);
  } finally {await f.service().stop(); db.close(); vi.useRealTimers();}
});
it("451: nested alias",async()=>{
  vi.useFakeTimers();
  const f=fixture(false,true,true,undefined,true);
  f.root.path="/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions="trusted";
  f.root.agents.other=structuredClone(f.root.agents["fixture-reader"]);
  const db=syntheticLease();
  const original=globalThis.fetch;
  vi.stubGlobal("fetch",async(input:string)=>{
    if(input.includes("AGENTS.md")) return Response.json({error:{code:"itemNotFound"}},{status:404});
    const path=decodeURIComponent(new URL(input).pathname);
    if(!path.includes("/drives/B/items/")) return original(input);
    const leaf=await (await original(input.split("/items/")[0]+"/items/b:/Müller-007.txt:")).json();
    const rows=["Folder","Sub",leaf.name].map((name,i)=>({
      ...leaf,id:["dir","sub",leaf.id][i],name,parentReference:{driveId:"B",id:["b","dir","sub"][i]},
      ...(i===2?{}:{file:undefined,folder:{}}),
    }));
    if(path.endsWith("/delta")) return Response.json({value:rows,"@odata.deltaLink":input.split("?")[0]+"?token=done"});
    for(const row of rows) if(path.endsWith("/"+row.name+":")) return Response.json(row);
    return original(input);
  });
  const params={location:undefined,accountId:"work",rootLabel:f.root.label,mode:"filename_exact",query:"MÜLLER-007.txt",findAll:false};
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(10000);
    f.calls.length=0;
    const before=await f.run(params);
    expect(before.error).toBeUndefined();
    expect(before.coverage?.catalog_no_match).not.toBe(true);
    expect(f.calls.filter(p=>p.endsWith("/delta")||p.endsWith("/children"))).toEqual([]);
    expect(before.items).toHaveLength(1);
    const paths = ["Mirror/Folder/Sub/Müller-007.txt", "Shared/Folder/Sub/Müller-007.txt"];
    expect(before.items[0].alias_paths).toEqual(paths);
    expect(paths).toContain(before.items[0].relative_path);
  } finally {await f.service().stop(); db.close(); vi.useRealTimers();}
});
import {connectionCatalogOracle,referenceFiles} from "./fixtures/connection-catalog-oracle.js";
it("453: registered nested final hit after 65 shortcuts",async()=>{
  vi.useFakeTimers();
  const f=fixture(false,true,true,undefined,true);
  const {root,pages}=connectionCatalogOracle(65,"initial",true);
  Object.assign(f.root,{path:"/",drive_id:root.driveId,item_id:root.itemId,agents_instructions:"trusted"});
  delete f.root.shortcut_bindings;
  const db=syntheticLease();
  const paths:string[]=[];
  vi.stubGlobal("fetch",async(input:string)=>{
    const u=new URL(input);
    const path=decodeURIComponent(u.pathname);
    paths.push(path);
    const miss=()=>Response.json({error:{code:"itemNotFound"}},{status:404});
    if(path.includes("AGENTS.md")) return miss();
    const m=path.match(/\/drives\/([^/]+)\/items\/([^/:]+)(.*)$/);
    if(!m) throw Error("unexpected request");
    const [,drive,id,suffix]=m;
    const rows=[...pages.values()].flatMap(p=>p.value).filter(r=>r.parentReference.driveId===drive)
      .map(r=>({...r,eTag:"v1",lastModifiedDateTime:"2026-03-01T00:00:00Z"}));
    if(suffix==="/children") return Response.json({value:rows.filter(r=>r.parentReference.id===id)});
    if(suffix==="/delta"){
      if(u.searchParams.has("done")) return Response.json({value:[],"@odata.deltaLink":input});
      const start=Number(u.searchParams.get("offset")??0);
      const next=start+4;
      const base=u.origin+u.pathname;
      return Response.json({value:rows.slice(start,next),...(next<rows.length?
        {"@odata.nextLink":base+"?offset="+next}:{"@odata.deltaLink":base+"?done=1"})});
    }
    if(!suffix) return Response.json({id,eTag:"v1",lastModifiedDateTime:"2026-03-01T00:00:00Z",name:"Library",folder:{},parentReference:{driveId:drive,id:"parent"}});
    const row=rows.find(r=>r.parentReference.id===id && suffix===":/"+r.name+":");
    return row?Response.json(row):miss();
  });
  const query="Needle-site-64.txt";
  const expected=referenceFiles(root,pages).filter(r=>r.path.endsWith("/"+query));
  try {
    f.service().start();
    const search=()=>f.run({location:undefined,accountId:"work",rootLabel:f.root.label,mode:"filename_exact",query,findAll:false});
    await vi.advanceTimersByTimeAsync(300000);
    const start=paths.length;
    const early=await search();
    expect(early.error).toBeUndefined();
    expect(early.coverage?.catalog_no_match).not.toBe(true);
    expect(paths.slice(start).filter(p=>/\/(children|delta)$/.test(p))).toEqual([]);
    await vi.advanceTimersByTimeAsync(200000);
    const feeds=paths.filter(p=>p.endsWith("/delta"));
    expect(new Set(feeds).size).toBe(129);
    const maintenance=feeds.length;
    paths.length=0;
    const result=await search();
    expect(result.error).toBeUndefined();
    expect(expected).toHaveLength(1);
    console.log({maintenance,foreground:paths.length});
    expect(paths.filter(p=>/\/(children|delta)$/.test(p))).toEqual([]);
    expect(result.items.map((row:any)=>row.relative_path)).toEqual(expected.map(row=>row.path));
  } finally {await f.service().stop(); db.close(); vi.useRealTimers();}
},30000);
it("452: service restart fences dated misses until linked checkpoint reconfirmation",async()=>{
  vi.useFakeTimers();
  const f=fixture(false,true,true,undefined,true);
  f.root.path="/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions="trusted";
  const db=syntheticLease();
  const original=globalThis.fetch;
  const feeds:string[]=[];
  vi.stubGlobal("fetch",async(input:string)=>{
    const url=new URL(input);
    if(input.includes("AGENTS.md")) return Response.json({error:{code:"itemNotFound"}},{status:404});
    if(url.pathname.endsWith("/delta")) feeds.push(url.pathname+url.search);
    return original(input);
  });
  const search=async()=> (await f.run({location:undefined,accountId:"work",rootLabel:f.root.label,mode:"filename_exact",query:"Absent446.pdf",findAll:false})).coverage;
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(10000);
    expect(await search()).toMatchObject({catalog_status:"synced",catalog_no_match:true});
    await f.service().stop();
    feeds.length=0;
    f.service().start();
    expect.soft((await search())?.catalog_no_match).not.toBe(true);
    await vi.advanceTimersByTimeAsync(1000);
    expect.soft((await search())?.catalog_no_match).not.toBe(true);
    await vi.advanceTimersByTimeAsync(9000);
    expect(feeds.filter(p=>p.endsWith("?token=done")).slice(0,2)).toEqual(["/v1.0/drives/A/items/a/delta?token=done","/v1.0/drives/B/items/b/delta?token=done"]);
    expect(await search()).toMatchObject({catalog_status:"synced",catalog_no_match:true});
  } finally {await f.service().stop(); db.close(); vi.useRealTimers();}
});
it("452: 429 Retry-After survives service restart",async()=>{
  vi.useFakeTimers();
  const f=fixture(false,true,true,undefined,true);
  f.root.path="/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions="trusted";
  const db=syntheticLease();
  const original=globalThis.fetch;
  const attempts:number[]=[];
  vi.stubGlobal("fetch",async(input:string)=>{
    if(input.includes("AGENTS.md")) return Response.json({error:{code:"itemNotFound"}},{status:404});
    if(new URL(input).pathname.endsWith("/delta")){
      attempts.push(Date.now());
      if(attempts.length===1) return Response.json({},{status:429,headers:{"Retry-After":"600"}});
    }
    return original(input);
  });
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(5000);
    expect(attempts).toHaveLength(1);
    await f.service().stop();
    f.service().start();
    await vi.advanceTimersByTimeAsync(attempts[0]+600000-Date.now()-1);
    expect(attempts).toHaveLength(1);
    await vi.advanceTimersByTimeAsync(10000);
    expect(attempts[1]).toBeGreaterThanOrEqual(attempts[0]+600000);
  } finally {await f.service().stop(); db.close(); vi.useRealTimers();}
});

it("450: embargo survives fresh registration",async()=>{
  vi.useFakeTimers();
  const f=fixture(false,true,true,undefined,true);
  f.root.path="/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions="trusted";
  const db=syntheticLease();
  const original=globalThis.fetch;
  const attempts:number[]=[];
  vi.stubGlobal("fetch",async(input:string)=>{
    if(input.includes("AGENTS.md")) return Response.json({error:{code:"itemNotFound"}},{status:404});
    if(new URL(input).pathname.endsWith("/delta")){
      attempts.push(Date.now());
      if(attempts.length===1) return Response.json({},{status:429,headers:{"Retry-After":"600"}});
    }
    return original(input);
  });
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(5000);
    expect(attempts).toHaveLength(1);
    await f.service().stop();
    f.restart();
    f.service().start();
    await vi.advanceTimersByTimeAsync(attempts[0]+600000-Date.now()-1);
    expect(attempts).toHaveLength(1);
    await vi.advanceTimersByTimeAsync(10000);
    expect(attempts[1]).toBeGreaterThanOrEqual(attempts[0]+600000);
  } finally {await f.service().stop(); db.close(); vi.useRealTimers();}
});

it("452: maintenance rebuilds after payload expiry without restart",async()=>{
  vi.useFakeTimers();
  const f=fixture(false,true,true,undefined,true);
  f.root.path="/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions="trusted";
  const db=syntheticLease();
  const cursors:string[]=[];
  vi.stubGlobal("fetch",async(input:string)=>{
    const u=new URL(input);
    if(!u.pathname.endsWith("/delta")) return Response.json({},{status:404});
    cursors.push(u.search);
    return Response.json({value:[],"@odata.deltaLink":u.origin+u.pathname+"?token=validFixture123"});
  });
  const published=()=>db.prepare("SELECT rev FROM connection_v1 WHERE payload IS NOT NULL").get()?.rev;
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(5000);
    expect(published()).toBe(1);
    vi.setSystemTime(Date.now()+86400001);
    await vi.advanceTimersByTimeAsync(240000);
    expect(Number(published())).toBeGreaterThan(2);
    expect(cursors.slice(1).some(q=>!q.includes("token="))).toBe(true);
  } finally {await f.service().stop(); db.close(); vi.useRealTimers();}
});

it.each([403,410])("R005: linked delta %i invalidates established absence",async status=>{
  vi.useFakeTimers();
  const f=fixture(false,true,true,undefined,true);
  f.root.path="/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions="trusted";
  const db=syntheticLease();
  const original=globalThis.fetch;
  let fail=false, failures=0;
  vi.stubGlobal("fetch",async(input:string)=>{
    const url=new URL(input);
    if(input.includes("AGENTS.md")) return Response.json({error:{code:"itemNotFound"}},{status:404});
    if(fail && url.pathname.endsWith("/drives/B/items/b/delta")){
      failures++;
      return Response.json({error:{code:status===410?"resyncRequired":"accessDenied"}},{status});
    }
    return original(input);
  });
  const search=async()=> (await f.run({location:undefined,accountId:"work",rootLabel:f.root.label,mode:"filename_exact",query:"Absent446.pdf",findAll:false})).coverage;
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(10000);
    expect(await search()).toMatchObject({catalog_status:"synced",catalog_no_match:true});
    fail=true;
    await vi.advanceTimersByTimeAsync(120000);
    expect(failures).toBeGreaterThan(0);
    const after=await search();
    expect(after?.catalog_no_match).not.toBe(true);
    expect(after?.catalog_as_of).toBeUndefined();
    expect(after?.catalog_status).not.toBe("synced");
  } finally {await f.service().stop(); db.close(); vi.useRealTimers();}
});

it("R005: replaced account cannot reuse established absence",async()=>{
  vi.useFakeTimers();
  const f=fixture(false,true,true,undefined,true);
  f.root.path="/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions="trusted";
  const db=syntheticLease();
  const original=globalThis.fetch;
  vi.stubGlobal("fetch",async(input:string)=>input.includes("AGENTS.md")
    ? Response.json({error:{code:"itemNotFound"}},{status:404}) : original(input));
  const search=async()=> (await f.run({location:undefined,accountId:"work",rootLabel:f.root.label,mode:"filename_exact",query:"Absent446.pdf",findAll:false})).coverage;
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(10000);
    expect(await search()).toMatchObject({catalog_status:"synced",catalog_no_match:true});
    const lease=isolated("synthetic","work")!;
    isolated.mockReturnValue({...lease,account:"other"});
    const after=await search();
    expect(after?.catalog_no_match).not.toBe(true);
    expect(after?.catalog_as_of).toBeUndefined();
    expect(after?.catalog_status).not.toBe("synced");
  } finally {await f.service().stop(); db.close(); vi.useRealTimers();}
});

it("R005: disjoint roots isolate results and reject reuse of another reader's hit",async()=>{
  vi.useFakeTimers();
  const f=fixture(false,true,true,undefined,true);
  f.root.path="/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions="trusted";
  const second={...structuredClone(f.root),label:"second",drive_id:"C",item_id:"c",
    agents:{other:structuredClone(f.root.agents["fixture-reader"])}};
  f.config.accounts!.work!.services.onedrive.allowed_roots.push(second);
  const db=syntheticLease();
  const original=globalThis.fetch;
  let added=false, requests=0;
  const file={...f.files[0],id:"second-file",parentReference:{driveId:"C",id:"c"}};
  vi.stubGlobal("fetch",async(input:string)=>{
    requests++; const u=new URL(input);
    if(input.includes("AGENTS.md")) return Response.json({error:{code:"itemNotFound"}},{status:404});
    if(!u.pathname.includes("/drives/C/")) return original(input);
    if(u.pathname.endsWith("/children")) return Response.json({value:added?[file]:[]});
    if(u.pathname.endsWith("/delta")) return Response.json({value:added?[file]:[{...file,id:"initial",name:"Initial.txt"}],
      "@odata.deltaLink":u.origin+u.pathname+"?token=done"});
    if(u.pathname.endsWith("/items/c")) return Response.json({eTag:"v1",lastModifiedDateTime:"2026-03-01T00:00:00Z",id:"c",name:"Second",folder:{},parentReference:{driveId:"C",id:"parent"}});
    if(decodeURIComponent(u.pathname).endsWith(":/"+file.name+":") && added) return Response.json(file);
    throw Error("unexpected second request");
  });
  const params={location:undefined,accountId:"work",rootLabel:f.root.label,mode:"filename_exact",query:file.name,findAll:false};
  const other={...params,rootLabel:second.label};
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(20000);
    const before=await f.run(params);
    expect(before.error).toBeUndefined();
    expect(before.items.length).toBeGreaterThan(0);
    expect.soft((await f.otherSearch(other)).coverage).toMatchObject({catalog_no_match:true});
    added=true;
    await vi.advanceTimersByTimeAsync(120000);
    const result=await f.otherSearch(other);
    expect(result.items.map((row:any)=>row.relative_path)).toContain(file.name);
    expect(await f.run(params)).toEqual(before);
    f.calls.length=0;
    const prior=requests;
    expect(await f.run({...other,driveId:"C",itemId:file.id})).toMatchObject({ok:false});
    expect(await f.run(other)).toMatchObject({ok:false,error:"access_denied"});
    expect(await f.otherSearch(params)).toMatchObject({ok:false,error:"access_denied"});
    expect(await f.download({...result.items[0],accountId:"work",root_label:second.label})).toMatchObject({ok:false,error:"access_denied"});
    expect(f.calls).toEqual([]);
    expect(requests).toBe(prior);
  } finally {await f.service().stop(); db.close(); vi.useRealTimers();}
});
it("452: late Delta response cannot publish through a stopped worker",async()=>{
  vi.useFakeTimers();
  const f=fixture(false,true,true,undefined,true);
  f.root.path="/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions="trusted";
  const db=syntheticLease();
  const original=globalThis.fetch;
  let release!:()=>void;
  const gate=new Promise<void>(resolve=>{release=resolve;});
  let intercepted=false;
  vi.stubGlobal("fetch",async(input:string)=>{
    if(input.includes("AGENTS.md")) return Response.json({error:{code:"itemNotFound"}},{status:404});
    if(!intercepted && new URL(input).pathname.endsWith("/delta")){
      intercepted=true;
      await gate;
    }
    return original(input);
  });
  const count=()=>db.prepare("SELECT count(*) AS n FROM connection_v1 WHERE payload IS NOT NULL").get()?.n;
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(1000);
    expect(intercepted).toBe(true);
    expect(count()).toBe(0);
    const stopping=f.service().stop();
    release();
    await stopping;
    expect(count()).toBe(0);
    f.service().start();
    await vi.advanceTimersByTimeAsync(10000);
    expect(count()).toBe(1);
    const result=await f.run({location:undefined,accountId:"work",rootLabel:f.root.label,mode:"filename_exact",query:"Absent446.pdf",findAll:false});
    expect(result.coverage).toMatchObject({catalog_status:"synced",catalog_no_match:true});
  } finally {release();await f.service().stop(); db.close(); vi.useRealTimers();}
});

it.each(["withdrawn","uncertain"])("450: sibling retention during Retry-After with %s reader authority",async change=>{
  vi.useFakeTimers();
  const f=fixture(false,false,true,undefined,true);
  f.root.path="/";
  delete f.root.shortcut_bindings;
  const second={...structuredClone(f.root),label:"second",drive_id:"B",item_id:"b"};
  f.config.accounts!.work!.services.onedrive.allowed_roots.push(second);
  const db=syntheticLease();
  let throttle=false, failures=0, requests=0, deadline=0;
  const original=globalThis.fetch;
  vi.stubGlobal("fetch",async(input:string)=>{
    requests++;
    const url=new URL(input);
    if(!url.pathname.endsWith("/delta")) return original(input);
    if(throttle){
      failures++;
      deadline=Date.now()+600000;
      return Response.json({}, {status:429,headers:{"Retry-After":"600"}});
    }
    const driveId=url.pathname.includes("/drives/A/")?"A":"B";
    const file={...f.files[0],name:"marker-"+driveId+".txt",parentReference:{driveId,id:driveId.toLowerCase()}};
    return Response.json({value:[file],"@odata.deltaLink":url.origin+url.pathname+"?token=done"});
  });
  const stored=()=>{
    const binding=isolated.mock.results[0]!.value!;
    const reader=generationStore(db,binding.key,binding,()=>db.isOpen);
    try { return reader.read().data?.toString() ?? ""; }
    finally { reader.close(); }
  };
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(20000);
    throttle=true;
    await vi.advanceTimersByTimeAsync(120000);
    expect(failures).toBe(1);
    expect(stored()).toContain("marker-A.txt");
    expect(stored()).toContain("marker-B.txt");
    const before=requests;
    if(change==="withdrawn") delete f.root.agents["fixture-reader"];
    else Object.assign(f.root,{agents:null});
    await vi.advanceTimersByTimeAsync(31000);
    expect(requests).toBe(before);
    const after=stored();
    expect(after.includes("marker-A.txt")).toBe(change==="uncertain");
    expect(after).toContain("marker-B.txt");
    await vi.advanceTimersByTimeAsync(deadline-Date.now()-1);
    expect(requests).toBe(before);
    if(change==="withdrawn") {
      throttle=false;
      await vi.advanceTimersByTimeAsync(15001);
      expect(requests).toBeGreaterThan(before);
      expect(stored()).not.toContain("marker-A.txt");
    }
  } finally {await f.service().stop(); db.close(); vi.useRealTimers();}
});

it("452: retire revoked lease during provider embargo",async()=>{
  vi.useFakeTimers();
  const f=fixture(false,true,true,undefined,true);
  f.root.path="/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions="trusted";
  const db=syntheticLease();
  const original=globalThis.fetch;
  let fail=false, failures=0;
  vi.stubGlobal("fetch",async(input:string)=>{
    const url=new URL(input);
    if(input.includes("AGENTS.md")) return Response.json({error:{code:"itemNotFound"}},{status:404});
    if(fail && url.pathname.endsWith("/drives/B/items/b/delta")){
      failures++;
      return Response.json({}, {status:429,headers:{"Retry-After":"600"}});
    }
    return original(input);
  });
  const count=()=>db.prepare("SELECT count(*) AS n FROM connection_v1 WHERE payload IS NOT NULL").get()?.n;
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(10000);
    fail=true;
    await vi.advanceTimersByTimeAsync(120000);
    expect(failures).toBe(1);
    expect(count()).toBe(1);
    isolated.mockReturnValue(undefined);
    await vi.advanceTimersByTimeAsync(31000);
    expect(count()).toBe(0);
    expect(failures).toBe(1);
  } finally {await f.service().stop(); db.close(); vi.useRealTimers();}
});

it.each([undefined,"another-user"])("452: no acquisition with invalid identity %s",async proof=>{
  vi.useFakeTimers();
  const f=fixture(false,true,true,undefined,true);
  f.root.path="/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions="trusted";
  const db=syntheticLease();
  const identity=vi.mocked(credentialProof.catalogPrincipal).mockReturnValue(proof);
  const original=globalThis.fetch;
  let pages=0;
  vi.stubGlobal("fetch",async(input:string)=>{
    if(new URL(input).pathname.endsWith("/delta")) pages++;
    return original(input);
  });
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(10000);
    expect(identity).toHaveBeenCalledWith(expect.any(AbortSignal),"test-only");
    expect(pages).toBe(0);
    expect(db.prepare("SELECT count(*) AS n FROM connection_v1 WHERE payload IS NOT NULL").get()?.n).toBe(0);
  } finally {await f.service().stop(); db.close(); vi.useRealTimers();}
});

it.each([false,true])("449: nested local hit stays partial with an unbound sibling shortcut=%s",async sibling=>{
  vi.useFakeTimers();
  const f=fixture(false,true,true,undefined,true);
  Object.assign(f.root,{path:"/Library",agents_instructions:"trusted"});
  delete f.root.shortcut_bindings;
  const provider=globalThis.fetch;
  const folder={id:"sub",name:"Sub",folder:{},eTag:"v1",parentReference:{driveId:"A",id:"a"}};
  const file={...f.files[0]!,parentReference:{driveId:"A",id:"sub"}};
  const rows=sibling?[folder,f.edges[0]!]:[folder];
  const paths:string[]=[];
  let denied=false;
  vi.stubGlobal("fetch",async(input:string)=>{
    const path=decodeURIComponent(new URL(input).pathname.slice("/v1.0".length));
    paths.push(path);
    if(path.includes("AGENTS.md")) return Response.json({error:{code:"itemNotFound"}},{status:404});
    if(path.startsWith("/drives/B/")) return Response.json({},{status:403});
    if(path==="/drives/A/items/a/children") return Response.json({value:rows});
    if(path==="/drives/A/items/sub/children") return Response.json({value:[file]});
    if(path==="/drives/A/items/a:/Sub:" || path==="/drives/A/items/sub") return Response.json(folder);
    if(path==="/drives/A/items/sub:/"+file.name+":" || path==="/drives/A/items/f0")
      return denied?Response.json({},{status:403}):Response.json(file);
    return provider(input);
  });
  const db=syntheticLease();
  const params={location:undefined,accountId:"work",rootLabel:f.root.label,mode:"filename_exact",query:file.name,findAll:false,search_strategy:"fast"};
  try {
    expect(await f.acknowledge({accountId:"work",relativeDirectory:"Sub"})).toMatchObject({acknowledgementRequired:false});
    expect(paths.some(path=>path.endsWith("/children"))).toBe(false);
    f.service().start();
    await vi.advanceTimersByTimeAsync(15000);
    expect(paths).toContain("/drives/A/items/a/children");
    expect(paths.some(path=>path.startsWith("/drives/B/"))).toBe(false);
    const start=paths.length;
    const result=await f.run(params);
    expect(result).toMatchObject({items:[{id:file.id,relative_path:"Sub/"+file.name}],
      scan_complete:false,coverage:{catalog_status:"partial"}});
    expect(result.coverage.catalog_no_match).not.toBe(true);
    expect(paths.slice(start).some(path=>path.includes(file.name)||path.endsWith("/f0"))).toBe(true);
    denied=true;
    const blocked=await f.run(params);
    expect(blocked).toMatchObject({items:[],scan_complete:false});
    expect(blocked.coverage?.catalog_no_match).not.toBe(true);
    expect(paths.filter(path=>path.endsWith("/items/sub:/"+file.name+":"))).toHaveLength(2);
    expect(paths.some(path=>path.startsWith("/drives/B/"))).toBe(false);
    expect(paths.slice(start).some(path=>path.endsWith("/children"))).toBe(false);
  } finally {await f.service().stop(); db.close(); vi.useRealTimers();}
});

it.each([false,true])("449: pinned local folder snapshot excludes unbound links (shortcut=%s)",async shortcut=>{
  vi.useFakeTimers();
  const f=fixture(false,shortcut,true,undefined,true);
  Object.assign(f.root,{path:"/Library",agents_instructions:"trusted"});
  delete f.root.shortcut_bindings;
  const provider=globalThis.fetch;
  vi.stubGlobal("fetch",async(input:string)=>decodeURIComponent(new URL(input).pathname)==="/v1.0/drives/A/items/a:/AGENTS.md:/content"
    ? Response.json({error:{code:"itemNotFound"}},{status:404}) : provider(input));
  const db=syntheticLease();
  const params={location:undefined,accountId:"work",rootLabel:f.root.label,mode:"filename_exact",query:f.files[0]!.name,findAll:false};
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(15000);
    expect(f.calls).toContain("/drives/A/items/a/children");
    expect(f.calls.every(p=>["/drives/A/items/a","/drives/A/items/a/children"].includes(p))).toBe(true);
    f.calls.length=0;
    const result=await f.run(params);
    if(shortcut) expect(result).toMatchObject({ok:true,items:[]});
    else expect(result).toMatchObject({items:[{id:"f0"}],scan_complete:false,coverage:{catalog_status:"partial"}});
    const miss=await f.run({...params,query:"absent.txt"});
    expect(miss).toMatchObject({ok:true,items:[],scan_complete:false});
    expect(miss.coverage?.catalog_no_match).not.toBe(true);
    expect(miss.coverage?.catalog_status).not.toBe("synced");
    expect(f.calls.some(p=>p.includes("/drives/B/") || /\/(children|delta)$/.test(p))).toBe(false);
  } finally {await f.service().stop(); db.close(); vi.useRealTimers();}
});

it.each([403,501,200])("449: unconfirmed pinned folder (%i) never enumerates",async status=>{
  vi.useFakeTimers();
  const f=fixture(false,false,true,undefined,true);
  Object.assign(f.root,{path:"/Library",agents_instructions:"trusted"});
  delete f.root.shortcut_bindings;
  const db=syntheticLease();
  const paths:string[]=[];
  vi.stubGlobal("fetch",async(input:string)=>{
    paths.push(new URL(input).pathname);
    return Response.json({id:"wrong",parentReference:{driveId:"A"},folder:{}},{status});
  });
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(45000);
    expect([...new Set(paths)]).toEqual(["/v1.0/drives/A/items/a"]);
  } finally {await f.service().stop(); db.close(); vi.useRealTimers();}
});

it("446: default connection follows first and last reader without setup", async () => {
  vi.useFakeTimers();
  const f = fixture(false, true, true, {label:"documents", policyOnly:true}, true);
  if (!("policy" in f.config)) throw Error("missing default policy");
  f.root.path = "/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions = "trusted";
  const readers = f.root.agents;
  f.root.agents = {};
  const db = syntheticLease();
  isolated.mockReturnValue(Object.freeze({account:"@legacy",tenant:"demo",principal:"fixture",epoch:"one",db,key:randomBytes(32)}));
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(5000);
    const feeds = () => f.calls.filter(path => path.endsWith("/delta"));
    expect(feeds()).toHaveLength(0);
    f.root.agents = readers;
    await vi.advanceTimersByTimeAsync(65000);
    expect(feeds().some(path => path.startsWith("/drives/A/"))).toBe(true);
    f.root.agents = {};
    const count = feeds().length;
    await vi.advanceTimersByTimeAsync(65000);
    expect(feeds()).toHaveLength(count);
  } finally {
    await f.service().stop();
    db.close();
    vi.useRealTimers();
  }
});

it("450: an unchanged root delta fences a direct miss until reconciliation", async () => {
  const factory=vi.spyOn(await import("./connection-queue.js"),"connectionQueue");
  vi.useFakeTimers();
  const f = fixture(false, true, true, undefined, true);
  f.root.path = "/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions = "trusted";
  const db = syntheticLease();
  const mirror = f.edges[1]!.remoteItem;
  mirror.id = "c";
  mirror.parentReference.driveId = "C";
  const file = (driveId: string, id: string, name: string) => ({
    ...f.files[0]!, id, name, parentReference: { driveId, id: driveId.toLowerCase() },
  });
  const feeds = [
    ["A", [...f.edges, file("A", "local", "Atlas.txt")]],
    ["B", [file("B", "north", "Birch.txt")]],
    ["C", [file("C", "south", "Cedar.txt")]],
  ] as const;
  const original = globalThis.fetch;
  const scans: string[] = [];
  vi.stubGlobal("fetch", async (input: string) => {
    const url = new URL(input);
    const path = decodeURIComponent(url.pathname);
    if (path.includes("AGENTS.md")) return Response.json({error:{code:"itemNotFound"}}, {status:404});
    if (/\/(children|delta)$|\/search\(/.test(path)) scans.push(path);
    for (const [drive, rows] of feeds) {
      const base = "/drives/" + drive + "/items/" + drive.toLowerCase();
      if (path.endsWith(base + "/delta")) {
        const value = url.searchParams.has("token") ? [] : rows;
        url.searchParams.set("token", "synthetic-page");
        return Response.json({value, "@odata.deltaLink": url.href});
      }
      if (path.endsWith(base + "/children")) return Response.json({value:rows});
      if (drive === "C" && path.endsWith(base)) return Response.json(mirror);
      for (const row of rows) {
        if (path.endsWith(base + ":/" + row.name + ":") ||
            path.endsWith("/drives/" + drive + "/items/" + row.id)) return Response.json(row);
      }
    }
    return original(input);
  });
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(10000);
    const pass=factory.mock.results.at(-1)!.value;
    const signal=new AbortController().signal;
    const sample=async()=>{
      scans.length=0;
      const result=await f.run({location:undefined,accountId:"work",rootLabel:f.root.label,
        mode:"filename_exact",query:"Absent.txt",directOnly:true,search_strategy:"fast",findAll:false});
      expect(scans).toEqual([]);
      expect(result.items).toEqual([]);
      expect(JSON.stringify(result)).not.toContain("root_pending");
      return result.coverage;
    };
    expect((await sample()).catalog_no_match).toBe(true);
    vi.setSystemTime(Date.now()+120001);
    await pass(signal);
    expect(scans).toEqual(["/v1.0/drives/A/items/a/delta"]);
    f.logger.info.mockClear();
    const pending=await sample();
    expect(pending.catalog_reason).toBe("request_unavailable");
    expect(pending.catalog_as_of).toBeUndefined();
    expect(pending.catalog_no_match).not.toBe(true);
    expect(f.logger.info.mock.calls.flat().join("")).toContain('"proof":"root_pending"');
    for(let i=0;i<8 && !scans.includes("/v1.0/drives/A/items/a/children");i++) await pass(signal);
    expect(scans).toContain("/v1.0/drives/A/items/a/children");
    expect((await sample()).catalog_no_match).toBe(true);
  } finally {
    await f.service().stop();
    db.close();
    vi.useRealTimers();
    factory.mockRestore();
  }
});

// #528: synthetic controls, not a reconstruction of any private case.
// Keep the oracle literal: never derive the expected identity from the feed.
it("528: registered 9 ranked, 3 exact and 4 dated controls survive restart and resync", async () => {
  const ranked = [
    ["R01", "Atlas", "", true, "local", "Atlas.txt"],
    ["R02", "Atlas.txt", "", false, "local", "Atlas.txt"],
    ["R03", "Atlas.txt", "", true, "local", "Atlas.txt"],
    ["R04", "Birch", "Shared", true, "north", "Shared/Birch.txt"],
    ["R05", "Birch.txt", "Shared", false, "north", "Shared/Birch.txt"],
    ["R06", "Birch.txt", "", false, "north", "Shared/Birch.txt"],
    ["R07", "Cedar", "Mirror", true, "south", "Mirror/Cedar.txt"],
    ["R08", "Cedar.txt", "Mirror", false, "south", "Mirror/Cedar.txt"],
    ["R09", "Cedar.txt", "", false, "south", "Mirror/Cedar.txt"],
  ] as const;
  const exact = [
    ["E01", "ATLAS.txt", "", true, "local", "Atlas.txt"],
    ["E02", "BIRCH.txt", "Shared", false, "north", "Shared/Birch.txt"],
    ["E03", "CEDAR.txt", "Mirror", false, "south", "Mirror/Cedar.txt"],
  ] as const;
  const misses = [
    ["N01", "", true], ["N02", "Shared", false], ["N03", "Mirror", false], ["N04", "", false],
  ] as const;
  vi.useFakeTimers();
  const f = fixture(false, true, true, undefined, true);
  f.root.path = "/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions = "trusted";
  const db = syntheticLease();
  const mirror = f.edges[1]!.remoteItem;
  mirror.id = "c";
  mirror.parentReference.driveId = "C";
  const file = (driveId: string, id: string, name: string) => ({
    ...f.files[0]!, id, name, parentReference: { driveId, id: driveId.toLowerCase() },
  });
  const feeds = [
    ["A", [...f.edges, file("A", "local", "Atlas.txt")]],
    ["B", [file("B", "north", "Birch.txt")]],
    ["C", [file("C", "south", "Cedar.txt")]],
  ] as const;
  const original = globalThis.fetch;
  const scans: string[] = [];
  vi.stubGlobal("fetch", async (input: string) => {
    const url = new URL(input);
    const path = decodeURIComponent(url.pathname);
    if (path.includes("AGENTS.md")) return Response.json({error:{code:"itemNotFound"}}, {status:404});
    if (/\/(children|delta)$|\/search\(/.test(path)) scans.push(path);
    for (const [drive, rows] of feeds) {
      const base = "/drives/" + drive + "/items/" + drive.toLowerCase();
      if (path.endsWith(base + "/delta")) return Response.json({
        value: rows, "@odata.deltaLink": url.origin + url.pathname + "?token=done",
      });
      if (path.endsWith(base + "/children")) return Response.json({value:rows});
      if (drive === "C" && path.endsWith(base)) return Response.json(mirror);
      for (const row of rows) {
        if (path.endsWith(base + ":/" + row.name + ":") ||
            path.endsWith("/drives/" + drive + "/items/" + row.id)) return Response.json(row);
      }
    }
    return original(input);
  });
  try {
    for (const phase of ["initial", "restart"] as const) {
      if (phase === "restart") {
        await f.service().stop();
        instructions.clear();
        f.restart(); // Same synthetic DB, principal, epoch and key; new registration.
      }
      scans.length = 0;
      f.service().start();
      await vi.advanceTimersByTimeAsync(10000);
      for (const drive of ["A","B","C"]) {
        expect(scans, phase).toContain("/v1.0/drives/" + drive + "/items/" + drive.toLowerCase() + "/delta");
      }
      scans.length = 0;
      const params = {location:undefined, accountId:"work", rootLabel:f.root.label,
        search_strategy:"fast", findAll:false};
      for (const [mode, cases] of [["filename_ranked", ranked], ["filename_exact", exact]] as const) {
        for (const [id, query, relativePath, directOnly, item, path] of cases) {
          const result = await f.run({...params, mode, query, relativePath, directOnly});
          expect(result.items, phase + id).toMatchObject([{id:item, relative_path:path}]);
          expect(result.coverage?.catalog_no_match, phase + id).not.toBe(true);
        }
      }
      for (const [id, relativePath, directOnly] of misses) {
        const result = await f.run({...params, mode:"filename_exact", query:"Absent528.pdf", relativePath, directOnly});
        expect(result.items, phase + id).toEqual([]);
        expect(result.coverage, phase + id).toMatchObject({
          catalog_status:"synced", catalog_no_match:true, catalog_as_of:expect.any(String),
        });
        expect(result.scan_complete, phase + id).not.toBe(true);
      }
      expect(scans, phase).toEqual([]);
    }
  } finally {
    await f.service().stop();
    db.close();
    vi.useRealTimers();
  }
});

it.each([
  ["filename_ranked", "paging"],
  ["filename_ranked", "complete"], ["filename_ranked", "malformed"],
  ["filename_exact", "complete"], ["filename_exact", "malformed"],
  ["filename_ranked", "missing"], ["filename_exact", "missing"],
  ["filename_ranked", "instructions"], ["filename_exact", "scan"],
  ["filename_ranked", "absent"], ["filename_ranked", "ambiguous"],
  ["filename_ranked", "budget"], ["filename_ranked", "denied"],
] as const)("528: registered local candidate %s, %s", async (mode, scenario) => {
  vi.useFakeTimers();
  const f = fixture(false, true, true, {label:"documents", policyOnly:true, unpinned:true}, true);
  f.root.agents_instructions = "trusted";
  const db = syntheticLease();
  isolated.mockReturnValue(Object.freeze({account:"@legacy",tenant:"demo",principal:"fixture",epoch:"one",db,key:randomBytes(32)}));
  const local = {...f.files[0]!, id:"local", name:"Atlas.txt", parentReference:{driveId:"A", id:"a"}};
  const rows: (typeof local | typeof f.edges[number])[] = [local];
  // A missing feed can hide an equivalent route. A malformed ordinary
  // sibling, in contrast, is discarded by retention before projection.
  if (scenario === "complete" || scenario === "missing" || scenario === "scan" || scenario === "paging") rows.push(f.edges[0]!);
  if (scenario === "malformed") rows.push({...local, id:"other", name:".."});
  if (scenario === "absent") rows.shift();
  if (scenario === "ambiguous") rows.push({...local, id:"duplicate"});
  if (scenario === "budget") {
    for (let i=0; i<100; i++) rows.push({...local, id:"extra"+i, name:"Atlas-"+i+".txt"});
  }
  const provider = globalThis.fetch;
  const calls: string[] = [];
  vi.stubGlobal("fetch", async (input:string) => {
    const url = new URL(input);
    const path = decodeURIComponent(url.pathname);
    calls.push(path);
    if (scenario === "instructions") {
      if (path.endsWith(":/AGENTS.md:")) return Response.json({...local,id:"rule",name:"AGENTS.md",size:5});
      if (path.endsWith("/content")) return new Response("Rules");
    }
    if (path.includes("AGENTS.md")) return Response.json({error:{code:"itemNotFound"}}, {status:404});
    if (path.endsWith("/A/items/a/children")) return Response.json({value:rows});
    if (path.endsWith("/A/items/a/delta")) return Response.json({
      value:rows, "@odata.deltaLink":url.origin + url.pathname + "?token=done",
    });
    if (scenario === "paging" && path.endsWith("/B/items/b/delta"))
      return Response.json({value:[], "@odata.nextLink":url.origin + url.pathname + "?page=private"});
    if (scenario === "scan") {
      if (path.endsWith("/B/items/b/delta")) return Response.json({}, {status:404});
      if (path.endsWith("/B/items/b")) return Response.json({id:"b",folder:{},parentReference:{driveId:"B"}});
      if (path.endsWith("/B/items/b/children")) return Response.json({value:[]});
    }
    if (scenario === "missing" && path.includes("/drives/B/"))
      return Response.json({error:{code:"accessDenied"}}, {status:403});
    if (path.endsWith("/B/items/b/delta")) return Response.json({
      value:[], "@odata.deltaLink":url.origin + url.pathname + "?token=done",
    });
    if (path.endsWith("/A/items/a:/Atlas.txt:") || path.endsWith("/A/items/local")) {
      if (scenario === "denied") return Response.json({error:{code:"accessDenied"}}, {status:403});
      return Response.json(local);
    }
    return provider(input);
  });
  async function checkGap(gap:string){
    expect(f.logger.info.mock.calls.flat().join("")).not.toContain("microsoft_graph_search_inconclusive");
    const start=calls.length;
    const miss=await f.run({mode,query:"Absent.txt",search_strategy:"fast",findAll:false});
    expect(miss).toMatchObject({items:[],scan_complete:false});
    expect(miss.coverage?.catalog_no_match).not.toBe(true);
    expect(JSON.stringify(miss)).not.toMatch(/link_|progress|paging|private|incomplete_projection/);
    expect(calls.slice(start)).toEqual([]);
    expect(f.logger.info).toHaveBeenCalledWith(JSON.stringify({
      event:"microsoft_graph_search_inconclusive",phase:"projection",reason:"incomplete_projection",gap,
      ...(gap==="link_unconfirmed"?{progress:"paging"}:{}),
    }));
  }
  try {
    f.service().start();
    if (scenario === "paging") {
      for(let i=0;i<100 && !calls.includes("/v1.0/drives/B/items/b/delta");i++)
        await vi.advanceTimersByTimeAsync(100);
      expect(calls.filter(p=>p.endsWith("/B/items/b/delta"))).toHaveLength(1);
      expect(f.logger.info.mock.calls.flat().join("")).not.toContain("microsoft_graph_search_inconclusive");
      calls.length=0;
      const early=await f.run({mode,query:"Atlas",search_strategy:"fast",findAll:false});
      expect(early).toMatchObject({items:[{id:"local",relative_path:"Atlas.txt"}],scan_complete:false});
      expect(early.coverage?.catalog_no_match).not.toBe(true);
      expect(JSON.stringify(early)).not.toMatch(/link_unconfirmed|link_scan|progress|paging|private|Shared/);
      expect(calls).toEqual(["/v1.0/drives/A/items/a:/AGENTS.md:","/v1.0/drives/A/items/a:/Atlas.txt:"]);
      await checkGap("link_unconfirmed");
      return;
    }
    if (scenario === "scan") {
      // Probe returned 200, but the worker has not published the listing yet.
      for (let i=0;i<100 && !calls.includes("/v1.0/drives/B/items/b");i++)
        await vi.advanceTimersByTimeAsync(100);
      expect(calls).toEqual(["/v1.0/drives/A/items/a/delta","/v1.0/drives/A/items/a/children",
        "/v1.0/drives/B/items/b/delta","/v1.0/drives/B/items/b"]);
      calls.length=0;
      const early=await f.run({mode,query:"ATLAS.txt",search_strategy:"fast",findAll:false});
      expect(early).toMatchObject({items:[{id:"local",relative_path:"Atlas.txt"}],scan_complete:false});
      expect(early.coverage?.catalog_no_match).not.toBe(true);
      expect(JSON.stringify(early)).not.toMatch(/link_unconfirmed|link_scan|progress|paging|private|Shared/);
      expect(calls).toEqual(["/v1.0/drives/A/items/a:/AGENTS.md:","/v1.0/drives/A/items/a:/Atlas.txt:"]);
      await checkGap("link_scan");
      await vi.advanceTimersByTimeAsync(5000);
      expect(calls).toContain("/v1.0/drives/B/items/b/children");
    } else await vi.advanceTimersByTimeAsync(10000);
    if (scenario !== "scan") expect(calls).toContain("/v1.0/drives/A/items/a/delta");
    if (scenario === "complete" || scenario === "missing")
      expect(calls).toContain("/v1.0/drives/B/items/b/delta");
    calls.length = 0;
    const result = await f.run({
      mode, query:mode === "filename_ranked" ? "Atlas" : "ATLAS.txt", search_strategy:"fast", findAll:false});
    expect(calls.filter(path => /\/(children|delta)$|\/search\(/.test(path))).toEqual([]);
    if (scenario === "instructions") {
      expect(calls).toEqual(["/v1.0/drives/A/items/a:/AGENTS.md:", "/v1.0/drives/A/items/rule/content"]);
      expect(result.error).toMatch(/^onedrive_agents_instructions_required:/);
      return;
    }
    const expected = scenario === "scan" ? [] : ["/v1.0/drives/A/items/a:/AGENTS.md:"];
    if (scenario === "complete" || scenario === "scan" || scenario === "malformed" || scenario === "denied" || scenario === "missing")
      expected.push("/v1.0/drives/A/items/a:/Atlas.txt:");
    expect(calls).toEqual(expected);
    expect(result.scan_complete).toBe(false);
    expect(result.coverage?.catalog_no_match).not.toBe(true);
    if (scenario === "complete" || scenario === "scan" || scenario === "malformed" || scenario === "missing") {
      expect(result.items).toMatchObject([{id:"local", relative_path:"Atlas.txt"}]);
      if(scenario==="missing") await checkGap("link_failed");
    } else {
      expect(result.items).toEqual([]);
      expect(JSON.stringify(result)).not.toMatch(/link_failed|incomplete_projection|microsoft_graph_search_inconclusive/);
      const diagnostic = {
        ambiguous:{phase:"projection", reason:"ambiguous_alias"},
        budget:{phase:"projection", reason:"budget_exhausted"},
        absent:{phase:"empty"},
        denied:{phase:"verify"},
      }[scenario];
      expect(f.logger.info).toHaveBeenCalledWith(JSON.stringify({
        event:"microsoft_graph_search_inconclusive", ...diagnostic,
      }));
    }
  } finally {
    await f.service().stop();
    db.close();
    vi.useRealTimers();
  }
});

it.each((["filename_ranked", "filename_exact"] as const).flatMap(mode =>
  (["before probe", "validated"] as const).flatMap(stage =>
    (["gone", "403", "timeout", "rebound", "hidden alias"] as const)
      .map(scenario => ({mode, stage, scenario})))))(
  "528: direct $mode, $stage, $scenario", async ({mode, stage, scenario}) => {
  vi.useFakeTimers();
  const f = fixture(false, true, true, {label:"documents", policyOnly:true, unpinned:true}, true);
  f.root.agents_instructions = "trusted";
  const db = syntheticLease();
  isolated.mockReturnValue(Object.freeze({account:"@legacy",tenant:"demo",principal:"fixture",epoch:"one",db,key:randomBytes(32)}));
  const local = {...f.files[0]!, id:"local", name:"Atlas.txt", parentReference:{driveId:"A", id:"a"}};
  const edge = f.edges[0]!;
  const sub = {id:"sub", name:"Team", folder:{}, eTag:"v1", parentReference:{driveId:"A", id:"a"}};
  const hidden = scenario === "hidden alias";
  const rows = hidden ? [sub, {...local,parentReference:{driveId:"A",id:"sub"}}, edge] : [local, edge];
  const nested = {...edge, id:"nested", name:"Nested", parentReference:{driveId:"B",id:"b"}, remoteItem:sub};
  const provider = globalThis.fetch;
  const calls: string[] = [];
  let challenge=false;
  const gone = () => Response.json({error:{code:"itemNotFound"}}, {status:404});
  vi.stubGlobal("fetch", async (input:string) => {
    const url = new URL(input);
    const path = decodeURIComponent(url.pathname).replace("/v1.0/drives/", "");
    const fields = url.searchParams.get("$select");
    calls.push(path + (path === "B/items/b" ? "?" + fields : ""));
    // A restored B can conceal a second route to Team/Atlas.txt under its own rules.
    if (hidden && path === "B/items/b/children") return Response.json({value:[nested]});
    if (hidden && path === "B/items/b:/AGENTS.md:") return Response.json({
      ...local, name:"AGENTS.md", id:"rule", parentReference:{driveId:"B",id:"b"},
    });
    if (hidden && path === "A/items/a:/Team:") return Response.json(sub);
    if (hidden && path === "A/items/sub:/Atlas.txt:") return Response.json(rows[1]);
    if (path.includes("AGENTS.md")) return gone();
    if (path === "A/items/a/children") return Response.json({value:hidden ? [sub, edge] : rows});
    if (path === "A/items/a/delta") return Response.json({
      value:rows, "@odata.deltaLink":url.origin + url.pathname + "?token=done",
    });
    if (path === "B/items/b/delta") return gone();
    if (path === "B/items/b") {
      // Only the worker validates the missing target, never the successful search.
      return gone();
    }
    if (path === "A/items/a:/Atlas.txt:") {
      if(!challenge) return Response.json(local);
      if(scenario==="403") return Response.json({error:{code:"accessDenied"}},{status:403});
      if(scenario==="timeout") throw new DOMException("timeout","TimeoutError");
      if(scenario==="rebound") return Response.json({...local,id:"replacement"});
      return gone();
    }
    if(path==="A/items/local") return gone();
    return provider(input);
  });
  try {
    f.service().start();
    // Stop between real worker turns. A Delta 404 alone proves nothing.
    for (let i=0; i<100 && !calls.includes("B/items/b/delta"); i++)
      await vi.advanceTimersByTimeAsync(100);
    expect(calls).toEqual(["A/items/a/delta", "A/items/a/children", "B/items/b/delta"]);
    calls.length = 0;
    if (stage === "validated") {
      await vi.advanceTimersByTimeAsync(5000);
      expect(calls).toEqual(["B/items/b?id,parentReference,folder,remoteItem,file"]);
      calls.length = 0;
    }
    const result = await f.run({
      mode, query:mode === "filename_ranked" ? "Atlas" : "ATLAS.txt", search_strategy:"fast", findAll:false});
    expect(result.scan_complete).toBe(false);
    expect(result.coverage?.status).toBe("partial");
    expect(result.coverage?.catalog_no_match).not.toBe(true);
    const name=hidden?"Team/Atlas.txt":"Atlas.txt";
    expect(result.items).toMatchObject([{id:"local",relative_path:name,alias_paths:[name]}]);
    expect(result.continuation).toBeUndefined();
    expect(result.truncated).toBe(false);
    expect(JSON.stringify(result)).not.toMatch(/Shared|Nested|link_probe|link_missing/);
    expect(calls).toEqual(["A/items/a:/AGENTS.md:",...(hidden?
      ["A/items/a:/Team:","A/items/sub:/Atlas.txt:"]:["A/items/a:/Atlas.txt:"])]);
    expect(f.logger.info.mock.calls.map(([line])=>JSON.parse(line))).toEqual([
      {event:"microsoft_graph",tool:"onedrive_search",agent_id:"fixture-reader",ok:true,duration_ms:0},
    ]);
    // Fail the route actually used; no probe of B can substitute for this check.
    if(!hidden){
      calls.length=0;
      challenge=true;
      const attempt=f.run({mode,query:"Atlas.txt",search_strategy:"fast",findAll:false});
      if(scenario==="timeout") await vi.advanceTimersByTimeAsync(300);
      const denied=await attempt;
      expect(calls).toEqual(Array(scenario==="timeout"?3:1).fill("A/items/a:/Atlas.txt:"));
      expect(denied).toMatchObject({items:[],truncated:false,scan_complete:false});
      expect(denied.continuation).toBeUndefined();
      expect(denied.coverage?.catalog_no_match).not.toBe(true);
      expect(f.logger.info).toHaveBeenCalledWith(JSON.stringify({event:"microsoft_graph_search_inconclusive",
        phase:"prepare",gap:stage==="validated"?"link_missing":"link_probe"}));
    }
    calls.length=0;
    const miss=await f.run({mode,query:"Absent.txt",search_strategy:"fast",findAll:false});
    expect(miss.items).toEqual([]);
    expect(miss.coverage?.catalog_no_match).not.toBe(true);
    expect(calls).toEqual([]);
    expect(f.logger.info).toHaveBeenCalledWith(JSON.stringify({event:"microsoft_graph_search_inconclusive",
      phase:"projection",reason:"incomplete_projection",gap:stage==="validated"?"link_missing":"link_probe"}));
  } finally {
    await f.service().stop();
    db.close();
    vi.useRealTimers();
  }
});

it("446: registered default search returns linked hits and dated misses without an account selector", async () => {
  vi.useFakeTimers();
  const f = fixture(false, true, true, {label:"documents", policyOnly:true, unpinned:true}, true);
  if (!("policy" in f.config)) throw Error("missing default policy");
  f.root.agents_instructions = "trusted";
  const db = syntheticLease();
  isolated.mockReturnValue(Object.freeze({account:"@legacy",tenant:"demo",principal:"fixture",epoch:"one",db,key:randomBytes(32)}));
  const original = globalThis.fetch;
  vi.stubGlobal("fetch", async (input:string) => input.includes("AGENTS.md")
    ? Response.json({error:{code:"itemNotFound"}},{status:404}) : original(input));
  const search = (query:string) => f.run({mode:"filename_exact",query,findAll:false});
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(10000);
    f.calls.length = 0;
    const hit = await search("MÜLLER-007.txt");
    expect(hit.items).toContainEqual(expect.objectContaining({relative_path:expect.stringMatching(/^(Shared|Mirror)\/Müller-007\.txt$/)}));
    expect(hit.items.every((item:any) => item.accountId === undefined)).toBe(true);
    expect(await search("Absent446.pdf")).toMatchObject({
      scan_complete:false, noResults:false, next_action:"narrow",
      coverage:{
        status:"partial",terminal_reason:"children_snapshot",
        catalog_status:"synced",catalog_no_match:true,catalog_as_of:expect.any(String),
        sources:[{source:"catalog",reason:"incomplete",next_action:"narrow"}],
        enumeration_exhausted:null,index_exhausted:null,catalog_exhausted:null,inventory_complete:false
      }
    });
    expect(f.calls.filter(path => path.endsWith("/delta") || path.endsWith("/children"))).toEqual([]);
    vi.setSystemTime(Date.now()+300000);
    const expired = await search("Absent446.pdf");
    expect(expired.coverage.catalog_status).toBe("stale");
    expect(expired.coverage.catalog_no_match).not.toBe(true);
  } finally {
    await f.service().stop();
    db.close();
    vi.useRealTimers();
  }
});

it("446: isolates warning throttles without logging account names", async () => {
  vi.useFakeTimers();
  const f = fixture(false, true, true, {label:"documents", policyOnly:true}, true);
  const other = graphPolicyFixture();
  other.services.onedrive.allowed_roots[0].path = "/Separate";
  Object.assign(f.config, { accounts: { privatefixture: other } });
  isolated.mockImplementation(()=>{ throw Error("sensitive-fixture"); });
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(130000);
    expect(f.logger.warn.mock.calls.filter(([s])=>String(s).includes("connection catalog")))
      .toEqual([1,2].map(n=>["Microsoft Graph connection catalog unavailable: storage slot="+n]));
    expect(JSON.stringify(f.logger.warn.mock.calls)).not.toMatch(/sensitive-fixture|privatefixture|Separate/);
    expect(f.calls.some(path=>path.endsWith("/delta"))).toBe(false);
  } finally {
    await f.service().stop();
    isolated.mockReset();
    vi.useRealTimers();
  }
});

it("446: reports a bounded connection startup failure without raw details", async () => {
  vi.useFakeTimers();
  const f = fixture(false, true, true, {label:"documents", policyOnly:true}, true);
  if (!("policy" in f.config)) throw Error("missing default policy");
  isolated.mockImplementation(()=>{ throw Error("sensitive-fixture"); });
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(130000);
    expect(f.logger.warn.mock.calls.filter(([s])=>String(s).includes("connection catalog")))
      .toEqual([["Microsoft Graph connection catalog unavailable: storage"]]);
    expect(JSON.stringify(f.logger.warn.mock.calls)).not.toContain("sensitive-fixture");
    expect(f.calls.some(path=>path.endsWith("/delta"))).toBe(false);
  } finally {
    await f.service().stop();
    isolated.mockReset();
    vi.useRealTimers();
  }
});

it.each([true,false])("446: confirmed root instructions allow a dated miss only after linked preflight (present=%s)",async present=>{
  vi.useFakeTimers();
  const f=fixture(false,true,true,{label:"documents",policyOnly:true,unpinned:true},true);
  if(!("policy" in f.config)) throw Error("missing default policy");
  f.root.agents_instructions="trusted";
  const db=syntheticLease();
  isolated.mockReturnValue(Object.freeze({account:"@legacy",tenant:"demo",principal:"fixture",epoch:"one",db,key:randomBytes(32)}));
  const provider=globalThis.fetch;
  vi.stubGlobal("fetch",async(input:string)=>{
    const path=decodeURIComponent(new URL(input).pathname);
    if(present && path.endsWith("/A/items/a:/AGENTS.md:/content")) return new Response("Fixture instructions");
    if(present && path.endsWith("/A/items/a:/AGENTS.md:")) return Response.json({...f.files[0],name:"AGENTS.md",id:"rule",size:20,parentReference:{driveId:"A",id:"a"}});
    if(path.endsWith("/A/items/rule/content")) return new Response("Fixture instructions");
    if(path.includes("AGENTS.md")) return Response.json({error:{code:"itemNotFound"}},{status:404});
    const response=await provider(input);
    if(!path.endsWith("/A/items/a/delta")) return response;
    const body=await response.json();
    body.value.push({...f.files[0],name:"AGENTS.md",id:"rule",parentReference:{driveId:"A",id:"a"}});
    return Response.json(body);
  });
  const miss=()=>f.run({mode:"filename_exact",query:"Absent446.pdf",findAll:false});
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(10000);
    const challenge=await f.acknowledge({relativeDirectory:""});
    expect(challenge.acknowledgementRequired).toBe(present);
    if(!present) {
      expect((await miss()).coverage?.catalog_no_match).not.toBe(true);
      return;
    }
    expect(await f.acknowledge({relativeDirectory:"",acknowledgement:challenge.acknowledgement})).toMatchObject({acknowledgementRequired:false});
    expect((await miss()).coverage?.catalog_no_match).not.toBe(true);
    for(const relativeDirectory of ["Shared","Mirror"]) {
      const result=await f.acknowledge({relativeDirectory});
      expect(result.ok).toBe(true);
      if(result.acknowledgementRequired) await f.acknowledge({relativeDirectory,acknowledgement:result.acknowledgement});
    }
    f.calls.length=0;
    expect((await miss()).coverage).toMatchObject({catalog_status:"synced",catalog_no_match:true,catalog_as_of:expect.any(String)});
    const rule=await f.run({mode:"filename_exact",query:"AGENTS.md",findAll:false});
    expect(rule.coverage?.catalog_no_match).not.toBe(true);
    expect(f.calls.filter(path=>/\/(children|delta)$/.test(path))).toEqual([]);
  } finally { await f.service().stop(); db.close(); vi.useRealTimers(); }
});

it("446: isolates connection backoff while preserving the failed account delay", async () => {
  vi.useFakeTimers();
  const f = fixture(false, true, true, {label:"documents"}, true);
  const attempts: string[] = [];
  isolated.mockImplementation((_dir, account) => {
    attempts.push(account);
    if (account === "@legacy") throw Error("synthetic unavailable");
    return undefined;
  });
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(10000);
    expect(attempts.slice(0,2)).toEqual(["@legacy","legacy"]);
    await vi.advanceTimersByTimeAsync(50000);
    expect(attempts.filter(id=>id==="@legacy")).toHaveLength(1);
    await vi.advanceTimersByTimeAsync(15000);
    expect(attempts.filter(id=>id==="@legacy")).toHaveLength(2);
  } finally {
    await f.service().stop();
    isolated.mockReset();
    vi.useRealTimers();
  }
});

it.each([true,false])("446: fast default drive scopes linked results and misses (direct=%s)", async directOnly => {
  vi.useFakeTimers();
  const f = fixture(false, true, true, {label:"documents", policyOnly:true, unpinned:true}, true);
  if (!("policy" in f.config)) throw Error("missing default policy");
  f.root.agents_instructions = "trusted";
  const db = syntheticLease();
  isolated.mockReturnValue(Object.freeze({account:"@legacy",tenant:"demo",principal:"fixture",epoch:"one",db,key:randomBytes(32)}));
  const original = globalThis.fetch;
  vi.stubGlobal("fetch", async (input:string) => input.includes("AGENTS.md")
    ? Response.json({error:{code:"itemNotFound"}},{status:404}) : original(input));
  const search = (query:string) => f.run({mode:"filename_exact",query,findAll:false,search_strategy:"fast",relativePath:"Shared",directOnly});
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(10000);
    f.calls.length = 0;
    const hit = await search("MÜLLER-007.txt");
    expect(hit.items.map((row:any)=>row.relative_path)).toEqual(["Shared/Müller-007.txt"]);
    const ranked=await f.run({mode:"filename_ranked",query:"Müller-007.txt",findAll:false,search_strategy:"fast",relativePath:"Shared",directOnly});
    expect(ranked.items.map((row:any)=>row.relative_path)).toEqual(["Shared/Müller-007.txt"]);
    expect((await search("Absent446.pdf")).coverage).toMatchObject({
      catalog_status:"synced",catalog_no_match:true,catalog_as_of:expect.any(String)
    });
    expect(f.calls.filter(path=>path.endsWith("/delta") || path.endsWith("/children"))).toEqual([]);
  } finally {
    await f.service().stop();
    db.close();
    vi.useRealTimers();
  }
});

it.each([false,true])("446: reliable exact scoped hit without waiting for the catalog (revoked=%s)", async revoked => {
  const f=fixture(false,true,true,undefined,true);
  f.root.path="/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions="trusted";
  const original=globalThis.fetch;
  vi.stubGlobal("fetch",async (input:string)=>input.includes("AGENTS.md")
    ? Response.json({error:{code:"itemNotFound"}},{status:404}) : original(input));
  if(revoked) f.revokeOnHit();
  const result=await f.run({location:undefined,accountId:"work",rootLabel:f.root.label,
    mode:"filename_exact",search_strategy:"reliable",relativePath:"Shared",query:"Müller-007.txt",findAll:false});
  if(revoked) {
    expect(result.code).toBe("access_denied");
    expect(result.items).toBeUndefined();
    return;
  }
  expect(result.items).toMatchObject([{id:"f0",relative_path:"Shared/Müller-007.txt",verification:"live_metadata"}]);
  expect(result.scan_complete).toBe(false);
  expect(f.calls.filter(path=>/\/(children|delta|content)$/.test(path))).toEqual([]);
});

it.each(["siblings","overflow","unacknowledged"])("446: fast cold miss: %s", async scenario => {
  vi.useFakeTimers();
  const f = fixture(false,true,true,undefined,true);
  f.root.path="/"; delete f.root.shortcut_bindings;
  f.root.agents_instructions = "trusted";
  const db = syntheticLease();
  isolated.mockReturnValue(Object.freeze({account:"work",tenant:"demo",principal:"fixture",epoch:"one",db,key:randomBytes(32)}));
  for(const name of (scenario==="overflow" ? ["Docs","Archive","Extra","Other"] : ["Docs","Archive"])) {
    const {file,...row}=f.files[0]!;
    f.files.push({...row,id:name,name,folder:{}} as any);
  }
  const provider=globalThis.fetch;
  vi.stubGlobal("fetch",async(input:string)=>{
    const path=decodeURIComponent(new URL(input).pathname);
    if(path.endsWith("/A/items/a:/AGENTS.md:/content")) return new Response("Fixture instructions");
    if(path.endsWith("/A/items/a:/AGENTS.md:")) return Response.json({...f.files[0],name:"AGENTS.md",id:"rule",size:20,parentReference:{driveId:"A",id:"a"}});
    if(path.endsWith("/A/items/rule/content")) return new Response("Fixture instructions");
    if(scenario==="unacknowledged" && path.includes("Docs") && path.includes("AGENTS.md")) return path.endsWith("content") ? new Response("Nested") : Response.json({...f.files[0],name:"AGENTS.md",id:"nested",size:6,parentReference:{driveId:"A",id:"Docs"}});
    if(path.includes("AGENTS.md")) return Response.json({error:{code:"itemNotFound"}},{status:404});
    const response=await provider(input);
    if(!path.endsWith("/A/items/a/delta")) return response;
    const body=await response.json();
    body.value.push({...f.files[0],name:"AGENTS.md",id:"rule",parentReference:{driveId:"A",id:"a"}});
    return Response.json(body);
  });
  const search = (query:string) => f.run({accountId:"work",location:undefined,rootLabel:f.root.label,relativePath:"Shared",mode:"filename_exact",query,findAll:false,search_strategy:"fast"});
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(10000);
    for(const relativeDirectory of ["","Shared"]) {
      const result=await f.acknowledge({accountId:"work",relativeDirectory});
      expect(result.ok).toBe(true);
      if(result.acknowledgementRequired) await f.acknowledge({accountId:"work",relativeDirectory,acknowledgement:result.acknowledgement});
    }
    f.calls.length = 0;
    const result=await search("Absent446.pdf");
    if(scenario!=="siblings"){
      expect(result.coverage?.catalog_no_match).not.toBe(true);
      expect(result.scan_complete).not.toBe(true);
    } else expect(result.coverage).toMatchObject({
      catalog_status:"synced",catalog_no_match:true,catalog_as_of:expect.any(String)
    });
    expect(f.calls.filter(path => path.endsWith("/delta") || path.endsWith("/children"))).toEqual([]);
  } finally {
    await f.service().stop();
    db.close();
    vi.useRealTimers();
  }
});

it.each([false,true])("446: fast ranked linked filename fragment named=%s", async named => {
  vi.useFakeTimers();
  const f = fixture(false, true, true, named ? undefined : {label:"documents", policyOnly:true, unpinned:true}, true);
  if (named) { f.root.path="/"; delete f.root.shortcut_bindings; }
  f.root.agents_instructions = "trusted";
  const db = syntheticLease();
  isolated.mockReturnValue(Object.freeze({account:named ? "work" : "@legacy",tenant:"demo",principal:"fixture",epoch:"one",db,key:randomBytes(32)}));
  const original = globalThis.fetch;
  vi.stubGlobal("fetch", async (input:string) => input.includes("AGENTS.md")
    ? Response.json({error:{code:"itemNotFound"}},{status:404}) : original(input));
  const search = (query:string) => f.run({...(named ? {accountId:"work",location:undefined,rootLabel:f.root.label} : {}),mode:"filename_ranked",search_strategy:"fast",query,findAll:false});
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(10000);
    f.calls.length = 0;
    const hit = await search("Müller");
    expect(hit.items).toContainEqual(expect.objectContaining({relative_path:expect.stringMatching(/^(Shared|Mirror)\/Müller-007\.txt$/)}));
    expect(hit.items.every((item:any) => item.accountId === (named ? "work" : undefined))).toBe(true);
    const numbered=await search("Müller-008");
    expect(numbered.items.map((item:any)=>item.relative_path)).toEqual([expect.stringMatching(/^(Shared|Mirror)\/Müller-008\.txt$/)]);
    expect(f.calls.filter(path => path.endsWith("/delta") || path.endsWith("/children"))).toEqual([]);
  } finally {
    await f.service().stop();
    db.close();
    vi.useRealTimers();
  }
});

it.each([["",false,false],["Shared",false,false],["Shared",true,false],["Shared",false,true]] as const)("446: full linked name at %s direct=%s incomplete=%s", async (relativePath,directOnly,incomplete) => {
  vi.useFakeTimers();
  const f = fixture(false, true, true, undefined, true);
  f.root.path="/"; delete f.root.shortcut_bindings;
  f.root.agents_instructions = "trusted";
  const db = syntheticLease();
  isolated.mockReturnValue(Object.freeze({account:"work",tenant:"demo",principal:"fixture",epoch:"one",db,key:randomBytes(32)}));
  const provider=globalThis.fetch;
  vi.stubGlobal("fetch",async(input:string)=>{
    const path=decodeURIComponent(new URL(input).pathname);
    if(path.endsWith("/A/items/a:/AGENTS.md:/content")) return new Response("Fixture instructions");
    if(path.endsWith("/A/items/a:/AGENTS.md:")) return Response.json({...f.files[0],name:"AGENTS.md",id:"rule",size:20,parentReference:{driveId:"A",id:"a"}});
    if(path.endsWith("/A/items/rule/content")) return new Response("Fixture instructions");
    if(path.includes("AGENTS.md")) return Response.json({error:{code:"itemNotFound"}},{status:404});
    if(incomplete && path.includes("/drives/C/")) return Response.json({error:{code:"accessDenied"}},{status:403});
    const response=await provider(input);
    if(!path.endsWith("/A/items/a/delta")) return response;
    const body=await response.json();
    if(incomplete) body.value.push({...f.edges[0],id:"Other",name:"Other",
      remoteItem:{...f.edges[0].remoteItem,id:"c",parentReference:{driveId:"C",id:"parent"}}});
    body.value.push({...f.files[0],name:"AGENTS.md",id:"rule",parentReference:{driveId:"A",id:"a"}});
    return Response.json(body);
  });
  const search = (query:string) => f.run({accountId:"work",location:undefined,rootLabel:f.root.label,
    mode:"filename_ranked",search_strategy:"fast",query,findAll:undefined,limit:100,
    ...(relativePath ? {relativePath}:{}),...(directOnly ? {directOnly}: {})});
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(10000);
    const params={accountId:"work",relativeDirectory:""};
    const challenge=await f.acknowledge(params);
    expect(challenge.acknowledgementRequired).toBe(true);
    expect(await f.acknowledge({...params,acknowledgement:challenge.acknowledgement})).toMatchObject({acknowledgementRequired:false});
    for(const relativeDirectory of ["Shared","Mirror"]) {
      expect(await f.acknowledge({accountId:"work",relativeDirectory})).toMatchObject({acknowledgementRequired:false});
    }
    const warm=await f.run({accountId:"work",location:undefined,rootLabel:f.root.label,mode:"filename_ranked",query:"Müller",findAll:false,variants:["Andere"]});
    await vi.advanceTimersByTimeAsync(10000);
    expect(warm.ok).toBe(true);
    f.calls.length = 0;
    const hit = await search("Müller-007.txt");
    expect(hit.items).toContainEqual(expect.objectContaining({relative_path:relativePath ? "Shared/Müller-007.txt" : expect.stringMatching(/^(Shared|Mirror)\/Müller-007\.txt$/)}));
    expect(hit.items.every((item:any) => item.accountId === "work")).toBe(true);
    if (directOnly) {
      const pageParams = { accountId:"work", location:undefined, rootLabel:f.root.label, relativePath,
        directOnly, mode:"filename_ranked", search_strategy:"fast", query:"Müller", findAll:undefined, limit:1 };
      const first = await f.run(pageParams);
      expect(first).toMatchObject({items:[{relative_path:expect.stringMatching(/^Shared\//)}], continuation:expect.any(String)});
      const second = await f.run({...pageParams, continuation:first.continuation});
      expect(second).toMatchObject({items:[{relative_path:expect.stringMatching(/^Shared\//)}]});
      expect(second.items[0].relative_path).not.toBe(first.items[0].relative_path);
    }
    expect(f.calls.filter(path => path.endsWith("/delta") || path.endsWith("/children"))).toEqual([]);
  } finally {
    await f.service().stop();
    db.close();
    vi.useRealTimers();
  }
});

it.each([
  ["filename_ranked","Shared"],["filename_exact","Shared"],
  ["filename_ranked",undefined],["filename_exact",undefined],
] as const)("453: maintenance allows verified %s linked hits under %s but not denied routes",async(mode,relativePath)=>{
  vi.useFakeTimers();
  const f=fixture(false,true,true,undefined,true);
  f.root.path="/"; delete f.root.shortcut_bindings;
  f.root.agents_instructions="trusted";
  const db=syntheticLease();
  isolated.mockReturnValue(Object.freeze({account:"work",tenant:"demo",principal:"fixture",epoch:"one",db,key:randomBytes(32)}));
  const provider=globalThis.fetch;
  let denied=false;
  vi.stubGlobal("fetch",async(input:string)=>{
    const path=decodeURIComponent(new URL(input).pathname);
    if(denied && path.endsWith("/A/items/a:/Mirror:")) return Response.json({error:{code:"accessDenied"}},{status:403});
    if(path.includes("AGENTS.md")) return Response.json({error:{code:"itemNotFound"}},{status:404});
    return provider(input);
  });
  const catalog=await import("./onedrive-catalog-search.js");
  const original=catalog.catalogSearch;
  let lockOwner="maintenance";
  const spy=vi.spyOn(catalog,"catalogSearch").mockImplementation(async(api,request)=>{
    if(!request.maintenanceBusy) return original(api,request);
    if(lockOwner==="blocked") request.blockLiveFallback?.();
    // Root searches encounter the same lock in local and combined partitions.
    for(let i=0;i<(request.path ? 1 : 2);i++){
      if(lockOwner!=="interactive") request.maintenanceBusy();
      request.unavailable?.("busy");
      request.blockLiveFallback?.();
    }
    return undefined;
  });
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(10000);
    for(const relativeDirectory of ["","Shared","Mirror"])
      expect(await f.acknowledge({accountId:"work",relativeDirectory})).toMatchObject({acknowledgementRequired:false});
    const search=()=>f.run({accountId:"work",location:undefined,rootLabel:f.root.label,
      relativePath,mode,query:"Müller-007.txt",search_strategy:"fast",findAll:false,limit:100});
    f.calls.length=0;
    for(lockOwner of ["interactive","blocked"]){
      const stopped=await search();
      expect(stopped.items).toEqual([]);
      expect(stopped.coverage.catalog_no_match).not.toBe(true);
    }
    lockOwner="maintenance";
    const found=await search();
    if(relativePath) expect(found.items).toMatchObject([{relative_path:"Shared/Müller-007.txt"}]);
    else expect(found.items).toMatchObject([{relative_path:"Mirror/Müller-007.txt",
      alias_paths:["Mirror/Müller-007.txt","Shared/Müller-007.txt"]}]);
    denied=true;
    const allowed=await search();
    expect(allowed.items).toMatchObject([{relative_path:"Shared/Müller-007.txt",alias_paths:["Shared/Müller-007.txt"]}]);
    expect(JSON.stringify(allowed)).not.toContain("Mirror");
    expect(allowed.coverage.catalog_no_match).not.toBe(true);
    f.files[0]!.eTag="changed";
    const rejected=await search();
    expect(rejected.items).toEqual([]);
    expect(rejected.coverage.catalog_no_match).not.toBe(true);
    expect(f.calls.filter(p=>p.endsWith("/children")||p.endsWith("/delta"))).toEqual([]);
  } finally {spy.mockRestore();await f.service().stop();db.close();vi.useRealTimers();}
});

it("453: fast linked search withholds unproven aliases and recovers after 403 without reset",async()=>{
  const relativePath="Shared";
  vi.useFakeTimers();
  const f = fixture(false, true, true, undefined, true);
  f.root.path="/"; delete f.root.shortcut_bindings;
  f.root.agents_instructions = "trusted";
  const db = syntheticLease();
  isolated.mockReturnValue(Object.freeze({account:"work",tenant:"demo",principal:"fixture",epoch:"one",db,key:randomBytes(32)}));
  let restored=false;
  const responses:number[]=[];
  const provider=globalThis.fetch;
  vi.stubGlobal("fetch",async(input:string)=>{
    const path=decodeURIComponent(new URL(input).pathname);
    if(path.endsWith("/A/items/a:/AGENTS.md:/content")) return new Response("Fixture instructions");
    if(path.endsWith("/A/items/a:/AGENTS.md:")) return Response.json({...f.files[0],name:"AGENTS.md",id:"rule",size:20,parentReference:{driveId:"A",id:"a"}});
    if(path.endsWith("/A/items/rule/content")) return new Response("Fixture instructions");
    if(path.includes("AGENTS.md")) return Response.json({error:{code:"itemNotFound"}},{status:404});
    if(path.includes("/drives/C/")) {
      if(path.endsWith("/delta")) responses.push(restored ? 200 : 403);
      if(restored && path.endsWith("/delta")) return Response.json({value:[],"@odata.deltaLink":new URL(input).origin+new URL(input).pathname+"?token=done"});
      return Response.json({error:{code:"accessDenied"}},{status:403});
    }
    const response=await provider(input);
    if(!path.endsWith("/A/items/a/delta")) return response;
    const body=await response.json();
    body.value.push({...f.edges[0],id:"Other",name:"Other",
      remoteItem:{...f.edges[0].remoteItem,id:"c",parentReference:{driveId:"C",id:"parent"}}});
    body.value.push({...f.files[0],name:"AGENTS.md",id:"rule",parentReference:{driveId:"A",id:"a"}});
    return Response.json(body);
  });
  try {
    f.service().start();
    // No timer tick before search.
    const params={accountId:"work",relativeDirectory:""};
    const challenge=await f.acknowledge(params);
    expect(challenge.acknowledgementRequired).toBe(true);
    expect(await f.acknowledge({...params,acknowledgement:challenge.acknowledgement})).toMatchObject({acknowledgementRequired:false});
    for(const relativeDirectory of ["Shared","Mirror"]) {
      expect(await f.acknowledge({accountId:"work",relativeDirectory})).toMatchObject({acknowledgementRequired:false});
    }
    for(const ms of [0,10000,60000]) {
      if(ms===60000) restored=true;
      if(ms) await vi.advanceTimersByTimeAsync(ms);
      if(ms) expect(responses.at(-1)).toBe(restored ? 200 : 403);
      for(const mode of ["filename_exact","filename_ranked"]) {
        const hit=await f.run({accountId:"work",location:undefined,rootLabel:f.root.label,relativePath,mode,query:"Müller-007.txt",search_strategy:"fast",findAll:undefined,limit:100});
        if(ms) {
          expect(JSON.stringify(hit)).not.toMatch(/Other|link_failed|inconclusive/);
          expect(hit.coverage?.catalog_no_match).not.toBe(true);
          expect(hit.items).toContainEqual(expect.objectContaining({relative_path:"Shared/Müller-007.txt"}));
          const miss=await f.run({accountId:"work",location:undefined,rootLabel:f.root.label,relativePath,
            mode,query:"Absent-446.txt",search_strategy:"fast",findAll:undefined,limit:100});
          expect(miss.items).toEqual([]);
          expect(miss.coverage?.catalog_no_match).not.toBe(true);
        }
        else {
          expect(hit.items).toEqual([]);
          expect(hit.coverage).toMatchObject({status:"partial",inventory_complete:false});
          expect(hit.coverage.catalog_no_match).toBeUndefined();
          expect(hit.coverage.catalog_as_of).toBeUndefined();
        }
      }
    }
  } finally {
    await f.service().stop();
    db.close();
    vi.useRealTimers();
  }
});

import * as syncProbe from "./onedrive-sync.js";
it.each(["cold","missing","stale","rebuilding","facet-root","facet-folder","hidden-root","hidden-folder","children-root","children-folder"] as const)("446: linked fast exact candidate with %s index or version", async kind=>{
  const childrenOnly=kind.startsWith("children-");
  const hidden=childrenOnly || kind.startsWith("hidden-");
  const recover=hidden || kind.startsWith("facet-");
  const relativePath=kind.endsWith("-root")?"":"Shared";
let removed=0;
  vi.useFakeTimers();
  const f = fixture(false, true, true, undefined, true);
  f.root.path="/"; delete f.root.shortcut_bindings;
  f.root.agents_instructions = "trusted";
  const db = syntheticLease();
  isolated.mockReturnValue(Object.freeze({account:"work",tenant:"demo",principal:"fixture",epoch:"one",db,key:randomBytes(32)}));
  const provider=globalThis.fetch;
  const local={...f.files[0],id:"localCopy",parentReference:{driveId:"A",id:"a"}};
  vi.stubGlobal("fetch",async(input:string,init?:RequestInit)=>{
    const path=decodeURIComponent(new URL(input).pathname);
    if(path.endsWith("/A/items/a:/AGENTS.md:/content")) return new Response("Fixture instructions");
    if(path.endsWith("/A/items/a:/AGENTS.md:")) return Response.json({...f.files[0],name:"AGENTS.md",id:"rule",size:20,parentReference:{driveId:"A",id:"a"}});
    if(path.endsWith("/A/items/rule/content")) return new Response("Fixture instructions");
    if(path.includes("AGENTS.md")) return Response.json({error:{code:"itemNotFound"}},{status:404});
    if(recover && (path.endsWith("/A/items/localCopy") || path.endsWith("/A/items/a:/Müller-007.txt:")))
      return Response.json(local);
    const response=await provider(input);
    if(kind==="missing" && path.includes("/drives/B/") && path.endsWith("/delta")){
      const b=await response.json(); for(const row of b.value) if(row.id==="f0"){delete row.eTag;removed++};return Response.json(b);
    }
    if(!path.endsWith("/A/items/a/delta")) return response;
    const body=await response.json();
    if(hidden){
      if(childrenOnly || new Headers(init?.headers).get("prefer")!=="Include-Feature=AddToOneDrive")
        body.value=body.value.filter((row:any)=>!row.remoteItem);
      body.value.push(local);
    }else if(recover){
      for(const row of body.value) if(row.remoteItem){delete row.remoteItem;row.folder={};removed++;}
      body.value.push(local);
    }
    body.value.push({...f.files[0],name:"AGENTS.md",id:"rule",parentReference:{driveId:"A",id:"a"}});
    return Response.json(body);
  });
  const search = (query:string) => f.run({accountId:"work",location:undefined,rootLabel:f.root.label,
    mode:"filename_ranked",search_strategy:"fast",query,findAll:undefined,limit:100,
    relativePath});
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(10000);
    const params={accountId:"work",relativeDirectory:""};
    const challenge=await f.acknowledge(params);
    expect(challenge.acknowledgementRequired).toBe(true);
    expect(await f.acknowledge({...params,acknowledgement:challenge.acknowledgement})).toMatchObject({acknowledgementRequired:false});
    for(const relativeDirectory of ["Shared","Mirror"]) {
      expect(await f.acknowledge({accountId:"work",relativeDirectory})).toMatchObject({acknowledgementRequired:false});
    }
if(!recover && !["cold","missing"].includes(kind)){
await f.run({accountId:"work",location:undefined,rootLabel:f.root.label,mode:"filename_ranked",query:"Müller",findAll:false,variants:["Andere"]});
await vi.advanceTimersByTimeAsync(10000);}
let inspections=0;
if(["stale","rebuilding"].includes(kind)) vi.spyOn(syncProbe,"inspectOneDriveCatalog").mockImplementation(()=>{inspections++;return {status:kind} as any});
f.calls.length=0;
const hit=await search("Müller-007.txt");
expect(hit.ok).toBe(true);
if(kind==="missing"){
  expect(removed).toBeGreaterThan(0);
  expect(hit.items).toEqual([]);
  expect(hit.coverage?.catalog_no_match).not.toBe(true);
}else if(recover){
  if(!hidden) expect(removed).toBe(2);
  expect(hit.items).toHaveLength(relativePath?1:2);
  if(!relativePath) expect(hit.items).toContainEqual(expect.objectContaining({relative_path:"Müller-007.txt"}));
  expect(hit.items).toContainEqual(expect.objectContaining({alias_paths:expect.arrayContaining(["Shared/Müller-007.txt"])}));
}else{
  if(kind!=="cold") expect(inspections).toBeGreaterThan(0);
  expect(hit.items).toEqual([expect.objectContaining({relative_path:"Shared/Müller-007.txt"})]);
}
expect(f.calls.filter(path=>path.endsWith("/children") || path.endsWith("/delta"))).toEqual([]);
}finally{vi.restoreAllMocks();await f.service().stop();db.close();vi.useRealTimers();}
});

it("446: verifies a linked hit while a real refresh holds children",async()=>{
  vi.useFakeTimers({shouldAdvanceTime:true});
  const f=fixture(false,true,true,undefined,true);
  f.root.path="/"; delete f.root.shortcut_bindings;
  f.root.agents_instructions="trusted";

  const stateDir=realpathSync(mkdtempSync(join(tmpdir(),"proof-446-")));
  dirs.push(stateDir);
  const key=randomBytes(32).toString("base64url");
  Object.assign(f.config,{credentialVaultKey:key}); publishedFeed.mockClear();
  const {createVaultCredential}=await import("./credential-vault.js");
  await createVaultCredential(stateDir,{clientId:"synthetic-client",refreshToken:"synthetic-refresh",
    tenant:"synthetic-tenant",scopes:["Files.Read","offline_access"]},key);
  const actual=await vi.importActual<typeof import("./credential.js")>("./credential.js");
  const mock=vi.mocked(tokenForAuthorizedOperation);
  const previous=mock.getMockImplementation()!;
  mock.mockImplementation(({signal})=>actual.tokenForAuthorizedOperation({stateDir,config:{credentialVaultKey:key},
    policy:graphPolicyFixture(),allowedScopes:["Files.Read"],signal,
    fetchFn:async()=>Response.json({access_token:"test-only",scope:"Files.Read",expires_in:3600})}));
  const host=await vi.importActual<typeof import("./connection-host.js")>("./connection-host.js");
  isolated.mockImplementation(host.isolatedGeneration);
  let proofs=0;
  const provider=globalThis.fetch;
  let hold=false, held=0, release!:()=>void;
  let missingLeaf=false, byId=0, fault="";
  const gate=new Promise<void>(r=>release=r);
  vi.stubGlobal("fetch",async(input:string)=>{
    const path=decodeURIComponent(new URL(input).pathname);
    if(path.endsWith("/me/drive")) {proofs++;return Response.json({id:"A",driveType:"business"});}
    if(path.includes("AGENTS.md")) return Response.json({error:{code:"itemNotFound"}},{status:404});
    if(fault==="alias" && path.endsWith("/items/a:/Mirror:"))
      return Response.json({...f.edges[1],id:"changed"});
    if(missingLeaf && path.endsWith("/items/b:/Müller-007.txt:"))
      return Response.json({error:{code:fault==="403"?"accessDenied":"itemNotFound"}},{status:fault==="403"?403:404});
    if(missingLeaf && path.endsWith("/drives/B/items/f0")) {
      byId++;
      if(fault==="revoke") f.root.agents["fixture-reader"].permissions.read=false;
      const changes:Record<string,object>={
        parent:{parentReference:{driveId:"B",id:"outside"}},
        drive:{parentReference:{driveId:"C",id:"b"}},
        id:{id:"other"},version:{eTag:"changed"},name:{name:"Other.txt"},folder:{folder:{}}
      };
      return Response.json({...f.files[0],...changes[fault]});
    }
    if(hold && path.endsWith("/children")) { held++; await gate; }
    return provider(input);
  });
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(1000);
    await vi.waitFor(()=>expect(proofs).toBeGreaterThan(0),{timeout:2500});
    const {setTimeout:pause}=await import("node:timers/promises");
    for(let n=0;n<200 && publishedFeed.mock.calls.length<2;n++) {await vi.advanceTimersByTimeAsync(100);await pause(10);}
    expect(publishedFeed.mock.calls.length).toBeGreaterThanOrEqual(2);
    for(const relativeDirectory of ["","Shared","Mirror"])
      expect(await f.acknowledge({accountId:"work",relativeDirectory})).toMatchObject({acknowledgementRequired:false});
    const cold=await f.run({accountId:"work",location:undefined,rootLabel:f.root.label,
      mode:"filename_ranked",query:"Müller-007.txt",search_strategy:"fast",findAll:false,limit:100});
    expect(cold.items,JSON.stringify(cold.coverage)).toMatchObject([{relative_path:"Mirror/Müller-007.txt"}]);
    for(const relativePath of [undefined,"Shared",undefined,"Shared"]) {
      const beforeListings=f.calls.filter(p=>p.endsWith("/children")).length;
      const exact=await f.run({accountId:"work",location:undefined,rootLabel:f.root.label,
        mode:"filename_exact",query:"Müller-007.txt",relativePath,search_strategy:"fast",findAll:false,limit:100});
      expect(exact.items,JSON.stringify(exact.coverage)).toMatchObject([{relative_path:(relativePath??"Mirror")+"/Müller-007.txt"}]);
      expect(f.calls.filter(p=>p.endsWith("/children")).length).toBe(beforeListings);
    }
    const ordinary=await f.run({accountId:"work",location:undefined,rootLabel:f.root.label,
      mode:"filename_exact",query:"Müller-007.txt",relativePath:"Shared",findAll:false,limit:100});
    expect(ordinary.items,JSON.stringify(ordinary.coverage)).toMatchObject([{relative_path:"Shared/Müller-007.txt"}]);
    hold=true;
    for(let i=0;i<600 && !held;i++) {await vi.advanceTimersByTimeAsync(1000);await pause(3);}
    expect(held).toBeGreaterThan(0);
    const before=held;
    const found=await f.run({accountId:"work",location:undefined,rootLabel:f.root.label,
      mode:"filename_ranked",query:"Müller-007.txt",search_strategy:"fast",findAll:false,limit:100});
    expect(held).toBe(before);
    expect(proofs).toBeGreaterThan(1);
    for(const directOnly of [false,true]) {
      const scoped=await f.run({accountId:"work",location:undefined,rootLabel:f.root.label,
        mode:"filename_ranked",query:"Müller-007.txt",relativePath:"Shared",directOnly,
        search_strategy:"fast",findAll:false,limit:100});
      expect(held).toBe(before);
      expect(scoped.items,JSON.stringify(scoped.coverage)).toMatchObject([{relative_path:"Shared/Müller-007.txt"}]);
    }
    expect(found.items,JSON.stringify(found.coverage)).toMatchObject([{relative_path:"Mirror/Müller-007.txt",
      alias_paths:["Mirror/Müller-007.txt","Shared/Müller-007.txt"]}]);
    missingLeaf=true;
    const search=()=>f.run({accountId:"work",location:undefined,rootLabel:f.root.label,
      mode:"filename_ranked",query:"Müller-007.txt",search_strategy:"fast",findAll:false,limit:100});
    const recovered=await search();
    expect(recovered.items,JSON.stringify(recovered.coverage)).toMatchObject([{relative_path:"Mirror/Müller-007.txt"}]);
    expect(byId).toBe(2);
    for(const relativePath of [undefined,"Shared"]) {
      const prior=byId;
      const exact=await f.run({accountId:"work",location:undefined,rootLabel:f.root.label,
        mode:"filename_exact",query:"Müller-007.txt",relativePath,search_strategy:"fast",findAll:false,limit:100});
      expect(exact.items,JSON.stringify(exact.coverage)).toMatchObject([{relative_path:(relativePath??"Mirror")+"/Müller-007.txt"}]);
      expect(byId-prior).toBe(relativePath?1:2);
    }
    for(fault of ["403","alias","parent","drive","id","version","name","folder","revoke"]) {
      const prior=byId;
      const result=await search();
      if(fault==="alias"){
        expect(result.items).toMatchObject([{relative_path:"Shared/Müller-007.txt",alias_paths:["Shared/Müller-007.txt"]}]);
        expect(JSON.stringify(result)).not.toContain("Mirror");
        expect(byId-prior).toBe(1);
      } else expect(result.items??[],fault).toEqual([]);
      expect(result.coverage?.catalog_no_match,fault).not.toBe(true);
      if(fault==="403") expect(byId).toBe(prior);
      else if(fault!=="alias") expect(byId,fault).toBeGreaterThan(prior);
    }
    expect(held).toBe(before);
  } finally {mock.mockImplementation(previous);hold=false;release();await vi.advanceTimersByTimeAsync(1000);await f.service().stop();vi.useRealTimers();}
});

it.each([["fast",false,false],["reliable",false,false],["fast",true,false],["reliable",true,false],["fast",false,true],["fast",true,true],["fast",false,false,true]] as const)("446: nine ranked scopes verify identity despite a local namesake (%s, missing=%s, paged=%s, rules=%s)",async (strategy,missing,paged,rules:boolean=false)=>{
  vi.useFakeTimers({shouldAdvanceTime:true});
  const f=fixture(false,true,true,undefined,true);
  f.root.path="/"; delete f.root.shortcut_bindings;
  f.root.agents_instructions="trusted";

  const stateDir=realpathSync(mkdtempSync(join(tmpdir(),"proof-446-")));
  dirs.push(stateDir);
  const key=randomBytes(32).toString("base64url");
  Object.assign(f.config,{credentialVaultKey:key}); publishedFeed.mockClear();
  const {createVaultCredential}=await import("./credential-vault.js");
  await createVaultCredential(stateDir,{clientId:"synthetic-client",refreshToken:"synthetic-refresh",
    tenant:"synthetic-tenant",scopes:["Files.Read","offline_access"]},key);
  const actual=await vi.importActual<typeof import("./credential.js")>("./credential.js");
  const mock=vi.mocked(tokenForAuthorizedOperation);
  const previous=mock.getMockImplementation()!;
  mock.mockImplementation(({signal})=>actual.tokenForAuthorizedOperation({stateDir,config:{credentialVaultKey:key},
    policy:graphPolicyFixture(),allowedScopes:["Files.Read"],signal,
    fetchFn:async()=>Response.json({access_token:"test-only",scope:"Files.Read",expires_in:3600})}));
  const host=await vi.importActual<typeof import("./connection-host.js")>("./connection-host.js");
  isolated.mockImplementation(host.isolatedGeneration);
  let externalRules=0,proofs=0,probes=0,rechecks=0,secondPages=0;
  let retarget=false,requiredFault:number|"retarget"=0,triggered=0,otherReads=0;
  const provider=globalThis.fetch;
  const folder={id:"sub",name:"Sub",folder:{},eTag:"v1",parentReference:{driveId:"B",id:"b"}};
  const linked=f.files.slice(0,2).map(row=>({...row,parentReference:{driveId:"B",id:"sub"}}));
  const local=[{...f.files[2]!,name:"Local.txt",id:"regular"},{...linked[1]!,id:"namesake"}]
    .map(row=>({...row,parentReference:{driveId:"A",id:"a"}}));
  vi.stubGlobal("fetch",async(input:string)=>{
    const url=new URL(input), path=decodeURIComponent(url.pathname);
    if(requiredFault && path.endsWith("/items/a:/Shared:")){
      triggered++;
      if(requiredFault===200) return Response.json({...f.edges[0],id:"replacement"});
      if(requiredFault==="retarget") return Response.json({...f.edges[0],remoteItem:{...f.edges[0]!.remoteItem,id:"outside"}});
      return Response.json({},{status:requiredFault});
    }
    if(path.endsWith("/items/a:/Other:")){
      otherReads++;
      if(retarget) return Response.json({...f.edges[0]!,id:"Other",name:"Other"});
    }
    if(path.endsWith("/items/forbidden/delta")) return Response.json({}, {status:404});
    if(path.endsWith("/items/forbidden")) {
      if(url.searchParams.get("$select")==="id") rechecks++;
      else probes++;
      return Response.json({},{status:404});
    }
    if(path.endsWith("/me/drive")) {proofs++;return Response.json({id:"A",driveType:"business"});}
    if(rules && path.includes("AGENTS.md") && !path.includes("/A/items/a:/AGENTS.md:")) externalRules++;
    if(rules) {
      for(const [suffix,driveId,id,rule] of [["/A/items/a:/AGENTS.md:","A","a","rootRule"],["/Shared/Sub/AGENTS.md:","B","sub","nestedRule"]] as const){
        const body="Synthetic "+rule;
        if(path.endsWith(suffix)) return Response.json({...f.files[0],name:"AGENTS.md",id:rule,size:body.length,parentReference:{driveId,id}});
        if(path.endsWith(suffix+"/content") || path.endsWith("/"+driveId+"/items/"+rule+"/content")) return new Response(body);
      }
    }
    if(path.includes("AGENTS.md")) return Response.json({error:{code:"itemNotFound"}},{status:404});
    for(const [base,rows] of [["/items/a",[...f.edges.slice(0,1),...(missing ? [{...f.edges[0]!,id:"Other",name:"Other",remoteItem:{...f.edges[0]!.remoteItem,id:"forbidden"}}] : []),...local]],["/items/b",[folder]],["/items/sub",linked]] as const){
      // A missing sibling must not suspend an unrelated multi-page feed.
      if(missing && paged && path.endsWith("/items/b/delta")){
        const page=Number(url.searchParams.get("page")??0);
        if(page<3) return Response.json({value:[],"@odata.nextLink":url.origin+url.pathname+"?page="+(page+1)});
      }
      if(path.endsWith(base+"/delta")) return Response.json({value:base==="/items/b"?[folder,...linked]:rows,"@odata.deltaLink":url.origin+url.pathname+"?token=done"});
      if(paged && base==="/items/a" && path.endsWith(base+"/children")){
        if(url.searchParams.get("$skiptoken")==="two") {secondPages++;return Response.json({value:rows.slice(0,1)});}
        return Response.json({value:rows.slice(1),"@odata.nextLink":url.origin+url.pathname+"?$skiptoken=two"});
      }
      if(path.endsWith(base+"/children")) return Response.json({value:rows});
      for(const row of rows) {
        if(path.endsWith(base+":/"+row.name+":")) return base==="/items/sub"
          ? Response.json({error:{code:"itemNotFound"}},{status:404}) : Response.json(row);
        if(path.endsWith("/items/"+row.id)) return Response.json(row);
      }
    }
    return provider(input);
  });
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(1000);
    await vi.waitFor(()=>expect(proofs).toBeGreaterThan(0),{timeout:2500});
    const {setTimeout:pause}=await import("node:timers/promises");
    for(let n=0;n<200 && publishedFeed.mock.calls.length<2;n++) {await vi.advanceTimersByTimeAsync(100);await pause(10);}
    expect(publishedFeed.mock.calls.length).toBeGreaterThanOrEqual(2);
    if(missing) {
      for(let n=0;n<100 && !probes;n++){await vi.advanceTimersByTimeAsync(250);await pause(10);}
      expect(probes).toBeGreaterThan(0);
    }
    if(paged) expect(secondPages).toBeGreaterThan(0);
    const parent="Shared/Sub";
    for(const relativeDirectory of ["","Shared",parent]){
      const params={accountId:"work",relativeDirectory};
      const check=await f.acknowledge(params);
      if(rules && relativeDirectory===""){
        expect(check).toMatchObject({acknowledgementRequired:true});
        expect(await f.acknowledge({...params,acknowledgement:check.acknowledgement}))
          .toMatchObject({acknowledgementRequired:false});
      } else expect(check).toMatchObject({acknowledgementRequired:false});
    }
    if(strategy==="fast"){
      const direct=await f.run({accountId:"work",location:undefined,rootLabel:f.root.label,
        mode:"filename_ranked",query:local[0]!.name,search_strategy:"fast",directOnly:true,findAll:false,limit:100});
      expect(direct.items).toContainEqual(expect.objectContaining({id:local[0]!.id,relative_path:local[0]!.name}));
      expect(direct.scan_complete).not.toBe(true);
      const stale=vi.spyOn(syncProbe,"inspectOneDriveCatalog").mockReturnValue({status:"stale",lastSync:0,units:[]});
      try{
        const searchDirect=()=>f.run({accountId:"work",location:undefined,rootLabel:f.root.label,
          mode:"filename_ranked",query:local[0]!.name,search_strategy:"fast",directOnly:true,findAll:false,limit:100});
        const checked=await searchDirect();
        expect(stale).toHaveBeenCalled();
        expect(checked.items).toContainEqual(expect.objectContaining({id:local[0]!.id,relative_path:local[0]!.name}));
        expect(checked.scan_complete).not.toBe(true);
        if(missing){
          retarget=true;
          const refused=await searchDirect();
          expect(f.logger.info.mock.calls.flat().join("")).not.toContain("microsoft_graph_search_inconclusive");
          expect(JSON.stringify(refused)).not.toContain("microsoft_graph_search_inconclusive");
          expect(refused.items).toMatchObject([{id:local[0]!.id,relative_path:local[0]!.name}]);
          expect(refused.scan_complete).not.toBe(true);
          expect(refused.coverage?.catalog_no_match).not.toBe(true);
        }
      }finally{retarget=false;stale.mockRestore();}
    }
    const targets=[...linked,local[0]!];
    const cases=[[0,parent,true],[0,"Shared"],[1,parent],[0,parent],[1,parent,true],[0],[1,"Shared"],[2],[1]] as const;
    for(const [i,relativePath,directOnly] of cases){
      const target=targets[i]!;
      const result=await f.run({accountId:"work",location:undefined,rootLabel:f.root.label,relativePath,directOnly,
        mode:"filename_ranked",query:target.name,search_strategy:strategy,findAll:false,limit:100});
      expect.soft(result.items,JSON.stringify([i,relativePath,result.coverage?.catalog_reason])).toContainEqual(
        expect.objectContaining({id:target.id,relative_path:(i===2?"":parent+"/")+target.name}));
    }
    expect(externalRules).toBe(0);
    if(missing) {
      expect(rechecks).toBe(0);
      if(strategy==="fast"){
        const before=rechecks;
        retarget=true;
        const changed=await f.run({accountId:"work",location:undefined,rootLabel:f.root.label,
          mode:"filename_ranked",query:local[0]!.name,search_strategy:"fast",findAll:false,limit:100});
        expect(changed.items).toMatchObject([{id:local[0]!.id,relative_path:local[0]!.name}]);
        expect(JSON.stringify(changed)).not.toContain("Other");
        expect(changed.coverage?.catalog_no_match).not.toBe(true);
        expect(rechecks).toBe(before);
        retarget=false;
      }
      if(strategy==="fast"){
        const request={accountId:"work",location:undefined,rootLabel:f.root.label,
          mode:"filename_ranked",query:linked[0]!.name,relativePath:"Shared",search_strategy:"fast",findAll:false,limit:100};
        for(requiredFault of ["retarget",200,403,429,500] as const){
          triggered=0;
          const denied=await f.run(request);
          expect(triggered,requiredFault.toString()).toBe(requiredFault===429?3:1);
          expect(denied.items).toEqual([]);
          expect(denied.scan_complete).not.toBe(true);
          expect(denied.catalog_no_match).not.toBe(true);
          expect(denied.coverage?.catalog_no_match).not.toBe(true);
          expect(denied.coverage.terminal_reason).toBe("catalog_inconclusive");
          expect(JSON.stringify(denied)).not.toMatch(/Other|replacement|outside|microsoft_graph_search_inconclusive|link_missing/);
        }
        expect(rechecks).toBe(0);
        expect(otherReads).toBe(0);
        const miss=await f.run({...request,relativePath:undefined,query:"Absent.txt"});
        expect(miss.items).toEqual([]);
        expect(miss.coverage?.catalog_no_match).not.toBe(true);
        expect(f.logger.info).toHaveBeenCalledWith(JSON.stringify({event:"microsoft_graph_search_inconclusive",
          phase:"projection",reason:"incomplete_projection",gap:"link_missing"}));
      }
    }
  } finally {mock.mockImplementation(previous);await f.service().stop();vi.useRealTimers();}
});

it.each(["blocked","revoked","identity","published","replacement"] as const)("446: registered nonblocking miss on %s",async mode=>{
  vi.useFakeTimers({toFake:["Date","setTimeout","clearTimeout","setInterval","clearInterval"]});
  const queues=await import("./connection-queue.js");
  const factory=vi.spyOn(queues,"connectionQueue");
  const f=fixture(false,false,true,{label:"documents",policyOnly:true,unpinned:true},true);
  f.root.agents_instructions="trusted";
  const db=syntheticLease();
  isolated.mockReturnValue(Object.freeze({account:"@legacy",tenant:"demo",principal:"fixture",epoch:"one",db,key:randomBytes(32)}));
  const provider=globalThis.fetch;
  let hold=false,entered=false;
  let release!:()=>void;
  const gate=new Promise<void>(resolve=>{release=resolve;});
  let resume!:()=>void;
  const projection=new Promise<void>(resolve=>{resume=resolve;});
  vi.stubGlobal("fetch",async(input:string)=>{
    if(input.includes("AGENTS.md")) return Response.json({error:{code:"itemNotFound"}},{status:404});
    if(hold && new URL(input).pathname.endsWith("/children")) {
      entered=true;
      await gate;
    }
    return provider(input);
  });
  const query="Incoming446.txt";
  const search=()=>f.run({mode:"filename_exact",query,findAll:false,search_strategy:"fast"});
  const originalService=f.service();
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(10000);
    expect((await search()).coverage).toMatchObject({catalog_no_match:true});
    const pass=factory.mock.results.at(-1)!.value;
    const wait=vi.spyOn(pass,"waitForIdle");
    hold=true;
    if(mode==="published") f.files.push({...f.files[0]!,id:"incoming",name:query});
    const signal=new AbortController().signal;
    vi.setSystemTime(Date.now()+120001);
    expect(await pass(signal)).toBe(0);
    const active=Promise.allSettled([pass(signal)]);
    await vi.advanceTimersByTimeAsync(1);
    expect(entered).toBe(true);
    // Pause the real candidate projection before its result reaches the caller.
    // The blocked control has no foreground gate and no clock advance.
    let projected=false;
    const candidates=pass.candidates;
    vi.spyOn(pass,"candidates").mockImplementationOnce(async(...args:Parameters<typeof candidates>)=>{
      const result=await candidates(...args);
      projected=true;
      if(mode!=="blocked") await projection;
      return result;
    });
    const pending=search();
    await new Promise<void>(resolve=>setImmediate(resolve));
    expect(projected).toBe(true);
    if(mode==="blocked") {
      const result=await Promise.race([pending,new Promise<never>((_,reject)=>
        setImmediate(()=>reject(Error("search waited for the blocked feed"))))]);
      expect(result).toMatchObject({items:[],scan_complete:false,match_satisfied:false,
        coverage:{status:"partial",terminal_reason:"catalog_inconclusive",catalog_status:"unavailable",catalog_reason:"unsupported"}});
      expect(result.coverage?.catalog_no_match).toBeUndefined();
      expect(result.coverage?.catalog_as_of).toBeUndefined();
      expect(wait).not.toHaveBeenCalled();
    }
    if(mode==="replacement") {
      f.replaceRegistration();
      f.service().start();
      await vi.advanceTimersByTimeAsync(1000);
      const replacement=factory.mock.results.at(-1)!.value;
      expect(replacement).toBeDefined();
      expect(replacement).not.toBe(pass);
    }
    if(mode==="revoked") f.root.agents["fixture-reader"].permissions.read=false;
    if(mode==="identity") vi.mocked(credentialProof.catalogPrincipal).mockReturnValue(undefined);
    release();
    await vi.advanceTimersByTimeAsync(1);
    const [outcome]=await active;
    if(mode==="revoked") expect(outcome).toMatchObject({status:"rejected",reason:expect.objectContaining({message:"obsolete_feed"})});
    else expect(outcome.status).toBe("fulfilled");
    resume();
    const result=await pending;
    expect(result.coverage?.catalog_no_match).not.toBe(true);
    if(mode==="published") expect((await search()).items).toContainEqual(expect.objectContaining({relative_path:query}));
    else if(mode==="replacement") expect(result).toMatchObject({items:[],scan_complete:false,coverage:{terminal_reason:"catalog_inconclusive"}});
    else if(mode!=="blocked") expect(result.error).toBe("access_denied");
  } finally {
    resume();
    release();
    if(originalService!==f.service()) await originalService.stop();
    await f.service().stop();
    factory.mockRestore();
    db.close();
    vi.useRealTimers();
  }
});

it.each(["baseline","hidden","version","revoked"] as const)(
  "529: ranked partial pages recheck visible leaves on resume: %s",async scenario=>{
    vi.useFakeTimers();
    const f=fixture(false,true,true,{label:"documents",policyOnly:true,unpinned:true},true);
    f.root.agents_instructions="trusted";
    const db=syntheticLease();
    isolated.mockReturnValue(Object.freeze({account:"@legacy",tenant:"demo",principal:"fixture",epoch:"one",db,key:randomBytes(32)}));
    const files=["Atlas.txt","Atlas Report.txt"].map((name,i)=>({...f.files[0]!,id:"local"+i,name,
      parentReference:{driveId:"A",id:"a"}}));
    const edge=f.edges[0]!;
    const calls:string[]=[];
    const gone=()=>Response.json({error:{code:"itemNotFound"}},{status:404});
    let resume=false,triggered=0,staged=0;
    vi.stubGlobal("fetch",async(input:string)=>{
      const url=new URL(input);
      const path=decodeURIComponent(url.pathname).replace("/v1.0/drives/","");
      calls.push(path);
      if(scenario!=="baseline" && path==="B/items/b/delta"){
        // Nonterminal rows must not participate in ranking or cursor generation.
        const value=Array.from({length:101},(_,i)=>({...files[0],id:"secret"+i,name:"Atlas"+i+".txt",
          parentReference:{driveId:"B",id:"b"}}));
        staged+=value.length;
        return Response.json({value,"@odata.nextLink":url.origin+url.pathname+"?page=2"});
      }
      if(path.includes("AGENTS.md")) return gone();
      if(path==="A/items/a/delta") return Response.json({
        value:[...files,edge],"@odata.deltaLink":url.origin+url.pathname+"?token=done",
      });
      if(path==="A/items/a/children") return Response.json({value:[...files,edge]});
      if(path==="B/items/b/delta") return gone();
      for(const file of files) if(path==="A/items/a:/"+file.name+":"){
        if(resume && file.id==="local1"){
          triggered++;
          if(scenario==="revoked") f.root.agents["fixture-reader"].permissions.read=false;
          if(scenario==="version") return Response.json({...file,eTag:"changed"});
        }
        return Response.json(file);
      }
      throw Error("unexpected_request");
    });
    try {
      f.service().start();
      for(let i=0;i<100 && !calls.includes("B/items/b/delta");i++) await vi.advanceTimersByTimeAsync(100);
      expect(calls).toContain("B/items/b/delta");
      expect(staged).toBe(scenario==="baseline"?0:101);
      calls.length=0;
      const params={mode:"filename_ranked",query:"Atlas",search_strategy:"fast",findAll:false,limit:1};
      const first=await f.run(params);
      expect(first).toMatchObject({items:[{id:"local0"}],truncated:true,continuation:expect.any(String),
        scan_complete:false,coverage:{status:"partial"}});
      expect(calls).toEqual(["A/items/a:/AGENTS.md:",
        "A/items/a:/Atlas.txt:","A/items/a:/Atlas Report.txt:"]);
      resume=true;
      calls.length=0;
      const second=await f.run({...params,continuation:first.continuation});
      expect(triggered).toBe(1);
      expect(calls).toEqual(["A/items/a:/Atlas.txt:","A/items/a:/Atlas Report.txt:"]);
      expect(JSON.stringify([first,second])).not.toMatch(/Shared|secret|link_probe|link_missing/);
      expect(first.continuation).not.toMatch(/Atlas|local/);
      expect(second.continuation).toBeUndefined();
      if(scenario==="revoked" || scenario==="version"){
        expect(second.error).toBeTruthy();
        expect(second.items).toBeUndefined();
      } else {
        expect(second).toMatchObject({items:[{id:"local1"}],truncated:false,scan_complete:false,coverage:{status:"partial"}});
        expect(f.logger.info.mock.calls.map(([line])=>JSON.parse(line))).toEqual(Array(2).fill({
          event:"microsoft_graph",tool:"onedrive_search",agent_id:"fixture-reader",ok:true,duration_ms:0,
        }));
      }
    } finally {await f.service().stop(); db.close(); vi.useRealTimers();}
  });

it.each(["single","denied","reverse","paging","both"] as const)("M1-route: %s alternative",async scenario=>{
  vi.useFakeTimers();
  const f=fixture(false,true,true,undefined,true);
  f.root.path="/"; delete f.root.shortcut_bindings;
  f.root.agents_instructions="trusted";
  const db=syntheticLease(),provider=globalThis.fetch;
  vi.stubEnv("OPENCLAW_STATE_DIR",f.stateDir);
  f.files.splice(1);
  Object.assign(f.files[0]!,{size:5,file:{mimeType:"text/plain"}});
  const shared=f.edges[0]!,mirror=f.edges[1]!;
  if(scenario==="single")f.edges.pop();
  if(scenario==="reverse")f.edges.reverse();
  // Mirror/AlsoShared reaches the same physical B/b as Shared. The worker has
  // received its edge, but the C/c snapshot isn't terminal yet.
  if(scenario==="paging"){
    mirror.remoteItem.id="c";
    mirror.remoteItem.parentReference.driveId="C";
  }
  let pages=0,denials=0,denyShared=false,revoke=false,retarget=false;
  vi.stubGlobal("fetch",async(input:string)=>{
    const url=new URL(input),path=decodeURIComponent(url.pathname);
    if(path.includes("AGENTS.md"))return Response.json({error:{code:"itemNotFound"}},{status:404});
    if(retarget && path.endsWith("/A/items/a:/Shared:"))
      return Response.json({...shared,remoteItem:{...shared.remoteItem,id:"replacement"}});
    if(revoke && path.endsWith("/B/items/b:/Müller-007.txt:")) f.root.agents["fixture-reader"].permissions.read=false;
    if((denyShared && path.endsWith("/A/items/a:/Shared:")) ||
       (scenario!=="both"&&path.endsWith("/A/items/a:/Mirror:"))){
      denials++;return Response.json({error:{code:"accessDenied"}},{status:403});
    }
    if(path.endsWith("/C/items/c/delta")){
      pages++;
      const nested={...shared,id:"AlsoShared",name:"AlsoShared",parentReference:{driveId:"C",id:"c"}};
      return Response.json({value:pages===1?[nested]:[],"@odata.nextLink":url.origin+url.pathname+"?page="+(pages+1)});
    }
    return provider(input);
  });
  try{
    f.service().start();
    await vi.advanceTimersByTimeAsync(10000);
    if(scenario==="paging")expect(pages).toBeGreaterThan(1);
    const revision=()=>db.prepare("SELECT rev FROM connection_v1").get()?.rev;
    const beforeHits=scenario==="paging"?revision():undefined;
    const beforePages=pages;
    f.calls.length=0;
    const params={accountId:"work",location:undefined,rootLabel:f.root.label,
      mode:"filename_exact",query:"Müller-007.txt",search_strategy:"fast",findAll:false};
    for(const mode of ["filename_ranked","filename_exact"]){
      const result=await f.run({...params,mode});
      const paths=scenario==="both"?["Mirror/Müller-007.txt","Shared/Müller-007.txt"]:["Shared/Müller-007.txt"];
      expect(result.items).toMatchObject([{id:"f0",relative_path:paths[0],alias_paths:paths}]);
      if(scenario!=="both")expect(JSON.stringify(result)).not.toContain("Mirror");
      if(scenario==="denied"||scenario==="reverse")expect(denials).toBeGreaterThan(0);
      expect(await f.download(result.items[0])).toMatchObject({ok:true,bytes:5});
      expect(result.coverage?.catalog_no_match).not.toBe(true);
    }
    expect(f.calls.filter(p=>p.endsWith("/children")||p.endsWith("/delta"))).toEqual([]);
    expect(await f.otherSearch(params)).toMatchObject({ok:false,error:"access_denied"});
    if(scenario==="paging"){
      const absent=await f.run({...params,query:"Absent.txt"});
      expect(beforeHits).toBeDefined();
      expect(revision()).toBe(beforeHits);
      expect(pages).toBe(beforePages);
      expect(absent.error).toBeUndefined();
      expect(absent.coverage?.catalog_status).toBe("partial");
      expect(absent.coverage?.catalog_as_of).toBeUndefined();
      expect(f.calls.filter(p=>p.endsWith("/children")||p.endsWith("/delta")||p.includes("/search("))).toEqual([]);
      expect(absent.items).toEqual([]);
      expect(absent.coverage?.catalog_no_match).not.toBe(true);
    }
    if(scenario==="denied"){
      const direct=await f.run({...params,relativePath:"Mirror"});
      expect(direct.items??[]).toEqual([]);
      expect(direct.coverage?.catalog_no_match).not.toBe(true);
      expect(await f.download({accountId:"work",root_label:f.root.label,relative_path:"Mirror/Müller-007.txt"})).toMatchObject({ok:false});
      denyShared=true;
      const none=await f.run(params);
      expect(none.items).toEqual([]);
      expect(none.coverage?.catalog_no_match).not.toBe(true);
      denyShared=false;
      retarget=true;
      const changed=await f.run(params);
      expect(changed.items).toEqual([]);
      expect(changed.coverage?.catalog_no_match).not.toBe(true);
      retarget=false;
      revoke=true;
      const revoked=await f.run(params);
      expect(f.root.agents["fixture-reader"].permissions.read).toBe(false);
      expect(revoked.items??[]).toEqual([]);
      expect(revoked.coverage?.catalog_no_match).not.toBe(true);
    }
  }finally{await f.service().stop();db.close();vi.useRealTimers();}
});

it("451: revoking one alias during pagination preserves independently verified access to the same item", async () => {
  vi.useFakeTimers();
  const f = fixture(false, true, true, undefined, true);
  f.root.path = "/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions = "trusted";
  const db = syntheticLease(), provider = globalThis.fetch;
  f.files.splice(2);
  f.files[0]!.name = "Atlas.txt";
  f.files[1]!.name = "Atlas Report.txt";
  let revoked = false, denials = 0;
  vi.stubGlobal("fetch", async (input: string) => {
    const path = decodeURIComponent(new URL(input).pathname);
    if (path.includes("AGENTS.md")) return Response.json({ error: { code: "itemNotFound" } }, { status: 404 });
    if (revoked && path.endsWith("/A/items/a:/Mirror:")) {
      denials++;
      return Response.json({ error: { code: "accessDenied" } }, { status: 403 });
    }
    return provider(input);
  });
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(10000);
    const params = { accountId: "work", location: undefined, rootLabel: f.root.label,
      mode: "filename_ranked", query: "Atlas", search_strategy: "fast", findAll: false, limit: 1 };
    const first = await f.run(params);
    expect(first).toMatchObject({ items: [{ id: "f0", alias_paths: ["Mirror/Atlas.txt", "Shared/Atlas.txt"] }],
      continuation: expect.any(String), truncated: true });

    revoked = true;
    const resumed = await f.run({ ...params, continuation: first.continuation });
    expect(denials).toBeGreaterThan(0);
    expect(resumed.error).toBeTruthy();
    expect(resumed.items).toBeUndefined();
    expect(resumed.continuation).toBeUndefined();

    denials = 0;
    const denied = await f.run({ ...params, relativePath: "Mirror" });
    expect(denials).toBeGreaterThan(0);
    expect(denied.items ?? []).toEqual([]);
    expect(denied.continuation).toBeUndefined();
    for (const result of [resumed, denied]) {
      expect(result.coverage?.catalog_no_match).not.toBe(true);
      expect(JSON.stringify(result)).not.toContain("Mirror");
    }

    const download = await f.download({ accountId: "work", root_label: f.root.label, relative_path: "Mirror/Atlas.txt" });
    expect(download).toMatchObject({ ok: false });
    expect(JSON.stringify(download)).not.toContain("Mirror");
    expect(f.calls).not.toContain("/drives/B/items/f0/content");

    const retry = await f.run({ ...params, limit: 2 });
    expect(retry.items).toMatchObject([
      { id: "f0", alias_paths: ["Shared/Atlas.txt"] },
      { id: "f1", alias_paths: ["Shared/Atlas Report.txt"] },
    ]);
    expect(JSON.stringify(retry)).not.toContain("Mirror");

    f.calls.length = 0;
    const fresh = await f.run({ ...params, relativePath: "Shared" });
    expect(fresh.items).toMatchObject([{ id: "f0", relative_path: "Shared/Atlas.txt", alias_paths: ["Shared/Atlas.txt"] }]);
    expect(f.calls).toContain("/drives/A/items/a:/Shared:");
    expect(f.calls).toContain("/drives/B/items/b:/Atlas.txt:");
    expect(JSON.stringify(fresh)).not.toContain("Mirror");
  } finally { await f.service().stop(); db.close(); vi.useRealTimers(); }
});

it("M1-route: rechecks the last allowed route on resume",async()=>{
  vi.useFakeTimers();
  const f=fixture(false,true,true,undefined,true);
  f.root.path="/"; delete f.root.shortcut_bindings;
  f.root.agents_instructions="trusted";
  const db=syntheticLease(),provider=globalThis.fetch;
  f.files.splice(2);
  f.files[0]!.name="Atlas.txt";
  f.files[1]!.name="Atlas Report.txt";
  let revoked=false,denials=0;
  vi.stubGlobal("fetch",async(input:string)=>{
    const path=decodeURIComponent(new URL(input).pathname);
    if(path.includes("AGENTS.md"))return Response.json({error:{code:"itemNotFound"}},{status:404});
    if(path.endsWith("/A/items/a:/Mirror:") || (revoked && path.endsWith("/A/items/a:/Shared:"))){
      if(revoked && path.endsWith("/A/items/a:/Shared:"))denials++;
      return Response.json({error:{code:"accessDenied"}},{status:403});
    }
    return provider(input);
  });
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(10000);
    const params={accountId:"work",location:undefined,rootLabel:f.root.label,
      mode:"filename_ranked",query:"Atlas",search_strategy:"fast",findAll:false,limit:1};
    const first=await f.run(params);
    expect(first).toMatchObject({items:[{relative_path:"Shared/Atlas.txt"}],continuation:expect.any(String),truncated:true});
    expect(JSON.stringify(first)).not.toContain("Mirror");
    revoked=true;
    const second=await f.run({...params,continuation:first.continuation});
    expect(denials).toBeGreaterThan(0);
    expect(second.error).toBeTruthy();
    expect(second.items).toBeUndefined();
    expect(second.continuation).toBeUndefined();
    expect(second.coverage?.catalog_no_match).not.toBe(true);
  }finally{await f.service().stop();db.close();vi.useRealTimers();}
});

it.each(["unchanged","changed","replaced","new","unacknowledged","missing version","missing content tag","raced read","expired"])(
  "451: nested instruction dated miss: %s", async scenario=>{
  vi.useFakeTimers();
  const f=fixture(false,false,true,{label:"documents",policyOnly:true,unpinned:true},true);
  f.root.agents_instructions="trusted";
  const db=syntheticLease();
  isolated.mockReturnValue(Object.freeze({account:"@legacy",tenant:"demo",principal:"fixture",epoch:"one",db,key:randomBytes(32)}));
  const provider=globalThis.fetch;
  const calls:string[]=[];
  const root={...f.files[0],name:"AGENTS.md",id:"root-rule",size:5,eTag:'"root-v1"'};
  const folder={id:"local",name:"Local",folder:{},parentReference:root.parentReference,eTag:"v1"};
  const rule={...root,id:"nested-rule",parentReference:{driveId:"A",id:"local"},eTag:'"nested-v1"'};
  const delta={...rule,id:scenario==="replaced"?"replacement":rule.id,
    eTag:scenario==="changed"?'"nested-v2"':scenario==="missing version"?undefined:rule.eTag};
  vi.stubGlobal("fetch",async(input:string)=>{
    const path=decodeURIComponent(new URL(input).pathname);
    calls.push(path);
    if(path.endsWith("/a:/AGENTS.md:")) return Response.json(root);
    if(path.endsWith("/a:/Local:")) return Response.json(folder);
    if(path.endsWith("/local:/AGENTS.md:")) return scenario==="new"
      ? Response.json({error:{code:"itemNotFound"}},{status:404}) : Response.json(rule);
    if(path.endsWith("/root-rule/content")) return new Response("rules",{headers:{etag:root.eTag}});
    if(path.endsWith("/nested-rule/content")) return new Response("local",{headers:scenario==="missing content tag"
      ? {} : {etag:scenario==="raced read"?'"other"':rule.eTag}});
    if(path.endsWith("/a/delta")) return Response.json({value:[root,folder,delta],"@odata.deltaLink":new URL(input).origin+new URL(input).pathname+"?token=done"});
    return provider(input);
  });
  const miss=()=>f.run({mode:"filename_exact",query:"Absent451.pdf",findAll:false});
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(10000);
    calls.length=0; // Isolate registered tool calls from background inventory.
    const challenge=await f.acknowledge({relativeDirectory:"Local"});
    expect(challenge.acknowledgementRequired).toBe(true);
    if(scenario!=="unacknowledged") expect(await f.acknowledge({relativeDirectory:"Local",acknowledgement:challenge.acknowledgement}))
      .toMatchObject({acknowledgementRequired:false});
    expect(calls.filter(path=>path.endsWith("/children"))).toEqual([]);
    if(scenario==="expired") vi.setSystemTime(Date.now()+24*60*60*1000);
    calls.length=0;
    const result=await miss();
    if(scenario==="unchanged") {
      expect(result.coverage).toMatchObject({catalog_status:"synced",catalog_no_match:true,catalog_as_of:expect.any(String)});
      expect(calls).toEqual([]);
    } else expect(result.coverage?.catalog_no_match).not.toBe(true);
    expect(calls.filter(path=>path.endsWith("/children"))).toEqual([]);
  } finally { await f.service().stop(); db.close(); vi.useRealTimers(); }
});

function worker450() {
  const f = fixture(false, true, true, undefined, true);
  f.root.path = "/";
  delete f.root.shortcut_bindings;
  f.root.agents_instructions = "trusted";
  const provider = globalThis.fetch;
  const search = (query: string, rootLabel = f.root.label) => f.run({
    location: undefined, accountId: "work", rootLabel, mode: "filename_exact", query, findAll: false,
  });
  const fallback = (input: string) => input.includes("AGENTS.md")
    ? Response.json({error:{code:"itemNotFound"}}, {status:404}) : provider(input);
  return { f, search, fallback };
}

async function until450(check: () => boolean) {
  for (let tick = 0; tick < 160 && !check(); tick++) await vi.advanceTimersByTimeAsync(1000);
  expect(check()).toBe(true);
}

it.each(["restart", "session_end"])("450: %s between linked Delta pages preserves exact changes", async scenario => {
  vi.useFakeTimers();
  const { f, search, fallback } = worker450();
  const principal = "a".repeat(64);
  const vault = randomBytes(32).toString("base64url");
  vi.spyOn(credentialProof, "catalogPrincipal").mockReturnValue(principal);
  const binding = {account:"work", tenant:"demo", principal, epoch:"one"};
  const open = () => {
    const storage = openConnectionStorage(f.stateDir, "work", vault, principal);
    isolated.mockReturnValue(Object.freeze({...binding, db:storage.db, key:storage.key, close:storage.close}));
    return storage;
  };
  let storage = open();
  // This small fixture uses the compact generation format. Read through the
  // authenticated store, independently of live item verification by search.
  const snapshot = () => {
    const reader = generationStore(storage.db, storage.key, binding, () => storage.db.isOpen);
    try {
      const {feeds} = JSON.parse(reader.read().data!.toString()) as {
        feeds: [string, string, [string, {name:string}][]][];
      };
      const linked = feeds.find(([id]) => id === JSON.stringify(["B","b"]));
      expect(linked).toBeDefined();
      expect(linked![1]).toBe(checkpointToken("https://graph.microsoft.com/v1.0/drives/B/items/b/delta?token=done"));
      return Object.fromEntries(linked![2].map(([id, row]) => [id, row.name]));
    } finally { reader.close(); }
  };
  const [old, removed, unchanged] = f.files;
  const renamed = {...old, name:"Renamed450.txt", eTag:"v2"};
  const added = {...old, id:"final450", name:"Final450.txt"};
  const rule = {...old, id:"rule", name:"AGENTS.md", size:20, parentReference:{driveId:"A",id:"a"}};
  const pages: string[] = [];
  vi.stubGlobal("fetch", async (input: string) => {
    const url = new URL(input);
    const path = decodeURIComponent(url.pathname);
    if (scenario === "session_end") {
      if (path.endsWith("/a:/AGENTS.md:")) return Response.json(rule);
      if (path.endsWith("/a:/AGENTS.md:/content") || path.endsWith("/rule/content")) return new Response("Fixture instructions");
      if (path.endsWith("/a/delta")) {
        const body = await (await fallback(input)).json();
        return Response.json({...body, value:[...body.value, rule]});
      }
    }
    if (!path.endsWith("/b/delta")) return fallback(input);
    const base = url.origin + url.pathname;
    pages.push(url.search);
    if (url.search === "?token=done") return Response.json({
      value:[renamed, {id:removed.id, deleted:{}}], "@odata.nextLink":base+"?page=last",
    });
    if (url.search === "?page=last") {
      f.files.splice(0, 2, renamed, added);
      return Response.json({value:[added], "@odata.deltaLink":base+"?token=next"});
    }
    return fallback(input);
  });
  const acknowledge = async () => {
    const params = {accountId:"work", relativeDirectory:""};
    const challenge = await f.acknowledge(params);
    expect(challenge.acknowledgementRequired).toBe(true);
    expect(await f.acknowledge({...params, acknowledgement:challenge.acknowledgement}))
      .toMatchObject({acknowledgementRequired:false});
    for (const relativeDirectory of ["Shared","Mirror"])
      expect(await f.acknowledge({...params, relativeDirectory})).toMatchObject({acknowledgementRequired:false});
  };
  const hit = async (file: typeof old) => {
    expect((await search(file.name)).items).toEqual([expect.objectContaining({id:file.id,
      relative_path:expect.stringMatching(/^(Mirror|Shared)\//)})]);
  };
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(10000);
    if (scenario === "session_end") await acknowledge();
    await hit(old);
    await hit(removed);
    expect(pages).toHaveLength(1);
    const committed = snapshot();
    expect(committed).toMatchObject({[old.id]:old.name, [removed.id]:removed.name, [unchanged.id]:unchanged.name});
    expect(committed).not.toHaveProperty(added.id);
    pages.length = 0;
    await until450(() => pages.length > 0);
    expect(pages).toEqual(["?token=done"]);
    expect(snapshot()).toEqual(committed);
    await hit(old);
    await hit(removed);
    for (const file of [renamed, added]) {
      const miss = await search(file.name);
      expect(miss.items).toEqual([]);
      expect(miss.coverage.catalog_no_match).not.toBe(true);
    }
    expect(pages).toEqual(["?token=done"]);
    if (scenario === "restart") {
      await f.service().stop();
      expect(storage.db.isOpen).toBe(false);
      expect(storage.key.equals(Buffer.alloc(32))).toBe(true);
      storage = open();
      expect(snapshot()).toEqual(committed);
      f.restart();
      f.service().start();
    } else {
      await f.endSession();
    }
    await vi.advanceTimersByTimeAsync(10000);
    expect(pages).toEqual(scenario === "restart"
      ? ["?token=done","?token=done","?page=last"] : ["?token=done","?page=last"]);
    if (scenario === "session_end") {
      const withheld = await search(added.name);
      expect(withheld.ok).toBe(false);
      expect(withheld.error).toMatch(/^onedrive_agents_instructions_required/);
      expect(withheld.items).toBeUndefined();
      await acknowledge();
    }
    f.calls.length = 0;
    for (const file of [renamed, unchanged, added]) await hit(file);
    for (const file of [old, removed])
      expect((await search(file.name)).coverage).toMatchObject({catalog_status:"synced",catalog_no_match:true});
    expect(f.calls.filter(path => path.endsWith("/children"))).toEqual([]);
  } finally { await f.service().stop(); storage.close(); vi.useRealTimers(); }
});

it("450: 410 rebuilds only the expired linked feed and preserves sibling hits and checkpoint", async () => {
  vi.useFakeTimers();
  const { f, search, fallback } = worker450();
  const db = syntheticLease();
  const sibling = {...f.files[0], id:"healthy", name:"Healthy450.txt", parentReference:{driveId:"C",id:"c"}};
  const folder = {...f.edges[1].remoteItem, id:"c", parentReference:{driveId:"C",id:"parent"}};
  f.edges[1].remoteItem = folder;
  const healthy: string[] = [], affected: string[] = [];
  let expired = false;
  vi.stubGlobal("fetch", async (input: string) => {
    const url = new URL(input);
    const path = decodeURIComponent(url.pathname);
    if (path.endsWith("/b/delta")) {
      affected.push(url.search);
      if (!expired && url.search === "?token=done") {
        expired = true;
        return Response.json({error:{code:"resyncRequired"}}, {status:410});
      }
    }
    if (!path.includes("/drives/C/") || path.includes("AGENTS.md")) return fallback(input);
    if (path.endsWith("/c/delta")) {
      healthy.push(url.search);
      return Response.json({value:healthy.length === 1 ? [sibling] : [],
        "@odata.deltaLink":url.origin+url.pathname+"?token=healthy"});
    }
    if (path.endsWith("/items/c")) return Response.json(folder);
    if (path.endsWith(":/"+sibling.name+":")) return Response.json(sibling);
    throw Error("unexpected sibling request");
  });
  const healthyHit = async () => expect((await search(sibling.name)).items)
    .toEqual([expect.objectContaining({id:sibling.id, relative_path:"Mirror/"+sibling.name})]);
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(10000);
    await healthyHit();
    expect((await search(f.files[0].name)).items).toHaveLength(1);
    await until450(() => expired);
    await healthyHit();
    expect((await search("Absent450.txt")).coverage?.catalog_no_match).not.toBe(true);
    f.files[0].name = "Rebuilt450.txt";
    await until450(() => affected.length === 3 && healthy.length === 2);
    expect(affected).toEqual([expect.stringContaining("$select="), "?token=done", expect.stringContaining("$select=")]);
    expect(healthy).toEqual([expect.stringContaining("$select="), "?token=healthy"]);
    await healthyHit();
    expect((await search("Rebuilt450.txt")).items).toEqual([expect.objectContaining({id:"f0", relative_path:"Shared/Rebuilt450.txt"})]);
    expect((await search("Absent450.txt")).coverage).toMatchObject({catalog_status:"synced",catalog_no_match:true});
  } finally { await f.service().stop(); db.close(); vi.useRealTimers(); }
});

it.each(["success", "error", "abort", "shutdown"])("450: %s releases worker resources without late work", async scenario => {
  vi.useFakeTimers();
  const { f, fallback } = worker450();
  const principal = "a".repeat(64);
  vi.spyOn(credentialProof, "catalogPrincipal").mockReturnValue(principal);
  const storage = openConnectionStorage(f.stateDir, "work", randomBytes(32).toString("base64url"), principal);
  const close = vi.fn(storage.close);
  isolated.mockReturnValue(Object.freeze({account:"work", tenant:"demo", principal, epoch:"one",
    db:storage.db, key:storage.key, close}));
  const signals: AbortSignal[] = [];
  const cancel = vi.fn();
  let release!: () => void;
  const gate = new Promise<void>(resolve => { release = resolve; });
  const fetch = vi.fn(async (input: string, init?: RequestInit) => {
    if (!init?.signal) throw Error("missing worker signal");
    signals.push(init.signal);
    if (scenario === "error") return new Response(new ReadableStream({cancel}), {status:500});
    if (scenario === "abort") throw new DOMException("cancelled", "AbortError");
    if (scenario === "shutdown") await gate;
    return fallback(input);
  });
  vi.stubGlobal("fetch", fetch);
  publishedFeed.mockClear();
  // Registration also schedules workspace staging reconciliation, outside the worker.
  const registeredTimers = vi.getTimerCount();
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(scenario === "success" ? 10000 : 1000);
    expect(vi.getTimerCount()).toBe(registeredTimers + 1);
    expect(signals.length).toBeGreaterThan(0);
    if (scenario === "success") expect(publishedFeed).toHaveBeenCalled();
    if (scenario === "error") expect(cancel).toHaveBeenCalledOnce();
    const calls = fetch.mock.calls.length;
    const commits = publishedFeed.mock.calls.length;
    if (scenario !== "success") expect(commits).toBe(0);
    const stopping = f.service().stop();
    release();
    await stopping;
    if (scenario === "shutdown") expect(signals[0].aborted).toBe(true);
    expect(close).toHaveBeenCalledOnce();
    expect(storage.db.isOpen).toBe(false);
    expect(storage.key.equals(Buffer.alloc(32))).toBe(true);
    for (const signal of signals) expect(getEventListeners(signal,"abort")).toEqual([]);
    expect(vi.getTimerCount()).toBe(registeredTimers);
    await vi.advanceTimersByTimeAsync(600000);
    expect(fetch).toHaveBeenCalledTimes(calls);
    expect(publishedFeed).toHaveBeenCalledTimes(commits);
    expect(vi.getTimerCount()).toBe(registeredTimers);
  } finally { release(); await f.service().stop(); storage.close(); vi.useRealTimers(); }
});

it("451: confirmed nested rule changes withhold only affected connection hits during cached acknowledgement",async()=>{
  vi.useFakeTimers();
  const f=fixture(false,false,true,{label:"documents",policyOnly:true,unpinned:true},true);
  f.root.agents_instructions="trusted";
  const db=syntheticLease();
  isolated.mockReturnValue(Object.freeze({account:"@legacy",tenant:"demo",principal:"fixture",epoch:"one",db,key:randomBytes(32)}));
  const provider=globalThis.fetch;
  const calls:string[]=[];
  const root={...f.files[0],name:"AGENTS.md",id:"root-rule",size:5,eTag:'"root-v1"'};
  const folder={id:"local",name:"Local",folder:{},parentReference:root.parentReference,eTag:"v1"};
  const rule={...root,id:"nested-rule",parentReference:{driveId:"A",id:"local"},eTag:'"nested-v1"'};
  const visible={...f.files[0],name:"Report451.txt"};
  const protectedFile={...visible,id:"protected",parentReference:rule.parentReference};
  let revision=0;
  vi.stubGlobal("fetch",async(input:string)=>{
    const path=decodeURIComponent(new URL(input).pathname);
    calls.push(path);
    if(path.endsWith("/a:/AGENTS.md:")) return Response.json(root);
    if(path.endsWith("/a:/Local:")) return Response.json(folder);
    if(path.endsWith("/local:/AGENTS.md:")) return Response.json(rule);
    if(path.endsWith("/root-rule/content")) return new Response("rules",{headers:{etag:root.eTag}});
    if(path.endsWith("/nested-rule/content")) return new Response("local",{headers:{etag:rule.eTag}});
    if(path.endsWith("/a:/Report451.txt:")) return Response.json(visible);
    if(path.endsWith("/local:/Report451.txt:")) return Response.json(protectedFile);
    if(path.endsWith("/a/delta")) return Response.json({
      value:++revision===1?[root,folder,rule,visible,protectedFile]:[{...rule,eTag:'"nested-v2"'}],
      "@odata.deltaLink":input.split("?")[0]+"?token="+revision});
    return provider(input);
  });
  const search=()=>f.run({mode:"filename_exact",query:visible.name,findAll:false});
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(10000); expect(revision).toBe(1);
    const challenge=await f.acknowledge({relativeDirectory:"Local"});
    expect(challenge.acknowledgementRequired).toBe(true);
    expect(await f.acknowledge({relativeDirectory:"Local",acknowledgement:challenge.acknowledgement}))
      .toMatchObject({acknowledgementRequired:false});
    expect((await search()).items.map((item:any)=>item.relative_path).sort()).toEqual(["Local/Report451.txt","Report451.txt"]);
    await vi.advanceTimersByTimeAsync(130000); expect(revision).toBe(2);
    calls.length=0;
    const result=await search();
    expect(result.items.map((item:any)=>item.relative_path)).toEqual(["Report451.txt"]);
    expect(JSON.stringify(result)).not.toContain("Local/");
    expect(result.continuation).toBeUndefined();
    expect(calls).toEqual(["/v1.0/drives/A/items/a:/Report451.txt:"]);
  } finally { await f.service().stop(); db.close(); vi.useRealTimers(); }
});

it.each([true,false])("451: registered physical budget with 100 nested matches, trusted rule present=%s", async present=>{
  vi.useFakeTimers();
  const f=fixture(false,true,true,{label:"documents",policyOnly:true,unpinned:true},true);
  f.root.agents_instructions="trusted";
  const db=syntheticLease();
  isolated.mockReturnValue(Object.freeze({account:"@legacy",tenant:"demo",principal:"fixture",epoch:"one",db,key:randomBytes(32)}));
  const visible={...f.files[0]!,id:"visible",name:"Atlas.txt",parentReference:{driveId:"A",id:"a"}};
  const folder={id:"vault-id",name:"Vault",folder:{},eTag:'"folder-v1"',parentReference:visible.parentReference};
  const parentReference={driveId:"A",id:folder.id};
  const instructions="Private fixture instructions";
  const rule={...visible,id:"vault-rule",name:"AGENTS.md",parentReference,size:instructions.length,eTag:'"rule-v1"'};
  const nested=Array.from({length:100},(_,i)=>({...visible,id:"hidden-"+i,name:"Atlas-"+i+".txt",parentReference}));
  const root={...visible,id:"root-rule",name:"AGENTS.md",size:5,eTag:'"root-v1"'};
  const rows=[root,folder,...(present?[rule]:[]),...nested,visible];
  const provider=globalThis.fetch;
  const calls:string[]=[];
  vi.stubGlobal("fetch",async(input:string)=>{
    const url=new URL(input);
    const path=decodeURIComponent(url.pathname).replace("/v1.0/drives/A/items/","");
    calls.push(path);
    if(path==="a:/AGENTS.md:") return Response.json(root);
    if(path==="root-rule/content") return new Response("rules",{headers:{etag:root.eTag}});
    if(path==="a/delta") return Response.json({value:rows,"@odata.deltaLink":url.origin+url.pathname+"?token=done"});
    if(path==="a:/Vault:") return Response.json(folder);
    if(present && path==="a:/Vault/AGENTS.md:") return Response.json(rule);
    if(present && path==="a:/Vault/AGENTS.md:/content") return new Response(instructions,{headers:{etag:rule.eTag}});
    if(path.includes("AGENTS.md")) return Response.json({error:{code:"itemNotFound"}},{status:404});
    if(path==="a:/Atlas.txt:") return Response.json(visible);
    return provider(input);
  });
  publishedFeed.mockClear();
  try {
    f.service().start();
    await vi.advanceTimersByTimeAsync(10000);
    expect(calls).toContain("a/delta");
    expect(publishedFeed).toHaveBeenCalled();
    // A missing root stops discovery. Acknowledge only the root, never Vault.
    const challenge=await f.acknowledge({relativeDirectory:""});
    expect(challenge.acknowledgementRequired).toBe(true);
    expect(await f.acknowledge({relativeDirectory:"",acknowledgement:challenge.acknowledgement}))
      .toMatchObject({acknowledgementRequired:false});
    calls.length=0;
    const result=await f.run({mode:"filename_ranked",query:"Atlas",search_strategy:"fast",findAll:false});
    expect(calls).toEqual(["a:/Vault/AGENTS.md:/content",...(present?["a:/Atlas.txt:"]:[])]);
    expect(result).toMatchObject({ok:true,truncated:false,scan_complete:false,match_satisfied:present,
      items:present?[{id:"visible",name:"Atlas.txt",relative_path:"Atlas.txt",alias_paths:["Atlas.txt"],
        verification:"live_metadata"}]:[]});
    expect(result.coverage?.catalog_no_match).not.toBe(true);
    expect(JSON.stringify(result)).not.toMatch(/vault|hidden-|Atlas-|AGENTS\.md|Private fixture|rule-v1|continuation|\b10[01]\b/i);
    // Without nested instructions the same 101 identities must overflow;
    // silently dropping even one matching file would invalidate this control.
    if(!present) expect(f.logger.info).toHaveBeenCalledWith(JSON.stringify({
      event:"microsoft_graph_search_inconclusive",phase:"projection",reason:"budget_exhausted",
    }));
  } finally {
    await f.service().stop();
    db.close();
    vi.useRealTimers();
  }
});

it.each([true, false].flatMap(reverse => [true, false].flatMap(directOnly => [false, true].map(restart => ({reverse, directOnly, restart})))))(
  "451: scoped disclosure with pending sibling $reverse $directOnly restart=$restart", async ({reverse, directOnly, restart}) => {
    const f = managedFixture();
    if (reverse) f.root.shortcut_bindings!.reverse();
    provision(f, ["A", "B"]);
    await f.discover("Shared");
    await f.discover("Mirror");
    const params = { ...ranked, relativePath: "Shared", directOnly };
    const expected = { items: [{ relative_path: "Shared/Müller-007.txt" }] };
    expect(await f.run(params), "prime").toMatchObject(expected);
    if (restart) f.restart();
    instructions.clearSession(f.context.sessionId);
    await f.discover("Shared");
    f.calls.length = 0;
    expect(await f.run(params), "disclose").toMatchObject(expected);
    expect(f.calls.some(p => p.includes("Mirror") || p.endsWith("/children"))).toBe(false);
  });

it("451: nested direct snapshot survives restart with pending sibling", async () => {
  const f = managedFixture();
  provision(f, ["A", "B"]);
  const folder = { ...f.edges[0], remoteItem: undefined, id: "docs", name: "Docs",
    parentReference: { driveId: "B", id: "b" } };
  const hit = { ...f.files[0], parentReference: { driveId: "B", id: "docs" } };
  const original = fetch;
  const calls: string[] = [];
  vi.stubGlobal("fetch", async (input: string) => {
    const path = decodeURIComponent(new URL(input).pathname.slice("/v1.0".length));
    calls.push(path);
    if (path === "/drives/B/items/b:/Docs:" || path === "/drives/B/items/docs") return Response.json(folder);
    if (path === "/drives/B/items/docs/children") return Response.json({value:[hit]});
    if (path === "/drives/B/items/docs:/" + hit.name + ":") return Response.json(hit);
    return original(input);
  });
  await f.discover("Shared/Docs");
  await f.discover("Mirror/Docs");
  const params = { ...ranked, relativePath: "Shared/Docs", directOnly: true };
  const expected = { items: [{ relative_path: "Shared/Docs/" + hit.name, verification: "live_metadata" }] };
  expect(await f.run(params), "prime nested").toMatchObject(expected);
  f.restart();
  instructions.clearSession(f.context.sessionId);
  await f.discover("Shared/Docs");
  calls.length = 0;
  expect(await f.run(params), "nested restart").toMatchObject(expected);
  expect(calls.some(p => p.includes("Mirror") || p.endsWith("/children"))).toBe(false);
});
