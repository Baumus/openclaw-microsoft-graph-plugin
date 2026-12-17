// Linux x64, Node 24+, npm ci + build + npm pack --ignore-scripts.
// node scripts/semantic-eval/installed-search.mjs ./package.tgz ../graph-245/.build245
// Default: ordinary children coverage. SEARCH_247_FEED=confirmed simulates a confirmed subtree feed.
// SEARCH_247_CLEAN=1 installs fresh dependencies from npm; Graph and runtime transport remain mocked.
// SEARCH_247_PREVIOUS points to the trusted pre-managed npm archive built from 8638b68.
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { createHash, createHmac, randomBytes } from "node:crypto";
import { channel } from "node:diagnostics_channel";
import { existsSync, mkdirSync, mkdtempSync, openAsBlob, statSync, readdirSync, readFileSync,
  realpathSync, rmSync, writeFileSync } from "node:fs";
import { join, resolve } from "node:path";
import { setTimeout as delay } from "node:timers/promises";
import { pathToFileURL } from "node:url";

const [, , archive, source, phase] = process.argv;
const split = process.env.SEARCH_251_SPLIT;
const comparison = process.env.SEARCH_252_MODEL;
if (comparison) assert(split === "dev" && ["minilm", "e5"].includes(comparison) && process.env.SEARCH_251_MODE === "hybrid");
const mode = process.env.SEARCH_251_MODE;
const repo = resolve(import.meta.dirname, "../..");
const pkg = JSON.parse(readFileSync(join(repo, "package.json"), "utf8"));

if (!phase) {
  assert(archive && source, "supply the built npm tarball and offline release directory");
  assert(!existsSync("/dev/tpmrm0"), "run on an isolated host without TPM access");
  const home = mkdtempSync("/tmp/installed-search-");
  try {
    const env = { PATH: process.env.PATH, HOME: home, TMPDIR: home, OPENCLAW_HOME: home,
      OPENCLAW_STATE_DIR: join(home, "state"), OPENCLAW_CONFIG_PATH: join(home, "openclaw.json"),
      SEARCH_247_FEED: process.env.SEARCH_247_FEED ?? "children", npm_config_cache: join(home, "cache"), npm_config_update_notifier: "false" };
    if (split) {
      if (comparison) env.SEARCH_252_MODEL = comparison;
      assert(!process.env.SEARCH_247_PREVIOUS && !process.env.SEARCH_247_CLEAN);
      Object.assign(env, { SEARCH_251_SPLIT: split, SEARCH_251_MODE: mode, SEARCH_247_FEED: "confirmed" });
    }
    const options = { cwd: home, env, timeout: split ? 3_600_000 : 240_000, stdio: "inherit" };
    // Same cold-cache installation strategy as check-outlook-package.mjs.
    const clean = process.env.SEARCH_247_CLEAN === "1";
    const overrides = clean ? {} : Object.fromEntries(Object.keys(pkg.dependencies).map(dep =>
      [dep, "file:" + join(repo, "node_modules", dep)]));
    writeFileSync(join(home, "package.json"), JSON.stringify({ private: true, overrides }));
    execFileSync("npm", ["install", ...(clean ? [] : ["--offline"]), "--ignore-scripts", "--legacy-peer-deps",
      "--no-audit", "--no-fund", "--install-links=false", clean ? "openclaw@2026.11.10" : "file:" + join(repo, "node_modules/openclaw"), realpathSync(archive)], options);
    const installed = join(home, "node_modules", pkg.name);
    assert.equal(realpathSync(installed), installed);
    mkdirSync(env.OPENCLAW_STATE_DIR, { mode: 0o700 });
    writeFileSync(join(home, "fixture.key"), randomBytes(32).toString("base64url"), { mode: 0o600 });
    const previous = process.env.SEARCH_247_PREVIOUS;
    const prior = join(home, "previous");
    if (previous) {
      mkdirSync(prior, { mode: 0o700 });
      const manifest = readFileSync(join(home, "package.json"), "utf8");
      writeFileSync(join(prior, "package.json"), manifest);
      execFileSync("npm", ["install", ...(clean ? [] : ["--offline"]), "--ignore-scripts", "--legacy-peer-deps",
        "--no-audit", "--no-fund", "--install-links=false", realpathSync(previous)], { ...options, cwd: prior });
    }
    const snapshot = () => readdirSync(env.OPENCLAW_STATE_DIR, { recursive: true }).sort()
      .filter(name => name.startsWith("onedrive-")).map(name => {
        const path = join(env.OPENCLAW_STATE_DIR, name);
        const info = statSync(path);
        return [name, info.ino, info.mtimeMs, info.isFile() ? createHash("sha256").update(readFileSync(path)).digest("hex") : "dir"];
      });
    const steps = previous ? ["baseline", "initial", "rollback", "restart", "clean"] : ["initial", "restart"];
    for (const step of steps) {
      const old = ["baseline", "rollback", "clean"].includes(step);
      const saved = step === "rollback" ? snapshot() : undefined;
      if (saved) assert(saved.some(([name]) => name.startsWith("onedrive-catalog-")));
      const entry = old ? join(prior, "node_modules", pkg.name) : installed;
      assert.equal(realpathSync(entry), entry);
      execFileSync(process.execPath, [import.meta.filename, entry, realpathSync(source), step], {
        ...options, env: { ...env, HAS_PREVIOUS: previous ? "1" : "0" },
      });
      if (saved) assert.deepEqual(snapshot(), saved, "rollback modified managed state");
    }
    if (split) {
      const results = ["cold", "warm"].map(name => JSON.parse(readFileSync(join(home, name + ".json"), "utf8")));
      writeFileSync(process.env.SEARCH_251_OUTPUT, JSON.stringify(results), { flag: "wx", mode: 0o600 });
    }
  } finally {
    rmSync(home, { recursive: true, force: true });
  }
} else {
  const old = ["baseline", "rollback", "clean"].includes(phase);
  assert(old || ["initial", "restart"].includes(phase));
  const home = process.cwd();
  assert.match(home, /^\/tmp\/installed-search-[a-zA-Z0-9]{6}$/);
  assert.equal(archive, join(old ? join(home, "previous") : home, "node_modules", pkg.name));
  const stateDir = join(home, "state");
  const credentialVaultKey = readFileSync(join(home, "fixture.key"), "utf8");
  const { artifacts } = await import("../../src/onedrive-semantic-release.ts");
  const { graphPolicyFixture } = await import("../../src/fixtures/graph-access-policy.ts");
  const { createVaultCredential } = await import("../../src/credential-vault.ts");
  const policy = graphPolicyFixture();
  const root = policy.services.onedrive.allowed_roots[0];
  delete root.agents_instructions;
  Object.assign(root, { drive_id: "A", item_id: "a", shortcut_bindings: [] });
  const accountId = "work", agentId = "fixture-reader", rootLabel = root.label;
  const context = { agentId, sessionId: "test-session", sessionKey: "fixture-key" };
  const confirmed = process.env.SEARCH_247_FEED === "confirmed";
  const initial = phase === "initial";
  if (phase === "baseline" || (initial && process.env.HAS_PREVIOUS !== "1")) {
    const account = join(stateDir, "plugin-data", "microsoft-graph", "accounts", accountId);
    mkdirSync(account, { recursive: true, mode: 0o700 });
    await createVaultCredential(account, { clientId: "fixture", tenant: "common",
      refreshToken: "fixture-only", scopes: ["Files.Read", "offline_access"] }, credentialVaultKey);
  }

  const stamp = { eTag: "v1", lastModifiedDateTime: "2026-03-01T00:00:00Z" };
  const folder = { ...stamp, id: "a", name: "Documents", folder: {}, parentReference: { driveId: "A", id: "parent" } };
  const files = ["vacation plans.pdf", "inventory.xlsx"].map((name, i) =>
    ({ ...stamp, name, id: "f" + i, file: {}, parentReference: { driveId: "A", id: "a" } }));
  const base = "/v1.0/drives/A/items/a";
  const entryUrl = pathToFileURL(join(archive, "dist/index.js")).href;
  const bench = split && (await import("./phase5-installed.mjs")).benchmark(split, mode, root, entryUrl);
  // Only an explicit development comparison can select the E5 adapter.
  const metrics = bench &&
    (await import("./compare-probe.mjs")).observe(comparison || (mode === "hybrid" ? "managed-e5" : "lexical"), entryUrl, stateDir);
  const downloads = [], unexpected = [];
  let scans = 0, graph = 0, verified = 0, launches = 0;
  globalThis.fetch = async (input, init = {}) => {
    const url = new URL(input.url ?? input);
    const artifact = artifacts.find(([, location]) => location === url.href);
    if (artifact) {
      downloads.push(artifact[0]);
      assert(initial, "restart must reuse runtime");
      return new Response(await openAsBlob(join(source, artifact[0])));
    }
    if (url.href === "https://login.microsoftonline.com/common/oauth2/v2.0/token") {
      assert.equal(new URLSearchParams(init.body).get("refresh_token"), "fixture-only");
      return Response.json({ access_token: "fixture-access", expires_in: 3600 });
    }
    const path = decodeURIComponent(url.pathname);
    if (url.origin === "https://graph.microsoft.com" && (init.method ?? "GET") === "GET") {
      graph++;
      assert.equal(new Headers(init.headers).get("authorization"), "Bearer fixture-access");
      if (bench) {
        const response = await bench.graph(url);
        if (response) return response;
        unexpected.push("unknown Graph route: " + (/\/children$/.test(path) ? "children" : /\/delta$/.test(path) ? "delta" : path.endsWith(":") ? "path" : "item"));
        throw Error("unrecognized synthetic request");
      }
      if (path === base) return Response.json(folder);
      if (path === base + "/delta") {
        scans++;
        return Response.json({ value: files, "@odata.deltaLink": url.origin + base + "/delta?token=done" });
      }
      if (path === base + "/children") return Response.json({ value: files });
      for (const file of files) if (path === base + ":/" + file.name + ":") {
        verified++;
        return Response.json(file);
      }
    }
    unexpected.push(path);
    throw Error("unrecognized offline request");
  };
  channel("child_process").subscribe(({ process: child }) => child.once("spawn", () => {
    const [python, flags] = child.spawnargs;
    if (python.startsWith(join(stateDir, "onedrive-semantic-runtime") + "/") &&
        python.endsWith("/python/bin/python3.12") && flags === "-IBS") launches++;
  }));

  const { default: entry } = await import(entryUrl);
  if (bench) bench.hook.deregister();
  let setup, tool;
  const noop = () => {};
  entry.register({
    runtime: { state: { resolveStateDir: () => stateDir } },
    pluginConfig: { enabled: true, credentialVaultKey, accounts: { work: policy } },
    registerGatewayMethod(name, handler, options) {
      if (name === "microsoft-graph.search.setup") {
        assert.equal(options.scope, "operator.admin");
        setup = handler;
      }
    },
    registerTool(factory) {
      const t = (typeof factory === "function" ? factory : factory.create)(context);
      if (t.name === "onedrive_search") tool = t;
    },
    on: noop, logger: { info: noop, warn: noop, error: noop },
  });
  const rpc = async action => {
    const replies = [];
    await setup({ params: { action, accountId, rootLabel, agentId }, respond: (...args) => replies.push(args) });
    assert.equal(replies.length, 1);
    assert.equal(replies[0][0], true);
    return replies[0][1];
  };
  const search = async query => (await tool.execute("search", { location: "Documents", query, findAll: false })).details;
  const checkHit = async (query, type) => {
    const before = verified;
    const result = await search(query);
    assert.equal(result.semantic_available, true, JSON.stringify(result));
    assert.equal(result.items[0]?.id, "f0");
    assert.equal(result.items[0].match_type, type);
    assert(verified > before, "expected live synthetic hit validation");
  };

  qualification: if (old) {
    assert.equal(setup, undefined);
    const exact = await search("vacation plans.pdf");
    assert.equal(exact.items?.[0]?.id, "f0");
    const semantic = await search("holiday itinerary");
    for (const result of [exact, semantic]) {
      assert(Array.isArray(result.items));
      assert.notEqual(result.semantic_available, true);
      assert(!result.items.some(item => item.match_type === "semantic_suggestion"));
    }
    assert.equal(launches + downloads.length + unexpected.length, 0);
    assert(graph > 0);
    console.log({ phase, graph, launches, exact: exact.items.length, semantic: semantic.items.length });
  } else {
    if (initial) {
      assert.equal((await rpc("status")).status, "disabled");
      assert.equal((await rpc("enable")).status, "preparing");
      if (confirmed) {
        const id = createHash("sha256").update(JSON.stringify([accountId, rootLabel, agentId])).digest("hex");
        const catalog = join(stateDir, "onedrive-catalog-" + id);
        const proof = [root, ...root.shortcut_bindings].map(target =>
          createHmac("sha256", readFileSync(catalog + ".key")).update(JSON.stringify([
            "subtree-v1", accountId, rootLabel, agentId, "A", "a", target.drive_id, target.item_id,
          ])).digest("hex")).join("\n");
        writeFileSync(catalog + ".subtree-v1", proof + "\n", { mode: 0o600, flag: "wx" });
      }
      const deadline = Date.now() + 190_000;
      let status;
      do {
        assert(Date.now() < deadline, "provisioning timed out");
        await delay(200);
        status = await rpc("status");
      } while (status.status === "preparing");
      assert.equal(status.reason, "catalog_not_ready", JSON.stringify(status));
      if (!bench) {
        await checkHit("vacation plans.pdf", "exact");
        await checkHit("vacaiton plans.pdf", "lexical");
      }
    }
    if (bench) {
      await bench.run({ initial, tool, home, grant: root.agents[agentId].permissions });
      assert.deepEqual(unexpected, []);
      assert.deepEqual(downloads.sort(), initial ? artifacts.map(([name]) => name).sort() : []);
      if (mode === "hybrid") assert(launches > 0);
      if (metrics) {
        const path = join(home, initial ? "cold.json" : "warm.json");
        const rows = JSON.parse(readFileSync(path, "utf8"));
        writeFileSync(path, JSON.stringify({ ...rows, ...metrics(), launches }));
      }
      break qualification;
    }
    await checkHit("holiday itinerary", "semantic_suggestion");
    // Outside timed trials; inspect only this synthetic scope, never key material.
    const { checkCatalog } = await import("./catalog-canary.mjs");
    const scopeId = createHash("sha256").update(JSON.stringify([accountId, rootLabel, agentId])).digest("hex");
    checkCatalog(join(stateDir, "onedrive-catalog-" + scopeId),
      [...files.map(file => file.name), "holiday itinerary"]);
    console.log({ phase, catalogCanary: "passed" });
    assert(launches > 0, "expected managed local inference in each process");
    const ready = await rpc("status");
    assert.equal(ready.status, confirmed ? "ready" : "degraded", JSON.stringify(ready));
    assert.equal(scans, confirmed && initial ? 1 : 0, "restart must reuse the catalog");
    if (!initial) {
      const grant = root.agents[agentId].permissions;
      grant.read = false;
      const prior = graph;
      assert.equal((await rpc("status")).status, "degraded");
      const denied = await search("holiday itinerary");
      assert.equal(denied.items, undefined);
      assert.equal(graph, prior, "revoked grant must not read Graph");
      assert.equal((await rpc("disable")).status, "disabled");
      grant.read = true;
      assert.equal((await rpc("status")).status, "disabled");
      const fallback = await search("vacation plans.pdf");
      assert.equal(fallback.items?.[0]?.id, "f0", "ordinary search must survive disable");
      assert.notEqual(fallback.semantic_available, true);
      assert(!fallback.items?.some(hit => hit.match_type === "semantic_suggestion"));
      assert.equal((await rpc("purge")).status, "disabled");
      const optOut = "onedrive-search-" + scopeId;
      assert.deepEqual(readdirSync(stateDir).filter(name => /^onedrive-(catalog|search)-/.test(name)), [optOut]);
      assert.equal(readFileSync(join(stateDir, optOut), "utf8"), "disabled");
      assert.equal((await rpc("status")).status, "disabled");
    }
    assert.deepEqual(unexpected, []);
    assert.deepEqual(downloads.sort(), initial ? artifacts.map(([name]) => name).sort() : []);
    console.log({ phase, status: ready.status, scans, verified, launches, artifacts: downloads.length });
  }
}
