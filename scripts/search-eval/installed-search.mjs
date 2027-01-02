import assert from "node:assert/strict";
import { createHash, createHmac } from "node:crypto";
import { channel } from "node:diagnostics_channel";
import { mkdirSync, readFileSync, readdirSync, writeFileSync, statSync } from "node:fs";
import { join } from "node:path";
import { DatabaseSync } from "node:sqlite";
import { pathToFileURL } from "node:url";
import { benchmark } from "./phase5-installed.mjs";

// Internal child: never load the checkout's dist or ambient account state.
const [, , phase, split, mode] = process.argv;
const home = process.cwd();
assert.match(home, /^\/tmp\/installed-search-[a-zA-Z0-9]{6}$/);
assert.equal(process.env.HOME, home);
assert(["initial", "restart"].includes(phase));
const stateDir = join(home, "state");
const archive = join(home, "node_modules", "@baumus/openclaw-microsoft-graph");
const credentialVaultKey = readFileSync(join(home, "fixture.key"), "utf8");
const initial = phase === "initial";
const lifecycle = split === "lifecycle";
const linked = lifecycle && mode === "linked";
const confirmed = !lifecycle || mode === "confirmed" || linked;
async function run() {
  const { graphPolicyFixture } = await import("../../src/fixtures/graph-access-policy.ts");
  const { createVaultCredential } = await import("../../src/credential-vault.ts");
  const policy = graphPolicyFixture();
  const root = policy.services.onedrive.allowed_roots[0];
  delete root.agents_instructions;
  Object.assign(root, { drive_id: "A", item_id: "a", shortcut_bindings: [] });
  const accountId = "work", agentId = "fixture-reader", rootLabel = root.label;
  const context = { agentId, sessionId: "test-session", sessionKey: "fixture-key" };
  if (initial) {
    const account = join(stateDir, "plugin-data", "microsoft-graph", "accounts", accountId);
    mkdirSync(account, { recursive: true, mode: 0o700 });
    await createVaultCredential(account, { clientId: "fixture", tenant: "common",
      refreshToken: "fixture-only", scopes: ["Files.Read", "offline_access"] }, credentialVaultKey);
  }

  if (split === "qualification" || split === "m1") {
    const { qualify } = await import("./qualification.mjs");
    const result = await qualify({ phase, mode, policy, context, stateDir, credentialVaultKey,
      entryUrl: pathToFileURL(join(archive, "dist/index.js")).href });
    writeFileSync(join(home, phase + ".json"), JSON.stringify(result), { flag:"wx", mode:0o600 });
    return;
  }
  const stamp = { eTag: "v1", lastModifiedDateTime: "2026-03-01T00:00:00Z" };
  const folder = { ...stamp, id: "a", name: "Documents", folder: {}, parentReference: { driveId: "A", id: "parent" } };
  const files = ["vacation plans.pdf", "inventory.xlsx"].map((name, i) =>
    ({ ...stamp, name, id: "f" + i, file: {}, parentReference: { driveId: "A", id: "a" } }));
  const base = "/v1.0/drives/A/items/a";
  const targets = new Map();
  if (linked) {
    for (const [name, driveId] of [["East", "B"], ["West", "C"]]) {
      const id = driveId.toLowerCase();
      const target = { ...folder, id, name, parentReference: { driveId, id: "parent" } };
      root.shortcut_bindings.push({ path: name, alias_drive_id: "A", alias_item_id: name,
        drive_id: driveId, item_id: id });
      files.push({ ...stamp, id: name, name, folder: {}, remoteItem: target,
        parentReference: { driveId: "A", id: "a" } });
      targets.set("/v1.0/drives/" + driveId + "/items/" + id, {
        target, item: { ...stamp, id: "doc-" + driveId, name: "Twin446.pdf", file: {},
          parentReference: { driveId, id } },
      });
    }
  }
  const entryUrl = pathToFileURL(join(archive, "dist/index.js")).href;
  const bench = !lifecycle && benchmark(split, mode, root);
  let requests = 0, oauth = 0;
  let listings = 0, scans = 0, graph = 0, verified = 0, unexpected = 0, launches = 0;
  channel("child_process").subscribe(() => launches++);
  globalThis.fetch = async (input, init = {}) => {
    requests++;
    const url = new URL(input.url ?? input);
    if (url.href === "https://login.microsoftonline.com/common/oauth2/v2.0/token") {
      assert.equal(new URLSearchParams(init.body).get("refresh_token"), "fixture-only");
      oauth++;
      if (bench) await bench.oauth();
      return Response.json({ access_token: "fixture-access", expires_in: 3600 });
    }
    const path = decodeURIComponent(url.pathname);
    if (url.origin === "https://graph.microsoft.com" && (init.method ?? "GET") === "GET") {
      graph++;
      assert.equal(new Headers(init.headers).get("authorization"), "Bearer fixture-access");
      if (bench) {
        const response = await bench.graph(url);
        if (response) return response;
      } else {
        for (const [prefix, { target, item }] of targets) {
          if (path === prefix) return Response.json(target);
          if (path === prefix + "/delta") {
            scans++;
            return Response.json({ value: [item], "@odata.deltaLink": url.origin + prefix + "/delta?token=done" });
          }
          if (path === prefix + "/children") {
            listings++;
            return Response.json({ value: [item] });
          }
          if (path === prefix + ":/" + item.name + ":") return Response.json(item);
        }
        if (path === base) return Response.json(folder);
        if (path === base + "/delta") {
          scans++;
          return Response.json({ value: files, "@odata.deltaLink": url.origin + base + "/delta?token=done" });
        }
        if (path === base + "/children") {
          listings++;
          return Response.json({ value: files });
        }
        for (const file of files) if (path === base + ":/" + file.name + ":") {
          verified++;
          return Response.json(file);
        }
      }
    }
    unexpected++;
    throw Error("unrecognized offline request");
  };

  const { default: entry } = await import(entryUrl);
  let setup, tool;
  const noop = () => {};
  // #454: no caller session; OAuth fixture lacks verified principal and scopes.
  if (linked && initial) {
    for (const hasReader of [false, true]) {
      const connection = structuredClone(policy);
      // No caller session or separate catalog switch.
      if (!hasReader) for (const root of connection.services.onedrive.allowed_roots) root.agents = {};
      delete connection.services.onedrive.allowed_roots[0].shortcut_bindings;
      connection.services.onedrive.allowed_roots[0].path = "/";
      let service, resolutions = 0;
      entry.register({
        runtime: { state: { resolveStateDir: () => { resolutions++; return stateDir; } } },
        pluginConfig: { enabled: true, credentialVaultKey, accounts: {work: connection} },
        registerGatewayMethod: noop, registerTool: noop, on: noop,
        logger: {info:noop, warn:noop, error:noop},
        registerService(candidate) {
          if (candidate.id === "microsoft-graph-onedrive-catalog") service = candidate;
        },
      });
      assert(service, "packaged catalog service missing");
      const before = resolutions;
      try {
        await service.start();
        await new Promise(resolve => setTimeout(resolve, 1500));
      } finally { await service.stop(); }
      assert(resolutions > before, "no startup reconciliation observed");
      assert.equal(requests, hasReader ? 1 : 0, "unexpected startup request count");
      assert.equal(oauth, hasReader ? 1 : 0, "identity bootstrap requires a reader");
      assert.equal(graph, 0, "Graph access before verified identity");
      assert.equal(unexpected, 0, "unknown startup request");
      assert(!readdirSync(stateDir).includes("microsoft-graph-connections"),
        "partition created before verified identity");
    }
  }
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
  const scopeId = createHash("sha256").update(JSON.stringify([accountId, rootLabel, agentId])).digest("hex");
  const catalog = join(stateDir, "onedrive-catalog-" + scopeId);
  const grant = root.agents[agentId].permissions;
  const exact = async () => {
    const before = graph;
    const result = await search(files[0].name);
    assert.equal(result.items?.[0]?.id, "f0", "expected exact hit");
    assert(graph > before);
    return result.freshness === "catalog_snapshot";
  };
  if (initial) {
    assert.equal((await rpc("status")).status, "disabled");
    if (lifecycle) assert.equal(await exact(), false);
    listings = 0;
    assert.equal((await rpc("enable")).status, "preparing");
    if (confirmed) {
      // Only for the synthetic feed; never use against a real catalog.
      const proof = [root, ...root.shortcut_bindings].map(target =>
        createHmac("sha256", readFileSync(catalog + ".key")).update(JSON.stringify([
          "subtree-v1", accountId, rootLabel, agentId, "A", "a", target.drive_id, target.item_id,
        ])).digest("hex")).join("\n");
      writeFileSync(catalog + ".subtree-v1", proof + "\n", { mode: 0o600, flag: "wx" });
    }
  }
  let evidence;
  if (bench) {
    evidence = await bench.run({ initial, tool, grant });
  } else {
    assert.equal(await exact(), true);
    assert(verified > 0);
    assert.equal(scans, confirmed && initial ? 1 + targets.size : 0);
    assert.equal(listings, !confirmed && initial ? 1 : 0);
    const beforeMiss = [scans, listings];
    const miss = (await tool.execute("search", {location:"Documents", mode:"filename_exact",
      query:"Absent446.pdf", findAll:false, search_strategy:"fast"})).details;
    assert.deepEqual(miss.items, []);
    assert.deepEqual([scans, listings], beforeMiss);
    assert.equal(miss.scan_complete, false);
    assert.equal(miss.coverage.inventory_complete, false);
    assert.equal(miss.coverage.catalog_status, confirmed ? "synced" : "partial");
    assert.equal(miss.coverage.catalog_no_match, confirmed ? true : undefined);
    if (confirmed) assert(Number.isFinite(Date.parse(miss.coverage.catalog_as_of)));
    else assert.equal(miss.coverage.catalog_as_of, undefined);
    if (linked) {
      for (const relativePath of ["East", "West", ""]) {
        const criteria = { accountId, rootLabel, ...(relativePath ? { relativePath } : {}),
          mode: "filename_exact", search_strategy: "fast", findAll: false };
        const empty = (await tool.execute("miss", { ...criteria, query: "Absent446.pdf" })).details;
        assert.deepEqual(empty.items, []);
        assert.equal(empty.coverage.catalog_status, "synced");
        assert.equal(empty.coverage.catalog_no_match, true);
        assert(Number.isFinite(Date.parse(empty.coverage.catalog_as_of)));
        assert.equal(empty.coverage.inventory_complete, false);
        const query = { ...criteria, query: "Twin446.pdf", limit: 1 };
        const first = (await tool.execute("hit", query)).details;
        const hits = [...first.items];
        if (!relativePath) {
          assert(first.continuation);
          const last = (await tool.execute("resume", { ...query, continuation: first.continuation })).details;
          assert(!last.continuation);
          hits.push(...last.items);
        }
        const expected = { East: ["East/Twin446.pdf:doc-B"], West: ["West/Twin446.pdf:doc-C"] };
        assert.deepEqual(hits.map(hit => hit.relative_path + ":" + hit.id).sort(),
          relativePath ? expected[relativePath] : [...expected.East, ...expected.West]);
      }
      assert.deepEqual([scans, listings], beforeMiss);
    }
    const ready = await rpc("status");
    assert.equal(ready.status, confirmed ? "ready" : "degraded");
    evidence = { phase, ready, scans, listings, verified, liveDefault: initial, reused: !initial };
  }
  const storage = readdirSync(catalog);
  let storageBytes = 0;
  for (const name of storage) {
    const path = join(catalog, name);
    storageBytes += statSync(path).size;
    const bytes = readFileSync(path);
    for (const marker of lifecycle ? files.map(f => f.name) : ["Archive-123.txt", "QZ-472.pdf"]) {
      assert(!bytes.includes(marker) && !bytes.includes(Buffer.from(marker, "utf16le")), "plaintext catalog");
    }
  }
  const dbs = storage.filter(name => name.endsWith(".sqlite"));
  assert.equal(dbs.length, 1);
  const db = new DatabaseSync(join(catalog, dbs[0]), { readOnly: true, defensive: true });
  try {
    assert(db.prepare("SELECT count(*) AS n FROM snapshots WHERE typeof(payload)='blob' AND length(payload)>28").get().n > 0);
  } finally { db.close(); }
  if (lifecycle && !initial) {
    grant.read = false;
    const prior = graph;
    assert.equal((await rpc("status")).status, "degraded");
    assert.equal((await search(files[0].name)).items, undefined);
    assert.equal(graph, prior);
    assert.equal((await rpc("disable")).status, "disabled");
    grant.read = true;
    assert.equal(await exact(), false);
    assert.equal((await rpc("purge")).status, "disabled");
    const marker = "onedrive-search-" + scopeId;
    assert.deepEqual(readdirSync(stateDir).filter(name => /^onedrive-(catalog|search)-/.test(name)), [marker]);
    assert.match(readFileSync(join(stateDir, marker), "utf8"), /^disabled:[0-9]{1,15}$/);
    assert.equal((await rpc("status")).status, "disabled");
    assert.equal(await exact(), false);
    Object.assign(evidence, { revoked: true, disabled: true, purged: true, liveRollback: true });
  }
  assert.equal(unexpected, 0, "unexpected HTTP request");
  assert.equal(launches, 0, "unexpected child process");
  writeFileSync(join(home, phase + ".json"), JSON.stringify({ ...evidence, storageBytes, graph, launches }),
    { flag: "wx", mode: 0o600 });
}
await run();
