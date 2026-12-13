// node scripts/check-outlook-assignment-restart.mjs [--owner-setup] [installed OpenClaw package directory]
// Requires Node with node:sqlite, openssl and the repo's esbuild. No shared dist.
import assert from "node:assert/strict";
import { execFileSync, spawn } from "node:child_process";
import { randomBytes } from "node:crypto";
import { once } from "node:events";
import { existsSync, mkdirSync, mkdtempSync, realpathSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { createServer } from "node:net";
import { delimiter, dirname, join, resolve } from "node:path";
import { DatabaseSync } from "node:sqlite";
import { setTimeout as sleep } from "node:timers/promises";
import { parseArgs } from "node:util";
import { build } from "esbuild";

function installedCli(directory) {
  // Skip PATH wrappers without a sibling distribution. Run Core directly so
  // shutdown always targets the Gateway child, not a launcher.
  const candidates = directory ? [resolve(directory)] : (process.env.PATH ?? "").split(delimiter)
    .filter(Boolean).map(dir => join(dir, "openclaw")).filter(existsSync)
    .map(bin => dirname(realpathSync(bin)));
  for (const dir of candidates) {
    const entry = join(dir, "dist/index.js");
    const manifest = join(dir, "package.json");
    if (existsSync(entry) && existsSync(manifest) &&
        JSON.parse(readFileSync(manifest, "utf8")).name === "openclaw") return entry;
  }
  throw Error("OpenClaw dist/index.js not found; pass the installed OpenClaw package directory.");
}
const { values, positionals } = parseArgs({
  options: { "owner-setup": { type: "boolean", default: false } }, allowPositionals: true,
});
assert.ok(positionals.length <= 1, "Expected at most one OpenClaw package directory");
const ownerSetup = values["owner-setup"];
const cli = installedCli(positionals[0]);
const fixtures = join(import.meta.dirname, "fixtures/outlook-assignment-restart");
const root = mkdtempSync("/tmp/assignment-proof-");
const path = name => join(root, name);
const put = (name, data) => writeFileSync(path(name), JSON.stringify(data), { mode: 0o600 });
const read = name => readFileSync(path(name), "utf8");
const rows = name => read(name).trim().split("\n").map(line => JSON.parse(line));
const token = randomBytes(32).toString("hex");
const env = {
  PROOF_OWNER_SETUP: String(ownerSetup),
  HOME: root, TMPDIR: root, PATH: process.env.PATH, CI: "1",
  OPENCLAW_STATE_DIR: path("state"), OPENCLAW_CONFIG_PATH: path("openclaw.json"),
  OPENCLAW_DISABLE_BONJOUR: "1", OPENCLAW_NO_RESPAWN: "1",
  HTTP_PROXY: "http://127.0.0.1:1", HTTPS_PROXY: "http://127.0.0.1:1",
  NO_PROXY: "localhost,127.0.0.1,::1", NODE_USE_ENV_PROXY: "1",
};
const cmd = (command, args) => execFileSync(command, args, {
  env, cwd: root, timeout: 50_000, encoding: "utf8", stdio: "pipe",
}).trim();

function certificates() {
  const ssl = (...args) => cmd("openssl", args);
  for (const role of ["ca", "server", "client"]) {
    const ca = role === "ca";
    ssl("req", "-new", "-nodes", "-newkey", "ec", "-pkeyopt", "ec_paramgen_curve:prime256v1",
      "-subj", "/CN=" + role, "-keyout", role + ".key", "-out", role + (ca ? ".crt" : ".csr"),
      ...(ca ? ["-x509", "-days", "1", "-addext", "basicConstraints=critical,CA:TRUE"] : []));
    if (ca) continue;
    writeFileSync(path("extensions"), "extendedKeyUsage=" + role + "Auth\n" +
      (role === "server" ? "subjectAltName=IP:127.0.0.1\n" : ""));
    ssl("x509", "-req", "-in", role + ".csr", "-CA", "ca.crt", "-CAkey", "ca.key",
      "-CAcreateserial", "-days", "1", "-extfile", "extensions", "-out", role + ".crt");
  }
  env.NODE_EXTRA_CA_CERTS = path("ca.crt");
}

async function freePort() {
  const server = createServer().listen(0, "127.0.0.1");
  await once(server, "listening");
  const { port } = server.address();
  await new Promise(resolve => server.close(resolve));
  return port;
}

const epoch = 1_800_000_000_000;
const day = 86_400_000;
// Cross seven days, but inspect the retired delivery before its 24-hour purge.
const elapsed = { 1: 0, 2: 6 * day, 3: 7.5 * day, 4: 8 * day, 5: 9 * day };
let gateway;
// Inspect without reopening a ledger (which would itself sweep old results).
function verifyLedger(phase) {
  const db = new DatabaseSync(path("state/assignments.sqlite"), { readOnly: true });
  try {
    const retained = db.prepare("SELECT count(*) AS n FROM assignment_result").get().n;
    assert.equal(retained, 0);
    assert.equal(db.prepare("SELECT count(*) AS n FROM assignment_retention").get().n, 0);
    const confirmed = db.prepare(`SELECT assignment_id, message_id, outcome, delivered
      FROM assignment_candidate LEFT JOIN assignment_processing USING (assignment_id, message_id)
      LEFT JOIN assignment_delivery USING (assignment_id, message_id) ORDER BY assignment_id`).all();
    const expected = phase === 1 ? [] : phase === 4 ? ["one", "two", "two"] : ["one", "two"];
    const assignments = JSON.parse(read("approved"));
    assert.notEqual(assignments.one.assignmentId, assignments.two.assignmentId);
    const ids = folders => folders.map(folder => assignments[folder].assignmentId).sort();
    assert.deepEqual(confirmed.map(row => row.assignment_id), ids(expected));
    const due = db.prepare("SELECT id, due_ms, interval_ms FROM assignment_due ORDER BY id").all();
    assert.deepEqual(due.map(row => row.id), ids(phase === 4 ? ["two"] : ["one", "two"]));
    for (const row of due) {
      assert.equal(row.interval_ms, 300_000);
      assert.equal(row.due_ms, epoch + elapsed[phase] + row.interval_ms);
    }
    for (const row of confirmed) {
      assert.equal(row.outcome, "processed");
      assert.equal(row.delivered, 1);
      assert.match(row.message_id, /^:[a-f0-9]{64}$/);
    }
    return { confirmed: confirmed.length, retained };
  } finally { db.close(); }
}

function verifyEffects(phase, folders) {
  const effects = rows("effects").filter(row => row.phase === phase);
  const expected = folders.map(resolve => ({ phase, resolve }));
  if (phase === 1 && !ownerSetup) expected.push({ phase, sampleRead: "one0" }, { phase, preview: "one0", model: "fixture/test" });
  if (phase === 2 || phase === 4) {
    for (const folder of folders) {
      const id = folder + (phase === 2 ? "1" : "2");
      expected.push({ phase, read: id }, { phase, complete: id, model: "fixture/test" },
        { phase, send: id, chat: folder === "one" ? "101" : "202" });
    }
  }
  const sorted = rows => rows.map(row => JSON.stringify(row)).sort();
  assert.deepEqual(sorted(effects), sorted(expected));
  return effects;
}
async function stop() {
  if (!gateway || gateway.exitCode !== null || gateway.signalCode !== null) return;
  const closed = once(gateway, "close");
  gateway.kill("SIGTERM");
  const timer = setTimeout(() => gateway.kill("SIGKILL"), 12_000);
  try { await closed; } finally { clearTimeout(timer); }
  assert.notEqual(gateway.signalCode, "SIGKILL", "fixture Gateway shutdown timed out");
}
for (const signal of ["SIGINT", "SIGTERM"]) process.once(signal, async () => {
  await stop();
  rmSync(root, { force: true, recursive: true });
  process.exit(1);
});

async function start(port, phase) {
  env.PROOF_PHASE = String(phase);
  env.PROOF_NOW = String(epoch + elapsed[phase]);
  gateway = spawn(process.execPath, [cli, "gateway", "run", "--bind", "loopback", "--port", String(port)],
    { cwd: root, env, stdio: "ignore" });
  const deadline = Date.now() + 60_000;
  while (Date.now() < deadline) {
    if (existsSync(path("failed-" + phase))) throw Error(read("failed-" + phase));
    assert.equal(gateway.exitCode, null, "fixture Gateway exited");
    if (existsSync(path("ready-" + phase))) {
      const ready = await fetch("http://127.0.0.1:" + port + "/readyz", {
        signal: AbortSignal.timeout(1000), redirect: "error",
      }).catch(() => undefined);
      if (ready?.ok) return JSON.parse(read("ready-" + phase));
    }
    await sleep(250);
  }
  throw Error("fixture Gateway/service not ready");
}

try {
  certificates();
  console.log(cmd(process.execPath, [cli, "--version"]));
  mkdirSync(path("plugin"));
  put("plugin/package.json", { name: "assignment-proof", version: "1.0.0", type: "module",
    openclaw: { extensions: ["./index.js"] } });
  put("plugin/openclaw.plugin.json", { id: "assignment-proof", activation: { onStartup: true },
    configSchema: { type: "object", properties: {}, additionalProperties: false } });
  await build({
    entryPoints: [join(fixtures, "plugin.mjs")], inject: [join(fixtures, "graph.mjs"), join(fixtures, "clock.mjs")],
    bundle: true, platform: "node", format: "esm", outfile: path("plugin/index.js"),
  });
  const port = await freePort();
  let mcpPort = await freePort();
  while (Math.abs(port - mcpPort) < 10) mcpPort = await freePort();
  env.PROOF_MCP_PORT = String(mcpPort);
  put("openclaw.json", {
    gateway: { mode: "local", bind: "loopback", port, auth: { mode: "token", token }, controlUi: { enabled: false } },
    discovery: { mdns: { mode: "off" } }, browser: { enabled: false },
    update: { checkOnStart: false }, cron: { enabled: true },
    agents: { defaults: { workspace: path("workspace"), heartbeat: { every: "0m" } } },
    plugins: { allow: ["assignment-proof"], entries: { "assignment-proof": { enabled: true } },
      load: { paths: [path("plugin")] } },
    mcp: { servers: { msgraphassignments: {
      url: "https://127.0.0.1:" + mcpPort + "/mcp", transport: "streamable-http",
      sslVerify: true, clientCert: path("client.crt"), clientKey: path("client.key"),
    } } },
  });

  const cron = (...args) => JSON.parse(cmd(process.execPath, [cli, "cron", ...args, "--port", String(port), "--json"]));
  let id;
  const processes = new Set();
  for (const phase of [1, 2, 3, 4]) {
    const receipt = await start(port, phase);
    id ??= receipt.id;
    assert.ok(id);
    assert.deepEqual(receipt, { ownerSetup, before: phase === 1 ? 0 : 1, stages: phase === 1 ? [id, id] : [], id });
    const jobs = cron("list", "--all").jobs.filter(job => job.name === "Outlook assignment trigger" || job.id === id);
    assert.equal(jobs.length, 1);
    const [job] = jobs;
    assert.equal(job.id, id);
    assert.equal(job.enabled, true);
    assert.equal(job.delivery.mode, "none");
    assert.equal(job.payload.kind, "script");
    assert.deepEqual(job.payload.toolsAllow, ["msgraphassignments__tick"]);
    assert.equal(job.schedule.everyMs, 300_000);
    const run = cron("run", id, "--wait", "--wait-timeout", "30s");
    assert.equal(run.ok, true);
    assert.equal(run.completed, true);
    assert.equal(run.run.jobId, id);
    assert.equal(run.run.runId, run.runId);
    assert.equal(run.run.action, "finished");
    assert.equal(run.run.status, "ok");
    assert.equal(run.run.completionStatus, "succeeded");
    assert.equal(run.run.deliveryStatus, "not-requested");
    assert.ok(run.processInstanceId);
    processes.add(run.processInstanceId);
    assert.equal(processes.size, phase);
    const ticks = rows("ticks");
    assert.equal(ticks.length, phase);
    const { name, args, response } = ticks.at(-1);
    assert.equal(ticks.at(-1).phase, phase);
    assert.equal(name, "tick");
    assert.deepEqual(args, {});
    const folders = phase === 4 ? ["two"] : ["one", "two"];
    assert.deepEqual(JSON.parse(response.content[0].text), { ran: folders.length, skipped: 0, failed: 0 });
    const reads = rows("reads").filter(r => r.phase === phase).sort((a, b) => a.folder.localeCompare(b.folder));
    assert.deepEqual(reads, folders.map(folder => ({
      phase, folder, cursor: phase === 1 ? null : "round" + (phase - 1),
      value: phase === 1 ? [] : [{ id: folder + (phase === 4 ? "2" : "1") }],
    })));
    const ledger = verifyLedger(phase);
    await stop();
    const effects = verifyEffects(phase, folders);
    if (phase === 3) assert.equal(read("retired"), "one");
    assert.equal(rows("ticks").length, phase);
    assert.equal(rows("reads").length, phase === 4 ? 7 : 2 * phase);
    console.log(JSON.stringify({ phase, pluginDays: elapsed[phase] / day, ...receipt, jobs: jobs.length, reads, effects, ledger, ticks: ticks.length,
      process: run.processInstanceId, run: run.runId, status: run.run.completionStatus,
      delivery: run.run.deliveryStatus, retiredOnStop: phase === 3 ? "one" : undefined }));
  }
  const repaired = await start(port, 5);
  assert.equal(repaired.id, id);
  const finalJobs = cron("list", "--all").jobs;
  assert.deepEqual(finalJobs.filter(job => job.name === "Outlook assignment trigger" || job.id === id || job.id === repaired.replacement).map(job => job.id), [repaired.replacement]);
  assert.equal(finalJobs.find(job => job.id === repaired.replacement)?.enabled, true);
  assert.equal(finalJobs.find(job => job.id === repaired.otherId)?.enabled, false);
  await stop();
  assert.equal(rows("ticks").length, 4);
  console.log(JSON.stringify({ phase: 5, ...repaired, preservedPauseAndDrift: true, unrelatedUnchanged: true }));
} catch (error) {
  // Never forward Gateway logs or raw CLI output.
  console.error("Phase " + (env.PROOF_PHASE ?? "setup") + ":",
    error.status !== undefined ? "child process failed, exit " + error.status :
      error.message.replaceAll(token, "[redacted]"));
  process.exitCode = 1;
} finally {
  try { await stop(); } finally { rmSync(root, { force: true, recursive: true }); }
}
