import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { randomBytes } from "node:crypto";
import { existsSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from "node:fs";
import { arch, cpus, platform, release } from "node:os";
import { join, resolve } from "node:path";
import { digest, seed } from "./phase5-corpus.mjs";
import { fixture } from "./phase5-installed.mjs";
import { modes, score } from "./phase5-score.mjs";
import { checkArchiveEntries, stageArchive } from "./phase5-pins.mjs";

const [, , action, split, output, archive] = process.argv;
const dir = import.meta.dirname;
const repo = resolve(dir, "../..");
const qualification = split === "qualification" || split === "m1";
const rules = digest(readFileSync(join(dir, qualification ? "qualification.mjs" : "phase5-score.mjs")));
const selected = split === "m1" ? ["denied", "paging"] : qualification ? ["complete", "pending"] :
  split === "lifecycle" ? ["children", "confirmed", "linked"] : split === "dev" ? modes : ["variants"];

function measure(staged, pkg, mode) {
  const home = mkdtempSync("/tmp/installed-search-");
  try {
    const env = { PATH: process.env.PATH, HOME: home, TMPDIR: home, OPENCLAW_HOME: home,
      OPENCLAW_STATE_DIR: join(home, "state"), OPENCLAW_CONFIG_PATH: join(home, "openclaw.json"),
      npm_config_cache: join(home, "cache"), npm_config_update_notifier: "false" };
    const options = { cwd: home, env, timeout: 600_000, stdio: ["ignore", 2, 2] };
    const overrides = Object.fromEntries(Object.keys(pkg.dependencies).map(dep =>
      [dep, "file:" + join(repo, "node_modules", dep)]));
    writeFileSync(join(home, "package.json"), JSON.stringify({ private: true, overrides }));
    staged.verify();
    execFileSync("npm", ["install", "--offline", "--ignore-scripts", "--legacy-peer-deps",
      "--no-audit", "--no-fund", "--install-links=false", "file:" + join(repo, "node_modules/openclaw"), staged.path], options);
    staged.verify();
    const installed = join(home, "node_modules", pkg.name);
    assert.equal(realpathSync(installed), installed);
    mkdirSync(env.OPENCLAW_STATE_DIR, { mode: 0o700 });
    writeFileSync(join(home, "fixture.key"), randomBytes(32).toString("base64url"), { mode: 0o600 });
    return ["initial", "restart"].map(phase => {
      execFileSync(process.execPath, [join(dir, "installed-search.mjs"), phase, split, mode], options);
      return JSON.parse(readFileSync(join(home, phase + ".json")));
    });
  } finally { rmSync(home, { recursive: true, force: true }); }
}

function run() {
  assert(archive && !existsSync("/dev/tpmrm0"), "supply trusted package on isolated host without TPM");
  assert(!existsSync(output), "refusing to overwrite evidence");
  const home = mkdtempSync("/tmp/graph-251-");
  try {
    const staged = stageArchive(archive, home);
    const pkg = checkArchiveEntries(staged.path);
    const revision = execFileSync("git", ["rev-parse", "HEAD"], { cwd: repo, encoding: "utf8" }).trim();
    const results = Object.fromEntries(selected.map(mode => [mode, measure(staged, pkg, mode)]));
    staged.verify();
    return { seed: qualification ? "synthetic-530-v1" : seed, split, rules, revision, archive: staged.hash, version: pkg.version, cpu: cpus()[0].model,
      logicalCpus: cpus().length, node: process.version, os: [platform(), release(), arch()], results };
  } finally { rmSync(home, { recursive: true, force: true }); }
}

try {
  assert(["run", "score"].includes(action) && (qualification ? action === "run" : ["dev", "heldout", "lifecycle"].includes(split)) && output,
    "run|score dev|heldout|lifecycle OUTPUT [TARBALL] or run qualification|m1 OUTPUT TARBALL");
  const data = !qualification && split !== "lifecycle" && fixture(split);
  const raw = action === "run" ? run() : JSON.parse(readFileSync(output));
  if (action === "run") writeFileSync(output, JSON.stringify(raw), { flag: "wx", mode: 0o600 });
  const { results, ...metadata } = raw;
  assert(raw.split === split && raw.seed === (qualification ? "synthetic-530-v1" : seed) && raw.rules === rules, "benchmark version mismatch");
  assert.deepEqual(Object.keys(results), selected);
  const reports = selected.map(mode => {
    const parts = results[mode];
    assert.equal(parts.length, 2);
    if (qualification) return { mode, parts };
    if (!data) {
      const [first, restart] = parts;
      assert(first.liveDefault && restart.reused && restart.revoked && restart.disabled &&
        restart.purged && restart.liveRollback, "incomplete lifecycle");
      for (const [i, part] of parts.entries()) {
        assert.equal(part.ready.status, mode === "children" ? "degraded" : "ready");
        assert.equal(part.listings, !i && mode === "children" ? 1 : 0);
        assert.equal(part.scans, i ? 0 : { children: 0, confirmed: 1, linked: 3 }[mode]);
        assert(part.launches === 0 && part.verified > 0 && part.storageBytes > 0);
      }
      return { mode, parts };
    }
    for (const part of parts) {
      assert(part.fixtureSha256 === data.fixtureSha256 && part.corpusSha256 === data.sha256, "fixture mismatch");
      assert(part.warmup.ready === true && part.launches === 0 && part.storageBytes > 0);
    }
    const rows = parts.flatMap(part => part.trials);
    for (const row of rows) {
      assert(Number.isFinite(row.cpuMs) && row.cpuMs >= 0 && row.peakRssKiB > 0);
      if (row.profile === "failure")
        assert(row.status === "partial_failure" && row.trips >= 2, "missing injected Graph failure");
    }
    const report = score(data.cases, rows, mode, split === "heldout", parts.every(p => p.warmup.ready === true));
    for (const [key, group] of Object.entries(report.groups)) {
      const sample = rows.filter(r => r.profile + "/" + data.cases.find(c => c.id === r.id).kind === key);
      group.cpuMs = sample.reduce((n, r) => n + r.cpuMs, 0);
      group.peakRssKiB = Math.max(...sample.map(r => r.peakRssKiB));
      group.toolCalls = sample.length;
    }
    return { ...report, phases: parts.map(({ warmup, storageBytes }) => ({ warmup, storageBytes })) };
  });
  console.log(JSON.stringify({ ...metadata, ...(data && { corpusSha256: data.sha256,
    fixtureSha256: data.fixtureSha256, files: data.files.size }), reports }, null, 2));
  if (data && reports.some(r => !r.safe || (split === "heldout" && !r.pass))) process.exitCode = 1;
} catch (error) {
  console.error(error.code ?? "invalid benchmark", error.message.split("\n")[0]);
  process.exitCode = 2;
}
