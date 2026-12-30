import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, symlinkSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";

const root = resolve(import.meta.dirname, "..");
const readJson = (path) => JSON.parse(readFileSync(path, "utf8"));
const pkg = readJson(join(root, "package.json"));
const host = join(root, "node_modules/openclaw");
const version = readJson(join(host, "package.json")).version;
const id = "microsoft-graph";
const name = "graph-outlook-workflows";
const skill = `skills/${name}/SKILL.md`;
const home = realpathSync(mkdtempSync(join(tmpdir(), "graph-outlook-")));
const workspace = join(home, "workspace");
const config = join(home, "openclaw.json");

function run(command, args, cwd = home, extra = {}) {
  return execFileSync(command, args, {
    cwd,
    encoding: "utf8",
    timeout: 90_000,
    maxBuffer: 8 * 1024 * 1024,
    env: {
      ...extra,
      PATH: process.env.PATH,
      HOME: home,
      TMPDIR: home,
      OPENCLAW_HOME: home,
      OPENCLAW_STATE_DIR: join(home, "state"),
      OPENCLAW_CONFIG_PATH: config,
      npm_config_offline: "true",
      npm_config_cache: join(home, "cache"),
      npm_config_update_notifier: "false",
    },
  });
}

try {
  mkdirSync(workspace);
  const packed = JSON.parse(run("npm", ["pack", "--json", "--ignore-scripts", "--pack-destination", home], root));
  const entry = Array.isArray(packed) ? packed[0] : packed[pkg.name];
  assert.ok(entry.files.some(({ path }) => path === skill), "missing Outlook skill in npm archive");

  // Install the tarball, not a link to this checkout. Only runtime dependencies
  // are linked to npm ci's copies so a cold npm cache needs no registry access.
  const overrides = Object.fromEntries(Object.keys(pkg.dependencies).map((dep) =>
    [dep, `file:${join(root, "node_modules", dep)}`]));
  writeFileSync(join(home, "package.json"), JSON.stringify({ private: true, overrides }));
  run("npm", ["install", "--legacy-peer-deps", "--ignore-scripts", "--no-audit", "--no-fund",
    "--install-links=false", join(home, entry.filename)]);
  const installed = join(home, "node_modules", pkg.name);
  assert.equal(realpathSync(installed), installed);
  const manifest = readJson(join(installed, "openclaw.plugin.json"));
  assert.equal(manifest.id, id);
  assert.deepEqual(manifest.skills, ["./skills"]);
  assert.deepEqual(readFileSync(join(installed, skill)), readFileSync(join(root, skill)));

  function discover(pluginEnabled, skillEnabled = true) {
    writeFileSync(config, JSON.stringify({
      logging: { file: join(home, "host.log") },
      agents: { defaults: { workspace } },
      plugins: { allow: [id], load: { paths: [installed] }, entries: { [id]: { enabled: pluginEnabled } } },
      skills: { entries: { [name]: { enabled: skillEnabled } } },
    }));
    const report = JSON.parse(run(process.execPath, [join(host, "openclaw.mjs"), "skills", "list", "--json"]));
    if (pluginEnabled) assert.equal(report.skills.filter(item => item.name === "graph-onedrive-search" && item.eligible).length, 1, "installed OneDrive skill");
    return report.skills.filter((item) => item.name === name);
  }

  symlinkSync(host, join(home, "node_modules/openclaw"), "dir");
  run(process.execPath, [join(root, "scripts/check-installed-ack.mjs"), installed]);
  const enabled = discover(true);
  assert.equal(enabled.length, 1, "expected one installed Outlook skill");
  assert.equal(enabled[0].eligible, true);
  assert.equal(enabled[0].source, "openclaw-extra");
  assert.equal(realpathSync(join(home, "state/plugin-skills", name, "SKILL.md")), join(installed, skill));
  const scoped = readJson(config);
  const limited = join(home, "limited");
  mkdirSync(limited);
  scoped.agents.list = [{ id: "eligible", workspace }, { id: "limited", workspace: limited, skills: [] }];
  writeFileSync(config, JSON.stringify(scoped));
  const skills = run(process.execPath, [join(root, "scripts/check-agent-skills.mjs"), installed]);
  const results = join(home, "workflow.jsonl");
  const candidate = join(installed, "dist/index.js");
  // Optional operator-provided trusted prior release; never inherit the host environment.
  const rollback = process.env.GRAPH_ROLLBACK_ENTRY && realpathSync(process.env.GRAPH_ROLLBACK_ENTRY);
  if (rollback) {
    assert.ok(!readFileSync(rollback).equals(readFileSync(candidate)), "rollback must differ from candidate");
  } else console.log("Post-revocation rollback: SKIPPED (no previous distribution)");
  run(process.execPath, [join(root,"node_modules/vitest/vitest.mjs"), "run",
    "--config", "./vitest.config.ts", "src/workflow-installed.test.ts", "src/connection-service.test.ts"], root,
    { ...(rollback ? { GRAPH_ROLLBACK_ENTRY: rollback } : {}), GRAPH_CONNECTION_ENTRY: candidate, GRAPH_WORKFLOW_REPORT: results, GRAPH_WORKFLOW_ENTRY: join(installed,"dist/index.js") });
  if (rollback) console.log("Post-revocation rollback: PASS");
  const cases = (skills + "\n" + readFileSync(results, "utf8")).split("\n").filter(line => line.startsWith('{"id":')).map(line => JSON.parse(line));
  if (process.platform === "linux") {
    run(process.execPath, [join(root,"node_modules/vitest/vitest.mjs"),"run",
      "--config","./vitest.config.ts","src/routine.integration.test.ts","-t",
      "reads selected Office content|compares two pinned|withholds comparison|identifies the previewed|returns a pinned DOCX page"],
      root,{GRAPH_OFFICE_ENTRY:join(installed,"dist/index.js")});
  }
  const required = Object.keys(readJson(join(root,"scripts/workflow-m1.json")));
  assert.deepEqual(cases.map(row => row.id).sort(), required.sort(), "missing or duplicate workflow report");
  for (const row of cases) console.log(JSON.stringify(row));
  if (process.argv.includes("--browser")) {
    const { checkExamples } = await import("./check-outlook-browser.mjs");
    await checkExamples(installed, manifest, enabled[0].description);
  }
  const disabled = discover(true, false);
  assert.equal(disabled.length, 1);
  assert.equal(disabled[0].disabled, true);
  assert.equal(disabled[0].eligible, false);
  assert.deepEqual(discover(false), [], "disabled plugin must not contribute the skill");

  mkdirSync(join(workspace, "skills", name), { recursive: true });
  const marker = "Synthetic workspace override";
  writeFileSync(join(workspace, skill), `---\nname: ${name}\ndescription: ${marker}\n---\nOverride fixture.\n`);
  const collision = discover(true);
  assert.equal(collision.length, 1);
  assert.equal(collision[0].source, "openclaw-workspace");
  assert.equal(collision[0].description, marker);
  console.log(JSON.stringify({ ok: true, version, skill, winner: collision[0].source }));
} finally {
  rmSync(home, { recursive: true, force: true });
}
