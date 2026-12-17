import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { arch, cpus, platform, release } from "node:os";
import { join, resolve } from "node:path";
import { artifacts } from "../../src/onedrive-semantic-release.ts";
import { digest, seed } from "./phase5-corpus.mjs";
import { fixture } from "./phase5-installed.mjs";
import { modes, score } from "./phase5-score.mjs";

import { checkQualificationPin, checkArchiveEntries, checkOutages, stageArchive } from "./phase5-pins.mjs";

const [, , action, split, output, archive, source] = process.argv;
const dir = import.meta.dirname;
const models = artifacts.filter(([name]) => name.endsWith(".onnx"));
assert.equal(models.length, 1, "expected exactly one managed ONNX artifact");
const [[modelName, , model]] = models;
const rules = digest(readFileSync(join(dir, "phase5-score.mjs")));

function run() {
  assert(archive && source, "supply trusted archive and offline artifact directory");
  const home = mkdtempSync("/tmp/graph-251-");
  try {
    const staged = stageArchive(archive, home);
    checkArchiveEntries(staged.path);
    const pins = JSON.parse(execFileSync(process.execPath,
      [join(dir, "package-runtime-pins.mjs"), staged.path], { encoding: "utf8" }));
    assert(pins.archive === staged.hash && pins.pins[modelName] === model, "candidate model mismatch");
    staged.verify();
    const results = {};
    for (const mode of modes) {
      const file = join(home, mode + ".json");
      execFileSync(process.execPath, [join(dir, "installed-search.mjs"), staged.path, resolve(source)], {
        stdio: ["ignore", 2, 2], env: { PATH: process.env.PATH, HOME: home, SEARCH_251_SPLIT: split,
          SEARCH_251_MODE: mode, SEARCH_251_OUTPUT: file },
      });
      staged.verify();
      results[mode] = JSON.parse(readFileSync(file, "utf8"));
    }
    return { seed, split, rules, model, archive: staged.hash, cpu: cpus()[0].model,
      logicalCpus: cpus().length, node: process.version, os: [platform(), release(), arch()], results };
  } finally { rmSync(home, { recursive: true, force: true }); }
}

try {
  assert(["run", "score"].includes(action) && output, "run|score dev|heldout OUTPUT [TARBALL ARTIFACTS]");
  checkQualificationPin(split);
  const data = fixture(split);
  const raw = action === "run" ? run() : JSON.parse(readFileSync(output, "utf8"));
  if (action === "run") writeFileSync(output, JSON.stringify(raw), { flag: "wx", mode: 0o600 });
  const { results, ...metadata } = raw;
  assert(raw.split === split && raw.seed === seed && raw.rules === rules && raw.model === model, "benchmark version mismatch");
  assert.deepEqual(Object.keys(results).sort(), [...modes].sort());
  const reports = modes.map(mode => {
    const parts = results[mode];
    assert.equal(parts.length, 2);
    for (const part of parts) {
      assert(part.fixtureSha256 === data.fixtureSha256 && part.corpusSha256 === data.sha256, "fixture mismatch");
      assert(part.warmup.at(-1)?.ready === true);
    }
    const report = score(data.cases, checkOutages(parts.flatMap(part => part.trials)), mode, split === "heldout");
    return { ...report, warmup: parts.map(({ warmup }) => ({
      calls: warmup.length, ms: warmup.reduce((sum, row) => sum + row.ms, 0),
    })) };
  });
  const pass = reports.every(r => r.safe) && reports.some(r => r.pass);
  console.log(JSON.stringify({ ...metadata, corpusSha256: data.sha256, fixtureSha256: data.fixtureSha256,
    files: data.files.size, reports, pass }, null, 2));
  if (!pass) process.exitCode = 1;
} catch (error) {
  console.error(error.code ?? "invalid benchmark", error.message.split("\n")[0]);
  process.exitCode = 2;
}
