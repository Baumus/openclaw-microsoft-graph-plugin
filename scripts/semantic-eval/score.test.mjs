import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { test } from "vitest";
import { fileURLToPath } from "node:url";

const cli = fileURLToPath(new URL("./score.mjs", import.meta.url));
const { queries } = JSON.parse(readFileSync(new URL("./heldout.json", import.meta.url)));
const verified = spawnSync(process.execPath, [cli, "--verify"], { encoding: "utf8" });
assert.equal(verified.status, 0, verified.stderr);
const { sha256 } = JSON.parse(verified.stdout);

function run(change, status) {
  const lexical = queries.map((q) => ({
    id: q.id,
    hits: q.kind === "exact" ? q.positive_ids : q.hard_negative_ids,
  }));
  const hybrid = structuredClone(lexical);
  hybrid[0].hits = ["c1"];
  const data = { sha256, lexical, hybrid };
  change(data);
  const dir = mkdtempSync(join(tmpdir(), "semantic-score-"));
  try {
    const file = join(dir, "results.json");
    writeFileSync(file, JSON.stringify(data));
    const result = spawnSync(process.execPath, [cli, file], { encoding: "utf8" });
    assert.equal(result.status, status, result.stderr);
    if (status !== 2) return JSON.parse(result.stdout);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}

test("score rank boundaries, ignore row order and permit allowed matches on denied probes", () => {
  const report = run(({ hybrid }) => {
    const prefix = Array.from({ length: 10 }, (_, i) => "c" + (i + 3));
    hybrid[0].hits = [...prefix.slice(0, 4), "c1"];
    hybrid[1].hits = [...prefix.slice(0, 5), "c1"];
    hybrid[2].hits = [...prefix.slice(0, 9), "c2"];
    hybrid[3].hits = [...prefix, "c2"];
    hybrid.reverse();
  }, 0);
  assert.equal(report.lexical.recallAt5, 0);
  assert.equal(report.lexical.hardNegativeTop1, 40);
  assert.deepEqual(report.hybrid, {
    recallAt5: 1 / 40, mrrAt10: (1 / 5 + 1 / 6 + 1 / 10) / 40,
    hardNegativeTop1: 36, exactTop1: 4, deniedHits: 0,
  });
});

test("reject ties, exact misses and denied IDs anywhere in either run", () => {
  run((d) => { d.hybrid = d.lexical; }, 1);
  run((d) => { d.hybrid[40].hits = []; }, 1);
  run((d) => { d.lexical[44].hits = ["c21"]; }, 1);
  run((d) => { d.hybrid[0].hits = Array.from({ length: 21 }, (_, i) => "c" + (i + 1)); }, 1);
});

test("reject mismatched fixture, incomplete, duplicate or unknown identifiers", () => {
  run((d) => { d.sha256 = "wrong"; }, 2);
  run((d) => d.lexical.pop(), 2);
  run((d) => { d.hybrid[0].id = "q2"; }, 2);
  run((d) => d.lexical[0].hits.push("c2"), 2);
  run((d) => d.hybrid[0].hits.push("unknown"), 2);
});

test("frozen exact probes survive production ranking through the scorer", async () => {
  const { produce } = await import("./produce.mjs");
  // Equal embeddings exercise precedence, not real-model quality.
  const data = await produce(async texts => texts.map(() => [1, ...Array(1023).fill(0)]));
  const dir = mkdtempSync(join(tmpdir(), "semantic-exact-"));
  try {
    const file = join(dir, "results.json");
    writeFileSync(file, JSON.stringify(data));
    const result = spawnSync(process.execPath, [cli, file], { encoding: "utf8" });
    const report = JSON.parse(result.stdout);
    for (const ranking of [report.lexical, report.hybrid]) {
      assert.equal(ranking.exactTop1, 4);
      assert.equal(ranking.deniedHits, 0);
    }
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});
