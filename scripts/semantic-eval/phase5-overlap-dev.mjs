// Optimistic bounds only. No changes to raw evidence or scoring rules.
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { digest } from "./phase5-corpus.mjs";
import { fixture } from "./phase5-installed.mjs";
import { score } from "./phase5-score.mjs";
const data = fixture("dev");
for (const path of process.argv.slice(2)) {
  const bytes = readFileSync(path);
  const raw = JSON.parse(bytes);
  assert.equal(raw.split, "dev");
  assert.equal(raw.rules, digest(readFileSync(new URL("./phase5-score.mjs", import.meta.url))));
  const parts = raw.results.hybrid;
  assert.equal(parts.length, 2);
  for (const p of parts) {
    assert.equal(p.fixtureSha256, data.fixtureSha256);
    assert.equal(p.corpusSha256, data.sha256);
  }
  const trials = parts.flatMap(p => p.trials);
  function group(rows) {
    const report = score(data.cases, rows, "hybrid", false);
    assert(report.safe);
    return report.groups["warm50/semantic"];
  }
  const { n, joint, hit5 } = group(trials);
  const optimistic = {};
  for (const stage of ["integrity", "catalog", "embedding", "scoring", "sorting", "verification"]) {
    const rows = trials.map(t => t.profile === "warm50" && t.ms >= 1000
      ? { ...t, ms: Math.max(49, t.ms - t.timing[stage]) } : t);
    const bound = group(rows);
    assert(bound.n === n && bound.hit5 === hit5 && bound.joint >= joint && bound.joint <= hit5);
    optimistic[stage] = bound.joint;
  }
  console.log(JSON.stringify({ sha256: digest(bytes), n, joint, hit5, optimistic }));
}
