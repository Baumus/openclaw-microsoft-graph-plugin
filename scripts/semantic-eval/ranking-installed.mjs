// Aggregate only: never serialize trial rows, paths or query text.
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { report } from "./compare-report.mjs";

const labels = JSON.parse(readFileSync(new URL("./phase5-dev.json", import.meta.url)));
const slice = new Map(labels.map(c => [c.id, c.slice]));
const results = process.argv.slice(2).map(file => {
  const parts = JSON.parse(readFileSync(file));
  const result = report(parts, "minilm");
  assert(result.safe);
  const trials = parts[1].trials.filter(t => t.profile === "warm50" && slice.has(t.id));
  for (const [key, row] of Object.entries(result.slices)) {
    const ms = trials.filter(t => slice.get(t.id) === key).map(t => t.ms).sort((a, b) => a - b);
    assert.equal(ms.length, row.n);
    row.p50 = Math.round(ms[Math.ceil(row.n / 2) - 1]);
    row.p95 = Math.round(ms[Math.ceil(row.n * 0.95) - 1]);
  }
  return result;
});
assert.equal(results.length, 2);
console.log(JSON.stringify({ baseline: results[0], candidate: results[1] }, null, 2));
