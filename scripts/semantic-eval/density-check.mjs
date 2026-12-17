import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

// Only for complete dual-view development sweeps, never acceptance data.
export function check(log) {
  const expected = new Set(["shortlist 0"]);
  for (const mode of ["fused", "dictionary"])
    for (const share of [0, .25, .5, .75, 1])
      for (const weight of [0, .25, .5, 1, 2])
        expected.add(`e5base-${mode}-title${share} ${weight}`);
  const results = new Map();
  for (const line of log.trim().split("\n")) {
    if (line.startsWith("{") || line.startsWith("unique titles,")) continue;
    const [model, weight, one, five, raw, ...rest] = line.split(" ");
    assert(/^\d+$/.test(one) && /^\d+$/.test(five));
    const key = model + " " + weight;
    assert(expected.delete(key), "duplicate or unexpected: " + key);
    assert.equal(rest.length, 0);
    const losses = JSON.parse(raw);
    const { outside, belowFive, retained, promoted, demoted } = losses;
    const counts = [outside, belowFive, retained, promoted, demoted];
    assert([+one, +five, ...counts].every(n => Number.isInteger(n) && n >= 0));
    assert(+one <= +five);
    assert.equal(counts.reduce((a,b) => a+b), 80);
    assert.equal(retained + promoted, +five);
    if (model === "shortlist") assert.equal(promoted + demoted, 0);
    const baseline = results.get("shortlist 0") ?? losses;
    assert.equal(outside, baseline.outside);
    assert.equal(retained + demoted, baseline.retained);
    results.set(key, losses);
  }
  assert.equal(expected.size, 0, "missing variants");
  return results;
}

if (import.meta.main) {
  assert(process.argv.length > 2, "provide complete dual-view logs");
  const runs = process.argv.slice(2).map(path => check(readFileSync(path, "utf8")));
  for (const key of runs[0].keys()) {
    const hits = runs.map(run => {
      const row = run.get(key);
      return row.retained + row.promoted;
    });
    console.log(key, Math.min(...hits), ...hits);
  }
}
