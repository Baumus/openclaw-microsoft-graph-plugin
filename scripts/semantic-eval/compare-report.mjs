import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { fixture } from "./phase5-installed.mjs";
import { score } from "./phase5-score.mjs";

// Mask labels outside a slice, not trials: preserve #251's schedule,
// validation and live-verification/joint-hit predicates byte-for-byte.
export function slices(cases, trials, labels) {
  const members = new Map(labels.map(({ id, slice }) => [id, slice]));
  assert.equal(members.size, labels.length);
  assert.deepEqual(new Set(members.keys()), new Set(cases.filter(c => c.kind === "semantic").map(c => c.id)));
  const output = {};
  for (const slice of new Set(members.values())) {
    const relevant = c => members.get(c.id) === slice;
    const masked = cases.map(c => relevant(c) ? c : { ...c, targets: [] });
    const { hit1, hit5, joint } = score(masked, trials, "hybrid", false).groups["warm50/semantic"];
    output[slice] = { n: cases.filter(relevant).length, hit1, hit5, joint };
  }
  const main = score(cases, trials, "hybrid", false).groups["warm50/semantic"];
  for (const key of ["n", "hit1", "hit5", "joint"])
    assert.equal(Object.values(output).reduce((sum, row) => sum + row[key], 0), main[key]);
  return output;
}

export function report(parts, model) {
  const data = fixture("dev");
  const labels = JSON.parse(readFileSync(new URL("./phase5-dev.json", import.meta.url)));
  assert(["minilm", "e5"].includes(model));
  assert.equal(parts.length, 2);
  assert.equal(parts[0].trials.length, 1);
  assert.equal(parts[1].trials[0]?.profile, "restart");
  for (const p of parts) {
    assert(p.model === model && p.corpusSha256 === data.sha256 && p.fixtureSha256 === data.fixtureSha256);
    assert(p.warmup.length > 0);
    for (const [i, row] of p.warmup.entries()) {
      assert.equal(row.ready, i === p.warmup.length - 1);
      assert(Number.isFinite(row.ms) && row.ms >= 0);
    }
    for (const n of [p.workerKiB, p.nodeKiB, p.indexBytes, p.launches]) assert(Number.isSafeInteger(n) && n > 0);
  }
  const trials = parts.flatMap(p => p.trials);
  const scored = score(data.cases, trials, "hybrid", false);
  return { model, corpus: data.sha256, fixture: data.fixtureSha256, slices: slices(data.cases, trials, labels),
    costs: parts.map(p => ({ nodeKiB: p.nodeKiB, workerKiB: p.workerKiB, indexBytes: p.indexBytes,
      launches: p.launches, callsToReady: 1 + p.warmup.length,
      msToReady: p.trials[0].ms + p.warmup.reduce((sum, row) => sum + row.ms, 0) })),
    ...scored };
}

if (import.meta.main) {
  const results = ["minilm", "e5"].map((model, i) => report(JSON.parse(readFileSync(process.argv[2 + i])), model));
  console.log(JSON.stringify(results, null, 2));
  if (!results.every(r => r.safe)) process.exitCode = 1;
}
