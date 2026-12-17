// Aggregate only. Never print query text, target IDs or individual ranks.
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { join } from "node:path";
import { digest } from "./phase5-corpus.mjs";
import { readFileSync } from "node:fs";
import { fixture } from "./phase5-installed.mjs";
import { score } from "./phase5-score.mjs";

export function breakdown(split, parts, mode) {
  const data = fixture(split);
  const { labels } = data;
  assert.equal(parts.length, 2);
  for (const p of parts) {
    assert.equal(p.fixtureSha256, data.fixtureSha256);
    assert.equal(p.corpusSha256, data.sha256);
  }
  const trials = parts.flatMap(p => p.trials);
  const main = score(data.cases, trials, mode, split === "heldout").groups["warm50/semantic"];
  const rows = new Map(trials.filter(t => t.profile === "warm50").map(t => [t.id, t]));
  const counted = [...rows.values()].some(t => t.workerStarts !== undefined);
  if (counted) for (const t of rows.values())
    assert(Number.isSafeInteger(t.workerStarts) && t.workerStarts >= 0);
  const slices = {};
  for (const slice of new Set(labels.map(x => x.slice))) {
    const ids = new Set(labels.filter(x => x.slice === slice).map(x => x.id));
    const cases = data.cases.filter(c => c.kind === "semantic" && ids.has(c.id));
    assert.equal(cases.length, ids.size);
    const masked = data.cases.map(c => ids.has(c.id) ? c : { ...c, targets: [] });
    const g = score(masked, trials, mode, split === "heldout").groups["warm50/semantic"];
    const ranks = [0, 0, 0, 0, 0];
    let late = 0, lateStarts = 0;
    for (const c of cases) {
      const t = rows.get(c.id);
      if (t.status !== "ok" || !t.catalog || !t.trips || t.verified.length > t.subrequests ||
          t.hits.some(id => !t.verified.includes(id))) continue;
      const i = t.hits.slice(0, 5).findIndex(id => c.targets.includes(id));
      if (i < 0) continue;
      ranks[i]++;
      if (t.ms >= 1000) {
        late++;
        if (t.workerStarts > 0) lateStarts++;
      }
    }
    const launches = counted ? cases.map(c => rows.get(c.id)).filter(t => t.workerStarts > 0) : null;
    assert.equal(ranks[0], g.hit1);
    assert.equal(ranks.reduce((a,b) => a+b), g.hit5);
    const fastNonJoint = g.hit5 - late - g.joint;
    assert(fastNonJoint >= 0);
    slices[slice] = { n: cases.length, ranks,
      lateWithStartAttempt: counted ? lateStarts : null,
      lateWithoutStartAttempt: counted ? late - lateStarts : null,
      withStartAttempt: launches?.length ?? null,
      slowWithStartAttempt: launches?.filter(t => t.ms >= 1000).length ?? null, misses: cases.length - g.hit5, late, fastNonJoint, joint: g.joint };
  }
  const sum = fn => Object.values(slices).reduce((n,s) => n + fn(s), 0);
  assert.equal(sum(s => s.n), main.n);
  assert.equal(sum(s => s.misses), main.n - main.hit5);
  assert.equal(sum(s => s.joint), main.joint);
  return slices;
}

// Historical reports lack these measurements. Never interpret absence as zero.
export function resources(parts, mode = "hybrid") {
  assert(["lexical", "hybrid"].includes(mode));
  assert.equal(parts.length, 2);
  const fields = ["nodeKiB", "workerKiB", "indexBytes"];
  if (parts.every(p => fields.every(k => p[k] === undefined))) return null;
  const [cold, restart] = parts.map(p => {
    assert.equal(p.model, mode === "hybrid" ? "managed-e5" : "lexical");
    return Object.fromEntries(fields.map(k => {
      if (mode === "lexical" && k === "workerKiB" && p[k] === null) return [k, null];
      assert(Number.isSafeInteger(p[k]) && p[k] > 0);
      return [k, p[k]];
    }));
  });
  return { cold, restart };
}

// Supplemental report only. The original scorer decides pass/fail.
if (import.meta.main) {
  try {
    const [, , split, path, archive] = process.argv;
    assert(["dev","heldout"].includes(split) && path && archive);
    const bytes = readFileSync(path);
    const raw = JSON.parse(bytes);
    assert.equal(raw.archive, digest(readFileSync(archive)));
    const result = spawnSync(process.execPath, [join(import.meta.dirname, "phase5.mjs"), "score", split, path],
      { encoding: "utf8", maxBuffer: 8 << 20 });
    assert([0,1].includes(result.status));
    const summary = JSON.parse(result.stdout);
    assert.equal(result.status, summary.pass ? 0 : 1);
    assert(bytes.equals(readFileSync(path)));
    const reports = summary.reports.map(({ mode }) => ({
      mode, slices: breakdown(split, raw.results[mode], mode),
      resources: resources(raw.results[mode], mode),
    }));
    console.log(JSON.stringify({ split, archive: raw.archive, pass: summary.pass, reports }, null, 2));
    process.exitCode = result.status;
  } catch {
    console.error("Invalid or inconsistent benchmark input");
    process.exitCode = 2;
  }
}
