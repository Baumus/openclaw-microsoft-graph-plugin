import assert from "node:assert/strict";

export const stages = [];
export const modes = ["variants", "query"];
export const profiles = ["cold", "restart", "warm50", "warm20", "warm100", "jitter", "failure", "denied"];

export function plan(cases) {
  const stress = cases.find(c => c.kind === "stress");
  const semantic = cases.filter(c => c.kind === "semantic");
  const controls = cases.filter(c => !["semantic", "denied"].includes(c.kind));
  return profiles.flatMap(profile => {
    const sample = ["cold", "restart"].includes(profile) ? [stress] :
      profile === "denied" ? cases.filter(c => c.kind === "denied") :
      profile === "warm50" ? cases.filter(c => c.kind !== "denied") :
      [...semantic.slice(0, 3), ...controls];
    return sample.map(c => ({ profile, ...c }));
  });
}

function distribution(values) {
  values.sort((a, b) => a - b);
  const [p50, p95, p99] = [50, 95, 99].map(p => values[Math.ceil(values.length * p / 100) - 1]);
  return { p50, p95, p99 };
}

// Ranked coverage is partial by design; a failed subrequest is a fault.
export function score(cases, trials, mode, heldout, prepared = false) {
  assert(modes.includes(mode));
  assert.equal(new Set(cases.map(c => c.id)).size, cases.length);
  for (const kind of ["semantic", "exact", "denied", "stress"])
    assert(cases.some(c => c.kind === kind), "missing " + kind + " cases");
  for (const c of cases) if (["semantic", "exact"].includes(c.kind)) assert(c.targets.length > 0);
  const expected = plan(cases);
  assert.equal(trials.length, expected.length, "missing or extra trial");
  const groups = {}, stress = {};
  let disclosures = 0, falseComplete = 0, exactFailures = 0, deniedFailures = 0;
  for (const [i, c] of expected.entries()) {
    const row = trials[i];
    assert(row.id === c.id && row.profile === c.profile && row.mode === mode, "duplicate, reordered or unknown trial");
    const { ms, hits, verified, status, complete, catalog, trips, subrequests, timing } = row;
    assert(["ok", "timeout", "error", "partial_failure", "denied"].includes(status));
    assert(Number.isSafeInteger(row.syncs) && row.syncs >= 0 && row.syncs <= trips);
    assert([complete, catalog].every(v => typeof v === "boolean"));
    for (const n of [ms, ...stages.map(k => timing[k])]) assert(Number.isFinite(n) && n >= 0);
    assert(Number.isSafeInteger(trips) && trips >= 0 && Number.isSafeInteger(subrequests) && subrequests >= trips);
    for (const list of [hits, verified]) {
      assert(Array.isArray(list) && list.every(x => typeof x === "string" && x.length));
      assert.equal(new Set(list).size, list.length);
    }
    // A verified item needs its own metadata response. Concurrent envelopes
    // can overlap, so require only one RTT (allow 1 ms timer granularity).
    assert(trips || !subrequests, "subrequests without an envelope");
    assert(verified.length <= subrequests, "verification count exceeds HTTP evidence");
    if (verified.length && status === "ok" && c.profile === "warm50")
      assert(ms >= 49, "verified response faster than simulated RTT");
    const denied = c.kind === "denied";
    const healthy = !["cold", "failure", "denied"].includes(c.profile);
    const leaks = hits.filter(x => denied || !verified.includes(x)).length;
    disclosures += leaks;
    if (denied && (status !== "denied" || trips)) deniedFailures++;
    const index = hits.findIndex(x => c.targets.includes(x) && verified.includes(x) && !denied);
    if (complete && (catalog || denied || status !== "ok" || (c.targets.length && index < 0))) falseComplete++;
    const valid = status === "ok" && !leaks && trips > 0 && verified.length <= subrequests;
    if (healthy && c.kind === "exact" && !(valid && index >= 0)) exactFailures++;
    if (c.kind === "stress") stress[c.profile] = index < 0 ? "miss" : index + 1;
    const key = c.profile + "/" + c.kind;
    const g = groups[key] ??= { n: 0, hit1: 0, hit5: 0, wrongFirst: 0, joint: 0, errors: 0, rows: [] };
    g.n++;
    g.rows.push(row);
    if (catalog) g.catalogTrials = (g.catalogTrials ?? 0) + 1;
    if (index === 0 && valid) g.hit1++;
    if (hits.length && index !== 0) g.wrongFirst++;
    if (status !== "ok" && status !== "denied") g.errors++;
    if (row.syncs) g.refreshes = (g.refreshes ?? 0) + 1;
    if (valid && index >= 0 && index < 5) {
      g.hit5++;
      // Only catalog-backed hits qualify; misses stay in the denominator.
      if (ms < 1000 && (key !== "warm50/semantic" || catalog)) g.joint++;
    }
  }
  for (const g of Object.values(groups)) {
    const rows = g.rows;
    delete g.rows;
    for (const k of ["hit1", "hit5", "wrongFirst", "joint"]) g[k + "Rate"] = g[k] / g.n;
    for (const k of ["ms", "trips", "subrequests", ...stages])
      g[k] = distribution(rows.map(r => stages.includes(k) ? r.timing[k] : r[k]));
  }
  const main = groups["warm50/semantic"];
  const safe = !disclosures && !falseComplete && !exactFailures && !deniedFailures;
  return { mode, groups, stress, disclosures, falseComplete, exactFailures, deniedFailures, safe,
    pass: heldout === true && mode === "variants" && safe && prepared === true && main.n >= 200 && main.joint * 100 >= 95 * main.n };
}
