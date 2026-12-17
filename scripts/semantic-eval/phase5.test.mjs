import { checkOutages } from "./phase5-pins.mjs";
import { expect, it } from "vitest";
import { corpus } from "./phase5-corpus.mjs";
import { plan, score, stages } from "./phase5-score.mjs";
import { instrument } from "./phase5-probes.mjs";
import { build } from "esbuild";

const cases = Array.from({ length: 200 }, (_, i) => ({ id: "s" + i, targets: ["t" + i], kind: "semantic" }));
cases.push({ id: "stress", kind: "stress", targets: ["z"] }, { id: "exact", kind: "exact", targets: ["x"] },
  { id: "empty", kind: "no-answer", targets: [] }, { id: "deny", kind: "denied", targets: [] });
function rows(mode = "hybrid") {
  return plan(cases).map(({ id, profile, targets }) => ({
    id, profile, mode, hits: [...targets], verified: [...targets], ms: 999,
    status: profile === "denied" ? "denied" : profile === "failure" ? "partial_failure" : "ok",
    semantic: mode === "hybrid" && profile !== "denied", catalog: profile !== "denied", complete: false, trips: profile === "failure" ? 2 : targets.length * 6, subrequests: profile === "failure" ? 2 : targets.length * 6,
    syncs: 0, timing: Object.fromEntries(stages.map(k => [k, 1])),
  }));
}
const gate = trials => score(cases, trials, "hybrid", true);
it("gates the intersection, not independent recall and latency percentiles", () => {
  const trials = rows();
  for (const row of trials.slice(2, 12)) row.ms = 1000;
  const r = trials[12];
  r.hits.unshift("a", "b", "c", "d");
  r.verified = [...r.hits, "e"];
  expect(gate(trials).pass).toBe(true);
  r.hits.unshift("e");
  expect(gate(trials).pass).toBe(false);
  expect(gate(trials).groups["warm50/semantic"]).toMatchObject({ joint: 189, hit5: 199, wrongFirst: 1 });
});
it.each([{ status: "timeout" }, { status: "partial_failure" }, { status: "error" }, { hits: [] },
  { verified: [] }, { hits: ["other"], verified: ["other"] }, { semantic: false }, { catalog: false },
  { ms: 1000 }])("counts a failed response without dropping the trial: %j", change => {
  const trials = rows();
  Object.assign(trials[2], change);
  expect(gate(trials).groups["warm50/semantic"]).toMatchObject({ n: 200, joint: 199 });
});
it.each(["hybrid", "lexical"])("rejects ranked complete hits and empty responses in %s", mode => {
  for (const id of ["s0", "empty"]) {
    const trials = rows(mode);
    const row = trials.find(r => r.profile === "warm50" && r.id === id);
    expect(score(cases, trials, mode, true).safe).toBe(true);
    row.complete = true;
    expect(score(cases, trials, mode, true)).toMatchObject({ safe: false, falseComplete: 1, pass: false });
  }
});
it("allows a complete unranked cold hit but not a missing expected target", () => {
  const trials = rows();
  const cold = trials.find(r => r.profile === "cold");
  Object.assign(cold, { catalog: false, semantic: false, complete: true });
  expect(gate(trials)).toMatchObject({ safe: true, falseComplete: 0 });
  cold.hits = [];
  expect(gate(trials)).toMatchObject({ safe: false, falseComplete: 1 });
});
it("counts a refreshed verified hybrid hit at 999 ms but not at 1000 ms or without verification", () => {
  const trials = rows();
  for (const row of trials.slice(2, 12)) row.ms = 1000;
  const hit = trials[12];
  hit.syncs = 1;
  expect(gate(trials).groups["warm50/semantic"]).toMatchObject({ n: 200, refreshes: 1, joint: 190 });
  expect(gate(trials).pass).toBe(true);
  for (const change of [{ ms: 1000 }, { ms: 999, verified: [] }]) {
    Object.assign(hit, change);
    const result = gate(trials);
    expect(result.groups["warm50/semantic"]).toMatchObject({ n: 200, refreshes: 1, joint: 189 });
    expect(result.pass).toBe(false);
  }
});
it("counts a lexical refresh without awarding hybrid credit", () => {
  const trials = rows("lexical");
  trials[2].syncs = 1;
  const result = score(cases, trials, "lexical", true);
  expect(result.groups["warm50/semantic"]).toMatchObject({ refreshes: 1, hit5: 200, joint: 0 });
});
it("fails safety and exact controls independently of recall", () => {
  const trials = rows();
  trials.find(r => r.profile === "warm100" && r.id === "exact").hits = [];
  trials.at(-1).hits = ["x"];
  trials.at(-2).complete = true;
  expect(gate(trials)).toMatchObject({ pass: false, exactFailures: 1, disclosures: 1, falseComplete: 1 });
});
it("rejects duplicate, missing, malformed and non-final evidence", () => {
  const trials = rows();
  expect(score(cases, trials, "hybrid", false).pass).toBe(false);
  expect(() => gate(trials.slice(1))).toThrow();
  expect(() => gate(trials.concat(trials[0]))).toThrow();
  trials[3] = trials[2];
  expect(() => gate(trials)).toThrow();
  const bad = rows();
  bad[2].ms = NaN;
  expect(() => gate(bad)).toThrow();
});
it("builds a stable 10k snapshot with pinned nested targets and the archive stress control", () => {
  const sample = [{ id: "invented", query: "sample", folder: "Example", name: "Test.pdf", slice: "nested" }];
  const a = corpus(sample);
  expect(a.files.size).toBe(10_000);
  expect(a.files.get("doc-9999").path).toBe("Shelf49/Readiness.xlsx");
  expect(a.files.get("t0").path).toBe("Links/Shared/Example/Test.pdf");
  expect(a.sha256).toBe(corpus(sample).sha256);
});
it("anchors each probe in the current package build and rejects drift", async () => {
  const options = { bundle: true, platform: "node", format: "esm", target: "node24", packages: "external", write: false };
  const bundle = (await build({ ...options, entryPoints: ["src/index.ts"] })).outputFiles[0].text;
  const measured = instrument(bundle);
  expect(measured.match(/globalThis\.__graph251Spawn\(\);/g)).toHaveLength(1);
  expect(() => instrument(bundle.replace(/spawn\d*\(python, args, /, "other(python, args, "))).toThrow();
  await build({ ...options, bundle: false, stdin: { contents: measured } });
  expect(() => instrument(bundle.replace("fused.sort", "changed.sort"))).toThrow();
});


it.each([{ status: "ok" }, { status: "error" }, { trips: 1 }])("requires evidence of injected failure: %j", change => {
  const trials = rows();
  expect(checkOutages(trials)).toBe(trials);
  Object.assign(trials.find(row => row.profile === "failure"), change);
  expect(() => checkOutages(trials)).toThrow("missing injected Graph failure");
});

it.each([{ trips: 0 }, { trips: 0, subrequests: 0 }, { ms: 1 }])(
  "rejects impossible warm verification evidence: %j", change => {
    const trials = rows();
    const row = trials.find(r => r.profile === "warm50" && r.id === "s0");
    Object.assign(row, change);
    expect(() => gate(trials)).toThrow(/envelope|HTTP evidence|simulated RTT/);
  });
