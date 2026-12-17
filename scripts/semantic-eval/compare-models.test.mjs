import { build } from "esbuild";
import { expect, it } from "vitest";
import { adapt, compact, modelHash, revision, miniModel, miniTokenizer } from "./compare-probe.mjs";
import { fixture } from "./phase5-installed.mjs";
import { report, slices } from "./compare-report.mjs";
import { plan, stages } from "./phase5-score.mjs";
import { instrument } from "./phase5-probes.mjs";

it("adapts only the measured encoder and fails closed on bundle drift", async () => {
  const bundle = (await build({ entryPoints: ["src/index.ts"], bundle: true, platform: "node",
    format: "esm", target: "node24", packages: "external", write: false })).outputFiles[0].text;
  expect(() => adapt(instrument(bundle))).toThrow("unexpected comparison bundle");
  const source = [miniModel, miniModel, miniTokenizer, miniTokenizer,
    "4d4828125b580644755dc7ec4cc59ef2fe8522d349eb461e843bfce256bd72b2",
    "e8f8c211226b894fcb81acc59f3b34ba3efd5f42-pointwise-v2",
    "embed([query], deadline)", "=> title(candidates[i].path)"].join("\n");
  const changed = adapt(source);
  expect(changed).toContain('embed(["query: " + query], deadline)');
  expect(changed).toContain('=> "passage: " + title(candidates[i].path)');
  expect(changed).toContain(revision + "-e5-prefix-pointwise-v1");
  expect(changed.split(modelHash)).toHaveLength(3);
  expect(changed).not.toContain(miniModel);
  expect(changed).not.toContain(miniTokenizer);
  expect(() => adapt(changed)).toThrow();
  expect(() => adapt(source.replace("embed([query]", "other([query]"))).toThrow();
  expect(() => compact(Buffer.from("{}"))).toThrow();
});

it("attributes only verified hits, retains late hits and rejects missing labels", () => {
  const cases = ["semantic", "semantic", "semantic", "stress", "exact", "denied"].map((kind, i) =>
    ({ id: String(i), kind, targets: ["t"] }));
  const rows = plan(cases).map(({ id, profile }) => ({
    id, profile, mode: "hybrid", hits: ["t"], verified: id === "2" ? [] : ["t"],
    ms: id === "1" ? 1000 : 999, status: "ok", semantic: true, catalog: true, complete: false,
    trips: 1, subrequests: 1, syncs: 0, timing: Object.fromEntries(stages.map(k => [k, 1])),
  }));
  const labels = ["a", "b", "b"].map((slice, i) => ({ id: String(i), slice }));
  expect(slices(cases, rows, labels)).toEqual({
    a: { n: 1, hit1: 1, hit5: 1, joint: 1 }, b: { n: 2, hit1: 1, hit5: 1, joint: 0 },
  });
  expect(() => slices(cases, rows, labels.slice(1))).toThrow();
  expect(() => slices(cases, rows, [...labels, { id: "3", slice: "a" }])).toThrow();
});

it("requires matching dev evidence and counts first call plus preparation separately per phase", () => {
  const data = fixture("dev");
  const trials = plan(data.cases).map(({ id, profile }) => ({
    id, profile, mode: "hybrid", hits: [], verified: [], ms: 10, status: "ok",
    semantic: true, catalog: true, complete: false, trips: 1, subrequests: 1, syncs: 0,
    timing: Object.fromEntries(stages.map(k => [k, 1])),
  }));
  const parts = [trials.slice(0, 1), trials.slice(1)].map(rows => ({
    trials: rows, model: "e5", corpusSha256: data.sha256, fixtureSha256: data.fixtureSha256,
    workerKiB: 1, nodeKiB: 1, indexBytes: 1, launches: 1, warmup: [{ ready: true, ms: 2 }],
  }));
  parts[0].warmup.unshift({ ready: false, ms: 5 });
  expect(report(parts, "e5").costs.map(c => c.msToReady)).toEqual([17, 12]);
  expect(() => report(parts, "minilm")).toThrow();
  expect(() => report(parts.slice(1), "e5")).toThrow();
  parts[0].warmup[0].ms = -1;
  expect(() => report(parts, "e5")).toThrow();
});
