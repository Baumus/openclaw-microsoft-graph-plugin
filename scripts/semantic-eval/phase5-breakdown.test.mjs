import { expect, test } from "vitest";
import { breakdown, resources } from "./phase5-breakdown.mjs";
import { fixture } from "./phase5-installed.mjs";
import { plan, stages } from "./phase5-score.mjs";

test("pinned slice projection contains only semantic membership, not query or path", () => {
  const { labels, cases } = fixture("dev");
  expect(labels.map(x => x.id)).toEqual(cases.filter(c => c.kind === "semantic").map(c => c.id));
  for (const row of labels) expect(row).toStrictEqual({ id: expect.any(String), slice: expect.any(String) });
});

test("aggregate ranks separate late and unverified hits and do not emit labels", () => {
  const { cases, fixtureSha256, sha256: corpusSha256 } = fixture("dev");
  const timing = Object.fromEntries(stages.map(k => [k, 1]));
  const trials = plan(cases).map(c => ({
    id: c.id, profile: c.profile, mode: "hybrid", status: c.profile === "failure" ? "partial_failure" : "ok", semantic: true, catalog: true,
    hits: c.targets.slice(0, 1), verified: c.targets.slice(0, 1), complete: false,
    ms: 999, timing, trips: c.profile === "failure" ? 2 : 1, syncs: 0, subrequests: 5,
  }));
  const [late, leak, fifth, fallback] = trials.filter(t => t.profile === "warm50" &&
    cases.some(c => c.kind === "semantic" && c.id === t.id));
  fallback.semantic = false;
  late.ms = 1000;
  leak.verified = [];
  fifth.hits = fifth.verified = ["a","b","c","d", ...fifth.hits];
  const parts = [trials.slice(0,1),trials.slice(1)].map(trials => ({ trials, fixtureSha256, corpusSha256 }));
  const rows = Object.values(breakdown("dev", parts, "hybrid"));
  const sum = fn => rows.reduce((a,r) => a + fn(r), 0);
  expect(sum(r => r.joint)).toBe(37);
  expect(sum(r => r.fastNonJoint)).toBe(1);
  expect(sum(r => r.late)).toBe(1);
  expect(sum(r => r.misses)).toBe(1);
  expect(sum(r => r.ranks[4])).toBe(1);
  expect(JSON.stringify(rows)).not.toContain(late.id);
  expect(rows.every(r => r.withStartAttempt === null)).toBe(true);
  for (const t of trials) t.workerStarts = 0;
  expect(rows.every(r => r.lateWithStartAttempt === null && r.lateWithoutStartAttempt === null)).toBe(true);
  const resident = Object.values(breakdown("dev", parts, "hybrid"));
  expect(resident.reduce((n,r) => n + r.lateWithoutStartAttempt, 0)).toBe(1);
  late.workerStarts = 2;
  const measured = Object.values(breakdown("dev", parts, "hybrid"));
  expect(measured.reduce((n,r) => n + r.slowWithStartAttempt, 0)).toBe(1);
  expect(measured.reduce((n,r) => n + r.joint, 0)).toBe(37);
  expect(measured.reduce((n,r) => n + r.lateWithStartAttempt, 0)).toBe(1);
  expect(measured.reduce((n,r) => n + r.lateWithoutStartAttempt, 0)).toBe(0);
  delete late.workerStarts;
  expect(() => breakdown("dev", parts, "hybrid")).toThrow();
  late.workerStarts = 2;
  parts[1].fixtureSha256 = "wrong";
  expect(() => breakdown("dev", parts, "hybrid")).toThrow();
});

test("resource reporting allowlists measurements and rejects partial or foreign samples", () => {
  const values = { nodeKiB: 10, workerKiB: 30, indexBytes: 500 };
  const part = { ...values, model: "managed-e5", trials: ["private"] };
  expect(resources([{}, {}])).toBeNull();
  const base = { ...part, model: "lexical", workerKiB: null };
  expect(resources([base, base], "lexical").restart).toEqual({ ...values, workerKiB: null });
  expect(() => resources([base, part], "lexical")).toThrow();
  expect(() => resources([part, { ...part, workerKiB: null }])).toThrow();
  expect(resources([part, part])).toEqual({ cold: values, restart: values });
  for (const invalid of [{}, { ...part, model: "minilm" }, { ...part, model: "e5" }, { ...part, workerKiB: 0 },
    { ...part, indexBytes: null }, { ...part, nodeKiB: 1.5 }])
    expect(() => resources([part, invalid])).toThrow();
});
