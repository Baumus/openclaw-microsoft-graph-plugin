import { expect, it } from "vitest";
import { compare } from "./word-report.mjs";

it("keeps exact precedence and stable ties across all word variants", () => {
  const candidates = Array.from({ length: 10_000 }, (_, i) => ({
    item: { identity: { item: String(i) }, name: i === 9999 ? "exact" : "same" },
    score: i === 9999 ? 0 : Infinity,
  }));
  const titles = new Map(candidates.map(({ item }) => [item.identity.item, [item.name, item.name]]));
  const vectors = new Map([["exact", [0]], ["query", [1]], ["same", [1]]]);
  const result = compare({ cases: [
    { id: "s", kind: "semantic", query: "query", targets: ["9999"] },
    { id: "t", kind: "stress", query: "query", targets: ["3"] },
  ], labels: [{ id: "s", slice: "test" }], titles, vectors, find: () => candidates });
  expect(Object.keys(result)).toHaveLength(7);
  for (const row of Object.values(result)) {
    expect(row.overall[0]).toBe(1);
    expect(row.stressRank).toBe(5);
  }
});
