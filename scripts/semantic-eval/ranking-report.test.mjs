import { expect, it } from "vitest";
import { compare } from "./ranking-report.mjs";

it("scores the full list and separates number penalties, grouping and lexical fusion", () => {
  const titles = new Map(), vectors = new Map([["query", [1]], ["folder", [0]]]);
  const candidates = Array.from({ length: 10_000 }, (_, i) => {
    const name = i === 9999 ? "guide" : i === 9998 ? "manual" : "volume-" + i;
    const id = String(i);
    titles.set(id, [name, name, "folder"]);
    vectors.set(name, [i === 9999 ? 0.4 : i === 9998 ? 0.1 : 0.49]);
    return { item: { identity: { item: id }, name: name + ".txt" }, score: Infinity };
  });
  const result = compare({ cases: [
    { id: "s", kind: "semantic", query: "query", targets: ["9998"] },
    { id: "t", kind: "stress", query: "query", targets: ["9999"] },
  ], labels: [{ id: "s", slice: "test" }], titles, vectors, find: () => {
    const rows = candidates.slice();
    rows[9998] = { ...rows[9998], score: 2 };
    return rows;
  } });
  expect(result.baseline.stressRank).toBe(10000);
  expect(result.numeric.stressRank).toBe(2);
  expect(result.group.stressRank).toBe(3);
  expect(result.baseline.overall[1]).toBe(1);
  expect(result.noFusion.overall[1]).toBe(0);
  expect(result.separate.stressRank).toBe(10000);
});
