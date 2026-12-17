import { expect, it } from "vitest";
import { expansionScore } from "./expansion-score.mjs";

const row = { sims: [0.29, 0.62], literal: false, compound: 3, offset: 0 };
it("distinguishes bonus admission from reranking", () => {
  expect(expansionScore(row, 0, "direct", "admit")).toBeCloseTo(0.89);
  expect(expansionScore(row, 0, "direct", "rerank")).toBeNull();
});
it("strict requires the original similarity even for an improved title", () => {
  expect(expansionScore(row, 1, "bounded", "rerank")).toBeCloseTo(0.99);
  expect(expansionScore(row, 1, "bounded", "strict")).toBeNull();
  expect(expansionScore({ ...row, sims: [0.30] }, 0, "direct", "strict")).toBeCloseTo(0.90);
});
it("keeps literal matches without awarding subthreshold semantic credit", () => {
  expect(expansionScore({ ...row, literal: true, offset: 1 }, 1, "max", "strict")).toBe(1);
});
