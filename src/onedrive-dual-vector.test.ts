import { expect, it } from "vitest";
import { rankDual } from "./onedrive-dual-vector.js";

it("validates the neutral vector and every row even when admission rejects everything", () => {
  const hits = [{ score: Infinity }];
  const bytes = new Int8Array(1536);
  const rows = new Map([[0, bytes]]);
  const query = new Float64Array(768);
  query[0] = 1;
  const run = (neutral: Float64Array) => rankDual(hits, rows, query, () => -Infinity, neutral);
  expect(run(query)).toEqual([]);
  expect(() => run(query.slice(1))).toThrow();
  for (const bad of [NaN, Infinity, 1.01]) {
    const invalid = query.slice();
    invalid[767] = bad;
    expect(() => run(invalid)).toThrow();
  }
  bytes[1535] = -128;
  expect(() => run(query)).toThrow();
});
