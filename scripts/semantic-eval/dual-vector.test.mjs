import { expect, test } from "vitest";
import { packDual, scoreDual } from "./dual-vector.mjs";
const axis = n => Float32Array.from({ length: 768 }, (_, i) => Number(i === n));

test("preserves mean similarity rather than normalizing the mean", () => {
  const x = axis(0), y = axis(767);
  const bytes = packDual(x, y);
  expect(bytes.length).toBe(1536);
  expect([...bytes.subarray(0, 2)]).toEqual([0, 64]);
  expect(scoreDual(bytes, y)).toBeCloseTo(.5, 4);
  expect(scoreDual(packDual(x, x), x)).toBe(1);
  expect(scoreDual(packDual(x, x.map(v => -v)), x)).toBe(0);
});

test("rejects malformed or legacy rows and invalid components", () => {
  const x = axis(0);
  expect(() => packDual(x, [])).toThrow();
  expect(() => scoreDual(Buffer.alloc(1024), x)).toThrow();
  const bytes = packDual(x, x);
  bytes.writeInt16LE(-32768, 1534);
  expect(() => scoreDual(bytes, x)).toThrow();
  for (const bad of [NaN, Infinity, -2]) {
    const y = axis(0);
    y[767] = bad;
    expect(() => packDual(y, x)).toThrow();
    expect(() => scoreDual(Buffer.alloc(1536), y)).toThrow();
  }
});
