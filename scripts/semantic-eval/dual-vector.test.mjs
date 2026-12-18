import { expect, test } from "vitest";
import { packDual, scoreDual } from "../../src/onedrive-dual-vector.ts";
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

import { rankDual } from "../../src/onedrive-dual-vector.ts";

test("scores beyond 32, retains exact priority and survivor order across removal", () => {
  const x = axis(0), y = axis(1);
  const hits = Array.from({length: 50}, (_, i) => ({i, score:i === 4 ? 0 : Infinity}));
  const rank = items => {
    const matrix = new Int8Array(items.length * 1536);
    const rows = new Map(items.map(({i}, j) => {
      const row = matrix.subarray(j * 1536, (j+1) * 1536);
      row.set(packDual(i === 49 ? x : y, y));
      return [j, row];
    }));
    return rankDual(items, rows, x);
  };
  const full = rank(hits);
  expect(full.slice(0,2)).toEqual([hits[4], hits[49]]);
  expect(rank(hits.slice(1))).toEqual(full.filter(h => h.i !== 0));
  expect(hits[0].i).toBe(0);
});

test("rejects incomplete, misplaced and malformed rows or non-unit queries", () => {
  const hits = [{score:Infinity}], x = axis(0);
  for (const rows of [new Map(), new Map([[1,new Int8Array(1536)]]), new Map([[0,new Int8Array(1024)]])])
    expect(() => rankDual(hits, rows, x)).toThrow();
  expect(() => rankDual(hits, new Map([[0,new Int8Array(1536)]]), axis(-1))).toThrow();
});

test("aligned and unaligned views respect offsets, neutral scores and invalid components", () => {
  const x = axis(0), y = axis(767);
  const hits = [{score:Infinity,id:0}, {score:Infinity,id:1}];
  for (const offset of [1, 2]) {
    const rows = new Map(hits.map(({id}) => {
      const row = new Int8Array(1540).subarray(offset, offset + 1536);
      row.set(packDual(x, id ? x : y));
      return [id, row];
    }));
    expect(rankDual(hits, rows, x, undefined, y)).toEqual([hits[1],hits[0]]);
    rows.get(0).set([0,-128], 1534);
    expect(() => rankDual(hits, rows, x, undefined, y)).toThrow("semantic_unavailable");
  }
});
