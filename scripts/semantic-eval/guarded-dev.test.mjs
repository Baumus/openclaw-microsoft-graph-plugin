import { expect, test } from "vitest";
import { guardedShortlist, compareGuarded } from "./guarded-dev.mjs";

test("path, name and stem survive both truncation and reranking", () => {
  const hits = Array.from({length: 50}, (_, i) => ({
    item: {i}, score: i < 3 ? i-1 : Infinity,
  }));
  const rows = hits.map(({item:{i}}) => ({i, title:i<3 ? -1 : 1, folder:0, bonus:0}));
  const short = guardedShortlist(hits, rows, .05, false);
  expect(short).toHaveLength(32);
  const ranked = short.map(x => ({...x, value:x.h.i})).sort(compareGuarded);
  expect(ranked.slice(0, 5).map(x => x.h.i)).toEqual([0,1,2,31,30]);
});

test("numeric floor, mismatch penalty and literal exception", () => {
  const rows = [.1,.2,.34,.36,-1].map((title,i) => ({i,title,folder:0,bonus:0,mismatch:i>=2}));
  const hits = rows.map(({i}) => ({item:{i},score:i===4 ? 5 : Infinity}));
  const admitted = numeric => guardedShortlist(hits, rows, 0, numeric).map(x=>x.h.i);
  expect(admitted(true)).toEqual([3,1,4]);
  expect(admitted(false)).toEqual([3,1,0,4]);
});
