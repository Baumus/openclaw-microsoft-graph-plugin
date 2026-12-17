import assert from "node:assert/strict";

export function guardedShortlist(hits, row, earlyFolder, numeric) {
  return hits.map(({item, score}) => {
    const h = row[item.i];
    assert.equal(h.i, item.i);
    const literal = Number.isFinite(score);
    const value = h.title + earlyFolder*h.folder + h.bonus +
      (literal ? 2/(2+score) : h.mismatch ? -.15 : 0);
    return {h, score:value, priority:Math.min(score, 2), literal};
  }).filter(x => x.literal || x.score >= (x.h.mismatch || numeric ? .20 : .10))
    .sort((a,b) => a.priority-b.priority || b.score-a.score).slice(0,32);
}

export function compareGuarded(a, b) {
  return a.priority - b.priority || b.value - a.value;
}
