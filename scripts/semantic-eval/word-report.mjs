import assert from "node:assert/strict";
import { digits, stem } from "../../src/onedrive-filename-index.ts";

const dot = (a, b) => {
  let sum = 0;
  for (let i = 0; i < a.length; i++) sum += a[i] * b[i];
  return sum;
};
const variants = ["numeric", "numericAvg", "numericPeak", "numericBoth", "numericAvgLow", "numericPeakLow", "numericBothLow"];
const words = s => s.match(/\p{L}{3,}/gu) ?? [];
export function compare({ cases, labels, find, titles, vectors }) {
  const output = {};
  for (const variant of variants) {
    const groups = {};
    for (const c of cases) {
      const slice = labels.find(l => l.id === c.id)?.slice ?? c.kind;
      const start = performance.now();
      const candidates = find("filename_candidates", c.query, "", {});
      assert.equal(candidates.length, 10000);
      const q = vectors.get(c.query);
      const rows = [], cache = new Map();
      const query = words(c.query);
      const numbers = digits(c.query);
      for (const hit of candidates) {
        const [title, name] = titles.get(hit.item.identity.item);
        const full = dot(q, vectors.get(title));
        const doc = words(name);
        let score = full;
        if (variant !== "numeric" && query.length && doc.length) {
          const pair = (a,b) => {
            const key = a + "/" + b;
            if (!cache.has(key)) cache.set(key,dot(vectors.get(a),vectors.get(b)));
            return cache.get(key);
          };
          const best = query.map(a => Math.max(...doc.map(b => pair(a,b))));
          const avg = a => a.reduce((x,y) => x+y,0)/a.length;
          const reverse = doc.map(b => Math.max(...query.map(a => pair(a,b))));
          const extra = variant.includes("Peak") ? Math.max(...best) :
            variant.includes("Both") ? (avg(best)+avg(reverse))/2 : avg(best);
          score = (full + extra)/2;
        }
        const lexical = Number.isFinite(hit.score);
        const threshold = variant.endsWith("Low") ? 0.20 : 0.30;
        if (!lexical && score < threshold) continue;
        const bonus = lexical ? 2 / (2 + hit.score) : 0;
        const penalty = !lexical && numbers !== digits(stem(hit.item.name)) ? 0.15 : 0;
        rows.push({ hit, value: bonus + (score >= threshold ? score : 0) - penalty });
      }
      rows.sort((a, b) => Math.min(a.hit.score, 2) - Math.min(b.hit.score, 2) || b.value - a.value);
      const elapsed = performance.now() - start;
      const rank = rows.findIndex(row => row.hit.item.identity.item === c.targets[0]) + 1;
      for (const key of c.kind === "stress" ? [slice] : [slice, "overall"]) {
        const g = groups[key] ??= { ranks: [], ms: [] };
        g.ranks.push(rank);
        g.ms.push(elapsed);
      }
    }
    const result = {};
    for (const [key, { ranks, ms }] of Object.entries(groups)) {
      ms.sort((a,b) => a-b);
      result[key] = [ranks.filter(r => r === 1).length, ranks.filter(r => r && r <= 5).length,
        ranks.filter(r => !r).length, +(ranks.reduce((s,r) => s + (r ? 1/r : 0), 0) / ranks.length).toFixed(3),
        Math.round(ms[Math.ceil(ms.length / 2)-1]), Math.round(ms[Math.ceil(ms.length * .95)-1])];
    }
    output[variant] = { ...result, stressRank: groups.stress.ranks[0] || null };
  }
  return output;
}
