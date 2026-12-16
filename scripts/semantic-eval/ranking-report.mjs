import assert from "node:assert/strict";
import { digits, stem } from "../../src/onedrive-filename-index.ts";

const dot = (a, b) => {
  let sum = 0;
  for (let i = 0; i < a.length; i++) sum += a[i] * b[i];
  return sum;
};
const variants = ["baseline", "filename", "separate", "noFusion", "group", "numeric", "lower", "numericLower",
  "numericQuarter", "numericLoose", "unfiltered", "blend", "maxSeparate"];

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
      const rows = [];
      const numbers = digits(c.query);
      for (const hit of candidates) {
        const [title, name, folder] = titles.get(hit.item.identity.item);
        const sim = key => dot(q, vectors.get(key));
        const score = variant === "blend" ? (sim(title) + sim(name)) / 2 :
          variant === "maxSeparate" ? Math.max(sim(name), sim(folder)) :
          variant === "filename" ? sim(name) : variant === "separate" ?
          0.75 * sim(name) + 0.25 * sim(folder) : sim(title);
        const lexical = Number.isFinite(hit.score);
        const threshold = variant === "unfiltered" ? -1 : variant === "numericLoose" ? 0.15 :
          variant === "numericQuarter" ? 0.25 : ["lower", "numericLower"].includes(variant) ? 0.2 : 0.3;
        if (!lexical && score < threshold) continue;
        const bonus = lexical && variant !== "noFusion" ? 2 / (2 + hit.score) : 0;
        const penalty = variant.startsWith("numeric") && !lexical && numbers !== digits(stem(hit.item.name)) ? 0.15 : 0;
        rows.push({ hit, value: bonus + (score >= threshold ? score : 0) - penalty });
      }
      rows.sort((a, b) => Math.min(a.hit.score, 2) - Math.min(b.hit.score, 2) || b.value - a.value);
      if (variant === "group") {
        const seen = new Set();
        const tail = [], front = [];
        for (const row of rows) {
          const key = row.hit.item.name.toLowerCase().replace(/\p{Nd}+/gu, "#");
          (front.length >= 5 || row.hit.score < 2 || !seen.has(key) ? front : tail).push(row);
          seen.add(key);
        }
        rows.splice(0, rows.length, ...front.slice(0, 5), ...tail, ...front.slice(5));
      }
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
