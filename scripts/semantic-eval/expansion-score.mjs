// Development ablation only. null means ineligible, not a zero-valued hit.
export function expansionScore(row, i, fusion, mode) {
  const base = row.sims[0], alt = row.sims[i];
  const cosine = fusion === "direct" ? alt : fusion === "max" ? Math.max(base,alt)
    : fusion === "mean" ? (base+alt)/2 : base+Math.min(.1,Math.max(0,alt-base));
  const score = cosine + (mode === "none" ? 0 : .30*Math.min(2,row.compound));
  const eligibility = mode === "strict" ? base : mode === "admit" ? score : cosine;
  if (!row.literal && eligibility < .30) return null;
  return (eligibility >= .30 ? score : 0) + row.offset;
}
