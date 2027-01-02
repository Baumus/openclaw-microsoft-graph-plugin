import { catalogFreshMs } from "./onedrive-catalog.js";

// Input is already scoped by the disclosure layer. Never return topology.
export type SourceEvidence =
  | { kind: "gap" }
  | { kind: "children" }
  | { kind: "delta"; terminal: boolean; successMs: number; generation: string; checkpointGeneration: string };

export function connectionCoverage(sources: readonly SourceEvidence[], discoveryComplete: boolean, now: number,
  query: { deterministic: boolean; exhausted: boolean; anyHit: boolean }) {
  if (!sources.some(s => s.kind !== "gap")) return { status: "unavailable", reason: "no_inventory" } as const;
  const validClock = Number.isSafeInteger(now);
  let complete = discoveryComplete && validClock;
  let oldest = Infinity;
  for (const s of sources) {
    if (!validClock || s.kind !== "delta" || !s.terminal || !s.generation || s.generation !== s.checkpointGeneration ||
      !Number.isSafeInteger(s.successMs) || s.successMs <= 0 || s.successMs > now) {
      complete = false;
      continue;
    }
    oldest = Math.min(oldest, s.successMs);
  }
  // Contributing time describes only known sources, never a scoped miss.
  if (!complete) return { status: "partial", reason: "incomplete_coverage",
    ...(Number.isFinite(oldest) ? { oldest } : {}) } as const;
  if (now - oldest >= catalogFreshMs) return { status: "stale", reason: "overdue", oldest } as const;
  if (query.deterministic && query.exhausted && !query.anyHit)
    return { status: "synced", oldest, noMatch: true } as const;
  return { status: "synced", oldest } as const;
}
