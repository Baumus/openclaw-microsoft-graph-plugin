import type { CatalogHealth } from "./onedrive-search-setup.js";

const count = (n: unknown): n is number => typeof n === "number" && Number.isSafeInteger(n) && n >= 0;
function sample(input: unknown, now: number) {
  if (input === undefined) return { status: "absent" };
  const { version, source, sampledAt, hits, eligible, regressions } = (input ?? {}) as Record<string, unknown>;
  if (version !== 1 || (source !== "synthetic" && source !== "live") ||
      !count(sampledAt) || !sampledAt || sampledAt > now ||
      !count(hits) || !count(eligible) || !eligible || hits > eligible ||
      !count(regressions) || regressions > eligible - hits) return { status: "incompatible" };
  return { status: now - sampledAt > 300_000 ? "stale" : "current", source, sampledAt, hits, eligible, regressions };
}

// Only consume a previously authorized status. No I/O, identifiers or history.
export function summarizeCatalog(health: CatalogHealth, snapshot?: unknown, now = Date.now()) {
  const time = (n?: number) => count(n) && n > 0 && n <= now ? n : null;
  const traversal = health.state === "failed" ? "failed"
    : health.state === "policy-blocked" ? "blocked"
    : health.liveness === "overdue" ? "stalled"
    : health.state === "ready" && health.complete && !health.continuing ? "complete"
    : health.state === "ready" && !health.continuing ? "partial"
    : ["queued", "building", "refreshing", "ready", "awaiting-session"].includes(health.state) ? "pending" : "unknown";
  return { lastSuccessfulSync: time(health.lastSync), lastAttempt: time(health.lastAttempt),
    traversal, indexedFiles: health.state === "ready" && count(health.files) ? health.files : null,
    inventoryComplete: null, measurement: sample(snapshot, now) };
}
