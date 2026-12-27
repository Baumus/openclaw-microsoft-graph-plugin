import { expect, it, vi } from "vitest";
import { summarizeCatalog } from "./catalog-summary.js";

it("separates evidence from status without provider reads or raw fields", () => {
  const spy = vi.spyOn(globalThis, "fetch").mockRejectedValue(Error("unexpected"));
  try {
    const report = { version: 1, source: "synthetic", sampledAt: 100, hits: 7, eligible: 8, regressions: 1,
      query: "private", id: "private", path: "private", name: "private", credential: "private" };
    const health = { state: "failed", lastSync: 10, lastAttempt: 20 } as const;
    expect(summarizeCatalog(health, report, 110)).toEqual({
      lastSuccessfulSync: 10, lastAttempt: 20, traversal: "failed", indexedFiles: null, inventoryComplete: null,
      measurement: { status: "current", sampledAt: 100, source: "synthetic", hits: 7, eligible: 8, regressions: 1 },
    });
    expect(summarizeCatalog(health, report, 400000).measurement.status).toBe("stale");
    expect(summarizeCatalog(health).measurement.status).toBe("absent");
    for (const bad of [{version:2},{eligible:0},{regressions:2},{source:"secret"},{sampledAt:111}])
      expect(summarizeCatalog(health, {...report,...bad},110).measurement.status).toBe("incompatible");
    expect(summarizeCatalog({state:"building",liveness:"overdue"}).traversal).toBe("stalled");
    expect(summarizeCatalog({state:"queued"}).traversal).toBe("pending");
    expect(summarizeCatalog({state:"missing"}).lastAttempt).toBeNull();
    expect(summarizeCatalog({state:"ready",freshness:"fresh",files:8,complete:true,lastSync:10}).traversal).toBe("complete");
    expect(spy).not.toHaveBeenCalled();
  } finally { spy.mockRestore(); }
});
