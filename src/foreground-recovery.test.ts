import { afterEach, expect, it, vi } from "vitest";
import { linkedRecall } from "./fixtures/linked-recall.js";

vi.mock("./credential.js", async (actual) => ({
  ...await actual<typeof import("./credential.js")>(),
  tokenForAuthorizedOperation: vi.fn(async () => "synthetic-token"),
}));
afterEach(() => vi.unstubAllGlobals());

it.each([undefined, "B"])("451: shared listing budget across local, mounts and linked recovery at %s", async relativePath => {
  const f = await linkedRecall({prime:false});
  try {
    let continuation: string | undefined;
    let peak = 0;
    const ids: string[] = [];
    for (let i = 0; i < 16; i++) {
      const start = f.trace.length;
      const page = await f.run({relativePath, continuation});
      const listings = f.trace.slice(start).filter(path => /\/(children|delta)#/.test(path));
      expect(listings.length, JSON.stringify(listings)).toBeLessThanOrEqual(8);
      peak = Math.max(peak, listings.length);
      expect(page).toMatchObject({ok:true, scan_complete:false, coverage:{inventory_complete:false}});
      for (const row of page.items) {
        expect(row.verification).toBe("live_metadata");
        ids.push(row.id);
      }
      continuation = page.continuation;
      if (!continuation) break;
    }
    expect(continuation).toBeUndefined();
    expect(peak).toBeGreaterThan(0);
    expect(ids).toContain("hit-work");
    expect(ids).toContain("inner");
    expect(new Set(ids).size).toBe(ids.length);
  } finally { await f.close(); }
});
