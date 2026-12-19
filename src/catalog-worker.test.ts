import { it, vi, expect } from "vitest";
import { catalogWorker } from "./catalog-worker.js";

it("bounds idle wakeups over ten minutes", async () => {
  vi.useFakeTimers();
  const list = vi.fn(() => []);
  const worker = catalogWorker(list, () => "revision", async () => ({state:"failed"}));
  try {
    worker.service.start();
    await vi.advanceTimersByTimeAsync(600000);
    console.info("idle callbacks", list.mock.calls.length);
    expect(list.mock.calls.length).toBeGreaterThan(0);
    expect(list.mock.calls.length).toBeLessThan(60);
  } finally { await worker.service.stop(); vi.useRealTimers(); }
});

vi.mock("./onedrive-search-setup.js", () => ({ searchMode: () => "managed" }));
vi.mock("./onedrive-search-storage.js", () => ({
  catalogId: () => "synthetic",
  manageOneDriveSearchStorage: () => ({status:"enabled"}),
}));

it("honors provider deadlines across idle ticks then drains a burst and stops", async () => {
  vi.useFakeTimers();
  const scope = {stateDir:"synthetic",account:"test",agent:"agent",root:"root"} as import("./onedrive-search-setup.js").SearchScope;
  const times: number[] = [];
  const start = Date.now();
  const worker = catalogWorker(() => [scope], () => "rev", async () => {
    times.push(Date.now()-start);
    return times.length === 1 ? {state:"building", retryAt: Date.now()+32000}
      : {state:"ready", freshness:"fresh", files: times.length, lastSync:Date.now(), complete:times.length >= 4, continuing: times.length < 4};
  });
  try {
    worker.service.start();
    await vi.advanceTimersByTimeAsync(50000);
    expect(times).toEqual([1000,33000,34000,35000]);
    await worker.service.stop();
    await vi.advanceTimersByTimeAsync(90000);
    expect(times).toHaveLength(4);
  } finally { await worker.service.stop(); vi.useRealTimers(); }
});
