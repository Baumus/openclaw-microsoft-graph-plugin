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

it("measures overdue work from eligibility, not queue age or provider backoff", async () => {
  vi.useFakeTimers();
  const scope = {stateDir:"synthetic",account:"test",agent:"agent",root:"root"} as import("./onedrive-search-setup.js").SearchScope;
  const second = {...scope,root:"other"};
  let resume!: () => void;
  const gate = new Promise<void>(resolve => { resume = resolve; });
  const worker = catalogWorker(() => [scope,second], () => "rev", async s => {
    if (s.root === scope.root) await gate;
    return {state:"building", retryAt: Date.now()+600000};
  });
  try {
    expect(worker.health(scope).liveness).toBeUndefined();
    worker.service.start();
    await vi.advanceTimersByTimeAsync(1000);
    expect(worker.health(second).liveness).toBe("waiting");
    expect(worker.health(scope).liveness).toBe("active");
    await vi.advanceTimersByTimeAsync(300001);
    expect(worker.health(second).liveness).toBe("overdue");
    expect(worker.health(scope).liveness).toBe("overdue");
    resume();
    await vi.advanceTimersByTimeAsync(350000);
    expect(worker.health(scope).liveness).toBe("backoff");
    await worker.service.stop();
    worker.service.start();
    expect(worker.health(scope).liveness).toBeUndefined();
  } finally { resume(); await worker.service.stop(); vi.useRealTimers(); }
});

it("recognizes ongoing slices over a long build and eventual readiness", async () => {
  vi.useFakeTimers();
  const scope = {stateDir:"synthetic",account:"test",agent:"agent",root:"root"} as import("./onedrive-search-setup.js").SearchScope;
  let slices = 0;
  const worker = catalogWorker(() => [scope], () => "rev", async () => ++slices <= 400
    ? {state:"building"} : {state:"ready",freshness:"fresh",files:1,lastSync:Date.now(),complete:true});
  try {
    worker.service.start();
    await vi.advanceTimersByTimeAsync(390000);
    expect(worker.health(scope)).toMatchObject({state:"building",liveness:"active",observedAt:Date.now()});
    await vi.advanceTimersByTimeAsync(11000);
    expect(worker.health(scope)).toMatchObject({state:"ready",liveness:"active"});
  } finally { await worker.service.stop(); vi.useRealTimers(); }
});

it("does not present a rejected scope as queued when no job was admitted", () => {
  const scope = {stateDir:"synthetic",account:"test",agent:"agent",root:"root"};
  const worker = catalogWorker(() => [], () => { throw Error("unsupported_scope"); }, async () => ({state:"failed"}));
  expect(worker.health(scope)).toEqual({state:"unsupported"});
});

it.each(["success","failure","cancel","revoke"])("410: scoped repair %s respects deadlines, coalescing and authority", async outcome => {
  vi.useFakeTimers();
  const scope = {stateDir:"synthetic",account:"test",agent:"agent",root:"root"};
  const hint = { generation:"g", drive:"D", parent:"P", item:"I", version:"v1", path:"Folder/File", observedAt:Date.now() };
  let rev = "v1";
  const repair = vi.fn(async () => ({ repaired: outcome === "success", retryAt: Date.now()+12000 }));
  const build = vi.fn(async () => ({state:"ready" as const, freshness:"fresh" as const,
    lastSync:Date.now(), files:1, complete:true, retryAt:Date.now()+8000}));
  const worker = catalogWorker(() => [scope], () => rev, build, undefined, repair);
  try {
    expect(worker.signalRepair(scope, rev, hint)).toBe(false);
    worker.service.start();
    await vi.advanceTimersByTimeAsync(1000);
    expect(worker.signalRepair(scope, "wrong", hint)).toBe(false);
    expect(worker.signalRepair(scope, rev, hint)).toBe(true);
    expect(worker.signalRepair(scope, rev, {...hint,item:"other"})).toBe(false);
    if (outcome === "cancel") worker.cancel(scope);
    if (outcome === "revoke") rev = "v2";
    await vi.advanceTimersByTimeAsync(7999);
    expect(repair).not.toHaveBeenCalled();
    await vi.advanceTimersByTimeAsync(12000);
    const allowed = outcome === "success" || outcome === "failure";
    expect(repair).toHaveBeenCalledTimes(allowed ? 1 : 0);
    await vi.advanceTimersByTimeAsync(30000);
    expect(repair).toHaveBeenCalledTimes(outcome === "failure" ? 2 : allowed ? 1 : 0);
    if (allowed) {
      expect(build).toHaveBeenCalledTimes(1);
      expect(worker.signalRepair(scope, rev, hint)).toBe(false);
    }
  } finally { await worker.service.stop(); vi.useRealTimers(); }
});

it("431: initial lookup starts only its queued scope once and respects backoff and stop", async () => {
  vi.useFakeTimers();
  const scope = {stateDir:"synthetic",account:"test",agent:"agent",root:"root"};
  const calls: string[] = [];
  const worker = catalogWorker(() => [{...scope, root:"other"}, scope], () => "rev", async selected => {
    calls.push(selected.root);
    return {state:"building", retryAt: Date.now()+32000};
  });
  try {
    worker.service.start();
    await worker.startQueued({...scope,root:"unknown"});
    await Promise.all([worker.startQueued(scope), worker.startQueued(scope)]);
    await worker.startQueued(scope);
    expect(calls).toEqual(["root"]);
    await worker.service.stop();
    await worker.startQueued({...scope,root:"other"});
    expect(calls).toEqual(["root"]);
  } finally { await worker.service.stop(); vi.useRealTimers(); }
});

it("449: one timer starts host maintenance without scopes, aborts on stop and respects retry time", async () => {
  vi.useFakeTimers();
  let aborted = false;
  const pass = vi.fn(async (signal: AbortSignal) => {
    await new Promise<void>(resolve => signal.addEventListener("abort", () => { aborted = true; resolve(); }, {once:true}));
    return Date.now() + 30000;
  });
  const worker = catalogWorker(()=>[],()=>"rev",async()=>({state:"failed"}),undefined,undefined,pass);
  try {
    worker.service.start();
    await vi.advanceTimersByTimeAsync(5000);
    expect(pass).toHaveBeenCalledTimes(1);
    await worker.service.stop();
    expect(aborted).toBe(true);
    worker.service.start();
    await vi.advanceTimersByTimeAsync(29000);
    expect(pass).toHaveBeenCalledTimes(1);
    await vi.advanceTimersByTimeAsync(1000);
    expect(pass).toHaveBeenCalledTimes(2);
  } finally { await worker.service.stop(); vi.useRealTimers(); }
});

it.each([1,2])("1032: contains enablement failure on call %i and retries",async(failAt)=>{
  vi.useFakeTimers();
  let checks=0,passes=0;
  const worker=catalogWorker(()=>[],()=>"rev",async()=>({state:"failed"}),undefined,undefined,
    async()=>{passes++;return Date.now()+1000;},()=>{
      if(++checks===failAt) throw Error("synthetic");
      return true;
    });
  try {
    worker.service.start();
    await vi.advanceTimersByTimeAsync(5000);
    expect(passes).toBe(failAt-1);
    await vi.advanceTimersByTimeAsync(65000);
    expect(passes).toBeGreaterThan(failAt-1);
    await worker.service.stop();
    const stopped=checks;
    await vi.advanceTimersByTimeAsync(65000);
    expect(checks).toBe(stopped);
  } finally {await worker.service.stop();vi.useRealTimers();}
});
