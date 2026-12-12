import { DatabaseSync } from "node:sqlite";
import { expect, it, vi } from "vitest";
import { reconcileOutlookCronBinding } from "./mail-assignment-cron-controller.js";
import { createMailAssignmentCronStore } from "./mail-assignment-cron-store.js";

it("stages once with a grant, then only inspects the saved disabled job", async () => {
  const db = new DatabaseSync(":memory:");
  try {
    const store = createMailAssignmentCronStore(db);
    type Cron = NonNullable<ReturnType<Parameters<typeof reconcileOutlookCronBinding>[0]>>;
    let jobs: Awaited<ReturnType<Cron["list"]>> = [];
    const add = vi.fn<Cron["add"]>(async job => {
      jobs = [{ ...job, id: "fixture-job" }];
      return { id: "fixture-job" };
    });
    const handle = { add, list: async () => jobs, isEnabled: async () => true };
    const signal = new AbortController().signal;
    expect(await reconcileOutlookCronBinding(() => handle, store, signal)).toBe("not_configured");
    expect(await reconcileOutlookCronBinding(() => handle, store, signal, {
      agentId: "owner", intervalMs: 300_000, assertCurrent() {},
    })).toBe("staged_disabled");
    expect(await reconcileOutlookCronBinding(() => handle, createMailAssignmentCronStore(db), signal)).toBe("disabled");
    const requested = { agentId: "owner", intervalMs: 300_000, assertCurrent() {} };
    for (const grant of [{ ...requested, agentId: "other" }, { ...requested, intervalMs: 600_000 }]) {
      const shouldNotRead = vi.fn(() => handle);
      expect(await reconcileOutlookCronBinding(shouldNotRead, store, signal, grant)).toBe("configuration_mismatch");
      expect(shouldNotRead).not.toHaveBeenCalled();
    }
    jobs = [];
    expect(await reconcileOutlookCronBinding(() => handle, store, signal)).toBe("unverified");
    expect(add).toHaveBeenCalledTimes(1);
  } finally { db.close(); }
});

it("automatically provisions once; only replaces a confirmed missing job and never an operator pause", async () => {
  using db = new DatabaseSync(":memory:");
  const store = createMailAssignmentCronStore(db);
  type Cron = NonNullable<ReturnType<Parameters<typeof reconcileOutlookCronBinding>[0]>>;
  let jobs: Awaited<ReturnType<Cron["list"]>> = [{ id: "unrelated" }];
  let n = 0;
  const cron: Cron = { isEnabled: async () => true, list: async () => jobs, add: async spec => {
    const job = { ...spec, id: "job-" + ++n };
    jobs = [...jobs, job];
    return job;
  } };
  const grant = { activate: true, intervalMs: 300_000, agentId: "one", assertCurrent() {} };
  const repair = { ...grant, replaceMissingId: "job-1" };
  const check = (args?: typeof grant) => reconcileOutlookCronBinding(() => cron, store, new AbortController().signal, args);
  expect(await check(grant)).toBe("matching");
  expect(await check()).toBe("matching");
  jobs = [jobs[0], { ...jobs[1], enabled: false }];
  expect(await check(grant)).toBe("disabled");
  expect(await check(repair)).toBe("unverified");
  jobs = [jobs[0], { ...jobs[1], enabled: true, schedule: { kind: "every", everyMs: 10 } }];
  expect(await check(repair)).toBe("unverified");
  expect(await check()).toBe("drift");
  jobs = [jobs[0]];
  expect(await check(grant)).toBe("unverified");
  expect(n).toBe(1);
  expect(await check(repair)).toBe("matching");
  expect(await check(repair)).toBe("unverified");
  expect(jobs.map(j => j.id)).toEqual(["unrelated", "job-2"]);
});
