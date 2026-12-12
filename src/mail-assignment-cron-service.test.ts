import { chmodSync, mkdirSync, mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { DatabaseSync } from "node:sqlite";
import { expect, it, vi } from "vitest";
import { MAIL_ASSIGNMENT_CRON_KEY } from "./mail-assignment-cron-payload.js";
import { createOutlookCronInspectionService } from "./mail-assignment-cron-service.js";
import { createMailAssignmentCronStore } from "./mail-assignment-cron-store.js";

it("does not touch Core without a saved binding and only reads the exact saved job", async () => {
  const dir = mkdtempSync(join(tmpdir(), "outlook-cron-service-"));
  const report = vi.fn();
  const controller = createOutlookCronInspectionService(() => dir, report);
  const binding = { id: "job", declarationKey: MAIL_ASSIGNMENT_CRON_KEY, agentId: "owner", intervalMs: 300_000 };
  const handle = { add: vi.fn(), isEnabled: async () => true, list: vi.fn(async () => [{ ...binding, enabled: false }]) };
  const ctx = { getCron: vi.fn(() => handle) };
  try {
    await controller.start(ctx);
    expect(ctx.getCron).not.toHaveBeenCalled();
    const parent = join(dir, "plugin-data", "microsoft-graph", "assignments");
    mkdirSync(parent, { recursive: true });
    const path = join(parent, "cron.sqlite");
    const db = new DatabaseSync(path);
    try {
      const store = createMailAssignmentCronStore(db);
      expect(store.reserveOnce(binding)).toBe(true);
      expect(store.saveVerified(binding)).toBe(true);
    } finally { db.close(); }
    chmodSync(path, 0o600);
    await controller.start(ctx);
    expect(handle.list).toHaveBeenCalledExactlyOnceWith({ includeDisabled: true });
    expect(report).toHaveBeenCalledExactlyOnceWith("disabled");
    handle.list.mockResolvedValueOnce([{ ...binding, enabled: true }]);
    expect(await controller.inspect()).toBe("drift");
    expect(handle.add).not.toHaveBeenCalled();
    controller.stop();
    expect(await controller.inspect()).toBe("unverified");
  } finally { controller.stop(); rmSync(dir, { recursive: true, force: true }); }
});

it("stages once through the live service and refuses after stop", async () => {
  const dir = mkdtempSync(join(tmpdir(), "outlook-cron-stage-"));
  const service = createOutlookCronInspectionService(() => dir, vi.fn());
  type Handle = NonNullable<ReturnType<NonNullable<Parameters<typeof service.start>[0]["getCron"]>>>;
  let jobs: Awaited<ReturnType<Handle["list"]>> = [];
  const add = vi.fn<Handle["add"]>(async job => {
    jobs = [{ ...job, id: "staged-job" }];
    return { id: "staged-job" };
  });
  const handle = { add, list: async () => jobs, isEnabled: async () => true };
  const grant = { agentId: "owner", intervalMs: 300_000, assertCurrent() {} };
  try {
    expect(await service.stage(grant)).toBe("unverified");
    await service.start({ getCron: () => handle });
    expect(await service.stage(grant)).toBe("staged_disabled");
    expect(await service.stage(grant)).toBe("disabled");
    service.stop();
    expect(await service.stage(grant)).toBe("unverified");
    expect(add).toHaveBeenCalledTimes(1);
  } finally { service.stop(); rmSync(dir, { recursive: true, force: true }); }
});

it("reopens the same saved singleton after restart and never replaces an operator-removed job", async () => {
  const dir = mkdtempSync(join(tmpdir(), "outlook-cron-restart-"));
  const first = createOutlookCronInspectionService(() => dir, vi.fn());
  const report = vi.fn();
  const restarted = createOutlookCronInspectionService(() => dir, report);
  type Handle = NonNullable<ReturnType<NonNullable<Parameters<typeof first.start>[0]["getCron"]>>>;
  let jobs: Awaited<ReturnType<Handle["list"]>> = [{ id: "unrelated" }];
  const add = vi.fn<Handle["add"]>(async job => {
    jobs = [...jobs, { ...job, id: "singleton" }];
    return { id: "singleton" };
  });
  const ctx = { getCron: () => ({ add, list: async () => jobs, isEnabled: async () => true }) };
  // Each service lifetime sees one stable handle; the replacement receives a fresh one.
  const grant = { agentId: "owner", intervalMs: 300_000, assertCurrent() {} };
  try {
    const handle = ctx.getCron();
    await first.start({ getCron: () => handle });
    expect(await first.stage(grant)).toBe("staged_disabled");
    first.stop();
    const replacement = ctx.getCron();
    await restarted.start({ getCron: () => replacement });
    expect(report).toHaveBeenCalledExactlyOnceWith("disabled");
    expect(await restarted.stage(grant)).toBe("disabled");
    expect(jobs.map(job => job.id)).toEqual(["unrelated", "singleton"]);
    jobs = jobs.filter(job => job.id !== "singleton");
    expect(await restarted.stage(grant)).toBe("unverified");
    expect(jobs).toEqual([{ id: "unrelated" }]);
    expect(add).toHaveBeenCalledTimes(1);
  } finally { first.stop(); restarted.stop(); rmSync(dir, { recursive: true, force: true }); }
});

it("does not adopt or replay a write with a lost receipt after service restart", async () => {
  const dir = mkdtempSync(join(tmpdir(), "outlook-cron-lost-receipt-"));
  const first = createOutlookCronInspectionService(() => dir, vi.fn());
  const report = vi.fn();
  const restarted = createOutlookCronInspectionService(() => dir, report);
  type Handle = NonNullable<ReturnType<NonNullable<Parameters<typeof first.start>[0]["getCron"]>>>;
  let jobs: Awaited<ReturnType<Handle["list"]>> = [];
  const add = vi.fn<Handle["add"]>(async job => {
    jobs = [{ ...job, id: "unknown-effect" }];
    throw Error("receipt unavailable");
  });
  const handle = { add, list: vi.fn(async () => jobs), isEnabled: async () => true };
  const ctx = { getCron: () => handle };
  const grant = { agentId: "owner", intervalMs: 300_000, assertCurrent() {} };
  try {
    await first.start(ctx);
    expect(await first.stage(grant)).toBe("unverified");
    first.stop();
    await restarted.start(ctx);
    expect(report).toHaveBeenCalledExactlyOnceWith("unverified");
    expect(await restarted.stage(grant)).toBe("unverified");
    expect(add).toHaveBeenCalledTimes(1);
    expect(handle.list).toHaveBeenCalledTimes(1);
  } finally { first.stop(); restarted.stop(); rmSync(dir, { recursive: true, force: true }); }
});
