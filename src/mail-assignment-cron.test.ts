import { expect, it, vi } from "vitest";
import { planMailAssignmentCron, reconcileMailAssignmentCron } from "./mail-assignment-cron.js";

const desired = { declarationKey: "fixture", intervalMs: 300_000, payloadFingerprint: "fixture-v1" };
const owned = { kind: "owned" as const, id: "job", spec: desired, enabled: true };
const input = { intent: "active" as const, desired, repairAuthorized: true, observed: owned };

it("reuses a verified job and repairs only the exact owned job on drift", () => {
  expect(planMailAssignmentCron(input)).toEqual({ kind: "reuse", id: "job" });
  expect(planMailAssignmentCron({ ...input, observed: { ...owned, spec: { ...desired, intervalMs: 5000 } } }))
    .toEqual({ kind: "repair", id: "job" });
  expect(planMailAssignmentCron({ ...input, observed: { ...owned, spec: { ...desired, declarationKey: "other" } } }).kind)
    .toBe("interrupted");
});

it("provisions only after authoritative absence and valid repair authority", () => {
  const absent = { kind: "absent" as const, intentionalRemovalExcluded: true };
  expect(planMailAssignmentCron({ ...input, observed: absent }).kind).toBe("provision");
  expect(planMailAssignmentCron({ ...input, observed: absent, repairAuthorized: false }).kind).toBe("interrupted");
  expect(planMailAssignmentCron({ ...input, observed: { ...absent, intentionalRemovalExcluded: false } }).kind).toBe("interrupted");
  expect(planMailAssignmentCron({ ...input, observed: { kind: "unverified" } }).kind).toBe("interrupted");
});

it("does not undo a paused or revoked assignment or a disabled job", () => {
  for (const intent of ["paused", "revoked"] as const) {
    expect(planMailAssignmentCron({ ...input, intent }).kind).toBe("inactive");
  }
  expect(planMailAssignmentCron({ ...input, observed: { ...owned, enabled: false } }))
    .toEqual({ kind: "interrupted", reason: "disabled" });
});

it("accepts a lost write response only after authoritative readback", async () => {
  const absent = { kind: "absent" as const, intentionalRemovalExcluded: true };
  const inspect = vi.fn<Parameters<typeof reconcileMailAssignmentCron>[2]["inspect"]>()
    .mockResolvedValueOnce(absent).mockResolvedValueOnce(owned);
  const apply = vi.fn(async () => { throw new Error("lost receipt"); });
  expect(await reconcileMailAssignmentCron(desired, () => input, { inspect, apply }))
    .toEqual({ kind: "reuse", id: "job" });
  expect(apply).toHaveBeenCalledTimes(1);
});

it("does not report a repair verified when readback returns a different job", async () => {
  const drift = { ...owned, spec: { ...desired, intervalMs: 42 } };
  const inspect = vi.fn<Parameters<typeof reconcileMailAssignmentCron>[2]["inspect"]>()
    .mockResolvedValueOnce(drift).mockResolvedValueOnce({ ...owned, id: "replacement" });
  expect(await reconcileMailAssignmentCron(desired, () => input, { inspect, apply: async () => {} }))
    .toEqual({ kind: "interrupted", reason: "readback_unverified" });
});

it("never writes when the intent is paused during inspection", async () => {
  let intent: "active" | "paused" = "active";
  const apply = vi.fn(async () => {});
  expect(await reconcileMailAssignmentCron(desired, () => ({ intent, repairAuthorized: true }), {
    inspect: async () => { intent = "paused"; return { kind: "absent", intentionalRemovalExcluded: true }; }, apply,
  })).toEqual({ kind: "inactive" });
  expect(apply).not.toHaveBeenCalled();
});

it("does not provision when the scheduler cannot be inspected", async () => {
  const apply = vi.fn(async () => {});
  expect(await reconcileMailAssignmentCron(desired, () => input, {
    inspect: async () => { throw new Error("scheduler replaced"); }, apply,
  })).toEqual({ kind: "interrupted", reason: "ownership_unverified" });
  expect(apply).not.toHaveBeenCalled();
});

it("reports an unavailable readback without retrying an uncertain write", async () => {
  const inspect = vi.fn<Parameters<typeof reconcileMailAssignmentCron>[2]["inspect"]>()
    .mockResolvedValueOnce({ kind: "absent", intentionalRemovalExcluded: true })
    .mockRejectedValueOnce(new Error("scheduler replaced"));
  const apply = vi.fn(async () => { throw new Error("lost receipt"); });
  expect(await reconcileMailAssignmentCron(desired, () => input, { inspect, apply }))
    .toEqual({ kind: "interrupted", reason: "readback_unverified" });
  expect(apply).toHaveBeenCalledTimes(1);
});
