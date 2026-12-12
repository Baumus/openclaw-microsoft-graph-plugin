import { expect, it, vi } from "vitest";
import { MAIL_ASSIGNMENT_CRON_KEY, buildMailAssignmentCronPayload, inspectMailAssignmentCoreCron, provisionDisabledMailAssignmentCoreJob, verifyMailAssignmentCoreJob } from "./mail-assignment-cron-payload.js";

const AsyncFunction = Object.getPrototypeOf(async () => {}).constructor;

it("calls only the parameterless trigger and returns no notice or wake", async () => {
  const job = buildMailAssignmentCronPayload();
  expect(job.sessionTarget).toBe("isolated");
  expect(job.payload.kind).toBe("script");
  expect(job.payload.toolsAllow).toEqual(["msgraphassignments__tick"]);
  expect(job.payload.toolBudget).toBe(1);
  expect(job.delivery.mode).toBe("none");
  expect(job.failureAlert).toBe(false);
  const tick = vi.fn(async () => ({ content: [{ type: "text", text: "not forwarded" }] }));
  expect(await new AsyncFunction("MCP", job.payload.script)({ msgraphassignments: { tick } })).toEqual({});
  expect(tick.mock.calls).toEqual([[{}]]);
});

it.each([{ isError: true }, { details: { status: "error" } }, null])(
  "fails visibly on an invalid or error MCP result without retrying: %j", async result => {
    const tick = vi.fn(async () => result);
    await expect(new AsyncFunction("MCP", buildMailAssignmentCronPayload().payload.script)(
      { msgraphassignments: { tick } },
    )).rejects.toThrow("assignment_tick_failed");
    expect(tick).toHaveBeenCalledTimes(1);
  },
);

const binding = { id: "saved", declarationKey: MAIL_ASSIGNMENT_CRON_KEY, agentId: "owner", intervalMs: 300_000 };
const observed = { ...buildMailAssignmentCronPayload(), ...binding, enabled: true,
  schedule: { kind: "every", everyMs: binding.intervalMs } };

it("requires the saved ID and owner, and refuses duplicate declarations", () => {
  expect(verifyMailAssignmentCoreJob([observed, { id: "unrelated" }], binding)).toBe("matching");
  expect(verifyMailAssignmentCoreJob([{ ...observed, id: "replacement" }], binding)).toBe("unverified");
  expect(verifyMailAssignmentCoreJob([{ ...observed, agentId: "other" }], binding)).toBe("unverified");
  expect(verifyMailAssignmentCoreJob([observed, { ...observed, id: "duplicate" }], binding)).toBe("unverified");
  expect(verifyMailAssignmentCoreJob([], binding)).toBe("unverified");
});

it("preserves operator disablement and detects unexpected tools and delivery", () => {
  expect(verifyMailAssignmentCoreJob([{ ...observed, enabled: false }], binding)).toBe("disabled");
  expect(verifyMailAssignmentCoreJob([{ ...observed, payload: { ...observed.payload, toolsAllow: ["*"] } }], binding)).toBe("drift");
  expect(verifyMailAssignmentCoreJob([{ ...observed, delivery: { mode: "announce" } }], binding)).toBe("drift");
  expect(verifyMailAssignmentCoreJob([{ ...observed, delivery: { mode: "none", completionDestination: {} } }], binding)).toBe("drift");
});

it("observes the exact disabled job and the separate scheduler switch", async () => {
  const list = vi.fn(async () => [{ ...observed, enabled: false }]);
  const handle = { isEnabled: async () => true, list };
  const signal = new AbortController().signal;
  expect(await inspectMailAssignmentCoreCron(() => handle, binding, signal)).toBe("disabled");
  expect(list).toHaveBeenCalledWith({ includeDisabled: true });
  const disabled = { ...handle, isEnabled: async () => false };
  list.mockClear();
  expect(await inspectMailAssignmentCoreCron(() => disabled, binding, signal)).toBe("scheduler_disabled");
  expect(list).not.toHaveBeenCalled();
});

it("discards observation on replacement, stop, or an older host", async () => {
  const controller = new AbortController();
  const handle = { isEnabled: async () => true, list: async () => [observed] };
  const stale = { ...handle, list: async () => { current = handle; return [observed]; } };
  let current = stale;
  expect(await inspectMailAssignmentCoreCron(() => current, binding, controller.signal)).toBe("unverified");
  const stopping = { ...handle, list: async () => { controller.abort(); return [observed]; } };
  expect(await inspectMailAssignmentCoreCron(() => stopping, binding, controller.signal)).toBe("unverified");
  expect(await inspectMailAssignmentCoreCron(() => ({ list: handle.list }), binding, new AbortController().signal)).toBe("unverified");
});

it("stages a disabled job once and requires exact readback", async () => {
  const list = vi.fn<() => Promise<Array<typeof observed>>>().mockResolvedValueOnce([])
    .mockResolvedValueOnce([{ ...observed, enabled: false }]);
  const add = vi.fn(async () => ({ id: binding.id }));
  const { id: _id, ...desired } = binding;
  const reserveOnce = vi.fn().mockResolvedValueOnce(true).mockResolvedValue(false);
  const auth = { assertCurrent() {}, reserveOnce };
  expect(await provisionDisabledMailAssignmentCoreJob({ list, add }, desired, auth))
    .toEqual({ kind: "verified", binding });
  expect(add).toHaveBeenCalledWith(expect.objectContaining({ enabled: false, delivery: { mode: "none" } }));
  expect(await provisionDisabledMailAssignmentCoreJob({ list, add }, desired, auth)).toEqual({ kind: "unverified" });
  expect(add).toHaveBeenCalledTimes(1);
});

it("does not adopt a same-key job or replay an uncertain write", async () => {
  const { id: _id, ...desired } = binding;
  const add = vi.fn(async () => { throw Error("lost receipt"); });
  const list = vi.fn<() => Promise<Array<typeof observed>>>().mockResolvedValueOnce([observed]).mockResolvedValue([]);
  const auth = { assertCurrent() {}, reserveOnce: vi.fn().mockResolvedValueOnce(true).mockResolvedValue(false) };
  expect(await provisionDisabledMailAssignmentCoreJob({ list, add }, desired, auth)).toEqual({ kind: "unverified" });
  expect(add).not.toHaveBeenCalled();
  expect(await provisionDisabledMailAssignmentCoreJob({ list, add }, desired, auth)).toEqual({ kind: "unverified" });
  expect(await provisionDisabledMailAssignmentCoreJob({ list, add }, desired, auth)).toEqual({ kind: "unverified" });
  expect(add).toHaveBeenCalledTimes(1);
});

it("refuses a per-assignment Cron declaration before reserving or inspecting Core", async () => {
  const reserveOnce = vi.fn(async () => true);
  const list = vi.fn(async () => []);
  const add = vi.fn();
  expect(await provisionDisabledMailAssignmentCoreJob({ list, add },
    { declarationKey: "per-assignment", agentId: "owner", intervalMs: 300_000 },
    { assertCurrent() {}, reserveOnce })).toEqual({ kind: "unverified" });
  expect(reserveOnce).not.toHaveBeenCalled();
  expect(list).not.toHaveBeenCalled();
  expect(add).not.toHaveBeenCalled();
});

it("refuses a staging write if personal authority ends during the scheduler read", async () => {
  const { id: _id, ...desired } = binding;
  const reserveOnce = vi.fn(async () => true);
  let stillAllowed = true;
  const list = vi.fn(async () => { stillAllowed = false; return []; });
  const add = vi.fn();
  const revalidate = vi.fn(async () => { if (!stillAllowed) throw Error("revoked"); });
  expect(await provisionDisabledMailAssignmentCoreJob({ list, add }, desired, {
    assertCurrent() {}, reserveOnce, revalidate,
  })).toEqual({ kind: "unverified" });
  expect(revalidate).toHaveBeenCalledOnce();
  expect(reserveOnce).not.toHaveBeenCalled();
  expect(add).not.toHaveBeenCalled();
});
