import { expect, it, vi } from "vitest";
import { tickMailAssignments } from "./mail-assignment-trigger.js";

const authority = () => ({ signal: new AbortController().signal, assertCurrent: vi.fn() });

it("dispatches several independently authorized assignments without returning identifiers or errors", async () => {
  const run = vi.fn<(id: string) => Promise<"skipped" | "ran">>()
    .mockResolvedValueOnce("skipped").mockRejectedValueOnce(new Error("private diagnostic")).mockResolvedValueOnce("ran");
  expect(await tickMailAssignments({}, authority(), {
    listDue: async () => ["revoked", "failed", "allowed", "allowed"], runIfAuthorized: run,
  })).toEqual({ ran: 1, skipped: 1, failed: 1 });
  expect(run).toHaveBeenCalledTimes(3);
});

it("rejects selectors before enumerating assignments", async () => {
  const listDue = vi.fn(async () => []);
  for (const field of ["folderId", "agentId", "accountId", "recipient", "assignmentId"]) {
    await expect(tickMailAssignments({ [field]: "injected" }, authority(), {
      listDue, runIfAuthorized: async () => "ran",
    })).rejects.toThrow("invalid_assignment_tick_input");
  }
  expect(listDue).not.toHaveBeenCalled();
});

it("stops the batch if automation authority is withdrawn during a run", async () => {
  const auth = authority();
  const runIfAuthorized = vi.fn(async () => {
    auth.assertCurrent.mockImplementation(() => { throw new Error("revoked"); });
    return "ran" as const;
  });
  await expect(tickMailAssignments({}, auth, { listDue: async () => ["one", "two"], runIfAuthorized }))
    .rejects.toThrow("revoked");
  expect(runIfAuthorized).toHaveBeenCalledTimes(1);
});
