import { DatabaseSync } from "node:sqlite";
import { expect, it, vi } from "vitest";
import { createAssignmentUi } from "./mail-assignment-ui.js";
import { createOutlookAdmissionRegistry } from "./mail-assignment-admission.js";
import { createMailAssignmentLedger } from "./mail-assignment-ledger.js";

it("scopes handoff and management to the personal admin and refuses stale intent", async () => {
  using db = new DatabaseSync(":memory:");
  let now = 0;
  let owner = "owner";
  const runtime = { db, inspectCron: async () => "matching", assertCurrent() {} };
  const ui = createAssignmentUi(() => runtime, async () => ({
    personProfileId: owner, scopes: ["operator.admin"], assertCurrent() {}, async revalidate() {},
  }), () => now);
  const call = async (params: unknown) => {
    const respond = vi.fn();
    await ui.handle({ params, respond });
    return respond.mock.calls[0];
  };
  const draft = { connectionKey: "named:work", folderId: "folder", agentId: "main", assignment: "Check deadlines",
    expectedOutput: "Next step", sender: "", subjectContains: "", delivery: "digest" };
  expect((await call({ action: "prepare", draft: { ...draft, recipient: "other" } }))[0]).toBe(false);
  const prepare = async () => (await call({ action: "prepare", draft }))[1].draftId;
  const id = await prepare();
  expect(() => ui.take(id, "other", "main")).toThrow();
  expect(() => ui.take(id, "owner", "other")).toThrow();
  expect(ui.take(id, "owner", "main")).toEqual(draft);
  expect(() => ui.take(id, "owner", "main")).toThrow();
  const expired = await prepare();
  now += 300_000;
  expect(() => ui.take(expired, "owner", "main")).toThrow();

  const registry = createOutlookAdmissionRegistry(db);
  const ledger = createMailAssignmentLedger(db);
  for (const profileId of ["owner", "other"]) {
    const assignmentId = (profileId === "owner" ? "a" : "b").repeat(32);
    registry.add({ id: "host-" + profileId, assignmentId, connectionKey: "default", analysisAgentId: "main",
      folderId: "folder", target: { agentId: "main", sessionId: "session", sessionKey: "key" },
      recipient: { channel: "telegram", accountId: "bot", profileId, senderId: "123", chatId: "123" } });
    ledger.initialize(assignmentId);
  }
  const assignmentId = "a".repeat(32);
  expect((await call({ action: "list" }))[1].assignments).toEqual([expect.objectContaining({ assignmentId, status: "initializing" })]);
  const pause = { action: "pause", assignmentId, epoch: 0 };
  owner = "other";
  expect((await call(pause))[0]).toBe(false);
  owner = "owner";
  expect((await call(pause))[0]).toBe(true);
  expect((await call(pause))[0]).toBe(false);
  const revise = { action: "revise", assignmentId, epoch: 1 };
  expect((await call({ ...revise, changes: { folderId: "other" } }))[0]).toBe(false);
  const correction = (await call({ ...revise, changes: { delivery: "digest" } }))[1].draftId;
  expect(ui.take(correction, owner, "main")).toEqual({ assignmentId, epoch: 1, agentId: "main", delivery: "digest" });
  const disable = { action: "disable", assignmentId, epoch: 1 };
  expect((await call(disable))[0]).toBe(false);
  expect((await call({ ...disable, confirm: assignmentId }))[0]).toBe(true);
  expect(registry.borrow(assignmentId, true)).toBeUndefined();
  expect(registry.borrow("b".repeat(32))).toBeDefined();
});
