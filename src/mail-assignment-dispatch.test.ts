import { DatabaseSync } from "node:sqlite";
import { createOutlookAdmissionRegistry } from "./mail-assignment-admission.js";
import { expect, it, vi } from "vitest";
import { createActivatedOutlookAssignmentResolver, createRegisteredOutlookAssignmentResolver, dispatchMailAssignmentTick } from "./mail-assignment-dispatch.js";
import { runMailAssignmentCycle } from "./mail-assignment-wake.js";

vi.mock("./mail-assignment-wake.js", () => ({ runMailAssignmentCycle: vi.fn() }));

it("isolates revoked, mismatched and current assignments before entering the cycle", async () => {
  const cycle = vi.mocked(runMailAssignmentCycle);
  cycle.mockResolvedValue({ kind: "authority_unavailable" });
  type Deps = Parameters<typeof dispatchMailAssignmentTick>[2];
  const target = { agentId: "owner", sessionKey: "test", sessionId: "test" };
  const make = (id: string, assertCurrent = () => {}) => ({
    admission: { id, assignmentId: id, target, folderId: id, connectionKey: id, analysisAgentId: "analysis" },
    draft: {} as Parameters<typeof runMailAssignmentCycle>[3],
    assertCurrent, tokenForExactBinding: vi.fn(async () => "synthetic"),
  });
  const revoked = make("revoked", () => { throw new Error("revoked"); });
  const allowed = make("allowed");
  const deps: Deps = {
    listDue: async () => ["revoked", "wrong", "allowed"],
    resolveCurrent: async id => id === "revoked" ? revoked : allowed,
    sessionWork: { run: async () => ({ status: "unavailable", reason: "fixture" }) },
    ledger: { read: vi.fn(), discard: vi.fn() } as unknown as Deps["ledger"],
    complete: vi.fn(),
  };
  const authority = { signal: new AbortController().signal, assertCurrent() {} };
  expect(await dispatchMailAssignmentTick({}, authority, deps)).toEqual({ ran: 0, skipped: 2, failed: 1 });
  expect(deps.ledger.discard).toHaveBeenCalledExactlyOnceWith("allowed");
  expect(cycle).toHaveBeenCalledTimes(1);
  expect(cycle.mock.calls[0]?.[1]).toBe(allowed.admission);
  expect(revoked.tokenForExactBinding).not.toHaveBeenCalled();
});

it("never loads policy for a retired admission and rejects a late revocation", async () => {
  using db = new DatabaseSync(":memory:");
  const registry = createOutlookAdmissionRegistry(db);
  const binding = { id: "host", assignmentId: "one", folderId: "folder", connectionKey: "account", analysisAgentId: "analysis",
    target: { agentId: "owner", sessionKey: "test", sessionId: "session" } };
  registry.add(binding);
  const load = vi.fn(async () => { registry.revoke("one", "host"); return undefined; });
  const resolve = createRegisteredOutlookAssignmentResolver(registry, load);
  const authority = { signal: new AbortController().signal, assertCurrent() {} };
  await expect(resolve("one", authority)).rejects.toThrow("outlook_assignment_admission_retired");
  expect(await resolve("one", authority)).toBeUndefined();
  expect(load).toHaveBeenCalledExactlyOnceWith(binding);
});

it("loads only the draft for the exact saved admission and rejects other folder bindings", async () => {
  using db = new DatabaseSync(":memory:");
  const registry = createOutlookAdmissionRegistry(db);
  const binding = { id: "host", assignmentId: "one", folderId: "folder", connectionKey: "account", analysisAgentId: "analysis",
    target: { agentId: "owner", sessionKey: "test", sessionId: "session" } };
  registry.add(binding);
  const draft = { connectionKey: "account", folderId: "folder", agentId: "analysis", folderPath: "Inbox",
    sender: "", subjectContains: "", assignment: "Find action", expectedOutput: "Next step", recipient: "fixture", delivery: "prompt" as const };
  const read = vi.fn().mockReturnValueOnce({ ...draft, folderId: "wrong" }).mockReturnValueOnce(draft);
  const loadPolicy = vi.fn(async () => ({ assertCurrent() {}, tokenForExactBinding: async () => "synthetic" }));
  const resolve = createActivatedOutlookAssignmentResolver(registry, { read }, loadPolicy);
  const authority = { signal: new AbortController().signal, assertCurrent() {} };
  expect(await resolve("one", authority)).toBeUndefined();
  expect(loadPolicy).not.toHaveBeenCalled();
  expect(await resolve("one", authority)).toMatchObject({ admission: binding, draft });
  expect(read).toHaveBeenLastCalledWith("one", "host");
  expect(loadPolicy).toHaveBeenCalledExactlyOnceWith(binding);
});
