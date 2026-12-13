import { createMailAssignmentDueStore } from "./mail-assignment-due.js";
import { createScheduledOutlookAssignmentMcpHandler } from "./mail-assignment-mcp.js";
import { DatabaseSync } from "node:sqlite";
import { afterEach, expect, it, vi } from "vitest";
import { createMailAssignmentLedger } from "./mail-assignment-ledger.js";
import { runMailAssignmentCycle, wakeMailAssignment } from "./mail-assignment-wake.js";

const target = { agentId: "agent", sessionKey: "key", sessionId: "incarnation", lifecycleRevision: "rev" };
const saved = { id: "admission", assignmentId: "assignment", folderId: "folder", target };
type Host = Parameters<typeof wakeMailAssignment>[0];
type Borrow = Parameters<Parameters<Host["run"]>[1]>[0];
function host(current: Borrow): Host {
  return { async run(id, work) {
    expect(id).toBe(saved.id);
    return { status: "completed", value: await work(current) };
  } };
}
const borrow = (override: Partial<Borrow> = {}): Borrow => ({
  target, signal: new AbortController().signal, assertCurrent: vi.fn(), ...override,
});

afterEach(() => vi.restoreAllMocks());

it("polls only inside the authority borrow for the original target", async () => {
  using db = new DatabaseSync(":memory:");
  const ledger = createMailAssignmentLedger(db);
  ledger.initialize(saved.assignmentId);
  vi.spyOn(globalThis, "fetch").mockResolvedValue(Response.json({
    value: [], "@odata.deltaLink": "https://graph.microsoft.com/v1.0/me/mailFolders/folder/messages/delta?$deltatoken=end",
  }));
  const current = borrow();
  const scope = vi.fn();
  expect(await wakeMailAssignment(host(current), saved, ledger, scope, async () => "synthetic"))
    .toMatchObject({ kind: "committed", baselineEstablished: true });
  expect(scope).toHaveBeenCalled();
  expect(current.assertCurrent).toHaveBeenCalled();
});

it("never asks for credentials when the host refuses the wake or the target changed", async () => {
  using db = new DatabaseSync(":memory:");
  const ledger = createMailAssignmentLedger(db);
  ledger.initialize(saved.assignmentId);
  const scope = vi.fn();
  const token = vi.fn(async () => "synthetic");
  const unavailable: Host = { async run() { return { status: "unavailable", reason: "fixture" }; } };
  expect(await wakeMailAssignment(unavailable, saved, ledger, scope, token)).toEqual({ kind: "authority_unavailable" });
  for (const key of ["sessionId", "lifecycleRevision", "sessionKey", "agentId"] as const) {
    expect(await wakeMailAssignment(host(borrow({ target: { ...target, [key]: "different" } })), saved, ledger, scope, token))
      .toEqual({ kind: "target_changed" });
  }
  expect(scope).not.toHaveBeenCalled();
  expect(token).not.toHaveBeenCalled();
  expect(ledger.read(saved.assignmentId)?.revision).toBe(0);
});

it("baselines first, then detects and analyzes once under the same current borrow", async () => {
  using db = new DatabaseSync(":memory:");
  const ledger = createMailAssignmentLedger(db);
  ledger.initialize(saved.assignmentId);
  const scope = vi.fn();
  const admission = { ...saved, connectionKey: "account", analysisAgentId: "designated" };
  const draft = { connectionKey: "account", folderId: "folder", folderPath: "Inbox", agentId: "designated",
    sender: "", subjectContains: "", assignment: "Find action", expectedOutput: "Next step", recipient: "unused", delivery: "prompt" as const };
  const endpoint = "https://graph.microsoft.com/v1.0/me/mailFolders/folder/messages/delta?$deltatoken=";
  const delta = (cursor: string) => Response.json({ value: [{ id: "mail" }], "@odata.deltaLink": endpoint + cursor });
  vi.spyOn(globalThis, "fetch").mockResolvedValueOnce(delta("base")).mockResolvedValueOnce(delta("next"))
    .mockResolvedValueOnce(Response.json({ id: "mail", parentFolderId: "folder", subject: "Example", body: { contentType: "text", content: "FYI" } }))
    .mockResolvedValueOnce(delta("replay"));
  const complete = vi.fn(async () => ({ text: '{"classification":"informational","nextStep":"None","deadline":null,"suggestedReply":null}' }));
  const run = () => runMailAssignmentCycle(host(borrow()), admission, ledger, draft, scope, async () => "synthetic", complete);
  expect(await run()).toMatchObject({ kind: "poll_only", poll: { baselineEstablished: true } });
  expect(complete).not.toHaveBeenCalled();
  expect(await run()).toMatchObject({ kind: "cycle", poll: { detectedCount: 1 }, processing: { kind: "processed" } });
  expect(await run()).toMatchObject({ kind: "cycle", poll: { detectedCount: 0 }, processing: { kind: "empty" } });
  expect(complete).toHaveBeenCalledTimes(1);
});

it("one tick handles independent bindings and never reads a revoked folder", async () => {
  using db = new DatabaseSync(":memory:");
  const ledger = createMailAssignmentLedger(db);
  const due = createMailAssignmentDueStore(db);
  let now = 60_000;
  for (const id of ["one", "two"]) {
    ledger.initialize(id);
    due.add(id, now, 60_000);
  }
  const revoked = new Set<string>();
  const fetch = vi.spyOn(globalThis, "fetch").mockImplementation(async input => {
    const url = new URL(String(input));
    const folder = url.pathname.includes("/one/") ? "one" : "two";
    expect(revoked.has(folder)).toBe(false);
    return Response.json({ value: [], "@odata.deltaLink":
      `https://graph.microsoft.com/v1.0/me/mailFolders/${folder}/messages/delta?$deltatoken=end` });
  });
  const token = vi.fn(async (id: string) => "synthetic-" + id);
  const complete = vi.fn();
  const call = createScheduledOutlookAssignmentMcpHandler(due, {
    ledger, complete,
    sessionWork: { async run(_id, work) {
      return { status: "completed", value: await work(borrow()) };
    } },
    resolveCurrent: async id => ({
      admission: { id, assignmentId: id, folderId: id, target, connectionKey: id, analysisAgentId: "designated" },
      draft: { connectionKey: id, folderId: id, folderPath: "Inbox", agentId: "designated",
        sender: "", subjectContains: "", assignment: "Find action", expectedOutput: "Next step", recipient: "unused", delivery: "prompt" },
      assertCurrent() { if (revoked.has(id)) throw Error("revoked"); },
      tokenForExactBinding: () => token(id),
    }),
  }, () => now);
  const run = async () => {
    const reply = await call("tick", {}, borrow());
    expect(reply).not.toHaveProperty("isError");
    return JSON.parse(reply.content[0]!.text);
  };
  expect(await run()).toEqual({ ran: 2, skipped: 0, failed: 0 });
  expect(await run()).toEqual({ ran: 0, skipped: 0, failed: 0 });
  revoked.add("one");
  now += 60_000;
  expect(await run()).toEqual({ ran: 1, skipped: 0, failed: 1 });
  expect(token.mock.calls).toEqual([["one"], ["two"], ["two"]]);
  expect(fetch).toHaveBeenCalledTimes(3);
  expect(ledger.read("one")?.revision).toBe(1);
  expect(ledger.read("two")?.revision).toBe(2);
  expect(complete).not.toHaveBeenCalled();
});

it("cancels the credential request when the MCP transport disconnects", async () => {
  using db = new DatabaseSync(":memory:");
  const ledger = createMailAssignmentLedger(db);
  ledger.initialize(saved.assignmentId);
  const transport = new AbortController();
  const admission = { ...saved, connectionKey: "account", analysisAgentId: "designated" };
  const draft = { connectionKey: "account", folderId: "folder", folderPath: "Inbox", agentId: "designated",
    sender: "", subjectContains: "", assignment: "Find action", expectedOutput: "Next step", recipient: "unused", delivery: "prompt" as const };
  const fetch = vi.spyOn(globalThis, "fetch").mockRejectedValue(Error("unexpected provider call"));
  const token = vi.fn(async (signal: AbortSignal) => {
    transport.abort();
    expect(signal.aborted).toBe(true);
    return "synthetic";
  });
  const result = runMailAssignmentCycle(host(borrow()), admission, ledger, draft, () => {}, token, vi.fn(), transport.signal);
  await expect(result).rejects.toThrow();
  expect(token).toHaveBeenCalledTimes(1);
  expect(fetch).not.toHaveBeenCalled();
});
