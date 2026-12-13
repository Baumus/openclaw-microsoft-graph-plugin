import { DatabaseSync } from "node:sqlite";
import { afterEach, expect, it, vi } from "vitest";
import {
  commitAssignment, createActivatedOutlookDraftStore, pauseOutlookAssignment,
  retireOutlookAssignment, retireOutlookAssignmentFromLiveTool,
} from "./mail-assignment-activation.js";
import { createOutlookAdmissionRegistry } from "./mail-assignment-admission.js";
import { createActivatedOutlookAssignmentResolver, dispatchMailAssignmentTick } from "./mail-assignment-dispatch.js";
import { createMailAssignmentLedger } from "./mail-assignment-ledger.js";
import { standingConsent } from "./mail-assignment-standing.js";
import { createAssignmentUi } from "./mail-assignment-ui.js";

const assignmentId = "a".repeat(32);
const target = { agentId: "main", sessionId: "session", sessionKey: "key" };
const recipient = { channel: "telegram" as const, accountId: "bot", profileId: "owner", senderId: "123", chatId: "123" };
const binding = { id: "host", assignmentId, target, recipient, mailboxKey: "a".repeat(64),
  analysisAgentId: "main", connectionKey: "default", folderId: "folder" };
const draft = { connectionKey: "default", folderId: "folder", folderPath: "Inbox", agentId: "main",
  sender: "", subjectContains: "", assignment: "Check deadlines", expectedOutput: "Next step",
  recipient: target.sessionId, delivery: "prompt" as const };
const standingPolicy = () => ({ model: "fixture/test", policy: "fixture" });
function activate(db: DatabaseSync) {
  const standing = standingConsent(binding, draft, standingPolicy);
  commitAssignment(db, { ...binding, standing }, draft, 0, 60_000, () => {});
  return createActivatedOutlookDraftStore(db);
}

afterEach(() => vi.restoreAllMocks());

it.each(["model", "telegram"])("stops queued %s work before provider dispatch", async stage => {
  using db = new DatabaseSync(":memory:");
  const drafts = activate(db);
  const track = vi.spyOn(drafts, "trackWork");
  const registry = createOutlookAdmissionRegistry(db);
  const authority = { signal: new AbortController().signal, assertCurrent() {} };
  const service = { signal: new AbortController().signal, standingPolicy };
  const delta = (cursor: string) => Response.json({
    value: cursor === "base" ? [] : [{ id: "mail" }],
    "@odata.deltaLink": "https://graph.microsoft.com/v1.0/me/mailFolders/folder/messages/delta?$deltatoken=" + cursor,
  });
  vi.spyOn(globalThis, "fetch").mockRejectedValue(Error("unexpected read"))
    .mockResolvedValueOnce(delta("base")).mockResolvedValueOnce(delta("next"))
    .mockResolvedValueOnce(Response.json({ id: "mail", parentFolderId: "folder", subject: "Example",
      body: { contentType: "text", content: "No action is needed." } }));
  let enter!: (signal: AbortSignal) => void;
  let release!: () => void;
  const entered = new Promise<AbortSignal>(resolve => { enter = resolve; });
  const ready = new Promise<void>(resolve => { release = resolve; });
  const infer = vi.fn();
  const send = vi.fn();
  async function prepare(signal: AbortSignal) {
    enter(signal);
    await ready;
    signal.throwIfAborted();
  }
  const sendText = async (_text: string, signal: AbortSignal) => {
    await prepare(signal);
    send();
    return { channel: "telegram", messageId: "sent", target: { kind: "chat", id: "123" } };
  };
  const tick = () => dispatchMailAssignmentTick({}, authority, {
    service, ledger: createMailAssignmentLedger(db), listDue: async () => [assignmentId],
    resolveCurrent: createActivatedOutlookAssignmentResolver(registry, drafts, async () => ({
      assertCurrent() {}, tokenForExactBinding: async () => "fixture",
    })),
    async complete({ signal }) {
      if (stage === "model") await prepare(signal);
      infer();
      return { text: JSON.stringify({ classification: "informational", nextStep: "No action required",
        evidence: "No action is needed", deadline: null, suggestedReply: null }) };
    },
    delivery: { inspectCron: async () => "matching", observe: () => undefined, load: async () => ({ sendText }) },
  });
  expect(await tick()).toMatchObject({ ran: 1 });
  const baseline = track.mock.results[0].value;
  const pending = tick();
  const signal = await Promise.race([entered, pending.then(() => { throw Error("cycle ended before queue"); })]);
  expect(signal.aborted).toBe(false);
  let inTransaction: boolean | undefined;
  signal.addEventListener("abort", () => { inTransaction = db.isTransaction; }, { once: true });
  try {
    if (stage === "telegram") {
      const ui = createAssignmentUi(() => ({ db, inspectCron: async () => "matching", assertCurrent() {} }),
        async () => ({ personProfileId: "owner", scopes: ["operator.admin"], assertCurrent() {}, async revalidate() {} }));
      const respond = vi.fn();
      await ui.handle({ params: { action: "pause", assignmentId, epoch: 0 }, respond });
      expect(respond).toHaveBeenCalledWith(true, { ok: true });
    } else {
      expect(await retireOutlookAssignmentFromLiveTool(db, {
        async withCurrent(_, run) { return run({ ...authority, target }); },
      }, { ...target, recipient, toolName: "retire" }, assignmentId)).toBe(true);
    }
    expect(signal.aborted).toBe(true);
    expect(baseline.signal.aborted).toBe(false);
    expect(inTransaction).toBe(false);
    expect(authority.signal.aborted || service.signal.aborted).toBe(false);
  } finally {
    release();
    await pending;
  }
  expect(await pending).toMatchObject({ skipped: 1 });
  expect(infer).toHaveBeenCalledTimes(stage === "model" ? 0 : 1);
  expect(send).not.toHaveBeenCalled();
});

it.each([pauseOutlookAssignment, retireOutlookAssignment])("only cancels matching live cycles after %s commits", change => {
  using db = new DatabaseSync(":memory:");
  using other = new DatabaseSync(":memory:");
  const drafts = activate(db);
  const live = [drafts.trackWork(assignmentId), drafts.trackWork(assignmentId)];
  const released = drafts.trackWork(assignmentId);
  released.release();
  const unrelated = [drafts.trackWork("different"), activate(other).trackWork(assignmentId)];
  expect(change(db, assignmentId, "wrong", () => {})).toBe(false);
  const registry = createOutlookAdmissionRegistry(db);
  expect(() => change(db, assignmentId, binding.id, () => {
    if (!registry.borrow(assignmentId)) throw Error("lost authority");
  })).toThrow("lost authority");
  expect(registry.borrow(assignmentId)).toBeDefined();
  for (const work of live) expect(work.signal.aborted).toBe(false);
  expect(change(db, assignmentId, binding.id, () => {})).toBe(true);
  for (const work of live) expect(work.signal.aborted).toBe(true);
  for (const work of [released, ...unrelated]) expect(work.signal.aborted).toBe(false);
  for (const work of [...live, ...unrelated]) work.release();
});
