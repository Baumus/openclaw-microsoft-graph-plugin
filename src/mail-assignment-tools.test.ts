import { DatabaseSync } from "node:sqlite";
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { expect, it, vi } from "vitest";
import { createAssignmentInboundRoutes } from "./mail-assignment-delivery.js";
import { createAssignmentTools } from "./mail-assignment-tools.js";
import { createOutlookAdmissionRegistry } from "./mail-assignment-admission.js";
import { createMailAssignmentLedger } from "./mail-assignment-ledger.js";
import { createActivatedOutlookDraftStore, pauseOutlookAssignment, retireOutlookAssignment } from "./mail-assignment-activation.js";

it("requires a native decision and identical private chat, persists the route, and drops results on retirement", async () => {
  const dir = mkdtempSync(join(tmpdir(), "assignment-review-"));
  const file = join(dir, "db");
  const fetch = vi.spyOn(globalThis, "fetch").mockImplementation(async url =>
    Response.json(String(url).includes("msgfolderroot") ? { id: "root" } : String(url).includes("/messages/") ?
      { id: "sample", parentFolderId: "folder", subject: "News", body: { contentType: "text", content: "Update. No action needed." } }
      : { id: "folder", displayName: "Inbox", parentFolderId: "root" }));
  const sendText = vi.fn(async () => ({ channel: "telegram", messageId: "test", target: { kind: "chat", id: "123" } }));
  const complete = vi.fn(async () => ({ text: JSON.stringify({ classification: "informational", nextStep: "No action required",
    evidence: "No action needed", deadline: null, suggestedReply: null }) }));
  const target = { agentId: "main", sessionId: "session", sessionKey: "chat" };
  const routes = createAssignmentInboundRoutes();
  function inbound(toolName: string, toolCallId: string) {
    const turn = { ...target, runId: "run-" + toolCallId };
    const event = { toolName, toolCallId, runId: turn.runId };
    routes.capture(event, { ...turn, ...event, trigger: "user", channelId: "telegram:123",
      requester: { senderIsOwner: true, channel: "telegram", accountId: "work", senderId: "123" } });
    return routes.take({ ...turn, senderIsOwner: true, requesterSenderId: "123", agentAccountId: "work",
      messageChannel: "telegram", deliveryContext: { channel: "telegram", accountId: "work", to: "telegram:123" } },
      toolName, toolCallId);
  }
  const ctx = inbound("outlook_assignment_review", "one");
  const signal = new AbortController().signal;
  const guard = () => signal.throwIfAborted();
  const invocation = { ...target, callId: "one" };
  const stage = vi.fn(async () => "matching" as const);
  let id: string;
  try {
    {
      using db = new DatabaseSync(file);
      let ownerSetup: true | undefined;
      const tools = createAssignmentTools({
        db, complete, assertCurrent: guard,
        policy: async () => ({ assertCurrent: guard, tokenForExactBinding: async () => "fixture" }),
        standingPolicy: () => ({ model: "fixture/test", policy: "test", ownerSetup }),
        host: { async withCurrent(_, run) { return run({ target, signal, assertCurrent: guard }); } },
        cron: { inspect: async () => stage.mock.calls.length ? "matching" : "not_configured", stage, start: vi.fn(), stop: vi.fn(), id: "cron" },
        delivery: { inspectCron: vi.fn(), observe: () => undefined, load: async () => ({ sendText }) },
      });
      const input = { connectionKey: "named:work", folderId: "folder",
        delivery: "digest" as const, assignment: "Find deadlines", expectedOutput: "Next step" };
      const preview = await tools.review(input, invocation, ctx, guard, signal);
      expect(preview.monitoring).toBe(false);
      const params = { reviewId: preview.reviewId };
      await expect(tools.activate(params, invocation, ctx, guard, signal)).rejects.toThrow("approval_required");
      const beforeDenial = fetch.mock.calls.length;
      const denied = tools.before(params, invocation).requireApproval;
      expect(denied.description).toContain(preview.setup);
      expect(denied.description).toContain("existing permissions");
      denied.onResolution("deny");
      await expect(tools.activate(params, invocation, ctx, guard, signal)).rejects.toThrow("approval_required");
      expect(fetch).toHaveBeenCalledTimes(beforeDenial);
      expect(stage).not.toHaveBeenCalled();
      expect(sendText).not.toHaveBeenCalled();
      expect(complete).not.toHaveBeenCalled();
      expect(db.prepare("SELECT name FROM sqlite_master WHERE type='table'").all()).toEqual([]);
      const sample = { ...params, messageId: "sample" };
      const sampleCall = { ...invocation, callId: "sample" };
      const sampleApproval = tools.before(sample, sampleCall, "outlook_assignment_sample").requireApproval;
      expect(sampleApproval.description).toContain("Model: fixture/test");
      sampleApproval.onResolution("allow-once");
      await expect(tools.test("outlook_assignment_notify", params, sampleCall, ctx, guard, signal)).rejects.toThrow("approval_required");
      await expect(tools.test("outlook_assignment_sample", { ...sample, messageId: "other" }, sampleCall, ctx, guard, signal))
        .rejects.toThrow("approval_required");
      expect(await tools.test("outlook_assignment_sample", sample, sampleCall, ctx, guard, signal))
        .toMatchObject({ kind: "preview", selection: { selected: true }, analysis: { classification: "informational" } });
      expect(sendText).not.toHaveBeenCalled();
      expect(new Headers(fetch.mock.calls.at(-1)?.[1]?.headers).get("prefer")).not.toContain("ImmutableId");
      const notify = { ...invocation, callId: "notify" };
      tools.before(params, notify, "outlook_assignment_notify").requireApproval.onResolution("allow-once");
      const reads = fetch.mock.calls.length;
      expect(await tools.test("outlook_assignment_notify", params, notify, ctx, guard, signal))
        .toEqual({ synthetic: true, confirmed: true });
      expect(fetch).toHaveBeenCalledTimes(reads);
      expect(complete).toHaveBeenCalledExactlyOnceWith(expect.objectContaining({ agentId: "main", model: "fixture/test" }));
      expect(sendText).toHaveBeenCalledExactlyOnceWith(expect.stringContaining("synthetic"), expect.any(AbortSignal));
      await expect(tools.test("outlook_assignment_notify", params, notify, ctx, guard, signal)).rejects.toThrow("approval_required");
      const approval = tools.before(params, invocation).requireApproval;
      expect(approval.description).toContain("Telegram DM 123 via work");
      expect(approval.description).toContain("Until revoked");
      expect(approval.description).toContain("hourly digest");
      expect(approval.description).toContain("named:work · Microsoft mailbox");
      expect(approval.description).toContain("Folder: Inbox");
      expect(approval.description).toContain("outlook_assignment_revoke");
      expect(preview.duration).toContain("Until revoked");
      approval.onResolution("allow-once");
      await expect(tools.activate(params, invocation, { ...ctx, requesterProfile: { id: "other" } }, guard, signal))
        .rejects.toThrow("destination_changed");
      expect(stage).not.toHaveBeenCalled();
      expect(() => tools.before(params, invocation)).toThrow("review_unavailable");
      invocation.callId = "two";
      ownerSetup = true;
      const freshPreview = await tools.review(input, invocation, ctx, guard, signal);
      expect(freshPreview.setup).toContain("setup and ongoing work");
      const fresh = { reviewId: freshPreview.reviewId };
      const concurrent = { ...invocation, callId: "concurrent" };
      const ownerApproval = tools.before(fresh, invocation).requireApproval;
      expect(ownerApproval.description).toContain(freshPreview.setup);
      expect(ownerApproval.description).toContain("every detected addition");
      expect(() => tools.before(fresh, concurrent)).toThrow("approval_unavailable");
      ownerApproval.onResolution("allow-once");
      expect(() => tools.before(fresh, concurrent)).toThrow("approval_unavailable");
      const first = tools.activate(fresh, invocation, inbound("outlook_assignment_activate", invocation.callId), guard, signal);
      await expect(tools.activate(fresh, concurrent, ctx, guard, signal)).rejects.toThrow("review_unavailable");
      const result = await first;
      expect(() => tools.before(fresh, concurrent)).toThrow("review_unavailable");
      await expect(tools.activate(fresh, invocation, ctx, guard, signal)).rejects.toThrow("review_unavailable");
      expect(result.monitoring).toBe("initializing");
      expect(stage).toHaveBeenCalledExactlyOnceWith(expect.objectContaining({ activate: true, intervalMs: 300_000 }));
      id = result.assignmentId;
      const registry = createOutlookAdmissionRegistry(db);
      const admission = registry.borrow(id)!.binding.id;
      const drafts = createActivatedOutlookDraftStore(db);
      const correction = { assignmentId: id, delivery: "prompt" as const };
      await expect(tools.revise(correction, invocation, ctx, guard, signal)).rejects.toThrow("pause_required");
      expect(pauseOutlookAssignment(db, id, admission, guard)).toBe(true);
      const edit = await tools.revise(correction, invocation, ctx, guard, signal);
      expect(drafts.read(id, admission)?.delivery).toBe("digest");
      const apply = { reviewId: edit.reviewId };
      const stale = { reviewId: (await tools.revise(correction, invocation, ctx, guard, signal)).reviewId };
      invocation.callId = "edit";
      const confirm = tools.before(apply, invocation).requireApproval;
      expect(confirm.description).toContain(id);
      confirm.onResolution("allow-once");
      expect((await tools.activate(apply, invocation, ctx, guard, signal)).assignmentId).toBe(id);
      expect(drafts.read(id, admission)?.delivery).toBe("prompt");
      expect(registry.borrow(id)?.binding.standing?.duration).toBe("until-revoked");
      expect(pauseOutlookAssignment(db, id, admission, guard)).toBe(true);
      invocation.callId = "stale";
      expect(() => tools.before(apply, invocation)).toThrow("review_unavailable");
      tools.before(stale, invocation).requireApproval.onResolution("allow-once");
      await expect(tools.activate(stale, invocation, ctx, guard, signal)).rejects.toThrow("edit_stale");
      const resume = await tools.revise({ assignmentId: id }, invocation, ctx, guard, signal);
      invocation.callId = "resume";
      const unchanged = { reviewId: resume.reviewId };
      tools.before(unchanged, invocation).requireApproval.onResolution("allow-once");
      await tools.activate(unchanged, invocation, ctx, guard, signal);
    }
    using reopened = new DatabaseSync(file);
    const saved = createOutlookAdmissionRegistry(reopened).borrow(id)!;
    expect(saved.binding.recipient).toEqual({ channel: "telegram", accountId: "work", senderId: "123", chatId: "123" });
    const ledger = createMailAssignmentLedger(reopened);
    ledger.commitRound(id, ledger.read(id)!.revision, { source: "created", from: null, next: "baseline", entries: [] });
    ledger.commitRound(id, ledger.read(id)!.revision, { source: "created", from: "baseline", next: "new", entries: [{ kind: "present", id: "msg" }] });
    ledger.recordAnalysis(id, "msg", ledger.claimNext(id)!.claim, "synthetic");
    expect(retireOutlookAssignment(reopened, id, saved.binding.id, guard)).toBe(true);
    expect(ledger.pending(id, false)).toEqual([]);
    expect(ledger.health(id)?.processed).toBe(1);
    expect(createActivatedOutlookDraftStore(reopened).read(id, saved.binding.id)).toBeUndefined();
    expect(reopened.prepare("SELECT binding FROM assignment_admission").get()?.binding).toBe("{}");
    expect(reopened.prepare("SELECT message_id FROM assignment_processing").get()?.message_id).not.toBe("msg");
    expect(ledger.read(id)?.sync.kind).toBe("baseline");
  } finally { fetch.mockRestore(); rmSync(dir, { recursive: true, force: true }); }
});