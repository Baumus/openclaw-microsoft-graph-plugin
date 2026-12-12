import { DatabaseSync } from "node:sqlite";
import { createMailAssignmentLedger } from "./mail-assignment-ledger.js";
import { processNextMailAssignment } from "./mail-assignment-process.js";
import { afterEach, expect, it, vi } from "vitest";
import { previewAuthorizedMailSample } from "./mail-assignment-sample.js";

const draft = { connectionKey: "account", folderId: "folder", folderPath: "Inbox", agentId: "agent",
  sender: "sender@example.test", subjectContains: "", assignment: "Find next action", expectedOutput: "Next step",
  recipient: "not used", delivery: "digest" as const };
const binding = () => ({ connectionKey: "account", folderId: "folder", agentId: "agent", messageId: "sample",
  signal: new AbortController().signal, assertCurrent: vi.fn(), tokenForExactBinding: vi.fn(async () => "fixture") });
const response = (address: string, content = "Please respond by Friday.") => Response.json({
  id: "sample", parentFolderId: "folder", subject: "Unexpected subject", from: { emailAddress: { address } },
  body: { contentType: "text", content },
});
const model = () => vi.fn(async () => ({ text: '{"classification":"action_required","nextStep":"Respond","deadline":"by Friday","suggestedReply":null}' }));

afterEach(() => vi.restoreAllMocks());

it("returns a private sample preview after exactly one read and one isolated completion", async () => {
  const fetch = vi.spyOn(globalThis, "fetch").mockResolvedValue(response("SENDER@example.test"));
  const complete = model();
  const result = await previewAuthorizedMailSample(draft, binding(), complete);
  expect(result).toMatchObject({ kind: "preview", selection: { selected: true },
    analysis: { classification: "action_required", deadline: "by Friday" } });
  expect(JSON.stringify(result)).not.toContain("Please respond");
  expect(fetch).toHaveBeenCalledTimes(1);
  expect(complete).toHaveBeenCalledTimes(1);
});

it("refuses a different connection, folder or agent before credential access", async () => {
  const bound = binding();
  for (const key of ["connectionKey", "folderId", "agentId"] as const) {
    expect(await previewAuthorizedMailSample({ ...draft, [key]: "other" }, bound, model())).toEqual({ kind: "binding_mismatch" });
  }
  expect(bound.tokenForExactBinding).not.toHaveBeenCalled();
});

it("does not submit filtered or truncated messages to the model", async () => {
  vi.spyOn(globalThis, "fetch").mockResolvedValueOnce(response("other@example.test"))
    .mockResolvedValueOnce(response("sender@example.test", "x".repeat(24_001)));
  const complete = model();
  expect(await previewAuthorizedMailSample(draft, binding(), complete))
    .toMatchObject({ kind: "not_selected", selection: { senderMatches: false } });
  expect(await previewAuthorizedMailSample(draft, binding(), complete)).toEqual({ kind: "sample_too_large" });
  expect(complete).not.toHaveBeenCalled();
});

it("processes a claimed candidate once and records the result without sending it", async () => {
  using db = new DatabaseSync(":memory:");
  const ledger = createMailAssignmentLedger(db);
  ledger.initialize("assignment");
  ledger.commitRound("assignment", 0, { source: "created", from: null, next: "base", entries: [] });
  ledger.commitRound("assignment", 1, {
    source: "created", from: "base", next: "next", entries: [{ kind: "present", id: "sample" }],
  });
  const fetch = vi.spyOn(globalThis, "fetch").mockResolvedValue(response("sender@example.test"));
  const complete = model();
  const bound = { ...binding(), assignmentId: "assignment" };
  expect(await processNextMailAssignment(ledger, draft, bound, complete)).toEqual({ kind: "processed" });
  expect(await processNextMailAssignment(ledger, draft, bound, complete)).toEqual({ kind: "empty" });
  expect(db.prepare("SELECT COUNT(*) AS count FROM assignment_result").get()?.count).toBe(1);
  expect(fetch).toHaveBeenCalledTimes(1);
  expect(complete).toHaveBeenCalledTimes(1);
});
