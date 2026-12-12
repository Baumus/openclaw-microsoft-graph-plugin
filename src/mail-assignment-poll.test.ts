import { DatabaseSync } from "node:sqlite";
import { afterEach, expect, it, vi } from "vitest";
import { createMailAssignmentLedger } from "./mail-assignment-ledger.js";
import { pollMailAssignment } from "./mail-assignment-poll.js";

const endpoint = "https://graph.microsoft.com/v1.0/me/mailFolders/folder/messages/delta";
const page = (cursor: string, id = "synthetic-mail") =>
  Response.json({ value: [{ id }], "@odata.deltaLink": endpoint + "?$deltatoken=" + cursor });
const context = () => ({
  assignmentId: "test", folderId: "folder", signal: new AbortController().signal,
  assertCurrent: vi.fn(), tokenForExactBinding: vi.fn(async () => "fixture-token"),
});

afterEach(() => vi.restoreAllMocks());

it("retains pending results on interruption but discards them on a Graph denial", async () => {
  using db = new DatabaseSync(":memory:");
  const ledger = createMailAssignmentLedger(db);
  ledger.initialize("test");
  const fetch = vi.spyOn(globalThis, "fetch").mockResolvedValueOnce(page("base")).mockResolvedValueOnce(page("next"))
    .mockImplementation(async () => new Response(null, { status: 503 }));
  const auth = context();
  await pollMailAssignment(ledger, auth);
  await pollMailAssignment(ledger, auth);
  const claim = ledger.claimNext("test")!;
  ledger.recordAnalysis("test", claim.messageId, claim.claim, "synthetic");
  await pollMailAssignment(ledger, auth);
  expect(ledger.pending("test", false)).toHaveLength(1);
  fetch.mockImplementation(async () => new Response(null, { status: 403 }));
  await pollMailAssignment(ledger, auth);
  expect(ledger.pending("test", false)).toHaveLength(0);
  expect(ledger.health("test")).toMatchObject({ processed: 1, delivered: 0, checkInterrupted: true });
});

it("connects baseline, detection, replay, cursor loss, and rebaseline without exposing identifiers", async () => {
  using db = new DatabaseSync(":memory:");
  const ledger = createMailAssignmentLedger(db);
  ledger.initialize("test");
  const fetch = vi.spyOn(globalThis, "fetch")
    .mockResolvedValueOnce(page("initial"))
    .mockResolvedValueOnce(page("second", "moved-in"))
    .mockResolvedValueOnce(page("third", "moved-in"))
    .mockResolvedValueOnce(new Response(null, { status: 410 }))
    .mockResolvedValueOnce(page("replacement"));
  const auth = context();
  expect(await pollMailAssignment(ledger, auth))
    .toEqual({ kind: "committed", detectedCount: 0, baselineEstablished: true, possibleGap: false });
  expect(await pollMailAssignment(ledger, auth)).toMatchObject({ detectedCount: 1 });
  expect(await pollMailAssignment(ledger, auth)).toMatchObject({ detectedCount: 0 });
  expect(await pollMailAssignment(ledger, auth)).toEqual({ kind: "rebaseline_required" });
  expect(String(fetch.mock.calls[1][0])).toContain("deltatoken=initial");
  expect(await pollMailAssignment(ledger, auth))
    .toEqual({ kind: "committed", detectedCount: 0, baselineEstablished: true, possibleGap: true });
});

it("does not commit even an expired cursor when the current borrow closes during the request", async () => {
  using db = new DatabaseSync(":memory:");
  const ledger = createMailAssignmentLedger(db);
  ledger.initialize("test");
  const auth = context();
  const fetch = vi.spyOn(globalThis, "fetch").mockResolvedValueOnce(page("initial"));
  await pollMailAssignment(ledger, auth);
  const before = ledger.read("test");
  fetch.mockImplementationOnce(async () => {
    auth.assertCurrent.mockImplementation(() => { throw new Error("authority_revoked"); });
    return new Response(null, { status: 410 });
  });
  await expect(pollMailAssignment(ledger, auth)).rejects.toThrow("authority_revoked");
  expect(ledger.read("test")).toEqual(before);
});

it("does not start a provider request after authority closes during credential acquisition", async () => {
  using db = new DatabaseSync(":memory:");
  const ledger = createMailAssignmentLedger(db);
  ledger.initialize("test");
  const auth = context();
  auth.tokenForExactBinding.mockImplementationOnce(async () => {
    auth.assertCurrent.mockImplementation(() => { throw new Error("authority_revoked"); });
    return "fixture-token";
  });
  const fetch = vi.spyOn(globalThis, "fetch");
  await expect(pollMailAssignment(ledger, auth)).rejects.toThrow("authority_revoked");
  expect(fetch).not.toHaveBeenCalled();
});

it("reports a provider interruption without advancing the checkpoint and clears it on a successful empty check", async () => {
  using db = new DatabaseSync(":memory:");
  let now = 100;
  const ledger = createMailAssignmentLedger(db, () => now);
  ledger.initialize("test");
  const fetch = vi.spyOn(globalThis, "fetch")
    .mockResolvedValueOnce(page("initial"))
    .mockResolvedValueOnce(new Response("private provider details", { status: 403 }))
    .mockResolvedValueOnce(Response.json({ value: [], "@odata.deltaLink": endpoint + "?$deltatoken=recovered" }));
  const auth = context();
  await pollMailAssignment(ledger, auth);
  const before = ledger.read("test");
  now = 200;
  expect(await pollMailAssignment(ledger, auth)).toEqual({ kind: "check_interrupted" });
  expect(ledger.read("test")).toEqual(before);
  expect(ledger.health("test")).toMatchObject({ checkInterrupted: true, lastSuccessfulCheckMs: 100 });
  expect(await pollMailAssignment(ledger, auth)).toMatchObject({ kind: "committed", detectedCount: 0 });
  expect(String(fetch.mock.calls[2][0])).toContain("deltatoken=initial");
  expect(ledger.health("test")).toMatchObject({ checkInterrupted: false, lastSuccessfulCheckMs: 200 });
  expect(ledger.recordPollInterruption("test", before!.revision)).toBe(false);
  expect(ledger.health("test")?.checkInterrupted).toBe(false);
});
