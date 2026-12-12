import { afterEach, expect, it, vi } from "vitest";
import { collectMailAssignmentDeltaRound } from "./mail-delta.js";

const path = "/me/mailFolders/synthetic/messages/delta";
const graph = "https://graph.microsoft.com/v1.0";
const checkpoint = path + "?$deltatoken=previous";
const next = path + "?$skiptoken=page2";
const end = path + "?$deltatoken=next";
const signal = () => new AbortController().signal;
const page = (linkType: "nextLink" | "deltaLink", link: string) =>
  Response.json({ value: [{ id: "synthetic-mail", isRead: true, body: "not kept" }], ["@odata." + linkType]: graph + link });

afterEach(() => vi.restoreAllMocks());

it("returns only a complete round and excludes initial folder contents", async () => {
  const fetch = vi.spyOn(globalThis, "fetch")
    .mockResolvedValueOnce(page("nextLink", next)).mockResolvedValueOnce(page("deltaLink", end))
    .mockResolvedValueOnce(page("deltaLink", end));
  const assertCurrent = vi.fn();
  expect(await collectMailAssignmentDeltaRound("synthetic", null, "fixture", signal(), assertCurrent))
    .toEqual({ source: "created", from: null, next: end, entries: [] });
  expect(String(fetch.mock.calls[0][0])).toContain("changeType=created");
  expect(assertCurrent).toHaveBeenCalledTimes(6);
  expect(await collectMailAssignmentDeltaRound("synthetic", checkpoint, "fixture", signal(), assertCurrent))
    .toEqual({ source: "created", from: checkpoint, next: end, entries: [{ id: "synthetic-mail", kind: "present" }] });
});

it("rejects foreign folder cursors before any request", async () => {
  const fetch = vi.spyOn(globalThis, "fetch");
  await expect(collectMailAssignmentDeltaRound("other", checkpoint, "fixture", signal(), vi.fn()))
    .rejects.toThrow("invalid_provider_response");
  expect(fetch).not.toHaveBeenCalled();
});

it("discards a partial round if authority changes during a request", async () => {
  let allowed = true;
  const fetch = vi.spyOn(globalThis, "fetch").mockImplementation(async () => {
    allowed = false;
    return page("nextLink", next);
  });
  await expect(collectMailAssignmentDeltaRound("synthetic", checkpoint, "fixture", signal(), () => {
    if (!allowed) throw new Error("revoked");
  })).rejects.toThrow("revoked");
  expect(fetch).toHaveBeenCalledTimes(1);
});

it("distinguishes expired state from an empty successful round", async () => {
  vi.spyOn(globalThis, "fetch").mockResolvedValue(new Response(null, { status: 410 }));
  await expect(collectMailAssignmentDeltaRound("synthetic", checkpoint, "fixture", signal(), vi.fn()))
    .rejects.toThrow("invalid_delta_state");
});

it("does not retry a later page after revocation or return the partial round", async () => {
  let allowed = true;
  const fetch = vi.spyOn(globalThis, "fetch")
    .mockResolvedValueOnce(page("nextLink", next))
    .mockImplementationOnce(async () => {
      allowed = false;
      return new Response(null, { status: 503, headers: { "retry-after": "0" } });
    });
  await expect(collectMailAssignmentDeltaRound("synthetic", checkpoint, "fixture", signal(), () => {
    if (!allowed) throw Error("revoked");
  })).rejects.toThrow("revoked");
  expect(fetch.mock.calls.map(([url]) => String(url))).toEqual([graph + checkpoint, graph + next]);
});
