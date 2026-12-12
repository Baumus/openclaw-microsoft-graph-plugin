import { afterEach, expect, it, vi } from "vitest";
import { readMailAssignmentMessage } from "./mail-assignment-message.js";

const signal = new AbortController().signal;
const mail = { id: "mail", parentFolderId: "folder", subject: "Example", body: { contentType: "text", content: "Example body" }, attachments: ["ignored"] };
const read = (guard = () => {}) => readMailAssignmentMessage("folder", "mail", "synthetic", signal, guard);

afterEach(() => vi.restoreAllMocks());

it("reads only the exact folder/message and keeps only bounded plain-text inputs", async () => {
  const fetch = vi.spyOn(globalThis, "fetch").mockResolvedValue(Response.json(mail));
  expect(await read()).toEqual({ kind: "message", subject: "Example", bodyText: "Example body", sender: null, clipped: false });
  expect(String(fetch.mock.calls[0][0])).toContain("/mailFolders/folder/messages/mail?");
  expect(new Headers(fetch.mock.calls[0][1]?.headers).get("prefer")).toContain('outlook.body-content-type="text"');
});

it("discards moved or missing mail and refuses HTML", async () => {
  vi.spyOn(globalThis, "fetch")
    .mockResolvedValueOnce(Response.json({ ...mail, parentFolderId: "other" }))
    .mockResolvedValueOnce(new Response(null, { status: 404 }))
    .mockResolvedValueOnce(Response.json({ ...mail, body: { contentType: "html", content: "not plain text" } }));
  expect(await read()).toEqual({ kind: "not_in_folder" });
  expect(await read()).toEqual({ kind: "not_in_folder" });
  await expect(read()).rejects.toThrow("invalid_assignment_message");
});

it("discards a successful response after authority is revoked", async () => {
  let revoked = false;
  vi.spyOn(globalThis, "fetch").mockImplementation(async () => {
    revoked = true;
    return Response.json(mail);
  });
  await expect(read(() => { if (revoked) throw new Error("revoked"); })).rejects.toThrow("revoked");
});

it("rechecks authorization before repeating a transient Graph request", async () => {
  let revoked = false;
  const fetch = vi.spyOn(globalThis, "fetch").mockImplementation(async () => {
    revoked = true;
    return new Response(null, { status: 503, headers: { "retry-after": "0" } });
  });
  await expect(read(() => { if (revoked) throw Error("revoked"); })).rejects.toThrow("revoked");
  expect(fetch).toHaveBeenCalledOnce();
});
