import { expect, it } from "vitest";
import { draftReview } from "./draft-review.js";

it("bounds long native replacement reviews without hiding the digest, risk or target distinction", () => {
  const long = "A".repeat(300);
  const p = { action: "replace_attachment", messageId: long, expectedChangeKey: long, attachmentId: long,
    attachmentName: long + "\n\u202e.png", attachmentContentType: long, sourceByteSize: 157286400, sourceSha256: "f".repeat(64) };
  const display = draftReview(long, p, long);
  expect(display.length).toBeLessThanOrEqual(512);
  expect(display).toContain(p.sourceSha256);
  expect(display).toContain("Both files may remain");
  expect(display).not.toMatch(/[\n\u202e]/);
  expect(display).not.toBe(draftReview(long, { ...p, attachmentId: long + "B" + long }, long));
});
