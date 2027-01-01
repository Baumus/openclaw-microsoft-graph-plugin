import { expect, it } from "vitest";
import { assertExportChangeKey } from "./message-export-key.js";

it.each([undefined, null, 1, "", " \t", "x".repeat(1025)])("rejects invalid MIME export key %#", key => {
  expect(() => assertExportChangeKey(key)).toThrow("invalid_change_key");
});

it("accepts a nonblank opaque export key at the limit", () => {
  expect(() => assertExportChangeKey(" " + "x".repeat(1023))).not.toThrow();
});
