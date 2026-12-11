import { expect, it } from "vitest";
import { shortcutCreateApprovalDescription, shortcutUpdateApprovalDescription } from "./index.js";

it("keeps a maximal shortcut approval within the Gateway limit without losing the filename or source digest", () => {
  const sha = "a".repeat(64);
  const target = "/drives/" + "%21".repeat(512) + "/items/" + "i".repeat(512);
  const description = shortcutUpdateApprovalDescription("r".repeat(160), "📁".repeat(400) + "/Report.xlsx", "a".repeat(128), target,
    { sourceSha256: sha, sourceByteSize: 250 * 1024 * 1024 });
  expect(description.length).toBeLessThanOrEqual(512);
  expect(Buffer.byteLength(description)).toBeLessThanOrEqual(512);
  expect(description).toContain("one-time, version-bound");
  expect(description).toContain("Connection:");
  expect(description).toContain("Report.xlsx");
  expect(description).toContain("Target: /drives/");
  expect(description).toContain(sha);
  expect(description).not.toContain("\uFFFD");
});

it.each([false, true])("keeps the legacy create approval within the Gateway limit (cached=%s)", cached => {
  const sha = "a".repeat(64);
  const target = "/drives/" + "%21".repeat(512) + "/items/" + "i".repeat(512);
  const description = shortcutCreateApprovalDescription("r".repeat(160), "📁".repeat(400) + "/Report.xlsx", "a".repeat(128), target,
    { sourceSha256: sha, sourceByteSize: 250 * 1024 * 1024 * 1024 }, cached);
  expect(Buffer.byteLength(description)).toBeLessThanOrEqual(512);
  expect(description).toContain("Create file (no overwrite)");
  expect(description).toContain("Parent folder: /drives/");
  expect(description).toContain("Report.xlsx");
  expect(description).toContain(sha);
  expect(description.includes("Allow-always")).toBe(cached);
  expect(description).not.toContain("\uFFFD");
});
