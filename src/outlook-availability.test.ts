import { expect, it } from "vitest";
import { guestCoverage, rankSlots, schedulingWindow } from "./outlook-availability.js";
const window = schedulingWindow("2026-01-01T10:00:00Z", "2026-01-01T11:00:00Z", 30);
const source = (status: string, optional = false) => ({ incomplete: false, optional, entries: [{ status, start: window.from, end: window.from + 900000 }] });
it("prioritizes incomplete required coverage over tentative, but never over a hard conflict", () => {
  const unknown = guestCoverage([], "guest", false, window);
  expect(rankSlots(window, [unknown, source("tentative")]).options[0].status).toBe("unchecked");
  expect(rankSlots(window, [unknown, source("oof")]).excluded).toBe(1);
  expect(rankSlots(window, [source("workingElsewhere")], true).excluded).toBe(1);
  expect(rankSlots(window, [source("busy")]).options[0].startDateTime).toContain("10:15");
  expect(rankSlots({ ...window, buffer: 5 }, [source("busy")]).excluded).toBe(2);
});
it("ranks preference before optional attendance, not before required coverage", () => {
  const preferred = [new Date(window.from).toISOString()];
  expect(rankSlots(window, [source("busy", true)]).options[0].optionalConflicts).toBe(0);
  expect(rankSlots(window, [source("busy", true)], false, preferred).options[0].preferred).toBe(true);
  expect(rankSlots(window, [source("tentative")], false, preferred).options[0].preferred).toBe(false);
});
it("checks schedule identity, interval size and contradictory detail", () => {
  const row = { scheduleId: "Guest", availabilityView: "000000000000", scheduleItems: [] };
  for (const rows of [[row, row], [{ ...row, availabilityView: "00" }], [{ ...row, scheduleId: "another" }]])
    expect(guestCoverage(rows, "guest", false, window).incomplete).toBe(true);
  expect(guestCoverage([row], "guest", false, window).incomplete).toBe(false);
  const mismatch = guestCoverage([{ ...row, availabilityView: "111111111111" }], "guest", false, window);
  expect(rankSlots(window, [mismatch]).options[0].status).toBe("unchecked");
});
