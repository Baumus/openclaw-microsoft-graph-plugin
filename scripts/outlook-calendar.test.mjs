import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { calendarEventPayload, schedulePage } from "../src/index.ts";
import { guide } from "./outlook-fixture.mjs";

const decide = guide(readFileSync("skills/graph-outlook-workflows/SKILL.md", "utf8"));
const busy = { start: 540, end: 570, showAs: "busy" };
const guest = "pat@example.org";
const free = { scheduleId: guest, availabilityView: "0000", scheduleItems: [] };
const times = [540, 570, 600, 630];
function options({ pages = [{ items: [] }], personal, guests = [free], buffer = 0, onsite, preferred } = {}) {
  const calls = ["microsoft_graph_capabilities", "list_calendars"];
  const events = [];
  let page = 0;
  while (pages[page]) {
    calls.push("list_events");
    events.push(...pages[page].items);
    if (!pages[page].continuation) break;
    page++;
  }
  if (!personal) calls.push("get_schedule");
  const schedule = personal ? undefined : schedulePage({ value: guests }).items.find(s => s.scheduleId === guest);
  const codes = schedule?.availabilityView;
  const gaps = !pages[page] || pages[page].truncated || codes?.length !== times.length;
  const slots = times.map((start, index) => {
    const overlaps = events.filter(e => !e.isCancelled && e.showAs !== "free" &&
      e.start < start + 30 + buffer && e.end + buffer > start);
    const required = overlaps.filter(e => !e.optional);
    const code = codes?.[index];
    const status = decide("slot", {
      "required busy or out of office": required.some(e => ["busy", "oof"].includes(e.showAs)) || ["2", "3"].includes(code),
      "required on site but elsewhere": onsite && required.some(e => e.showAs === "workingElsewhere"),
      "required tentative": code === "1" || required.some(e => e.showAs === "tentative"),
      "missing, coarse or contradictory required coverage": gaps || required.some(e => e.showAs === "unknown"),
    });
    return { start, status, optionalConflict: overlaps.some(e => e.optional) };
  });
  const ranked = slots.filter(s => s.status !== "exclude").sort((a, b) =>
    Number(b.status === "available") - Number(a.status === "available") ||
    Number(b.start === preferred) - Number(a.start === preferred) ||
    Number(a.optionalConflict) - Number(b.optionalConflict) || a.start - b.start);
  return { calls, slots, visible: ranked.length ? ranked.slice(0, 3) : "Try a wider window?" };
}

it("6. marks personal, missing guest, coarse interval and unfinished pages unchecked", () => {
  for (const fixture of [{ personal: true }, { guests: [] }, { guests: [{ ...free, availabilityView: "00" }] },
    { pages: [{ items: [], continuation: "next" }] }]) {
    const { visible, calls } = options(fixture);
    expect(visible.map(slot => slot.status)).toEqual(["unchecked", "unchecked", "unchecked"]);
    expect(calls.includes("get_schedule")).toBe(!fixture.personal);
  }
});
it("6. uses a later-page moved occurrence, not its cancelled original", () => {
  const result = options({ pages: [
    { items: [{ ...busy, isCancelled: true }], continuation: "next" },
    { items: [{ ...busy, type: "exception", start: 570, end: 600 }] },
  ] });
  expect(result.calls).toEqual(["microsoft_graph_capabilities", "list_calendars", "list_events", "list_events", "get_schedule"]);
  expect(result.visible.map(s => s.start)).toEqual([540, 600, 630]);
});
it("7. separates tentative, absent, elsewhere, adjacent, buffered and optional conflicts", () => {
  const one = (event, settings) => options({ pages: [{ items: [event] }], ...settings });
  expect(one({ ...busy, showAs: "tentative" }).slots[0].status).toBe("tentative");
  expect(one({ ...busy, showAs: "tentative" }, { guests: [] }).slots[0].status).toBe("unchecked");
  expect(one({ ...busy, showAs: "workingElsewhere" }, { onsite: true }).slots[0].status).toBe("exclude");
  expect(one({ ...busy, showAs: "free", isAllDay: true }).slots[0].status).toBe("available");
  expect(one({ ...busy, showAs: "oof", isAllDay: true, end: 1440 }).visible).toBe("Try a wider window?");
  expect(one(busy).visible[0].start).toBe(570);
  expect(one(busy, { buffer: 5 }).visible[0].start).toBe(600);
  expect(one({ ...busy, optional: true }).visible.map(s => s.start)).toEqual([570, 600, 630]);
  expect(options({ guests: [{ ...free, availabilityView: "1230" }] }).visible.map(s => s.start)).toEqual([630, 540]);
});
it.each([["2027-03-28", []], ["2027-10-31", [0, 1]]])("7. resolves Berlin 02:30 on %s using IANA data", (date, hours) => {
  const formatter = new Intl.DateTimeFormat("de-DE", { timeZone: "Europe/Berlin", hour: "2-digit", minute: "2-digit" });
  const possible = [0, 1, 2].filter(hour => formatter.format(new Date(date + "T0" + hour + ":30:00Z")) === "02:30");
  expect(possible).toEqual(hours);
  expect(decide("book", { "ambiguous time or incomplete details": possible.length !== 1 })).toBe("clarify booking");
});

function book(prompt, refresh) {
  const events = [], calls = [];
  const selected = options().visible[1];
  const suggestion = prompt !== "Book the second" && prompt !== "Buche den zweiten";
  const fresh = suggestion ? undefined : options(refresh);
  if (fresh) calls.push(...fresh.calls);
  const action = decide("book", {
    "suggestion or no booking authority": suggestion,
    "changed on recheck": fresh?.slots.find(s => s.start === selected.start)?.status !== selected.status,
  });
  if (action !== "create") return { events, calls, message: action };
  const time = minutes => new Date(Date.UTC(2027, 0, 4, 0, minutes)).toISOString();
  const event = calendarEventPayload({ subject: "Plan", attendees: [guest],
    startDateTime: time(selected.start), endDateTime: time(selected.start + 30) });
  calls.push("approval", action);
  events.push(event);
  calls.push("get_event");
  return { events, calls, message: events[0].subject };
}
it("8. selection is not booking; a fresh conflict stops the write; unchanged books once", () => {
  expect(book("Use the second as a suggestion")).toEqual({ events: [], calls: [], message: "suggestion only, nothing reserved" });
  const changed = book("Book the second", { pages: [{ items: [{ ...busy, start: 570, end: 600 }] }] });
  expect(changed.events).toEqual([]);
  expect(changed.message).toBe("stop and refresh options");
  const saved = book("Buche den zweiten");
  expect(saved.events).toMatchObject([{ subject: "Plan", attendees: [{ emailAddress: { address: guest } }] }]);
  expect(saved.calls.slice(-4)).toEqual(["get_schedule", "approval", "create", "get_event"]);
  expect(saved.message).toBe("Plan");
});
it("10. preferences change ranking, never occupancy", () => {
  const results = [undefined, 540, 630].map(preferred => options({ pages: [{ items: [busy] }], preferred }));
  expect(results.map(r => r.visible[0].start)).toEqual([570, 570, 630]);
  for (const result of results) expect(result.slots).toEqual(results[0].slots);
});
