const minute = 60_000;
const iso = (ms: number) => new Date(ms).toISOString();
type Interval = { start: number; end: number; status: string };
export type Coverage = { entries: Interval[]; incomplete: boolean; optional?: boolean };

export function schedulingWindow(start: string, end: string, duration: number, buffer = 0) {
  // Explicit instants avoid silently choosing a side of a DST fold.
  const instant = (s: string) => /(?:Z|[+-]\d\d:\d\d)$/.test(s) ? Date.parse(s) : NaN;
  const from = instant(start), until = instant(end);
  if (!Number.isInteger(duration) || duration < 5 || duration > 1440 || duration % 5 ||
      !Number.isInteger(buffer) || buffer < 0 || buffer > 120 || buffer % 5 ||
      !Number.isFinite(until - from) || until - from < duration * minute || until - from > 7 * 86400000 ||
      from % minute || until % minute) throw Error("invalid_calendar_window");
  return { from, until, duration, buffer, start: from - buffer * minute, end: until + buffer * minute };
}
type Window = ReturnType<typeof schedulingWindow>;

export function calendarCoverage(items: any[], incomplete: boolean): Coverage {
  const entries: Interval[] = [];
  const utc = (value: any) => value?.timeZone === "UTC" && typeof value.dateTime === "string"
    ? Date.parse(value.dateTime.replace(/Z?$/, "Z")) : NaN;
  for (const item of items) {
    if (item?.isCancelled === true) continue;
    const status = item?.showAs ?? item?.status;
    const start = utc(item?.start), end = utc(item?.end);
    if (!(end > start)) { incomplete = true; continue; }
    entries.push({ start, end, status });
  }
  return { entries, incomplete };
}

export function guestCoverage(rows: any[], address: string, optional: boolean, window: Window): Coverage {
  const matches = rows.filter(row => typeof row?.scheduleId === "string" && row.scheduleId.toLowerCase() === address.toLowerCase());
  const row = matches[0], view = row?.availabilityView;
  const step = 5 * minute;
  if (matches.length !== 1 || row.error || !Array.isArray(row.scheduleItems) || typeof view !== "string" ||
      view.length !== Math.ceil((window.end - window.start) / step) || !/^[01234]+$/.test(view))
    return { entries: [], optional, incomplete: true };
  const coverage = calendarCoverage(row.scheduleItems, false);
  const codes: Record<string, string> = { free: "0", workingElsewhere: "0", tentative: "1", busy: "2", oof: "3" };
  // Compare exact intervals to the merged view; never infer free from a gap.
  const merged = Array(view.length).fill("0");
  for (const entry of coverage.entries) {
    const code = codes[entry.status];
    if (!code) continue;
    const first = Math.max(0, Math.floor((entry.start - window.start) / step));
    const last = Math.min(view.length, Math.ceil((entry.end - window.start) / step));
    for (let i = first; i < last; i++) if (code > merged[i]) merged[i] = code;
  }
  for (let i = 0; i < view.length; i++) {
    if (view[i] === merged[i]) continue;
    const start = window.start + i * step;
    coverage.entries.push({ start, end: start + step, status: view[i] === "2" || view[i] === "3" ? "busy" : "unknown" });
  }
  return { ...coverage, optional };
}

export function rankSlots(window: Window, sources: Coverage[], onsite = false, preferences: string[] = []) {
  const preferred = new Set(preferences.map(value => Date.parse(value)));
  const options = [];
  let excluded = 0;
  for (let from = window.from; from + window.duration * minute <= window.until; from += 15 * minute) {
    const until = from + window.duration * minute;
    let blocked = false, tentative = false, unchecked = !sources.length, optionalConflicts = 0;
    for (const source of sources) {
      let missing = source.incomplete, soft = false, hard = false;
      for (const event of source.entries) {
        if (event.start >= until + window.buffer * minute || event.end <= from - window.buffer * minute) continue;
        switch (event.status) {
          case "busy": case "oof": hard = true; break;
          case "workingElsewhere": hard ||= onsite; break;
          case "tentative": soft = true; break;
          case "free": break;
          default: missing = true;
        }
      }
      if (source.optional) optionalConflicts += Number(hard || soft || missing);
      else { blocked ||= hard; tentative ||= soft; unchecked ||= missing; }
    }
    if (blocked) { excluded++; continue; }
    const status = unchecked ? "unchecked" : tentative ? "tentative" : "available";
    options.push({ startDateTime: iso(from), endDateTime: iso(until), status, preferred: preferred.has(from), optionalConflicts });
  }
  const order = ["available", "tentative", "unchecked"];
  options.sort((a, b) => order.indexOf(a.status) - order.indexOf(b.status) || Number(b.preferred) - Number(a.preferred)
    || a.optionalConflicts - b.optionalConflicts || a.startDateTime.localeCompare(b.startDateTime));
  return { options: options.slice(0, 3), excluded, reserved: false };
}

// Advisory only: never expose the underlying event or guest identity.
export function organizerWarnings(window: Window, sources: Coverage[]) {
  const warnings = [];
  for (const source of sources) {
    if (source.optional) continue;
    let unknown = source.incomplete;
    for (const item of source.entries) {
      const start = Math.max(window.from, item.start), end = Math.min(window.until, item.end);
      if (end <= start || item.status === "free" || item.status === "workingElsewhere") continue;
      if (!["busy", "oof", "tentative"].includes(item.status)) { unknown = true; continue; }
      warnings.push({ code: "calendar_overlap", role: "organizer", start: iso(start), end: iso(end) });
    }
    if (unknown) warnings.push({ code: "availability_unknown", role: "organizer" });
  }
  return warnings;
}
