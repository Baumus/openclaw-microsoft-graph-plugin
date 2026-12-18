import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { setTimeout as delay } from "node:timers/promises";

export const seed = "graph-251-model-free-v1";
export const digest = value => createHash("sha256").update(value).digest("hex");
const itemPath = (drive, id) => "/v1.0/drives/" + drive + "/items/" + id;

export function corpus(input) {
  const cases = [], routes = new Map(), feeds = new Map(), files = new Map();
  const listings = new Map();
  const stamp = { eTag: "v1", lastModifiedDateTime: "2026-03-01T00:00:00Z" };
  const binding = { path: "Links/Shared", alias_drive_id: "A", alias_item_id: "edge", drive_id: "B", item_id: "b" };
  function root(drive, id, name) {
    const row = { ...stamp, id, name, folder: {}, parentReference: { driveId: drive, id: "parent" } };
    routes.set(itemPath(drive, id), row);
    listings.set(itemPath(drive, id) + "/children", []);
    feeds.set(itemPath(drive, id) + "/delta", []);
    return row;
  }
  const a = root("A", "a", "Documents"), b = root("B", "b", "Library");
  function add(parent, id, name, facets) {
    const driveId = parent.parentReference.driveId;
    const row = { ...stamp, id, name, ...facets, parentReference: { driveId, id: parent.id } };
    const path = itemPath(driveId, parent.id) + ":/" + name + ":";
    assert(!routes.has(path), "fixture collision");
    routes.set(path, row);
    listings.get(itemPath(driveId, parent.id) + "/children").push(row);
    if (row.folder && !row.remoteItem) listings.set(itemPath(driveId, id) + "/children", []);
    feeds.get(itemPath(driveId, driveId.toLowerCase()) + "/delta").push(row);
    return row;
  }
  add(add(a, "links", "Links", { folder: {} }), "edge", "Shared", { folder: {}, remoteItem: b });
  const folders = new Map();
  function file(id, folder, name, nested = false) {
    const base = nested ? b : a;
    const key = base.id + "/" + folder;
    if (!folders.has(key)) folders.set(key, add(base, "dir" + folders.size, folder, { folder: {} }));
    const item = add(folders.get(key), id, name, { file: {} });
    files.set(id, { item, path: (nested ? "Links/Shared/" : "") + folder + "/" + name });
    return id;
  }
  for (const [i, { id, query, variants = [], folder, name, slice }] of input.entries()) {
    const nested = /shortcut|nested/i.test(slice) || i % 20 === 0;
    const target = file("t" + i, folder, name, nested);
    cases.push({ id, query, variants, kind: "semantic", targets: [target] });
  }
  // Sibling administrative records share topical words but not the requested artifact.
  for (const [i, { folder, name, slice }] of input.entries()) {
    const topic = name.split(/[ _.,-]/)[0];
    const nested = /shortcut|nested/i.test(slice) || i % 20 === 0;
    file("log" + i, folder, topic + " - Druckerwarteschlange " + i + ".csv", nested);
    file("cost" + i, folder, "Courier receipt " + i + ".pdf", nested);
  }
  const stress = file("doc-9999", "Shelf49", "Readiness.xlsx");
  const remote = file("remote", "Cabinet", "QZ-472.pdf", true);
  const pair = ["North", "South"].map((side, i) => file("pair" + i, side, "Notes.pdf"));
  cases.push(
    { id: "ctl-stress", kind: "stress", query: "launch checklist", targets: [stress] },
    { id: "ctl-direct", kind: "exact", query: "Readiness.xlsx", targets: [stress] },
    { id: "ctl-nested", kind: "exact", query: "QZ-472.pdf", targets: [remote] },
    { id: "ctl-ambiguous", kind: "ambiguous", query: "Notes.pdf", targets: pair },
    { id: "ctl-absent", kind: "no-answer", query: "ZXQ999 lunar rover calibration", targets: [] },
    { id: "ctl-denied", kind: "denied", query: "QZ-472.pdf", targets: [] },
  );
  const recurring = ["Minutes", "Checklist", "Plan", "Protokoll", "Budget", "Report", "Tabelle", "Übersicht"];
  for (let i = 0; files.size < 10_000; i++) {
    const shelf = Math.floor(i / 200);
    const name = i % 200 < 80
      ? recurring[i % recurring.length] + "-" + (2017 + Math.floor(i % 200 / recurring.length)) + ".pdf"
      : "Archive-" + i + ".txt";
    file("doc-" + i, "Shelf" + shelf, name);
  }
  assert.equal(files.size, 10_000);
  assert.equal(new Set([...files.values()].map(f => f.path.toLowerCase())).size, files.size);
  assert.equal(new Set(cases.map(c => c.id)).size, cases.length);
  const sha256 = digest(JSON.stringify([seed, [...feeds], cases]));
  return { cases, binding, files, sha256, async graph(url, row) {
    const path = decodeURIComponent(url.pathname);
    if (row) {
      row.trips++;
      row.subrequests++;
      const jitter = parseInt(digest([seed, row.id, row.trips].join(":")).slice(0, 4), 16) % 81;
      await delay(({ warm20: 20, warm100: 100, jitter: 10 + jitter })[row.profile] ?? 50);
      if (row.profile === "failure" && row.trips >= 2) {
        row.status = "partial_failure";
        return Response.json({}, { status: 403 });
      }
    }
    if (feeds.has(path)) {
      if (row) row.syncs++;
      return Response.json({ value: url.searchParams.has("token") ? [] : feeds.get(path),
        "@odata.deltaLink": url.origin + path + "?token=done" });
    }
    // A degraded live traversal must see the same direct children as the feed.
    // Listing a file does not count as a successful individual verification.
    if (listings.has(path)) {
      const items = listings.get(path);
      const top = Number(url.searchParams.get("$top") ?? 100);
      const offset = Number(url.searchParams.get("$skiptoken") ?? 0);
      if (!Number.isSafeInteger(top) || top < 1 || top > 1000 ||
          !Number.isSafeInteger(offset) || offset < 0 || offset > items.length)
        return Response.json({}, { status: 400 });
      const end = offset + top;
      const next = new URL(url);
      next.searchParams.set("$skiptoken", String(end));
      return Response.json({ value: items.slice(offset, end),
        ...(end < items.length ? { "@odata.nextLink": next.href } : {}) });
    }
    const result = routes.get(path);
    if (!result) return;
    if (row && result.file && !row.verified.includes(result.id)) row.verified.push(result.id);
    return Response.json(result);
  } };
}
