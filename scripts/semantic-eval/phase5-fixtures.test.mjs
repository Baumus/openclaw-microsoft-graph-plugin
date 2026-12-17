import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import { test } from "vitest";

// Freeze the exact bytes before retrieval. Keep assertion output free of labels.
import { splits, checkFixture, stageArchive } from "./phase5-pins.mjs";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

test("rejects changed or swapped fixtures without exposing labels", () => {
  const bytes = read("dev");
  expectMismatch("heldout", bytes);
  expectMismatch("dev", Buffer.concat([bytes, Buffer.from(" ")]));
  function expectMismatch(split, data) {
    assert.throws(() => checkFixture(split, data), /frozen fixture mismatch/);
  }
});

test("both modes use the same staged bytes even if the source changes", () => {
  const dir = mkdtempSync(join(tmpdir(), "archive-"));
  try {
    const source = join(dir, "source.tgz");
    writeFileSync(source, "original");
    const staged = stageArchive(source, dir);
    writeFileSync(source, "replacement");
    staged.verify();
    assert.equal(readFileSync(staged.path, "utf8"), "original");
    assert.throws(() => stageArchive(source, dir), { code: "EEXIST" });
    writeFileSync(staged.path, "changed");
    assert.throws(staged.verify, /staged archive changed/);
  } finally { rmSync(dir, { recursive: true, force: true }); }
});
const read = split => readFileSync(new URL("./phase5-" + split + ".json", import.meta.url));
const normalize = value => value.normalize("NFKC").toLowerCase().replace(/[^\p{L}\p{N}]/gu, "");

for (const [split, count, hash] of splits) {
  test(split + ": frozen bytes and balanced query-to-target language slices", () => {
    const data = read(split);
    assert.equal(createHash("sha256").update(data).digest("hex"), hash);
    const rows = JSON.parse(data);
    assert.ok(Array.isArray(rows));
    assert.equal(rows.length, count);
    for (const language of ["de", "en", "de-en", "en-de"]) {
      for (const style of ["paraphrase", "typo", "abbreviation"]) {
        const slice = language + "-" + style;
        assert.equal(rows.filter(row => row.slice === slice).length,
          (style === "paraphrase" ? 3 : 1) * count / 20, slice);
      }
    }
  });
}

test("semantic cases: safe segments, disjoint families, queries and target basenames", () => {
  const keys = ["id", "family", "slice", "query", "folder", "name"];
  const seen = new Map(["id", "family", "query", "name"].map(key => [key, new Set()]));
  for (const [split] of splits) {
    for (const [index, row] of JSON.parse(read(split)).entries()) {
      const label = split + " row " + (index + 1);
      assert.equal(Object.keys(row).length, keys.length, label);
      for (const key of keys) {
        const value = row[key];
        assert.ok(typeof value === "string" && value.trim() === value && normalize(value), label);
        const set = seen.get(key);
        if (set) {
          assert.ok(!set.has(normalize(value)), label + ": repeated " + key);
          set.add(normalize(value));
        }
      }
      assert.ok(row.id === split + "-" + String(index + 1).padStart(3, "0"), label);
      assert.ok(/^[a-z]+(?:-[a-z]+)*$/.test(row.family), label);
      assert.ok(/^[\p{L} -]+$/u.test(row.folder), label);
      assert.ok(/^[\p{L} -]+\.(pdf|docx|xlsx|pptx)$/u.test(row.name), label);
      assert.ok(!/^(con|prn|aux|nul|links|cabinet|north|south)$/i.test(row.folder), label);
      assert.ok(!/^(con|prn|aux|nul|readiness|notes)\./i.test(row.name), label);
      assert.ok(!/\d|[\r\n]/.test(row.query), label);
      const query = normalize(row.query);
      assert.ok(query !== normalize(row.name.split(".")[0]) && query !== normalize(row.name), label);
    }
  }
});

test("live fallback lists direct children only, without granting verification or following an alias", async () => {
  const { corpus } = await import("./phase5-corpus.mjs");
  const { graph } = corpus([]);
  const row = { trips: 0, subrequests: 0, verified: [], profile: "warm20", id: "listing" };
  const get = path => graph(new URL("https://graph.microsoft.com/v1.0/drives/" + path + "/children"), row);
  const a = (await (await get("A/items/a")).json()).value;
  assert.ok(a.every(x => x.parentReference.id === "a" && !x.file));
  const b = (await (await get("B/items/b")).json()).value;
  assert.equal(b.length, 1);
  const files = (await (await get("B/items/" + b[0].id)).json()).value;
  assert.deepEqual(files.map(x => x.id), ["remote"]);
  assert.equal(await get("A/items/edge"), undefined);
  assert.equal(await get("A/items/" + b[0].id), undefined);
  assert.deepEqual(row.verified, []);
  assert.equal(row.trips, 5);
  row.profile = "failure";
  assert.equal((await get("A/items/a")).status, 403);
});

test("live children honor page limits without skipping or duplicating entries", async () => {
  const { corpus } = await import("./phase5-corpus.mjs");
  const { graph } = corpus([]);
  const start = "https://graph.microsoft.com/v1.0/drives/A/items/";
  const root = await (await graph(new URL(start + "a/children"))).json();
  const folder = root.value.find(x => x.name === "Shelf0");
  const path = start + folder.id + "/children";
  let link = path + "?$top=73";
  const ids = [];
  for (const n of [73, 73, 54]) {
    const page = await (await graph(new URL(link))).json();
    assert.equal(page.value.length, n);
    ids.push(...page.value.map(x => x.id));
    link = page["@odata.nextLink"];
  }
  assert.equal(link, undefined);
  assert.deepEqual(ids, Array.from({ length: 200 }, (_, i) => "doc-" + i));
  assert.equal((await graph(new URL(path + "?$skiptoken=-1"))).status, 400);
});

test("any positive completion claim survives conflicting partial markers", async () => {
  const { claimsComplete } = await import("./phase5-installed.mjs");
  const partial = { scan_complete: false, coverage: { status: "partial" }, completeness: "unknown" };
  assert.equal(claimsComplete(undefined), false);
  assert.equal(claimsComplete(partial), false);
  for (const claim of [{ scan_complete: true }, { coverage: { status: "complete" } }, { completeness: "complete" }])
    assert.equal(claimsComplete({ ...partial, ...claim }), true);
});
