import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import { test } from "vitest";

// Freeze the exact bytes before retrieval. Keep assertion output free of labels.
const splits = [
  ["dev", 40, "21cbe48ab320d03e424943e9a5e37aa4fe9e3ab71cf8f0f366038302b809ef27"],
  ["heldout", 200, "03c496b76f784a950a232bafd5a05382f4cf9d75c7b9e248165dab9f33a06477"],
];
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
