// Static fixture audit only: no installed plugin, graph calls, ranking or trials.
import assert from "node:assert/strict";
import { corpus, digest } from "../phase5-corpus.mjs";
import { fixture } from "./index.mjs";

const norm = s => s.toLowerCase().normalize("NFKC").replace(/[^\p{L}\d]+/gu, " ").trim();
const seen = new Set(), requests = new Set(), families = new Set();
for (const split of ["dev", "heldout"]) {
  const input = fixture(split);
  const { files, cases, sha256 } = corpus(input);
  const names = new Set(input.map(c => norm(c.name)));
  const current = new Set(input.map(c => c.family));
  for (const f of current) {
    assert(!families.has(f));
    families.add(f);
  }
  for (const [i, c] of input.entries()) {
    assert(!requests.has(norm(c.request)));
    requests.add(norm(c.request));
    const phrases = [c.query, ...c.variants].map(norm);
    assert.equal(new Set(phrases).size, 4);
    for (const phrase of phrases) {
      assert(phrase && !names.has(phrase) && !seen.has(phrase), "duplicate or leaked filename: " + c.id);
      seen.add(phrase);
    }
    const label = norm(c.folder + " " + c.name);
    for (const number of c.request.match(/\d+/g) ?? []) {
      assert(label.includes(number), "missing numeric context: " + c.id);
    }
    assert(phrases.join(" ").split(" ").some(w => w.length >= 4 && label.includes(w)), "review relevance: " + c.id);
    assert.equal(cases[i].id, c.id);
    assert.deepEqual(cases[i].targets, ["t" + i]);
    assert(files.get("t" + i).path.endsWith(c.folder + "/" + c.name));
  }
  console.log(split, input.length, "input", digest(JSON.stringify(input)), "corpus", sha256);
}
