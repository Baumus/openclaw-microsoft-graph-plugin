import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { digest } from "../phase5-corpus.mjs";

const pins = Object.assign({}, ...["freeze", "labels"].map(stage =>
  JSON.parse(readFileSync(new URL("./" + stage + ".json", import.meta.url)))));
function lines(file) {
  const data = readFileSync(new URL(file, import.meta.url), "utf8");
  assert.equal(digest(data), pins[file], "fixture changed: " + file);
  return data.trimEnd().split("\n");
}

// Input for corpus(input); target identity is determined by the frozen order.
export function fixture(split) {
  assert(["dev", "heldout"].includes(split));
  return (split === "dev" ? ["d"] : ["h", "i", "j", "k"]).flatMap(family => {
    const requests = lines(family + ".requests.txt");
    const queries = lines(family + ".queries.txt");
    const labels = lines(family + ".labels.txt");
    assert.equal(requests.length, family === "d" ? 24 : family === "i" ? 51 : 50);
    assert.equal(requests.length, queries.length);
    assert.equal(requests.length, labels.length);
    return requests.map((request, i) => {
      const [query, ...variants] = queries[i].split("|");
      const [folder, name, slice] = labels[i].split("|");
      return { id: family + (i + 1), family, request, query, variants, folder, name, slice };
    });
  });
}
