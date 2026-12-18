// Node 26: node scripts/search-eval/variant-fusion.dev.mjs
// Synthetic diagnostic for complementary terms, NOT acceptance or end-to-end timing.
import { readFileSync } from "node:fs";
import { filenameIndex } from "../../src/onedrive-filename-index.ts";
import { corpus } from "./phase5-corpus.mjs";
import { fixture } from "./fixtures/index.mjs";

const rows = readFileSync(new URL("./variant-fusion.dev.txt", import.meta.url), "utf8").trim().split("\n");
const challenge = rows.map((row, i) => {
  const [folder, name, query, ...variants] = row.split("|");
  return { id: "z" + i, folder, name, query, variants, slice: "dev" };
});
for (const input of [challenge, fixture("dev")]) {
  const { files, cases } = corpus(input);
  const find = filenameIndex([...files].map(([id, { item, path }]) => ({
    kind: "file", identity: { drive: item.parentReference.driveId, item: id }, name: item.name, aliases: [path],
  })));
  const ranks = [];
  let candidates = 0;
  for (const c of cases.filter(c => c.kind === "semantic")) {
    const hits = find("filename_ranked", c.query, "", {}, c.variants);
    candidates += hits.length;
    ranks.push(1 + hits.findIndex(hit => c.targets.includes(hit.item.identity.item)));
  }
  console.log({ cases: ranks.length, first: ranks.filter(r => r === 1).length,
    top5: ranks.filter(r => r > 0 && r <= 5).length, candidates });
}
