// Node 26, synthetic factorial diagnostic only. Correlated rows, not independent holdouts.
// Compare separated evidence with one explicit paired variant; no live verification.
import { filenameIndex } from "../../src/onedrive-filename-index.ts";
import { corpus } from "./phase5-corpus.mjs";
const folders = "Garten Garage Balkon Küche Keller Fassade Turbine Engine Warehouse Workshop Laundry Office".split(" ");
const topics = "Abnahme Planung Wartung Angebot Rechnung Lieferung inspection repairs inventory schedule insurance warranty".split(" ");
const rows = folders.flatMap(folder => topics.map(topic => ({
  id: folder + topic, folder, name: topic + ".pdf", slice: "dev",
  query: folder + " records archive", variants: [topic + " document copy"],
})));
const { files, cases } = corpus(rows);
const find = filenameIndex([...files].map(([id, { item, path }]) => ({
  kind: "file", identity: { drive: item.parentReference.driveId, item: id }, name: item.name, aliases: [path],
})));
for (const paired of [false, true]) {
  const ranks = [], times = [];
  let candidates = 0;
  for (const c of cases.filter(c => c.kind === "semantic")) {
    const start = performance.now();
    const hits = find("filename_ranked", c.query, "", {}, paired ?
      [...c.variants, c.query.split(" ")[0] + " " + c.variants[0].split(" ")[0]] : c.variants);
    times.push(performance.now() - start);
    candidates += hits.length;
    ranks.push(1 + hits.findIndex(hit => c.targets.includes(hit.item.identity.item)));
  }
  times.sort((a,b) => a-b);
  console.log({ paired, cases: ranks.length, first: ranks.filter(r => r === 1).length,
    top5: ranks.filter(r => r > 0 && r <= 5).length, candidates, indexP95Ms: times[Math.ceil(times.length * 0.95) - 1] });
}
