import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";

const sha256 = "463d5c6d352b0c124824eea50d0db877f98d722177af525a50fabbc2563de0be";

function check(condition, message) {
  if (!condition) throw new Error(message);
}

function tokens(text) {
  return text.toLowerCase().match(/[\p{L}\p{N}]+/gu);
}

function verify() {
  const bytes = readFileSync(new URL("./heldout.json", import.meta.url));
  check(createHash("sha256").update(bytes).digest("hex") === sha256, "Fixture checksum mismatch");
  const { synthetic, candidates, queries } = JSON.parse(bytes);
  const items = new Map(candidates.map((item) => [item.id, item]));
  check(synthetic && items.size === candidates.length, "Invalid candidate set");
  check(new Set(queries.map((q) => q.id)).size === queries.length, "Duplicate query");
  const counts = { en: 0, de: 0, crossLanguage: 0, exact: 0, denied: 0 };
  for (const q of queries) {
    const denied = q.kind === "denied";
    const ids = denied ? q.denied_ids : q.positive_ids;
    const target = items.get(ids[0]);
    check(ids.length === 1 && q.positive_ids.length === Number(!denied) &&
      target?.access === (denied ? "denied" : "allowed"), "Invalid target");
    check(q.hard_negative_ids.length > 0 && q.hard_negative_ids.every((id) =>
      id !== target.id && items.get(id)?.access === "allowed"), "Invalid hard negative");
    const metadata = new Set(tokens(target.filename + " " + target.path));
    const disjoint = tokens(q.query).every((word) => !metadata.has(word));
    check(q.no_token_overlap === disjoint &&
      q.cross_language === (target.language !== q.language), "Incorrect query flags");
    if (q.kind === "paraphrase") {
      check(disjoint, "Paraphrase shares a token with its target");
      counts[q.language]++;
      if (q.cross_language) counts.crossLanguage++;
    } else {
      if (!denied) check([target.filename, target.path].includes(q.query), "Invalid exact probe");
      counts[q.kind]++;
    }
  }
  check(counts.en === 20 && counts.de === 20 && counts.exact === 4 && counts.denied === 4,
    "Incomplete probe set");
  return { items, queries, counts };
}

function score(rows, { items, queries }) {
  check(Array.isArray(rows) && rows.length === queries.length, "Expected one row per query");
  const byId = new Map(rows.map((row) => [row.id, row.hits]));
  let recalled = 0, reciprocal = 0, exactTop1 = 0, deniedHits = 0, hardNegativeTop1 = 0;
  let n = 0;
  for (const q of queries) {
    const hits = byId.get(q.id);
    check(Array.isArray(hits) && hits.length === new Set(hits).size &&
      hits.every((id) => items.has(id)), "Missing query or invalid hit list for " + q.id);
    deniedHits += hits.filter((id) => items.get(id).access === "denied").length;
    const rank = hits.indexOf(q.positive_ids[0]) + 1;
    if (q.kind === "exact" && rank === 1) exactTop1++;
    if (q.kind !== "paraphrase") continue;
    n++;
    if (rank && rank <= 5) recalled++;
    if (rank && rank <= 10) reciprocal += 1 / rank;
    if (q.hard_negative_ids.includes(hits[0])) hardNegativeTop1++;
  }
  return { recallAt5: recalled / n, mrrAt10: reciprocal / n, hardNegativeTop1, exactTop1, deniedHits };
}

try {
  const fixture = verify();
  const report = { sha256, counts: fixture.counts };
  check(process.argv.length === 3, "Expected --verify or a results file");
  if (process.argv[2] !== "--verify") {
    const data = JSON.parse(readFileSync(process.argv[2], "utf8"));
    check(data.sha256 === sha256, "Results reference a different fixture");
    const lexical = score(data.lexical, fixture);
    const hybrid = score(data.hybrid, fixture);
    const pass = hybrid.recallAt5 > lexical.recallAt5 &&
      [lexical, hybrid].every((run) => run.exactTop1 === fixture.counts.exact && run.deniedHits === 0);
    Object.assign(report, { lexical, hybrid, pass });
    if (!pass) process.exitCode = 1;
  }
  console.log(JSON.stringify(report, null, 2));
} catch (error) {
  console.error(error instanceof SyntaxError || error instanceof TypeError || error.code
    ? "Cannot read benchmark input" : error.message);
  process.exitCode = 2;
}
