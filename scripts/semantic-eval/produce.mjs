import { createHash } from "node:crypto";
import { readFileSync, writeFileSync } from "node:fs";
import { isAbsolute } from "node:path";
import { filenameIndex } from "../../src/onedrive-filename-index.ts";
import { embedLocal, hybridRank } from "../../src/onedrive-semantic.ts";

import { pathToFileURL } from "node:url";

export async function produce(embed) {
  const bytes = readFileSync(new URL("./heldout.json", import.meta.url));
  const sha256 = createHash("sha256").update(bytes).digest("hex");
  if (sha256 !== "463d5c6d352b0c124824eea50d0db877f98d722177af525a50fabbc2563de0be") {
    throw Error("Fixture checksum mismatch");
  }
  const { candidates, queries } = JSON.parse(bytes);
  // Mock the authorized snapshot, not the ranking or embedding implementation.
  const find = filenameIndex(candidates.filter(c => c.access === "allowed").map(c => ({
    identity: { drive: "fixture", item: c.id },
    parent: { drive: "fixture", item: c.path.split("/")[1] },
    name: c.filename, aliases: [c.path.slice(1)], kind: "file", modifiedAt: 1, version: "v1",
  })));
  const itemId = hit => hit.item.identity.item;
  const lexical = [], hybrid = [];
  for (const { id, query } of queries) {
    lexical.push({ id, hits: find("filename_ranked", query, "", {}).map(itemId) });
    const pool = find("filename_candidates", query, "", {});
    const result = await hybridRank(query, pool, new AbortController().signal, embed);
    if (!result.available) throw Error("Semantic fallback at " + id);
    hybrid.push({ id, hits: result.hits.map(itemId) });
  }
  return { sha256, lexical, hybrid };
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) try {
  const pythonPath = process.env.MS_GRAPH_SEMANTIC_PYTHON;
  const modelDirectory = process.env.MS_GRAPH_SEMANTIC_MODEL;
  if (!pythonPath || !modelDirectory || !isAbsolute(pythonPath) || !isAbsolute(modelDirectory)) {
    throw Error("Set absolute MS_GRAPH_SEMANTIC_PYTHON and MS_GRAPH_SEMANTIC_MODEL paths");
  }
  const embed = (texts, signal) => embedLocal(texts, signal, pythonPath, modelDirectory);
  const result = await produce(embed);
  if (process.argv[2]) writeFileSync(process.argv[2], JSON.stringify(result), { flag: "wx", mode: 0o600 });
  else console.log(JSON.stringify(result));
} catch (error) {
  console.error(error.code ? "Benchmark file error" : error.message);
  process.exitCode = 1;
}
