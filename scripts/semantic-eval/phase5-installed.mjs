import assert from "node:assert/strict";
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { checkFixture } from "./phase5-pins.mjs";
import { corpus } from "./phase5-corpus.mjs";
import { modes, plan, stages } from "./phase5-score.mjs";
import { probes } from "./phase5-probes.mjs";

export function claimsComplete(result) {
  return result?.scan_complete === true || result?.coverage?.status === "complete" ||
    result?.completeness === "complete";
}

export function fixture(split) {
  assert(["dev", "heldout"].includes(split));
  const bytes = readFileSync(new URL("./phase5-" + split + ".json", import.meta.url));
  const fixtureSha256 = checkFixture(split, bytes);
  const input = JSON.parse(bytes);
  if (split === "heldout") assert(input.length >= 200);
  // Use the very same pinned bytes for aggregate slice names and membership.
  const labels = input.map(({ id, slice }) => ({ id, slice }));
  return { ...corpus(input), fixtureSha256, labels };
}

export function benchmark(split, mode, root, entryUrl) {
  assert(modes.includes(mode));
  const data = fixture(split);
  root.shortcut_bindings = [data.binding];
  let active;
  const hook = probes(entryUrl, () => active);
  return {
    hook,
    graph: url => data.graph(url, active),
    async run({ initial, tool, home, grant }) {
      const trials = [], warmup = [];
      const params = query => ({ location: "Documents", query, findAll: false,
        ...(mode === "lexical" ? { mode: "filename_ranked" } : {}) });
      async function trial({ id, query, profile }) {
        const row = { id, profile, mode, workerStarts: 0, trips: 0, subrequests: 0, syncs: 0,
          timing: Object.fromEntries(stages.map(k => [k, 0])), verified: [], status: "ok" };
        const args = params(query);
        active = row;
        let result;
        const start = performance.now();
        try { result = (await tool.execute("search", args)).details; }
        catch (error) { row.status = error?.name === "TimeoutError" ? "timeout" : "error"; }
        finally { row.ms = performance.now() - start; active = undefined; }
        if (row.status === "ok" && !Array.isArray(result?.items)) {
          row.status = profile === "denied" && result?.error === "access_denied" ? "denied" :
            /timeout|timed.out|request_aborted/i.test(JSON.stringify(result)) ? "timeout" : "error";
        }
        row.hits = (result?.items ?? []).map(item =>
          data.files.get(item.id)?.path === item.relative_path ? item.id : "invalid");
        row.complete = claimsComplete(result);
        row.semantic = result?.semantic_available === true && result.match_rule === "hybrid";
        row.catalog = result?.ok === true && result.freshness === "catalog_snapshot" && result.ranking_available === true;
        trials.push(row);
      }
      const schedule = plan(data.cases).filter(c => (c.profile === "cold") === initial);
      // First call after setup or process restart; never reuse it as warm evidence.
      await trial(schedule.shift());
      for (let i = 0; i < 214; i++) {
        const start = performance.now();
        const result = (await tool.execute("warmup", params("Archive-123.txt"))).details;
        const ready = result?.freshness === "catalog_snapshot" && result.items?.[0]?.id === "doc-123" &&
          (mode === "lexical" || result.semantic_available === true);
        warmup.push({ ms: performance.now() - start, ready });
        if (ready) break;
        assert(result?.freshness === "catalog_snapshot", "warm-up lost catalog");
      }
      assert(warmup.at(-1).ready, "10k preparation incomplete");
      for (const c of schedule) {
        if (c.kind === "denied") grant.read = false;
        await trial(c);
      }
      writeFileSync(join(home, initial ? "cold.json" : "warm.json"),
        JSON.stringify({ fixtureSha256: data.fixtureSha256, corpusSha256: data.sha256, trials, warmup }),
        { flag: "wx", mode: 0o600 });
    },
  };
}
