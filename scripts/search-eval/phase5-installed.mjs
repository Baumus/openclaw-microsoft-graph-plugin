import assert from "node:assert/strict";
import { corpus, digest } from "./phase5-corpus.mjs";
import { modes, plan } from "./phase5-score.mjs";
import { fixture as input } from "./fixtures/index.mjs";

export function fixture(split) {
  const cases = input(split);
  return { ...corpus(cases), fixtureSha256: digest(JSON.stringify(cases)) };
}

export function claimsComplete(result) {
  return result?.scan_complete === true || result?.coverage?.status === "complete" ||
    result?.completeness === "complete";
}

export function params({ query, variants, kind }, mode) {
  return { location: "Documents", query, findAll: false,
    ...(kind === "exact" ? { mode: "filename_exact" } :
      mode === "variants" && variants?.length ? { variants: [...variants] } : {}) };
}

export function benchmark(split, mode, root) {
  assert(modes.includes(mode));
  const data = fixture(split);
  root.shortcut_bindings = [data.binding];
  let active;
  return {
    graph: url => data.graph(url, active),
    async oauth() {
      if (!active) return;
      active.oauth++;
      // Apply the same envelope clock as Graph, without claiming a file verification.
      await data.graph(new URL("https://login.microsoftonline.com/token"), active);
    },
    async run({ initial, tool, grant }) {
      const trials = [];
      async function trial(c) {
        const { id, profile } = c;
        const row = { id, profile, mode, trips: 0, subrequests: 0, syncs: 0, oauth: 0,
          timing: {}, verified: [], status: "ok" };
        const args = params(c, mode);
        active = row;
        let result;
        const cpu = process.cpuUsage();
        const start = performance.now();
        try { result = (await tool.execute("search", args)).details; }
        catch (error) { row.status = error?.name === "TimeoutError" ? "timeout" : "error"; }
        finally { row.ms = performance.now() - start; active = undefined; }
        const { user, system } = process.cpuUsage(cpu);
        row.cpuMs = (user + system) / 1000;
        row.peakRssKiB = process.resourceUsage().maxRSS;
        if (row.status === "ok" && !Array.isArray(result?.items)) {
          row.status = profile === "denied" && result?.error === "access_denied" ? "denied" :
            /timeout|timed.out|request_aborted/i.test(JSON.stringify(result)) ? "timeout" : "error";
        }
        row.hits = (result?.items ?? []).map(item =>
          data.files.has(item.id) && data.files.get(item.id).path === item.relative_path ? item.id : "invalid");
        row.complete = claimsComplete(result);
        row.catalog = result?.ok === true && result.freshness === "catalog_snapshot";
        trials.push(row);
      }
      const schedule = plan(data.cases).filter(c => (c.profile === "cold") === initial);
      await trial(schedule.shift());
      const start = performance.now();
      const result = (await tool.execute("warmup", params({ query: "Archive-123.txt" }, mode))).details;
      const warmup = { ms: performance.now() - start, ready: result?.freshness === "catalog_snapshot" &&
        result.items?.[0]?.id === "doc-123" };
      assert(warmup.ready, "10k preparation incomplete");
      for (const c of schedule) {
        if (c.kind === "denied") grant.read = false;
        await trial(c);
      }
      return { fixtureSha256: data.fixtureSha256, corpusSha256: data.sha256, trials, warmup };
    },
  };
}
