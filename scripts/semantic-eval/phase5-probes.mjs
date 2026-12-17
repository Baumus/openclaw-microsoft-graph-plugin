import assert from "node:assert/strict";
import { registerHooks } from "node:module";

// Only transform the disposable installed entry in memory. Assert every
// anchor is unique so bundle drift cannot silently produce zero timings.
export function instrument(source) {
  function replace(pattern, fn) {
    let count = 0;
    source = source.replace(pattern, (...args) => { count++; return fn(...args); });
    assert.equal(count, 1, "unexpected bundle shape: " + pattern);
  }
  // Count attempts, not successful starts. Do not retain arguments or output.
  replace(/^  const child = spawn\d*\(python, args, \{/gm, line =>
    "  globalThis.__graph251Spawn();\n" + line);
  const clock = "globalThis.__graph251";
  replace(/^function access\(scope, update, inspect\) \{/gm, line =>
    line + ' return ' + clock + '("catalog", () => phase5Access(scope, update, inspect)); }\nfunction phase5Access(scope, update, inspect) {');
  replace(/await runtimeDigest\(dir, signal\)(?= !== release\))/g, () =>
    'await ' + clock + '("integrity", () => runtimeDigest(dir, signal))');
  const dual = source.includes("function rankDual(");
  if (dual) {
    replace(/return await (embedLocal\(\s+texts,\s+signal,\s+join\d*\(dir, interpreter\),\s+dir,\s+join\d*\(dir, "packages"\),\s+scope \?\? \{ lifetime: once.signal \},\s+true\s+\));/g,
      (_, call) => 'return await ' + clock + '("embedding", () => ' + call + ');');
    replace(/rankDual\(candidates, vectors, unit\d*\(rows\[0\]\)(?:, minimum\d*(?:, unit\d*\(rows\[1\]\))?)?\)/g,
      call => clock + '("scoring", () => ' + call + ')');
    replace(/return hits\.map\(\(hit, i\) => \{([^{}]*?const value = scoreDual[\s\S]*?)\}\)((?:\.filter\(.*?\))?)\.sort\((.*?)\)\.map\(\(x\) => x.hit\);/g,
      (_, body, filter, cmp) => 'const scored = hits.map((hit, i) => {' + body + '})' + filter + '; return ' + clock + '("sorting", () => scored.sort(' + cmp + ')).map((x) => x.hit);');
    replace(/missing\d*\.sort\(\(i, j\).*?\);/g, call => clock + '("sorting", () => ' + call.slice(0,-1) + ');');
  } else replace(/return (embedLocal\(texts, signal, .*?, packages.*?\));|return (embedLocal\(texts, signal, join\d*\(dir, interpreter\).*?\));/g,
    (_, a, b) => 'return ' + clock + '("embedding", () => ' + (a ?? b) + ');');
  // Resident-worker preparation can overlap preflight. Stage times
  // are not additive; the gate still measures the entire invocation.
  if (source.includes("hasIdleSemanticWorker")) {
    replace(/await ((?:runtimeDigest|preflightDigest)\(dir, check\d*\))(?= === (?:release|parallelRelease)\))/g, (_, call) =>
      'await ' + clock + '("integrity", () => ' + call + ')');
    replace(/return (embedLocal\(texts, AbortSignal\.any\(\[check\d*, deadline\]\), .*?scope(?:, true)?\));/g,
      (_, call) => 'return ' + clock + '("embedding", () => ' + call + ');');
  }
  // Time the barrier, not the sum of overlapping per-hit durations.
  replace(/await (verifyWave\d*\(wave\))/g, (_, call) =>
    'await ' + clock + '("verification", () => ' + call + ')');
  replace(/const candidates = (host\.cached\.find\(.*?\));/g, (_, call) =>
    'const candidates = ' + clock + '("scoring", () => ' + call + ');');
  for (const pattern of [/\[\.\.\.hits\.values\(\)\]\.sort\(.*?\);/g, /fused\.sort\(.*?\);/g, /missing\d*\.sort\(\(a, b\).*?\);/g])
    replace(pattern, call => clock + '("sorting", () => ' + call.slice(0, -1) + ');');
  // Keep the original loop and its early returns in their enclosing function.
  replace(/(const fused = \[\];)([\s\S]*?)(?=globalThis\.__graph251\("sorting")/g,
    (_, decl, loop) => decl + ' const phase5Start = performance.now(); try {' + loop +
      '} finally { globalThis.__graph251End("scoring", phase5Start); }\n');
  return source;
}

export function probes(entryUrl, current) {
  globalThis.__graph251Spawn = () => {
    const row = current();
    if (row) row.workerStarts++;
  };
  globalThis.__graph251End = (key, start) => {
    const row = current();
    if (row) row.timing[key] += performance.now() - start;
  };
  globalThis.__graph251 = (key, fn) => {
    const row = current();
    if (!row) return fn();
    const start = performance.now(), sort = row.timing.sorting;
    const finish = () => {
      row.timing[key] += performance.now() - start - (key === "scoring" ? row.timing.sorting - sort : 0);
    };
    try {
      const result = fn();
      if (result instanceof Promise) return result.finally(finish);
      finish();
      return result;
    } catch (error) { finish(); throw error; }
  };
  return registerHooks({ load(url, context, next) {
    const result = next(url, context);
    if (url !== entryUrl) return result;
    return { ...result, source: instrument(Buffer.from(result.source).toString()) };
  } });
}
