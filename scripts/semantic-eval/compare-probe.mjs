import assert from "node:assert/strict";
import { channel } from "node:diagnostics_channel";
import { readFileSync, readdirSync, statSync } from "node:fs";
import { join } from "node:path";
import { registerHooks } from "node:module";

import { digest } from "./phase5-corpus.mjs";
// Historical MiniLM pins at 9ec25d5; never substitute the current encoder.
export const miniModel = "98a01d88b7de996cdea58c32ca71208c09968d143798814b2ea09d3439dc334f";
export const miniTokenizer = "2c3387be76557bd40970cec13153b3bbf80407865484b209e655e5e4729076b8";

export const revision = "614241f622f53c4eeff9890bdc4f31cfecc418b3";
export const modelHash = "dd476dd0c2514e9b9be83aeb3853fac0763e0bdf4a71645407587d77c48a2d88";
const tokenizerHash = "0b44a9d7b51c3c62626640cda0e2c2f70fdacdc25bbbd68038369d14ebdf4c39";
const compactHash = "47a2f17e41a229a5b5811b31bfd6106b08a2e994a3deef7838b9b24d260d75fb";
const runtimeHash = "dafa1ed873d58ec7de1d54a2e193b89cb71341c32036e5e49abf9a6a27e9cac1";

export function compact(bytes) {
  assert.equal(digest(bytes), tokenizerHash);
  const output = JSON.stringify(JSON.parse(bytes));
  assert.equal(digest(output), compactHash);
  return output;
}

// Source URLs are offline fixture keys only. Keep both the managed installer
// and worker checks, including original byte limits and whole-tree integrity.
export function adapt(source) {
  const change = (from, to, count = 1) => {
    assert.equal(source.split(from).length, count + 1, "unexpected comparison bundle: " + from);
    source = source.replaceAll(from, to);
  };
  change(miniModel, modelHash, 2);
  change(miniTokenizer, compactHash, 2);
  change("4d4828125b580644755dc7ec4cc59ef2fe8522d349eb461e843bfce256bd72b2", runtimeHash);
  change("e8f8c211226b894fcb81acc59f3b34ba3efd5f42-pointwise-v2", revision + "-e5-prefix-pointwise-v1");
  change("embed([query], deadline)", 'embed(["query: " + query], deadline)');
  change("=> title(candidates[i].path)", '=> "passage: " + title(candidates[i].path)');
  return source;
}

export function observe(model, entry, state) {
  let workerKiB = 0;
  channel("child_process").subscribe(({ process: child }) => child.once("spawn", () => {
    if (!child.spawnargs[0].startsWith(join(state, "onedrive-semantic-runtime/")) ||
        child.spawnargs[1] !== "-IBS") return;
    const timer = setInterval(() => {
      try {
        const status = readFileSync("/proc/" + child.pid + "/status", "utf8");
        workerKiB = Math.max(workerKiB, Number(status.match(/^VmHWM:\s+(\d+)/m)?.[1] ?? 0));
      } catch (error) { if (error.code !== "ENOENT" && error.code !== "ESRCH") throw error; }
    }, 50).unref();
    child.once("exit", () => clearInterval(timer));
  }));
  if (model === "e5") registerHooks({ load(url, context, next) {
    const result = next(url, context);
    if (url !== entry) return result;
    return { ...result, source: adapt(Buffer.from(result.source).toString()) };
  } });
  return () => {
    const dirs = readdirSync(state).filter(x => /^onedrive-catalog-[a-f0-9]{64}$/.test(x));
    assert.equal(dirs.length, 1);
    const dir = join(state, dirs[0]);
    const files = readdirSync(dir).filter(x => x.endsWith(".sqlite"));
    assert.equal(files.length, 1);
    if (model !== "lexical") assert(workerKiB > 0);
    return { model, nodeKiB: process.resourceUsage().maxRSS, workerKiB: workerKiB || null, indexBytes: statSync(join(dir, files[0])).size };
  };
}
