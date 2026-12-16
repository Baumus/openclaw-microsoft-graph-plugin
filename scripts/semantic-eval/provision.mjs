// Build first; supply a directory of public artifacts by manifest name.
// Only the transport is mocked. No environment-provided Python or model.
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { openAsBlob } from "node:fs";
import { mkdir, mkdtemp, readdir, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { provisionSemanticRuntime, managedSemanticEmbed } from "../../dist/index.js";
import { artifacts } from "../../src/onedrive-semantic-release.ts";

const [, , source, restart] = process.argv;
assert(source, "supply the offline release fixture directory");
let requests = 0;
globalThis.fetch = async url => {
  requests++;
  assert(!restart);
  const [name] = artifacts.find(([, location]) => location === url.href);
  return new Response(await openAsBlob(join(source, name)));
};

if (restart) {
  assert.deepEqual(await provisionSemanticRuntime(restart, true), { ready: true, reused: true });
  const [query, hit, other] = await managedSemanticEmbed(restart)(
    ["car", "Automobil", "Banane"], AbortSignal.timeout(12000));
  const score = row => row.reduce((sum, x, i) => sum + x * query[i], 0);
  assert(score(hit) > 0.3 && score(hit) > score(other));
  assert.equal(requests, 0);
  console.log({ dimensions: query.length, matching: score(hit), unrelated: score(other) });
} else {
  const root = await mkdtemp(join(tmpdir(), "semantic-probe-"));
  try {
    const prior = join(root, "semantic-prior");
    await mkdir(prior);
    await writeFile(join(prior, "marker"), "prior");
    assert.deepEqual(await provisionSemanticRuntime(root, true), { ready: true, reused: false });
    assert.equal(requests, artifacts.length);
    execFileSync(process.execPath, [fileURLToPath(import.meta.url), source, root],
      { stdio: "inherit", timeout: 30000, env: {} });
    const [active] = (await readdir(root)).filter(name => name !== "semantic-prior");
    await writeFile(join(root, active, "python/bin/python3.12"), "tampered");
    assert.deepEqual(await provisionSemanticRuntime(root, true), { ready: false, reason: "verification_failed" });
    await assert.rejects(managedSemanticEmbed(root)(["synthetic"], AbortSignal.timeout(12000)), /semantic_unavailable/);
    assert.equal(requests, artifacts.length);
    assert.equal(await readFile(join(prior, "marker"), "utf8"), "prior");
  } finally {
    await rm(root, { recursive: true, force: true });
  }
}
