// Build first; supply a directory of public artifacts by manifest name.
// Only the transport is mocked. No environment-provided Python or model.
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { channel } from "node:diagnostics_channel";
import { openAsBlob } from "node:fs";
import { mkdir, mkdtemp, readdir, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { provisionSemanticRuntime, managedSemanticEmbed } from "../../dist/index.js";
import { dictionaryBonus, loadDictionary } from "../../src/onedrive-dictionary.ts";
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
  // Observe only the actual managed launch in this disposable process.
  const launches = [];
  const children = channel("child_process");
  const observe = ({ process: child }) => child.once("spawn", () => launches.push(child.spawnargs));
  children.subscribe(observe);
  const [query, hit, other] = await managedSemanticEmbed(restart)(
    ["car", "Automobil", "Banane"], AbortSignal.timeout(12000));
  children.unsubscribe(observe);
  assert.equal(launches.length, 1);
  const [python, flags, command, worker, directory, packages] = launches[0];
  assert.deepEqual([flags, command], ["-IBS", "-c"]);
  assert.equal(python, join(directory, "python/bin/python3.12"));
  assert.equal(packages, join(directory, "packages"));
  // Check the source scorer against the exact index created by the built package.
  await loadDictionary(directory, AbortSignal.timeout(5000));
  const pair = dictionaryBonus("Haus Baum");
  const single = dictionaryBonus("Haus Haus");
  assert.equal(pair("house-tree.txt"), .20);
  assert.equal(single("tree.txt"), 0);
  assert.equal(single("house-house.txt"), .10);
  assert.equal(pair("tree.txt"), .10);
  for (let i = 0; i < 4200; i++) pair("probe" + i.toString(26).replace(/[0-9]/g, c => String.fromCharCode(97 + Number(c))));
  assert.equal(pair("tree-house.txt"), .20);
  const harness = await readFile(new URL("./seccomp.py", import.meta.url), "utf8");
  for (const mode of ["missing", "load-error", "enforce"]) {
    const output = execFileSync(python, [flags, command, harness, mode, worker, directory, packages], {
      cwd: "/", encoding: "utf8", timeout: 5000, input: '["synthetic"]',
      env: { OPENBLAS_NUM_THREADS: "1", OMP_NUM_THREADS: "1", TOKENIZERS_PARALLELISM: "false" },
    }).trim().split("\n");
    if (mode === "enforce") {
      assert.equal(JSON.parse(output.shift())[0].length, 1024);
      assert.deepEqual(output, ["EPERM: socket socketpair connect io_uring_setup"]);
    } else assert.deepEqual(output, [mode]);
    console.log("seccomp:", output[0]);
  }
  const score = row => row.reduce((sum, x, i) => sum + x * query[i], 0);
  assert(score(hit) > 0.3 && score(hit) > score(other));
  assert.equal(requests, 0);
  console.log({ dimensions: query.length, matching: score(hit), unrelated: score(other) });
} else {
  const root = await mkdtemp(join(process.platform === "linux" ? "/tmp" : tmpdir(), "semantic-probe-"));
  try {
    const prior = join(root, "semantic-prior");
    await mkdir(prior);
    await writeFile(join(prior, "marker"), "prior");
    assert.deepEqual(await provisionSemanticRuntime(root, true), { ready: true, reused: false });
    assert.equal(requests, artifacts.length);
    execFileSync(process.execPath, [fileURLToPath(import.meta.url), source, root],
      { stdio: "inherit", timeout: 45000, env: {} });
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
