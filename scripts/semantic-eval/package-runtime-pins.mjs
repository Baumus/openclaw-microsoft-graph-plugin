// Companion evidence for a trusted package, separate from frozen scoring.
// Pin presence is not evidence that inference succeeded.
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { artifacts } from "../../src/onedrive-semantic-release.ts";
import { checkArchiveEntries, stageArchive } from "./phase5-pins.mjs";

const dir = mkdtempSync(join(tmpdir(), "graph-pins-"));
try {
  const staged = stageArchive(process.argv[2], dir);
  checkArchiveEntries(staged.path);
  const bundle = execFileSync("tar", ["-xOzf", staged.path, "package/dist/index.js"],
    { encoding: "utf8", maxBuffer: 16 << 20 });
  const setup = readFileSync(new URL("../../src/onedrive-semantic-setup.ts", import.meta.url), "utf8");
  const runtime = setup.match(/const release = "([a-f0-9]{64})";/)?.[1];
  assert(runtime && bundle.includes(runtime), "runtime pin missing");
  const pins = Object.fromEntries(artifacts.map(([name, url, hash]) => {
    assert(bundle.includes(name) && bundle.includes(url) && bundle.includes(hash), "missing pin: " + name);
    return [name, hash];
  }));
  assert.equal(Object.keys(pins).length, artifacts.length);
  staged.verify();
  console.log(JSON.stringify({ archive: staged.hash, runtime, pins }, null, 2));
} finally { rmSync(dir, { recursive: true, force: true }); }
