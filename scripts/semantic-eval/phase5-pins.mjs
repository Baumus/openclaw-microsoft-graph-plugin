import { execFileSync } from "node:child_process";
import assert from "node:assert/strict";
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { digest } from "./phase5-corpus.mjs";

export const splits = [
  ["dev", 40, "21cbe48ab320d03e424943e9a5e37aa4fe9e3ab71cf8f0f366038302b809ef27"],
  ["heldout", 200, "03c496b76f784a950a232bafd5a05382f4cf9d75c7b9e248165dab9f33a06477"],
];

export function checkFixture(split, bytes) {
  const hash = digest(bytes);
  assert(splits.some(([name, , expected]) => name === split && hash === expected),
    "frozen fixture mismatch");
  return hash;
}

export function stageArchive(source, directory) {
  const path = join(directory, "candidate.tgz");
  const bytes = readFileSync(source);
  const hash = digest(bytes);
  writeFileSync(path, bytes, { flag: "wx", mode: 0o600 });
  return { path, hash, verify() {
    assert(digest(readFileSync(path)) === hash, "staged archive changed");
  } };
}

// Validate collection separately from the frozen scoring rules.
export function checkOutages(trials) {
  for (const row of trials) {
    if (row.profile === "failure")
      assert(row.status === "partial_failure" && row.trips >= 2, "missing injected Graph failure");
  }
  return trials;
}

// Inspect the staged trusted package, not the checkout's dist directory.
export function checkArchiveEntries(path) {
  const read = (...args) => execFileSync("tar", args, { encoding: "utf8", maxBuffer: 1024 * 1024 });
  const entries = read("-tzf", path).trimEnd().split("\n");
  const required = name => assert.equal(entries.filter(x => x === "package/" + name).length, 1,
    "missing or duplicate package entry: " + name);
  required("openclaw.plugin.json");
  required("dist/index.js");
  required("dist/onedrive-integrity-worker.js");
  const { controlUi } = JSON.parse(read("-xOzf", path, "package/openclaw.plugin.json"));
  assert.match(controlUi.entry, /^dist\/control-ui\/[a-f0-9]{64}\/index\.js$/);
  required(controlUi.entry);
  for (const style of controlUi.styles ?? []) required(style);
}

// #255: prior qualification attempts count even if combined scoring failed.
export function checkQualificationPin(split, pins = splits) {
  if (split !== "heldout") return;
  const retired = new Set([
    "03c496b76f784a950a232bafd5a05382f4cf9d75c7b9e248165dab9f33a06477",
    "b045502d22c16d6f9989a0386d0f229b13f4ed19fed60c7641265650b7093b64",
    "2f843f9cbe42b4cc9060e0f63f722ad8eaf92945c5192a89bd878cc50957a10e",
  ]);
  const matches = pins.filter(([name]) => name === split);
  assert(matches.length === 1 && matches[0][1] >= 200 &&
    /^[a-f0-9]{64}$/.test(matches[0][2]) && !retired.has(matches[0][2]),
    "retired qualification split or invalid pin; freeze fresh independent cases");
}
