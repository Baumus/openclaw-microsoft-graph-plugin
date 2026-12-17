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
