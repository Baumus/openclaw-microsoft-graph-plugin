import assert from "node:assert/strict";
import { execFileSync, spawnSync } from "node:child_process";
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { test } from "vitest";
import { checkArchiveEntries, checkQualificationPin } from "./phase5-pins.mjs";

test("requires exactly one copy of each staged benchmark entry", () => {
  const cwd = mkdtempSync(join(tmpdir(), "phase5-archive-"));
  try {
    const entry = "dist/control-ui/" + "a".repeat(64) + "/index.js";
    const styles = ["dist/control-ui/style.css"];
    const files = ["openclaw.plugin.json", "dist/index.js", "dist/onedrive-integrity-worker.js", entry, ...styles];
    for (const file of files) {
      const path = join(cwd, "package", file);
      mkdirSync(dirname(path), { recursive: true });
      writeFileSync(path, file === files[0] ? JSON.stringify({ controlUi: { entry, styles } }) : "test");
    }
    function check(names) {
      const archive = join(cwd, "candidate.tgz");
      execFileSync("tar", ["-czf", archive, ...names.map(name => "package/" + name)], { cwd });
      checkArchiveEntries(archive);
    }
    check(files);
    for (const file of files) {
      assert.throws(() => check(files.filter(name => name !== file)), /missing or duplicate package entry/);
      assert.throws(() => check([...files, file]), /missing or duplicate package entry/);
    }
  } finally { rmSync(cwd, { recursive: true, force: true }); }
});

test("the scoring CLI loads the managed model and rejects mismatched dev evidence", () => {
  const cwd = mkdtempSync(join(tmpdir(), "phase5-cli-"));
  try {
    const file = join(cwd, "bad.json");
    writeFileSync(file, "{}");
    const result = spawnSync(process.execPath, [join(import.meta.dirname, "phase5.mjs"), "score", "dev", file],
      { encoding: "utf8" });
    assert.equal(result.status, 2);
    assert.match(result.stderr, /benchmark version mismatch/);
  } finally { rmSync(cwd, { recursive: true, force: true }); }
});

test("rejects retired, missing, undersized and duplicate qualification pins", () => {
  const retired = ["heldout", 200, "03c496b76f784a950a232bafd5a05382f4cf9d75c7b9e248165dab9f33a06477"];
  const priorAttempt = ["heldout", 200, "b045502d22c16d6f9989a0386d0f229b13f4ed19fed60c7641265650b7093b64"];
  const measuredV3b = ["heldout", 200, "2f843f9cbe42b4cc9060e0f63f722ad8eaf92945c5192a89bd878cc50957a10e"];
  const fresh = ["heldout", 200, "a".repeat(64)];
  for (const pins of [[retired], [priorAttempt], [measuredV3b], [], [["heldout",199,fresh[2]]], [fresh,fresh]]) {
    assert.throws(() => checkQualificationPin("heldout", pins), /retired qualification split/);
  }
  checkQualificationPin("dev", [retired]);
  checkQualificationPin("heldout", [fresh]);
});
