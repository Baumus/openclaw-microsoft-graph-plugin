import assert from "node:assert/strict";
import { execFileSync, spawnSync } from "node:child_process";
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { test } from "vitest";
import { checkArchiveEntries, stageArchive } from "./phase5-pins.mjs";
import { claimsComplete, params } from "./phase5-installed.mjs";

test("requires unique installed entries and pins staged bytes", () => {
  const cwd = mkdtempSync(join(tmpdir(), "phase5-archive-"));
  try {
    const entry = "dist/control-ui/" + "a".repeat(64) + "/index.js";
    const styles = ["dist/control-ui/style.css"];
    const files = ["openclaw.plugin.json", "package.json", "dist/index.js", entry, ...styles];
    for (const file of [...files, "dist/model.onnx"]) {
      const path = join(cwd, "package", file);
      mkdirSync(dirname(path), { recursive: true });
      writeFileSync(path, file === files[0] ? JSON.stringify({ controlUi: { entry, styles } }) :
        file === files[1] ? readFileSync(new URL("../../package.json", import.meta.url)) : "test");
    }
    const archive = join(cwd, "packed.tgz");
    function check(names) {
      execFileSync("tar", ["-czf", archive, ...names.map(name => "package/" + name)], { cwd });
      checkArchiveEntries(archive);
    }
    check(files);
    const staged = stageArchive(archive, cwd);
    for (const file of files) {
      assert.throws(() => check(files.filter(name => name !== file)), /missing package entry/);
      assert.throws(() => check([...files, file]), /duplicate package entry/);
    }
    assert.throws(() => check([...files, "dist/model.onnx"]), /model runtime/);
    staged.verify();
    writeFileSync(staged.path, "changed");
    assert.throws(staged.verify, /staged archive changed/);
  } finally { rmSync(cwd, { recursive: true, force: true }); }
});

test("scoring CLI rejects mismatched development evidence", () => {
  const result = spawnSync(process.execPath, [join(import.meta.dirname, "phase5.mjs"), "score", "dev",
    join(import.meta.dirname, "../../package.json")], { encoding: "utf8" });
  assert.equal(result.status, 2);
  assert.match(result.stderr, /benchmark version mismatch/);
});

test("only frozen search arguments reach the tool; physical labels never do", () => {
  const c = { query: "summary", variants: ["abstract"], targets: ["private"], kind: "semantic" };
  const expected = { query: c.query, location: "Documents", findAll: false };
  assert.deepEqual(params(c, "query"), expected);
  assert.deepEqual(params(c, "variants"), { ...expected, variants: c.variants });
  assert.deepEqual(params({ ...c, kind: "exact" }, "variants"), { ...expected, mode: "filename_exact" });
  assert(!claimsComplete({ match_satisfied: true }));
  assert(claimsComplete({ coverage: { status: "complete" } }));
});
