import { execFileSync, spawnSync } from "node:child_process";
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { expect, it } from "vitest";

const check = fileURLToPath(new URL("./check-artifacts.mjs", import.meta.url));

it("checks HEAD even after a local rebuild and preserves dirty and untracked files", () => {
  const cwd = mkdtempSync(join(tmpdir(), "artifact-fixture-"));
  const env = { PATH: process.env.PATH, HOME: cwd, GIT_CONFIG_NOSYSTEM: "1" };
  const git = (...args) => execFileSync("git", args, { cwd, env });
  const put = (path, data) => writeFileSync(join(cwd, path), data);
  const old = "dist/control-ui/" + "a".repeat(64);
  const current = "dist/control-ui/" + "b".repeat(64);
  try {
    git("init", "--quiet");
    mkdirSync(join(cwd, old), { recursive: true });
    put("package.json", JSON.stringify({ name: "fixture", scripts: { "plugin:build": "node build.mjs" } }));
    put("package-lock.json", JSON.stringify({ name: "fixture", lockfileVersion: 3, packages: { "": {} } }));
    put("build.mjs", `
      import { mkdirSync, writeFileSync } from "node:fs";
      mkdirSync("dist");
      mkdirSync("${current}", { recursive: true });
      writeFileSync("${current}/index.js", "new");
      writeFileSync("dist/index.js", "correct");
      writeFileSync("openclaw.plugin.json", "{}");
    `);
    put(old + "/index.js", "obsolete");
    put("dist/index.js", "incorrect");
    put("openclaw.plugin.json", "{ }");
    git("add", ".");
    git("-c", "user.name=Fixture", "-c", "user.email=test@example.invalid", "commit", "-qm", "fixture");
    put("dist/index.js", "correct");
    put("dist/local", "keep");
    const result = spawnSync(process.execPath, [check], { cwd, env, encoding: "utf8" });
    expect(result.status).toBe(1);
    expect(result.stderr).toContain("committed vs rebuilt");
    for (const pair of [
      ["altered", "dist/index.js"], ["altered", "openclaw.plugin.json"],
      ["missing", current + "/index.js"], ["stale", old + "/index.js"],
    ]) expect(result.stderr).toContain(JSON.stringify(pair));
    expect(readFileSync(join(cwd, "dist/index.js"), "utf8")).toBe("correct");
    expect(readFileSync(join(cwd, "dist/local"), "utf8")).toBe("keep");
    expect(existsSync(join(cwd, current))).toBe(false);
  } finally {
    rmSync(cwd, { recursive: true, force: true });
  }
}, 30000);
