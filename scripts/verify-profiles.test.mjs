import { spawnSync } from "node:child_process";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { expect, it } from "vitest";

const { scripts } = JSON.parse(readFileSync("package.json", "utf8"));
const guards = ["check:boundaries", "check:guidance", "check:artifacts"];

// Exercise npm's actual chaining with no provider, build or recursive test run.
it.each([...guards, "plugin:build"])("locked verification stops at %s", failure => {
  const cwd = mkdtempSync(join(tmpdir(), "graph-verify-"));
  try {
    const fixture = { ...scripts };
    for (const step of [...guards, "test", "plugin:build"]) {
      fixture[step] = "node record.mjs";
    }
    writeFileSync(join(cwd, "record.mjs"), `
      import { appendFileSync } from "node:fs";
      const step = process.env.npm_lifecycle_event;
      appendFileSync("steps", step + "\\n");
      if (step === process.env.FAIL_STEP) process.exit(1);
    `);
    // Stop the successful path at the first regenerating command.
    writeFileSync(join(cwd, "package.json"), JSON.stringify({ scripts: fixture }));
    const result = spawnSync("npm", ["run", "verify"], {
      cwd, env: { PATH: process.env.PATH, HOME: cwd, FAIL_STEP: failure },
    });
    expect(result.status).toBe(1);
    const steps = readFileSync(join(cwd, "steps"), "utf8").trim().split("\n");
    expect(steps).toEqual(failure === "plugin:build"
      ? [...guards, "test", "plugin:build"]
      : guards.slice(0, guards.indexOf(failure) + 1));
  } finally {
    rmSync(cwd, { recursive: true, force: true });
  }
}, 30000);
