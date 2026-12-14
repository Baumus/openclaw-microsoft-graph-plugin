// GRAPH_DOCUMENT_IMAGE=<local image ID> node_modules/.bin/vitest run src/document-timeout.native.test.ts
import { execFileSync, spawn } from "node:child_process";
import { setTimeout as sleep } from "node:timers/promises";
import { userInfo } from "node:os";
import { expect, it, vi } from "vitest";

// Observe the real launches without replacing Podman, timers or the runner's cleanup.
vi.mock("node:child_process", async (original) => {
  const actual = await original<typeof import("node:child_process")>();
  return { ...actual, spawn: vi.fn(actual.spawn) };
});

const image = process.env.GRAPH_DOCUMENT_IMAGE;

it.skipIf(!image)("T12: Podman deadline kills the worker without fallback and the next job succeeds",
  async () => {
    const path = "../documents/runner.mjs";
    const { runJob } = await import(path);
    const launches = vi.mocked(spawn);
    launches.mockClear();
    const job = (code: string) => ({ inputs: [], outputs: [], code });

    // No caller cancellation: outlast --timeout=60 but not by consuming CPU.
    const start = performance.now();
    const rejected = expect(runJob(image, job("import time\ntime.sleep(120)\nresult = 'late'")))
      .rejects.toThrow("document_runtime_failed");
    await Promise.race([sleep(50_000), rejected]);
    expect(launches).toHaveBeenCalledTimes(1);
    const child = launches.mock.results[0].value;
    expect(child.spawnargs.slice(0, 2)).toEqual(["/usr/bin/podman", "run"]);
    expect(child.spawnargs).toContain("--timeout=60");
    expect(child.spawnargs).toContain(image);
    const name = child.spawnargs[child.spawnargs.indexOf("--name") + 1];
    expect(name).toMatch(/^graph-document-[a-f0-9-]{36}$/);
    const { uid, homedir } = userInfo();
    const containers = (all: boolean) => execFileSync("/usr/bin/podman",
      ["ps", ...(all ? ["--all"] : []), "--filter", "name=^" + name + "$", "--format", "{{.ID}}"], {
        env: { PATH: "/usr/bin:/bin", HOME: homedir, XDG_RUNTIME_DIR: "/run/user/" + uid },
        encoding: "utf8", timeout: 5000,
      }).trim();
    expect(containers(false)).toMatch(/^[a-f0-9]+$/);
    await rejected;
    const elapsed = performance.now() - start;
    expect(elapsed).toBeGreaterThanOrEqual(59_000);
    expect(elapsed).toBeLessThan(85_000);
    // Podman can return 255 rather than 137. The CLI must exit on its own,
    // not be killed by the runner's 70s watchdog.
    expect([137, 255]).toContain(child.exitCode);
    expect(child.signalCode).toBeNull();
    expect(containers(true)).toBe("");
    expect(launches).toHaveBeenCalledTimes(1);

    await expect(runJob(image, job("result = {'healthy': True}"), AbortSignal.timeout(15_000)))
      .resolves.toEqual({ files: [], result: { healthy: true } });
    expect(launches).toHaveBeenCalledTimes(2);
    expect(launches.mock.results[1].value.exitCode).toBe(0);
  }, 120_000);
