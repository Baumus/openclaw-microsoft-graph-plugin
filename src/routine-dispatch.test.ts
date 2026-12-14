import { randomUUID } from "node:crypto";
import { mkdtemp, readFile, readdir, rm, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { dispatch } from "./routine-dispatch.js";

let directory: string;
const id = randomUUID();
const verified = async () => "verified" as const;
beforeEach(async () => {
  directory = await mkdtemp(join(process.cwd(), ".dispatch-test-"));
});
afterEach(async () => {
  await rm(directory, { recursive: true, force: true });
});

it("reserves before send and reuses the result after module restart", async () => {
  const send = vi.fn(async () => {
    const duplicate = await dispatch(directory, id.toUpperCase(), send, verified);
    expect(duplicate.writeStatus).toBe("uncertain");
    return "accepted" as const;
  });
  const results = await Promise.all(Array.from({ length: 8 }, () => dispatch(directory, id, send, verified)));
  expect(results.some(r => r.writeStatus === "accepted")).toBe(true);
  vi.resetModules();
  const restarted = await import("./routine-dispatch.js");
  expect(await restarted.dispatch(directory, id, send, verified)).toMatchObject({
    writeStatus: "accepted", mutationApplied: true, verification: "verified",
  });
  expect(send).toHaveBeenCalledTimes(1);
});

it.each([true, false])("lost response, applied=%s: no replay or attribution", async applied => {
  const rows: string[] = [];
  const send = vi.fn(async () => {
    if (applied) rows.push("private-marker");
    throw new Error("504 private-marker");
  });
  const readback = async () => rows.length ? "verified" as const : "discrepancy" as const;
  for (let i = 0; i < 2; i++) {
    vi.resetModules();
    const restarted = await import("./routine-dispatch.js");
    const result = await restarted.dispatch(directory, id, send, readback);
    expect(result).toMatchObject({
      writeStatus: "uncertain", mutationApplied: "unknown", safeToRetry: false,
      retrySafety: "do_not_repeat", verification: applied ? "verified" : "discrepancy",
    });
    expect(JSON.stringify(result)).not.toContain("private-marker");
  }
  expect(rows).toHaveLength(Number(applied));
  expect(send).toHaveBeenCalledTimes(1);
  expect(await readdir(directory)).toEqual([id + ".dispatch"]);
  expect(await readFile(join(directory, id + ".dispatch"), "utf8")).toBe("");
});

it.each(["", "?", "AA"])("never reclaims incomplete or malformed state %j", async state => {
  await writeFile(join(directory, id + ".dispatch"), state);
  const send = vi.fn(async () => "accepted" as const);
  expect((await dispatch(directory, id, send, verified)).writeStatus).toBe("uncertain");
  expect(send).not.toHaveBeenCalled();
});

it.each(["conflict", "failed"] as const)("persists definitive %s without readback", async status => {
  const send = vi.fn(async () => status);
  const readback = vi.fn(verified);
  for (let i = 0; i < 2; i++) {
    expect(await dispatch(directory, id, send, readback)).toMatchObject({
      writeStatus: status, mutationApplied: false, verification: "not_attempted", safeToRetry: false,
    });
  }
  expect(send).toHaveBeenCalledTimes(1);
  expect(readback).not.toHaveBeenCalled();
});

it.each(["verified", "unavailable", "later_revision", "discrepancy"] as const)(
  "keeps acceptance separate from %s", async verification => {
    const result = await dispatch(directory, id, async () => "accepted", async () => {
      if (verification === "unavailable") throw new Error("private-marker");
      return verification;
    });
    expect(result).toMatchObject({ writeStatus: "accepted", mutationApplied: true, verification });
    expect(JSON.stringify(result)).not.toContain("private-marker");
  },
);

it("fails closed without leaking paths or invalid identifiers", async () => {
  const send = vi.fn(async () => "accepted" as const);
  for (const [dir, key] of [[directory, "../private-marker"], [join(directory, "private-marker"), id]]) {
    await expect(dispatch(dir, key, send, verified)).rejects.toThrow(
      /^Dispatch state unavailable\. Do not retry; reconcile by authorized readback\.$/,
    );
  }
  expect(send).not.toHaveBeenCalled();
  expect(await readdir(directory)).toEqual([]);
});
