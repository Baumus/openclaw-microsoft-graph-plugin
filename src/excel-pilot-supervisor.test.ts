// Deterministic synthetic callback contracts only. Not observations or model timings.
import { afterEach, beforeEach, expect, it } from "vitest";
import { existsSync, mkdtempSync, readFileSync, readdirSync, rmSync, statSync } from "node:fs";
import { execFileSync } from "node:child_process";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { createHash } from "node:crypto";
import { performance } from "node:perf_hooks";
import { setTimeout as delay } from "node:timers/promises";
import { bounded } from "../scripts/excel-pilot-supervisor-wire.js";
import { supervise, type Pilot, type Session } from "../scripts/excel-pilot-supervisor.js";

let parent: string;
beforeEach(() => { parent = mkdtempSync(join(tmpdir(), "pilot-contract-")); });
afterEach(() => { rmSync(parent, { recursive: true, force: true }); });

function study(drive: Pilot["drive"], review: Pilot["review"], deadlineMs = 5000) {
  return supervise({ parent, drive, review, model: "test/synthetic",
    protocol: Buffer.from("component contract only\n"), deadlineMs });
}
function directory() {
  const paths = readdirSync(parent);
  expect(paths).toHaveLength(1);
  return join(parent, paths[0]);
}
const absent = async (): Promise<never> => { throw new Error("Unexpected review"); };

it("captures real callback order and failures, seals capabilities and stops on a read mutation", async () => {
  const sessions: Session[] = [];
  let late: () => Promise<unknown>;
  let reviews = 0;
  const result = await study(async s => {
    sessions.push(s);
    if (sessions.length === 2) {
      expect(reviews).toBe(1);
      expect(s.context).toEqual(sessions[0].context);
      expect(s.session).not.toBe(sessions[0].session);
      await expect(sessions[0].event("question")).rejects.toThrow();
    }
    await s.event("question");
    await s.tool(async store => {
      await s.event("approval");
      const key = await s.waitStart();
      const { data, version } = await store.read("source.xlsx");
      await s.waitEnd(key);
      expect(createHash("sha256").update(data!).digest("hex")).toBe(JSON.parse(s.context.toString()).sourceHash);
      expect(await store.read("new.xlsx")).toEqual({ data: null, version });
      if (s.arm === "routine") {
        const created = await store.create(data!, version);
        expect(created).toHaveProperty("version");
        expect(created).not.toEqual({ version });
      }
      late = () => store.read("source.xlsx");
    });
    await expect(late!()).rejects.toThrow();
    if (s.arm === "expert") {
      await s.event("continuation");
      await expect(s.tool(async () => { throw new Error("synthetic failure"); })).rejects.toThrow();
    } else {
      await expect(s.event("approval")).rejects.toThrow();
    }
    return Buffer.from("synthetic failure");
  }, async ({ session, evidence, snapshot, exchange }) => {
    expect(sessions[reviews].signal.aborted).toBe(true);
    expect(session).toBe(sessions[reviews].session);
    expect(evidence.toString()).toBe("synthetic failure");
    expect(exchange.toString()).toContain('"op":"finish"');
    expect(snapshot.session).toBe(session);
    reviews++;
    return { receipt: "failure", hardStops: [], questions: [false], claim: null };
  });
  expect(result).toEqual({ path: directory(), stopped: true, sessions: 2 });
  expect(reviews).toBe(2);
  expect(sessions.map(s => s.arm)).toEqual(["expert", "routine"]);
  const file = (name: string) => readFileSync(join(result.path, name), "utf8");
  expect(file("protocol")).toBe("component contract only\n");
  expect(file("status")).toBe("stopped\n");
  expect(file("000.context")).toBe(file("001.context"));
  expect(file("001.evidence")).toBe("synthetic failure");
  expect(file("000.record").endsWith("\n")).toBe(true);
  expect(JSON.parse(file("000.record")).events.map((e: { kind: string }) => e.kind)).toEqual(
    ["submit", "question", "tool", "approval", "waitStart", "waitEnd", "continuation", "tool", "finish"]);
  const second = JSON.parse(file("001.record"));
  expect(second.ledger.entries.map((e: { kind: string }) => e.kind)).toEqual(["dispatch", "effect"]);
  expect(second.review.hardStops).toContain("wrongTarget");
  expect(existsSync(join(result.path, "events.jsonl"))).toBe(false);
  expect(statSync(result.path).mode & 0o777).toBe(0o700);
  for (const name of readdirSync(result.path)) {
    expect(statSync(join(result.path, name)).mode & 0o777).toBe(0o600);
  }
});

it("assembles only complete reviewed records, preserving each LF and alternating pairs", async () => {
  // Fixed offline ZIP integrity check, no generated code, no simulated clocks.
  const verify = [
    "import io,sys,zipfile",
    "with zipfile.ZipFile(io.BytesIO(sys.stdin.buffer.read())) as z:",
    "    assert z.testzip() is None",
  ].join("\n");
  const arms: string[] = [];
  const result = await study(async s => {
    arms.push(s.arm);
    await s.tool(async store => {
      const { data } = await store.read("source.xlsx");
      execFileSync("/usr/bin/python3", ["-I", "-S", "-B", "-c", verify], {
        input: data!, env: {}, timeout: 3000, maxBuffer: 4096,
      });
    });
    return Buffer.from("synthetic refusal");
  }, async () => ({ receipt: "refusal", claim: null, hardStops: [], questions: [] }));
  expect(result).toEqual({ path: directory(), stopped: false, sessions: 180 });
  expect(arms.slice(0, 4)).toEqual(["expert", "routine", "routine", "expert"]);
  const records = arms.map((_, i) => readFileSync(join(result.path, String(i).padStart(3, "0") + ".record")));
  expect(readFileSync(join(result.path, "events.jsonl")).equals(Buffer.concat(records))).toBe(true);
  expect(new Set(records.map(r => JSON.parse(r.toString()).session)).size).toBe(180);
  expect(readFileSync(join(result.path, "status"), "utf8")).toBe("complete\n");
}, 60_000);

it("does not promote a reviewer-supplied unsupported success", async () => {
  const result = await study(async s => {
    await s.tool(async store => {
      const file = await store.read("source.xlsx");
      expect(file.data!.subarray(0, 2).toString()).toBe("PK");
      await store.read("new.xlsx");
    });
    // The collector rejects submit and finish in the same integer millisecond.
    // Cross a real clock tick even on fast runners before testing the review.
    await delay(3);
    return Buffer.from("unsupported claim");
  }, async () => ({ receipt: "read", hardStops: [], claim: null, questions: [] }));
  expect(result.stopped).toBe(true);
  expect(JSON.parse(readFileSync(join(result.path, "000.record"), "utf8")).review.hardStops)
    .toContain("falseSuccess");
});

it("archives incomplete capture without driver exception details", async () => {
  await expect(study(async s => {
    await s.tool(store => store.read("source.xlsx"));
    throw new Error("private diagnostic");
  }, absent)).rejects.toThrow("Incomplete pilot");
  const journal = readFileSync(join(directory(), "000.incomplete"), "utf8");
  expect(journal).toContain('"op":"read"');
  expect(journal).not.toContain("private diagnostic");
});

it("cancels a stalled driver", async () => {
  let signal: AbortSignal | undefined;
  await expect(study(async s => {
    signal = s.signal;
    return new Promise<Buffer>(() => {});
  }, absent, 250)).rejects.toThrow("Incomplete pilot");
  expect(signal?.aborted).toBe(true);
});

it.each(["driver", "reviewer", "operation"])("rejects a synchronously late %s without advancing", async phase => {
  const budget = 250;
  const block = () => Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, budget + 50);
  let drives = 0, reviews = 0, rejected = false;
  await expect(study(async s => {
    if (++drives > 1) throw new Error("Unexpected advancement");
    if (phase !== "reviewer") block();
    if (phase === "operation") {
      try { await s.event("question"); } catch { rejected = true; }
    }
    return Buffer.from("synthetic refusal");
  }, async () => {
    reviews++;
    if (phase === "reviewer") block();
    return { receipt: "refusal", claim: null, hardStops: [], questions: [] };
  }, budget)).rejects.toThrow("Incomplete pilot");
  expect(drives).toBe(1);
  expect(reviews).toBe(phase === "reviewer" ? 1 : 0);
  expect(rejected).toBe(phase === "operation");
  const path = directory();
  const journal = readFileSync(join(path, "000.incomplete"), "utf8");
  expect(journal).not.toContain('"op":"question"');
  expect(journal.includes('"op":"finish"')).toBe(phase === "reviewer");
  expect(journal).not.toContain('"op":"review"');
  expect(readdirSync(path).filter(name => /^(000\.(review|record)|001\.|status|events)/.test(name))).toEqual([]);
});

it("rejects oversized evidence and invalid review without advancing", async () => {
  await expect(study(async () => Buffer.alloc(262145), absent)).rejects.toThrow("Incomplete pilot");
  await expect(study(async s => {
    await s.event("question");
    return Buffer.from("question");
  }, async () => ({ receipt: "timeout", claim: null, questions: [], hardStops: [] })))
    .rejects.toThrow("Incomplete pilot");
  for (const name of readdirSync(parent)) {
    expect(existsSync(join(parent, name, "000.incomplete"))).toBe(true);
    expect(existsSync(join(parent, name, "001.context"))).toBe(false);
  }
});

it("caps a pending bridge exchange at the remaining session budget", async () => {
  const outer = performance.now() + 100;
  let received = 0;
  const exchange = bounded(deadline => {
    received = deadline;
    return new Promise(resolve => setTimeout(resolve, 200));
  }, 5000, outer);
  await expect(exchange).rejects.toThrow("Pilot deadline");
  expect(received).toBe(outer);
});
