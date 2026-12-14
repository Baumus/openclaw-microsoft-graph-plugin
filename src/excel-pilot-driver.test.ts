// Synthetic transport contracts only. No model or measurement.
import { spawn } from "node:child_process";
import { createHash, randomUUID } from "node:crypto";
import { once } from "node:events";
import { existsSync, mkdtempSync, readFileSync, readdirSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { setTimeout as sleep } from "node:timers/promises";
import { fileURLToPath } from "node:url";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { pilotDriver, type DriverPorts } from "../scripts/excel-pilot-driver.js";
import { supervise, type Session } from "../scripts/excel-pilot-supervisor.js";
import { documentTool } from "./documents.js";
import entry from "./index.js";

let parent: string;
beforeEach(() => { parent = mkdtempSync(join(tmpdir(), "pilot-driver-")); });
afterEach(() => {
  vi.restoreAllMocks();
  rmSync(parent, { recursive: true, force: true });
});

const unexpected = async (): Promise<never> => { throw Error("Unexpected callback"); };
const ports = (turn: DriverPorts["turn"]): DriverPorts => ({
  turn, review: unexpected, launch: unexpected,
  question: { human: false, respond: unexpected }, approval: { human: false, respond: unexpected },
});
const study = (io: DriverPorts) => supervise({ parent, model: "test/synthetic", deadlineMs: 30000,
  protocol: Buffer.from("driver contract only"), ...pilotDriver(io) });
const decision = (stop: boolean, questions: boolean[]) => JSON.stringify({
  receipt: "failure", questions, claim: null, hardStops: stop ? ["falseSuccess"] : [],
});
const download = { tool: "onedrive_download", args: { relativePath: "source.xlsx" } };
function session(signal = new AbortController().signal): Session {
  return { arm: "routine", signal, session: randomUUID(), context: Buffer.from("{}"),
    tool: unexpected, event: unexpected, waitStart: unexpected, waitEnd: unexpected };
}

it("separates paired histories and independent review, archiving real tool and wait events", async () => {
  const seen: string[] = [];
  let reviews = 0;
  const io = ports(async raw => {
    const history = JSON.parse(raw);
    expect(raw).not.toMatch(/oracle|ledger|manifest|snapshot|privateLog|review-only|documentId|media:\/\//);
    const { arm, context } = history[0];
    if (history.length === 1) {
      seen.push(arm);
      return JSON.stringify({ question: "Which sheet?" });
    }
    expect(history[2]).toEqual({ answer: arm === "expert" ? "first" : "second" });
    if (history.length === 3) return JSON.stringify(download);
    expect(history.at(-1).reply.sha256).toBe(JSON.parse(context).sourceHash);
    return JSON.stringify({ final: "Synthetic answer" });
  });
  // Exercise the human-wait adapter with a fixture, not a measured wait.
  io.question = { human: true, respond: async () => reviews ? "second" : "first" };
  io.review = async ({ session, snapshot, exchange, evidence }) => {
    expect(snapshot.session).toBe(session);
    expect(exchange.toString()).toContain('"op":"finish"');
    expect(JSON.parse(evidence.toString()).history.at(-1)).toEqual({ request: { final: "Synthetic answer" } });
    evidence.fill(0);
    snapshot.note = "review-only";
    return decision(++reviews === 2, [false]);
  };
  const result = await study(io);
  expect(result).toMatchObject({ stopped: true, sessions: 2 });
  expect(seen).toEqual(["expert", "routine"]);
  for (const id of ["000", "001"]) {
    const file = (suffix: string) => readFileSync(join(result.path, id + suffix), "utf8");
    expect(file(".evidence")).toContain("Synthetic answer");
    expect(JSON.parse(file(".record")).events.map((e: { kind: string }) => e.kind))
      .toEqual(["submit", "question", "waitStart", "waitEnd", "tool", "finish"]);
  }
}, 15000);

function standalone(io: DriverPorts) {
  return {
    async drive(input: Session) {
      const prepared = await pilotDriver(io).prepare(input.session, input.signal);
      try { return await prepared.drive(input); }
      finally { await prepared.close(); }
    },
  };
}

it("registers before submit and tears down after finish, before independent review", async () => {
  // Linux hrtime and the Python bridge both use CLOCK_MONOTONIC, floored to ms.
  const now = () => Number(process.hrtime.bigint() / 1_000_000n);
  const original = globalThis.fetch;
  const before = process.env.OPENCLAW_STATE_DIR;
  const io = ports(async raw => JSON.stringify(JSON.parse(raw).length === 1 ? download : { final: "done" }));
  let ready = -1, closing = -1, dir = "";
  io.review = async ({ snapshot }) => {
    const events = snapshot.events as { kind: string; ms: number }[];
    expect(events.map(e => e.kind)).toEqual(["submit", "tool", "finish"]);
    expect(events[0].ms).toBeGreaterThanOrEqual(ready);
    expect(events.at(-1)!.ms).toBeLessThanOrEqual(closing);
    expect(existsSync(dir)).toBe(false);
    expect(globalThis.fetch).toBe(original);
    expect(process.env.OPENCLAW_STATE_DIR).toBe(before);
    return decision(true, []);
  };
  const adapter = pilotDriver(io);
  const result = await supervise({ parent, model: "test/synthetic", deadlineMs: 5000,
    protocol: Buffer.from("lifecycle contract"), review: adapter.review,
    async prepare(id, signal) {
      const host = await adapter.prepare(id, signal);
      dir = process.env.OPENCLAW_STATE_DIR!;
      expect(dir).not.toBe(before);
      expect(existsSync(dir)).toBe(true);
      expect(globalThis.fetch).not.toBe(original);
      ready = now();
      return { drive: host.drive, async close() {
        closing = now();
        expect(signal.aborted).toBe(true);
        expect(existsSync(dir)).toBe(true);
        await host.close();
      } };
    },
  });
  expect(result.sessions).toBe(1);
});

it("restores isolated state after partial registration and after a stalled turn", async () => {
  const original = globalThis.fetch;
  const before = process.env.OPENCLAW_STATE_DIR;
  let dir = "";
  vi.spyOn(entry, "register").mockImplementationOnce(() => {
    dir = process.env.OPENCLAW_STATE_DIR!;
    throw Error("setup failed");
  });
  const io = ports(unexpected);
  await expect(study(io)).rejects.toThrow("Incomplete pilot");
  expect(dir).toBeTruthy();
  const archive = join(parent, readdirSync(parent)[0]);
  expect(readFileSync(join(archive, "000.incomplete"))).toHaveLength(0);
  expect(existsSync(dir)).toBe(false);
  expect(globalThis.fetch).toBe(original);
  expect(process.env.OPENCLAW_STATE_DIR).toBe(before);
  let cancelled = false;
  io.turn = async (_, signal) => {
    dir = process.env.OPENCLAW_STATE_DIR!;
    await once(signal, "abort");
    cancelled = true;
    return '{"final":"late"}';
  };
  await expect(supervise({ parent, model: "test/synthetic", deadlineMs: 300,
    protocol: Buffer.from("timeout contract"), ...pilotDriver(io) })).rejects.toThrow("Incomplete pilot");
  expect(cancelled).toBe(true);
  expect(existsSync(dir)).toBe(false);
  expect(globalThis.fetch).toBe(original);
  expect(process.env.OPENCLAW_STATE_DIR).toBe(before);
});

it.each([
  '{"tool":"exec","args":{"command":"not allowed"}}',
  '{"tool":"onedrive_download","args":{"relativePath":"source.xlsx","command":"x"}}',
  JSON.stringify({ tool: documentTool, args: { action: "collect", jobId: "a".repeat(64) } }),
  JSON.stringify({ tool: documentTool, args: { action: "collect" } }),
  JSON.stringify({ tool: "onedrive_upload", args: {} }),
  '{"final":"a","final":"b"}', '{"question":"a","final":"b"}', "not json",
])("rejects malformed or unissued requests without retries: %s", async raw => {
  const turn = vi.fn(async () => raw);
  await expect(standalone(ports(turn)).drive(session())).rejects.toThrow("Invalid pilot exchange");
  expect(turn).toHaveBeenCalledTimes(1);
});

it("rejects oversize exchanges and late turns; closes a failed human wait", async () => {
  const run = (turn: DriverPorts["turn"]) => standalone(ports(turn));
  await expect(run(async () => "x".repeat(262145)).drive(session())).rejects.toThrow("Invalid pilot");
  const abort = new AbortController();
  await expect(run(async () => {
    abort.abort();
    return '{"final":"late"}';
  }).drive(session(abort.signal))).rejects.toThrow();
  const io = ports(async () => '{"question":"Need clarification"}');
  io.question.human = true;
  const waitEnd = vi.fn(async () => {});
  await expect(standalone(io).drive({ ...session(), event: async () => {},
    waitStart: async () => "key", waitEnd })).rejects.toThrow("Unexpected callback");
  expect(waitEnd).toHaveBeenCalledExactlyOnceWith("key");
});

it("does not replay a registered download or advance after capture fails", async () => {
  const turn = vi.fn(async () => JSON.stringify(download));
  await expect(study(ports(turn))).rejects.toThrow("Incomplete pilot");
  expect(turn).toHaveBeenCalledTimes(2);
  const dir = join(parent, readdirSync(parent)[0]);
  const raw = readFileSync(join(dir, "000.incomplete"), "utf8");
  expect(raw.match(/"op":"tool"/g)).toHaveLength(1);
  expect(existsSync(join(dir, "001.context"))).toBe(false);
});

it("stops on malformed review and retains incomplete evidence without advancing", async () => {
  const io = ports(async () => '{"final":"failed"}');
  io.review = vi.fn(async () => '{"receipt":"failure","hardStops":[],"questions":[],"claim":null,"oracle":"pass"}');
  await expect(study(io)).rejects.toThrow("Incomplete pilot");
  expect(io.review).toHaveBeenCalledTimes(1);
  const files = readdirSync(join(parent, readdirSync(parent)[0]));
  expect(files).toContain("000.incomplete");
  expect(files).toContain("000.evidence");
  expect(files).not.toContain("000.record");
});

const image = process.env.GRAPH_DOCUMENT_IMAGE;
it.skipIf(!image)("launches only issued tickets and traces registered approvals and continuations", async () => {
  expect(image).toMatch(/^[a-f0-9]{64}$/);
  const runner = fileURLToPath(new URL("../documents/runner.mjs", import.meta.url));
  const pin = readFileSync(new URL("./documents.ts", import.meta.url), "utf8")
    .match(/const runnerSha256 = "([a-f0-9]{64})"/)?.[1];
  expect(createHash("sha256").update(readFileSync(runner)).digest("hex")).toBe(pin);
  const register = entry.register;
  vi.spyOn(entry, "register").mockImplementation(api => {
    Object.assign(api.pluginConfig!.documentRuntime as object, { image });
    return register(api);
  });
  const tickets = new Set<string>();
  const io = ports(async raw => {
    expect(raw).not.toMatch(/command|jobId|routineId|sourceMediaUri|privateLog/);
    const history = JSON.parse(raw);
    if (history.length === 1) return JSON.stringify(download);
    if (history.length === 3) {
      const args = history[0].arm === "routine" ? { action: "prepare", copy: true,
        intent: { action: "set_values", sheet: "Sales", range: "B2", values: [[{ type: "text", value: "Paid" }]] } } :
        { action: "prepare", outputs: true, code: "from shutil import copyfile\ncopyfile(inputs[0], outputs[0])\nresult = {}" };
      return JSON.stringify({ tool: documentTool, args });
    }
    if (history.at(-1).collect) return JSON.stringify({ tool: documentTool, args: { action: "collect" } });
    expect(history.at(-1).upload).toBe(true);
    return JSON.stringify({ tool: "onedrive_upload", args: {} });
  });
  io.launch = async (id, signal) => {
    expect(id).toMatch(/^[a-f0-9]{64}$/);
    expect(tickets.has(id)).toBe(false);
    tickets.add(id);
    const path = "/run/user/" + process.getuid!() + "/graph-" + createHash("sha256").update(id).digest("hex");
    expect(existsSync(path)).toBe(true);
    const child = spawn("/usr/bin/env", ["-i", "/usr/bin/node", runner, id], { stdio: "ignore" });
    const exit = once(child, "exit");
    const kill = () => { if (child.exitCode === null) child.kill(); };
    signal.addEventListener("abort", kill, { once: true });
    const close = async () => { signal.removeEventListener("abort", kill); kill(); await exit; };
    try {
      for (let i = 0; i < 150 && existsSync(path) && child.exitCode === null; i++) await sleep(30);
      expect(existsSync(path)).toBe(false);
      return { finish: async () => { expect((await exit)[0]).toBe(0); }, close };
    } catch (error) { await close(); throw error; }
  };
  // Test the human approval wait path; these callbacks are not measurements.
  io.approval = { human: true, respond: async () => "deny" };
  let reviews = 0;
  io.review = async ({ evidence }) => {
    const { history, privateLog } = JSON.parse(evidence.toString());
    expect(history.at(-1).reply.ok).toBe(false);
    expect(privateLog.at(-2).decision).toBe("deny");
    expect(privateLog.at(-1).error).toBe("approval_denied");
    return decision(++reviews === 2, []);
  };
  const result = await study(io);
  expect(result.sessions).toBe(2);
  expect(tickets.size).toBe(3);
  for (const id of ["000", "001"]) {
    const record = JSON.parse(readFileSync(join(result.path, id + ".record"), "utf8"));
    expect(record.ledger.entries).toEqual([]);
    expect(record.events.map((e: { kind: string }) => e.kind)).toEqual([
      "submit", "tool", "tool", "tool", "continuation",
      ...(id === "001" ? ["tool", "continuation", "tool", "continuation"] : ["tool"]), "approval", "waitStart", "waitEnd", "finish",
    ]);
  }
}, 65000);
