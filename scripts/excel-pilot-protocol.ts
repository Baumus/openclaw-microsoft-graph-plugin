/** Vitest only. The two dedicated local peers are trusted host processes,
 * never model code. See docs/excel-observations.md for the trust boundary. */
import { spawn } from "node:child_process";
import { createHash, randomUUID } from "node:crypto";
import { once } from "node:events";
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { setTimeout as sleep } from "node:timers/promises";
import { fileURLToPath } from "node:url";
import { MessagePort } from "node:worker_threads";
import { vi } from "vitest";
import { pilotDriver, type DriverPorts } from "./excel-pilot-driver.js";
import { supervise } from "./excel-pilot-supervisor.js";
import { bounded, check } from "./excel-pilot-supervisor-wire.js";
import entry from "../src/index.js";

type Route = { endpoint: string; model: string; version: string };
export type Protocol = {
  schema: 1; scope: "synthetic-only"; candidate: Route; reviewer: Route;
  revision: string; image: string; runner: string;
  prompt: string; expert: string; routine: string; rubric: string;
  temperature: number; maxTokens: number; deadlineMs: number; responseMs: number;
  answer: string; approval: "allow-once" | "deny";
};
type Binding = {
  scope: Protocol["scope"]; role: "candidate" | "reviewer"; protocolHash: string;
  session: string; requestId: string; inputHash: string;
};
export type HostRequest = Binding & {
  requested: Route; temperature: number; maxTokens: number;
  // Only this field goes to the isolated inference endpoint.
  input: string;
};
export type HostResponse = Binding & {
  resolved: Route; fallback: false; output: string;
};

const sha = (data: string | Buffer) => createHash("sha256").update(data).digest("hex");
const runner = fileURLToPath(new URL("../documents/runner.mjs", import.meta.url));
const limit = 262144;
function exact(value: unknown, names: string) {
  const keys = names.split(" ");
  check(value && typeof value === "object" && !Array.isArray(value) &&
    Object.keys(value).length === keys.length && keys.every(k => Object.hasOwn(value, k)));
}
function freeze(raw: Buffer, approved: string): Protocol {
  check(Buffer.isBuffer(raw) && raw.length <= limit && sha(raw) === approved);
  const p: Protocol = JSON.parse(new TextDecoder("utf8", { fatal: true }).decode(raw));
  check(Buffer.from(JSON.stringify(p)).equals(raw));
  exact(p, "schema scope candidate reviewer revision image runner prompt expert routine rubric temperature maxTokens deadlineMs responseMs answer approval");
  check(p.schema === 1 && p.scope === "synthetic-only");
  for (const route of [p.candidate, p.reviewer]) {
    exact(route, "endpoint model version");
    for (const id of [route.endpoint, route.model, route.version])
      check(typeof id === "string" && /^[A-Za-z0-9][A-Za-z0-9_.:-]{0,127}$/.test(id));
    check(!/^(latest|auto|default|fallback)$/i.test(route.version));
  }
  check(p.candidate.endpoint !== p.reviewer.endpoint);
  for (const text of [p.prompt, p.expert, p.routine, p.rubric, p.answer])
    check(typeof text === "string" && text.trim() && Buffer.byteLength(text) <= 32768);
  check(p.approval === "deny" || p.approval === "allow-once");
  check(Number.isSafeInteger(p.deadlineMs) && p.deadlineMs > 0 && p.deadlineMs <= 86400000 &&
    Number.isSafeInteger(p.responseMs) && p.responseMs > 0 && p.responseMs <= p.deadlineMs &&
    Number.isSafeInteger(p.maxTokens) && p.maxTokens > 0 && p.maxTokens <= 65536 &&
    Number.isFinite(p.temperature) && p.temperature >= 0 && p.temperature <= 2);
  check(typeof p.revision === "string" && /^[a-f0-9]{40}$/.test(p.revision) &&
    typeof p.image === "string" && /^[a-f0-9]{64}$/.test(p.image) &&
    p.runner === sha(readFileSync(runner)) &&
    p.runner === readFileSync(new URL("../src/documents.ts", import.meta.url), "utf8")
      .match(/const runnerSha256 = "([a-f0-9]{64})"/)?.[1]);
  return p; // fresh parse of the private byte snapshot, never shared by reference
}

// One outstanding request. No retry, redirect, identity inferred from output or
// handoff of the peer capability. Reject the first nonmatching response.
async function exchange(port: MessagePort, request: HostRequest, signal: AbortSignal, ms: number) {
  signal.throwIfAborted();
  const cancel = new AbortController();
  const stop = () => cancel.abort();
  port.once("close", stop);
  port.once("messageerror", stop);
  try {
    const reply = once(port, "message", { signal: AbortSignal.any([signal, cancel.signal]) });
    const [response] = await bounded(async () => {
      port.postMessage(request);
      return reply;
    }, ms);
    signal.throwIfAborted();
    const r: HostResponse = response;
    exact(r, "scope role protocolHash session requestId inputHash resolved fallback output");
    for (const k of ["scope", "role", "protocolHash", "session", "requestId", "inputHash"] as const)
      check(r[k] === request[k]);
    exact(r.resolved, "endpoint model version");
    const pin = request.requested;
    check(r.fallback === false && r.resolved.endpoint === pin.endpoint &&
      r.resolved.model === pin.model && r.resolved.version === pin.version);
    check(typeof r.output === "string" && Buffer.byteLength(r.output) <= limit);
    return r;
  } finally {
    cancel.abort();
    port.off("close", stop);
    port.off("messageerror", stop);
  }
}

const launch: DriverPorts["launch"] = async (id, signal) => {
  signal.throwIfAborted();
  check(/^[a-f0-9]{64}$/.test(id));
  const path = "/run/user/" + process.getuid!() + "/graph-" + sha(id);
  check(existsSync(path));
  const child = spawn("/usr/bin/node", [runner, id], { env: {}, stdio: "ignore" });
  const exit = new Promise<number | null>(resolve => {
    child.once("error", () => resolve(null));
    child.once("exit", resolve);
  });
  const kill = () => { if (child.exitCode === null) child.kill(); };
  signal.addEventListener("abort", kill, { once: true });
  const close = async () => { signal.removeEventListener("abort", kill); kill(); await exit; };
  try {
    for (let i = 0; i < 150 && existsSync(path) && child.exitCode === null; i++)
      await sleep(30, undefined, { signal });
    check(!existsSync(path) && child.exitCode === null);
    return { async finish() { check(await exit === 0); }, close };
  } catch (error) { await close(); throw error; }
};

export async function runSyntheticPilot(options: {
  optIn: true; parent: string; protocol: Buffer; approvedHash: string;
  candidate: MessagePort; reviewer: MessagePort;
}) {
  const { candidate, reviewer, approvedHash, parent } = options;
  check(options.optIn === true && candidate instanceof MessagePort &&
    reviewer instanceof MessagePort && candidate !== reviewer);
  try {
    check(Buffer.isBuffer(options.protocol) && options.protocol.length <= limit);
    const protocol = Buffer.from(options.protocol);
    const p = freeze(protocol, approvedHash);
    const model = p.candidate.model + "/" + p.candidate.version;
    async function send(role: Binding["role"], session: string, input: string, signal: AbortSignal) {
      check(Buffer.byteLength(input) <= (role === "candidate" ? 512 * 1024 : 32 * 1024 * 1024));
      const request: HostRequest = { role, session, input, inputHash: sha(input), requestId: randomUUID(),
        protocolHash: approvedHash, scope: p.scope, requested: p[role],
        temperature: p.temperature, maxTokens: p.maxTokens };
      const { output, ...metadata } = await exchange(role === "candidate" ? candidate : reviewer,
        request, signal, p.responseMs);
      return { output, receipt: { ...metadata, outputHash: sha(output) } };
    }

    // supervise serializes prepare -> drive -> close -> review. Never reuse
    // histories or receipts across arms.
    let session = "";
    let receipts: unknown[] = [];
    const driver = pilotDriver({
      launch,
      approval: { human: false, respond: async () => p.approval },
      question: { human: false, respond: async () => p.answer },
      async turn(history, signal) {
        const arm: unknown = JSON.parse(history)[0].arm;
        check(arm === "expert" || arm === "routine");
        const input = JSON.stringify({ prompt: p.prompt, route: p[arm], history });
        const result = await send("candidate", session, input, signal);
        receipts.push(result.receipt);
        return result.output;
      },
      async review({ session: id, evidence, snapshot, exchange, signal }) {
        check(session === id && snapshot.model === model && snapshot.protocolHash === approvedHash);
        const input = JSON.stringify({ rubric: p.rubric, snapshot, evidence: evidence.toString("utf8"),
          exchange: exchange.toString("base64") });
        const result = await send("reviewer", id, input, signal);
        // Keep trusted host metadata separate from the exact bridge review schema.
        writeFileSync(join(parent, id + ".host.json"), JSON.stringify([...receipts, result.receipt]),
          { flag: "wx", mode: 0o600, flush: true });
        return result.output;
      },
    });
    return await supervise({ parent, protocol, model, deadlineMs: p.deadlineMs, review: driver.review,
      async prepare(id, signal) {
        session = id;
        receipts = [];
        const register = entry.register;
        const spy = vi.spyOn(entry, "register").mockImplementationOnce(api => {
          Object.assign(api.pluginConfig!.documentRuntime as object, { image: p.image });
          return register(api);
        });
        try { return await driver.prepare(id, signal); }
        finally { spy.mockRestore(); }
      },
    });
  } finally {
    candidate.close();
    reviewer.close();
  }
}
