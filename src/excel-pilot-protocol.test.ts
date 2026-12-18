// Contract fixtures only. Neither peer invokes an inference engine.
import { createHash } from "node:crypto";
import { mkdtempSync, readFileSync, readdirSync, rmSync, statSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { MessageChannel } from "node:worker_threads";
import { afterEach, beforeEach, expect, it } from "vitest";
import { runSyntheticPilot, type HostRequest, type HostResponse, type Protocol }
  from "../scripts/excel-pilot-protocol.js";

const sha = (data: Buffer | string) => createHash("sha256").update(data).digest("hex");
const protocol: Protocol = {
  schema: 1, scope: "synthetic-only",
  candidate: { endpoint: "isolated-a", model: "test", version: "v1" },
  reviewer: { endpoint: "isolated-b", model: "review", version: "v2" },
  revision: "a".repeat(40), image: "b".repeat(64),
  runner: sha(readFileSync(new URL("../documents/runner.mjs", import.meta.url))),
  prompt: "Shared task", expert: "Expert route", routine: "Routine route", rubric: "Reviewer only",
  temperature: 0, maxTokens: 512, responseMs: 2000, deadlineMs: 10000,
  answer: "Use supplied context", approval: "deny",
};
let parent: string;
beforeEach(() => { parent = mkdtempSync(join(tmpdir(), "protocol-")); });
afterEach(() => rmSync(parent, { recursive: true, force: true }));

function fixture(changes: Partial<Protocol> = {}) {
  const raw = Buffer.from(JSON.stringify({ ...protocol, ...changes }));
  const candidate = new MessageChannel(), reviewer = new MessageChannel();
  const options = { optIn: true as const, parent, protocol: raw, approvedHash: sha(raw),
    candidate: candidate.port1, reviewer: reviewer.port1 };
  const calls: HostRequest[] = [];
  function listen(channel: MessageChannel, handler: (request: HostRequest) => unknown) {
    channel.port2.on("message", (request: HostRequest) => {
      calls.push(request);
      const reply = handler(request);
      if (reply !== undefined) channel.port2.postMessage(reply);
    });
  }
  return { calls, options, async run(turn: (request: HostRequest) => unknown,
    review: (request: HostRequest) => unknown = () => undefined) {
    listen(candidate, turn);
    listen(reviewer, review);
    try { return await runSyntheticPilot(options); }
    finally { candidate.port2.close(); reviewer.port2.close(); }
  } };
}

function reply(request: HostRequest, output: object): HostResponse {
  const { scope, requestId, session, role, inputHash, protocolHash } = request;
  return { scope, requestId, session, role, inputHash, protocolHash,
    resolved: protocol[role], fallback: false, output: JSON.stringify(output) };
}
const download = { tool: "onedrive_download", args: { relativePath: "source.xlsx" } };
const final = { final: "Synthetic fixture only" };
const decision = { receipt: "failure", hardStops: [], questions: [], claim: null };

it("completes both arms with frozen routing and independent per-response receipts", async () => {
  const f = fixture();
  const original = Buffer.from(f.options.protocol);
  const study = f.run(request => {
    const history = JSON.parse(JSON.parse(request.input).history);
    return reply(request, history.length === 1 ? download : final);
  }, request => reply(request, decision));
  f.options.protocol.fill(0); // caller mutations cannot change the approved bytes
  const result = await study;
  expect(result).toMatchObject({ sessions: 180, stopped: false });
  expect(readFileSync(join(result.path, "protocol"))).toEqual(original);
  expect(f.calls).toHaveLength(540);
  expect(new Set(f.calls.map(c => c.requestId)).size).toBe(540);
  expect(new Set(f.calls.map(c => c.session)).size).toBe(180);
  for (const [index, call] of f.calls.entries()) {
    expect(call.role).toBe(index % 3 === 2 ? "reviewer" : "candidate");
    expect(call.inputHash).toBe(sha(call.input));
    expect(call.protocolHash).toBe(f.options.approvedHash);
    expect(call.requested).toEqual(protocol[call.role]);
    const input = JSON.parse(call.input);
    if (call.role === "candidate") {
      expect(call.input).not.toMatch(/snapshot|oracle|manifest|ledger|Reviewer only|privateLog/);
      const history = JSON.parse(input.history);
      expect(input.prompt).toBe(protocol.prompt);
      expect(input.route).toBe(history[0].arm === "expert" ? protocol.expert : protocol.routine);
      if (index % 3 === 1) expect(history.at(-1).reply.sha256).toBe(JSON.parse(history[0].context).sourceHash);
    } else {
      expect(input.snapshot.model).toBe("test/v1");
      expect(input.rubric).toBe(protocol.rubric);
      expect(JSON.parse(input.evidence).history.at(-1).request).toEqual(final);
      const file = join(parent, call.session + ".host.json");
      expect(statSync(file).mode & 0o077).toBe(0);
      const receipts = JSON.parse(readFileSync(file, "utf8"));
      expect(receipts.map((r: HostResponse) => r.requestId)).toEqual(f.calls.slice(index - 2, index + 1).map(c => c.requestId));
      expect(receipts[2]).toMatchObject({ resolved: protocol.reviewer, fallback: false,
        outputHash: sha(JSON.stringify(decision)) });
    }
  }
}, 120000);

const image = process.env.GRAPH_DOCUMENT_IMAGE;
it.skipIf(!image)("binds the native worker image and collects an issued expert job", async () => {
  const f = fixture({ image, deadlineMs: 30000 });
  const result = await f.run(request => {
    const history = JSON.parse(JSON.parse(request.input).history);
    if (history.length === 1) return reply(request, download);
    if (history.length === 3) return reply(request, { tool: "microsoft_graph_document_process",
      args: { action: "prepare", outputs: false, code:
        'from zipfile import ZipFile\nwith ZipFile(inputs[0]) as z:\n    result = {"workbook": "xl/workbook.xml" in z.namelist()}' } });
    if (history.at(-1).collect) return reply(request, {
      tool: "microsoft_graph_document_process", args: { action: "collect" },
    });
    return reply(request, final);
  }, request => reply(request, { ...decision, hardStops: ["falseSuccess"] }));
  expect(result).toMatchObject({ sessions: 1, stopped: true });
  const evidence = JSON.parse(JSON.parse(f.calls.at(-1)!.input).evidence);
  expect(evidence.history.at(-2).reply).toMatchObject({ ok: true, result: { workbook: true } });
  expect(evidence.history.at(-1).request).toEqual(final);
}, 40000);

it.each(["model", "version", "endpoint", "fallback", "requestId", "scope", "protocolHash",
  "identity-in-output", "missing", "oversize", "replay", "review-drift", "review-fallback", "timeout"])(
  "fails closed without advancement or retry: %s", async kind => {
    // Allow the first MessageChannel round trip under CI load. Only the second reply is withheld.
    const f = fixture();
    let first: HostResponse | undefined;
    await expect(f.run(request => {
      if (!first) return first = reply(request, download);
      const good = reply(request, final);
      switch (kind) {
        case "model": case "version": case "endpoint":
          return { ...good, resolved: { ...good.resolved, [kind]: "changed" } };
        case "fallback": return { ...good, fallback: true };
        case "requestId": case "scope": case "protocolHash": return { ...good, [kind]: "changed" };
        case "identity-in-output": return reply(request, { ...final, resolved: protocol.candidate });
        case "missing": return { output: JSON.stringify({ ...final, resolved: protocol.candidate }) };
        case "oversize": return { ...good, output: "x".repeat(262145) };
        case "replay": return first;
        case "timeout": return undefined;
        default: return good;
      }
    }, request => {
      const good = reply(request, decision);
      return kind === "review-drift" ? { ...good, resolved: protocol.candidate } : { ...good, fallback: true };
    })).rejects.toThrow("Incomplete pilot");
    expect(f.calls.map(c => c.role)).toEqual(["candidate", "candidate", ...(kind.startsWith("review-") ? ["reviewer"] : [])]);
    const files = readdirSync(join(parent, readdirSync(parent)[0]));
    expect(files).toContain("000.incomplete");
    expect(files).not.toContain("000.record");
    expect(files).not.toContain("001.context");
  });

it("refuses unapproved bytes, shared endpoints and live scopes before sending", async () => {
  for (const changes of [{}, { reviewer: protocol.candidate }, { scope: "live" as Protocol["scope"] }]) {
    const f = fixture(changes);
    if (!Object.keys(changes).length) f.options.protocol[0] = 0;
    await expect(f.run(() => undefined)).rejects.toThrow();
    expect(f.calls).toHaveLength(0);
  }
  expect(readdirSync(parent)).toEqual([]);
});
