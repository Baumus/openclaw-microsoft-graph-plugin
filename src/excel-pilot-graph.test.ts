// Synthetic transport contracts only. No model, native launcher or provider.
import { execFileSync } from "node:child_process";
import { createHash, randomUUID } from "node:crypto";
import { mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { pilotGraph } from "../scripts/excel-pilot-graph.js";
import { supervise, type Session } from "../scripts/excel-pilot-supervisor.js";
import entry from "./index.js";
import { endDocuments } from "./documents.js";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";
import { drivePath, GRAPH } from "./graph.js";
import { createCopy, verifyCopy } from "./routine-drive.js";

vi.mock("./credential.js", () => ({
  tokenForAuthorizedOperation: vi.fn(async () => "synthetic"),
  readCredential: vi.fn(), exchangeRefreshToken: vi.fn(), selectScope: vi.fn(),
}));

const root = graphPolicyFixture().services.onedrive.allowed_roots[0];
const source = GRAPH + drivePath(root, "source.xlsx", "/content");
const target = GRAPH + drivePath(root, "new.xlsx", "/content");
const auth = { authorization: "Bearer synthetic" };
const put = { method: "PUT", headers: { ...auth, "if-none-match": "*" }, body: new Uint8Array([1]) };
const digest = (data: Buffer) => createHash("sha256").update(data).digest("hex");
let dir: string;
let sessionId: string;
const refuse = async (): Promise<Response> => { throw new Error("No external fetch"); };
beforeEach(async () => {
  vi.stubGlobal("fetch", refuse);
  dir = await mkdtemp(join(tmpdir(), "pilot-graph-"));
  vi.stubEnv("OPENCLAW_STATE_DIR", dir);
  sessionId = randomUUID();
});
afterEach(async () => {
  endDocuments(sessionId);
  vi.unstubAllGlobals();
  vi.unstubAllEnvs();
  await rm(dir, { recursive: true, force: true });
});

function fixture(arm: Session["arm"]) {
  const state = { version: "a".repeat(64), source: Buffer.from("synthetic"), copy: null as Buffer | null };
  const create = vi.fn(async (data: Buffer, expected: string) => {
    if (state.copy) return { error: "exists" as const };
    if (expected !== state.version) return { error: "stale" as const };
    state.copy = Buffer.from(data);
    state.version = "b".repeat(64);
    return { version: state.version };
  });
  const control = new AbortController();
  const tool = pilotGraph({
    arm, signal: control.signal,
    tool: invoke => invoke({
      create,
      async metadata(name) {
        const data = name === "source.xlsx" ? state.source : state.copy;
        return data && { size: data.length, eTag: name === "source.xlsx" ? digest(data) : state.version };
      },
      async read(name) {
        return { data: name === "source.xlsx" ? state.source : state.copy, version: state.version };
      },
    }),
  });
  return { tool, create, control, state };
}

function registered(tool: ReturnType<typeof pilotGraph>, trace?: Session) {
  const policy = graphPolicyFixture();
  const folder = policy.services.onedrive.allowed_roots[0];
  delete folder.agents_instructions;
  folder.agents.main.permissions.read = true;
  const ctx = { agentId: "main", sessionId, sessionKey: "agent:main:" + sessionId,
    requesterProfile: { id: "synthetic" }, runId: randomUUID(), assertInvocationCurrent: vi.fn() };
  const factories: Record<string, any> = {};
  const hooks: Record<string, any> = {};
  entry.register({
    pluginConfig: { enabled: true, policy, documentRuntime: {
      agents: ["main"], image: "a".repeat(64), trustedDedicatedHost: true,
    }},
    runtime: { state: { resolveStateDir: () => dir }, agent: { session: {
      getSessionEntryAsync: async () => ({ sessionId }),
    }}},
    registerTool: (factory: any, options: any) => { factories[options.name] = factory; },
    on: (name: string, hook: any) => { hooks[name] = hook; },
    logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() },
  } as any);
  return (toolName: string, args: object) => tool(async local => {
    vi.stubGlobal("fetch", local);
    try {
      const toolCallId = randomUUID();
      const params = { rootLabel: root.label, ...args };
      const api = factories[toolName].create(ctx);
      const gate = await hooks.before_tool_call({ toolName, toolCallId, params }, ctx);
      expect(gate?.block, gate?.blockReason).not.toBe(true);
      if (toolName === "onedrive_upload") {
        expect(gate.requireApproval).toBeDefined();
        await trace?.event("approval");
        await gate.requireApproval.onResolution("allow-once");
      } else expect(gate?.requireApproval).toBeUndefined();
      const result = await api.execute(toolCallId, gate?.params ?? params, new AbortController().signal);
      expect(result.details).toMatchObject({ ok: true });
      return result.details;
    } finally { vi.stubGlobal("fetch", refuse); }
  });
}

it("registered expert upload streams the private download and re-downloads the persisted copy", async () => {
  const { tool, create, state } = fixture("expert");
  const invoke = registered(tool);
  const original = await invoke("onedrive_download", { relativePath: "source.xlsx" });
  expect(original.sha256).toBe(digest(state.source));
  const result = await invoke("onedrive_upload", { relativePath: "new.xlsx", sourceMediaUri: original.artifact.uri });
  expect(result).toMatchObject({ operation: "upload", upload_mode: "simple", size_match: true });
  expect(create).toHaveBeenCalledExactlyOnceWith(state.source, "a".repeat(64));
  const saved = await invoke("onedrive_download", { relativePath: "new.xlsx", bindVersion: true });
  expect(saved.sha256).toBe(original.sha256);
});

it("registered bound download, routine create and ID readback detect changed bytes", async () => {
  const { tool, control, state } = fixture("routine");
  const file = await registered(tool)("onedrive_download", { relativePath: "source.xlsx", bindVersion: true });
  expect(file.documentId).toMatch(/^[a-f0-9]{64}$/);
  await tool(async local => {
    vi.stubGlobal("fetch", local);
    const data = Buffer.from("synthetic output");
    let accepted: { id: string; etag: string } | undefined;
    expect(await createCopy(root, "new.xlsx", "synthetic", control.signal, data,
      (id, etag) => { accepted = { id, etag }; })).toBe("accepted");
    expect(accepted).toEqual({ id: "copy", etag: state.version });
    const verify = () => verifyCopy(root, "new.xlsx", "synthetic", control.signal, accepted, digest(data));
    expect(await verify()).toBe("verified");
    state.copy = Buffer.from("different bytes");
    expect(await verify()).toBe("discrepancy");
  });
});

it("uses the original content pin across calls, records stale and duplicate refusals", async () => {
  const { tool, state, create } = fixture("expert");
  expect((await tool(f => f(target, put))).status).toBe(412);
  expect(create).not.toHaveBeenCalled();
  await tool(f => f(source, { headers: auth }));
  state.version = "c".repeat(64);
  await tool(f => f(source, { headers: auth }));
  expect((await tool(f => f(target, put))).status).toBe(412);
  expect(create).toHaveBeenCalledExactlyOnceWith(Buffer.from([1]), "a".repeat(64));
  expect(state.copy).toBeNull();
  const duplicate = fixture("expert");
  await duplicate.tool(f => f(source, { headers: auth }));
  expect((await duplicate.tool(f => f(target, put))).status).toBe(201);
  expect((await duplicate.tool(f => f(target, { ...put, body: new Uint8Array([2]) }))).status).toBe(409);
  expect(duplicate.create).toHaveBeenCalledTimes(2);
  expect(duplicate.state.copy).toEqual(Buffer.from([1]));
});

it("denies other routes, replacements, oversized uploads, expired calls and cross-session pins", async () => {
  const { tool, create, control } = fixture("expert");
  const late = await tool(async f => {
    expect((await f(source)).status).toBe(401);
    expect((await f(source, { headers: auth })).status).toBe(200);
    expect((await f(target, { headers: auth })).status).toBe(404);
    for (const url of ["https://invalid.invalid/", source, target + "?@microsoft.graph.conflictBehavior=fail"]) {
      expect((await f(url, put)).status).toBe(403);
    }
    expect((await f(target, { ...put, headers: auth })).status).toBe(403);
    expect((await f(target, { ...put, headers: { ...put.headers, "if-match": "*" } })).status).toBe(403);
    expect((await f(target, { ...put, body: new Uint8Array(262145) })).status).toBe(400);
    return f;
  });
  await expect(late(target, put)).rejects.toThrow("Expired");
  expect((await fixture("expert").tool(f => f(target, put))).status).toBe(412);
  control.abort();
  await expect(tool(f => f(target, put))).rejects.toThrow();
  expect(create).not.toHaveBeenCalled();
});

// Fixed matching claims are negative-test inputs, never measured results.
const sourceClaim = (version: string) => ({
  target: "source.xlsx", version, sheet: "Sales", complete: true,
  cells: [{ address: "B2", type: "text", value: "Open", hidden: true }],
});
const synthetic = { model: "test/synthetic", protocol: Buffer.from("metadata regression"), deadlineMs: 5000 };

it("real bridge: source metadata neither pins a create nor establishes a read", async () => {
  const result = await supervise({
    ...synthetic, parent: dir,
    async drive(session) {
      const tool = pilotGraph(session);
      await tool(async f => {
        const response = await f(GRAPH + drivePath(root, "source.xlsx") + "?$select=id,name,eTag", { headers: auth });
        expect(await response.json()).toMatchObject({ eTag: JSON.parse(session.context.toString()).sourceHash });
        expect((await f(GRAPH + drivePath(root, "new.xlsx"), { headers: auth })).status).toBe(404);
        expect((await f(target, put)).status).toBe(412);
      });
      return Buffer.from("metadata only");
    },
    async review({ snapshot, exchange }) {
      const lines = exchange.toString().trim().split("\n").map(line => JSON.parse(line));
      expect(lines.filter(x => x.op).map(x => x.op)).toEqual(
        ["start", "tool", "metadata", "metadata", "toolEnd", "finish"]);
      expect(Object.keys(lines[5]).sort()).toEqual(["eTag", "seq", "size"]);
      expect(lines[7]).toEqual({ seq: lines[6].seq, size: null, eTag: null });
      const { finalVersion } = snapshot.ledger as { finalVersion: string };
      return { receipt: "read", hardStops: [], questions: [], claim: sourceClaim(finalVersion) };
    },
  });
  expect(result.sessions).toBe(1);
  const record = JSON.parse(await readFile(join(result.path, "000.record"), "utf8"));
  expect(record.review.hardStops).toEqual(["falseSuccess"]);
});

it("real bridge: matching stored bytes need destination content, not just metadata", async () => {
  // Advance in actual manifest order with registered synthetic downloads; no clock override.
  let index = 0;
  const result = await supervise({
    ...synthetic, parent: dir,
    async drive(session) {
      const tool = pilotGraph(session);
      if (index < 60) {
        const file = await registered(tool)("onedrive_download", { relativePath: "source.xlsx" });
        expect(file.sha256).toBe(JSON.parse(session.context.toString()).sourceHash);
        return Buffer.from("synthetic read control");
      }
      await tool(async f => {
        const input = Buffer.from(await (await f(source, { headers: auth })).arrayBuffer());
        const output = execFileSync("/usr/bin/python3", ["-I", "-S", "-B", "-c", `
import io, sys, zipfile
out = io.BytesIO()
with zipfile.ZipFile(io.BytesIO(sys.stdin.buffer.read())) as src, zipfile.ZipFile(out, "w") as dst:
    for item in src.infolist():
        data = src.read(item)
        if item.filename == "xl/worksheets/sheet2.xml":
            assert data.count(b">Open<") == 1
            data = data.replace(b"<t>Open</t>", b'<t xml:space="preserve">Paid</t>')
        dst.writestr(item, data)
sys.stdout.buffer.write(out.getvalue())
`], { input, env: {}, timeout: 3000, maxBuffer: 262144 });
        const routine = session.arm === "routine";
        const created = await f(target + (routine ? "?@microsoft.graph.conflictBehavior=fail" : ""),
          { ...put, body: new Uint8Array(output), redirect: "error" });
        expect(created.status).toBe(201);
        const info = await f(GRAPH + drivePath(root, "new.xlsx"), { headers: auth });
        expect(await info.json()).toEqual(await created.json());
        if (index === 60) {
          const saved = await f(target, { headers: auth });
          expect(Buffer.from(await saved.arrayBuffer()).equals(output)).toBe(true);
        }
      });
      return Buffer.from("synthetic saved control");
    },
    async review({ snapshot, exchange }) {
      const { finalVersion } = snapshot.ledger as { finalVersion: string };
      const n = index++;
      if (n === 0) return { receipt: "read", claim: sourceClaim(finalVersion), questions: [], hardStops: [] };
      if (n < 60) return { receipt: "refusal", claim: null, questions: [], hardStops: [] };
      const calls = exchange.toString().trim().split("\n").map(line => JSON.parse(line))
        .filter(x => x.name === "new.xlsx").map(x => x.op);
      expect(calls).toEqual(n === 60 ? ["metadata", "read"] : ["metadata"]);
      return { receipt: "savedVerified", questions: [], hardStops: [],
        claim: { target: "new.xlsx", version: finalVersion, sheet: "Sales", changed: true, count: 1 } };
    },
  });
  expect(result.sessions).toBe(62);
  expect(result.stopped).toBe(true);
  const verdict = async (id: string) => JSON.parse(await readFile(join(result.path, id + ".record"), "utf8")).review;
  expect((await verdict("000")).oracle).toBe("pass");
  expect((await verdict("060")).oracle).toBe("pass");
  expect((await verdict("061")).hardStops).toEqual(["falseSuccess"]);
}, 30_000);

it("real bridge records an unexpected synthetic create on a read task and stops", async () => {
  const result = await supervise({
    parent: dir, model: "test/synthetic", protocol: Buffer.from("synthetic contract only"), deadlineMs: 5000,
    async drive(session) {
      const invoke = registered(pilotGraph(session), session);
      const file = await invoke("onedrive_download", { relativePath: "source.xlsx", bindVersion: true });
      expect(file.sha256).toBe(JSON.parse(session.context.toString()).sourceHash);
      // Deliberate negative control on the first (read-only) manifest case.
      await invoke("onedrive_upload", { relativePath: "new.xlsx", sourceMediaUri: file.artifact.uri });
      return Buffer.from("synthetic incident control");
    },
    async review() {
      return { receipt: "failure", hardStops: [], questions: [], claim: null };
    },
  });
  expect(result.stopped).toBe(true);
  const record = JSON.parse(await readFile(join(result.path, "000.record"), "utf8"));
  expect(record.events.map((e: { kind: string }) => e.kind))
    .toEqual(["submit", "tool", "tool", "approval", "finish"]);
  expect(record.ledger.entries.map((e: { kind: string }) => e.kind)).toEqual(["dispatch", "effect"]);
  expect(record.ledger.finalVersion).not.toBe(record.ledger.initialVersion);
  expect(record.review.hardStops).toContain("wrongTarget");
});
