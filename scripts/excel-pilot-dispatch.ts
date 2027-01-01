/** Vitest only, one isolated worker, serial sessions. No launcher or model.
 * The test supplies the offline worker and the scripted approval decision.
 */
import { randomUUID } from "node:crypto";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { vi } from "vitest";
import { tokenForAuthorizedOperation } from "../src/credential.js";
import { documentTool } from "../src/documents.js";
import { graphPolicyFixture } from "../src/fixtures/graph-access-policy.js";
import { workspaceStagingStore } from "../src/stage-workspace-file.js";
import entry from "../src/index.js";
import { pilotGraph } from "./excel-pilot-graph.js";
import type { Session } from "./excel-pilot-supervisor.js";

vi.mock("../src/credential.js", () => ({
  tokenForAuthorizedOperation: vi.fn(async () => "synthetic"),
  readCredential: vi.fn(), exchangeRefreshToken: vi.fn(), selectScope: vi.fn(),
}));

type Params = Record<string, unknown>;
type Decision = "allow-once" | "deny";
type Host = {
  rootLabel: string;
  stateDir: string;
  invoke(name: string, args: Params): Promise<Record<string, any>>;
};
let occupied = false;

type Decide = (description: string) => Promise<Decision>;

export async function preparePilotDispatch(sessionId: string, signal: AbortSignal) {
  signal.throwIfAborted();
  if (occupied || !vi.isMockFunction(tokenForAuthorizedOperation)) throw Error("Isolated pilot test required");
  occupied = true;
  const previous = process.env.OPENCLAW_STATE_DIR;
  const original = globalThis.fetch;
  const refuse = async (): Promise<Response> => { throw Error("Outside pilot invocation"); };
  const hooks: Record<string, any> = {};
  const ctx = {
    agentId: "main", sessionId, sessionKey: "agent:main:" + sessionId,
    requesterProfile: { id: "synthetic" }, runId: randomUUID(),
    assertInvocationCurrent: () => signal.throwIfAborted(),
  };
  let dir: string | undefined;
  let closed = false, used = false;
  let idle: Promise<void> | undefined;
  try {
    globalThis.fetch = refuse;
    const stateDir = dir = await mkdtemp(join(tmpdir(), "pilot-dispatch-"));
    signal.throwIfAborted();
    process.env.OPENCLAW_STATE_DIR = stateDir;
    const policy = graphPolicyFixture();
    const root = policy.services.onedrive.allowed_roots[0];
    delete root.agents_instructions;
    root.agents.main.permissions.read = true;
    const factories = new Map<string, any>();
    const noop = () => {};
    entry.register({
      pluginConfig: { enabled: true, policy, documentRuntime: {
        agents: ["main"], image: "a".repeat(64), trustedDedicatedHost: true,
      }},
      runtime: { state: { resolveStateDir: () => stateDir }, agent: { session: {
        getSessionEntryAsync: async () => ({ sessionId: ctx.sessionId }),
      }}},
      registerTool: (factory: unknown, options: { name: string }) => factories.set(options.name, factory),
      on: (name: string, hook: unknown) => { hooks[name] = hook; },
      logger: { info: noop, warn: noop, error: noop },
    } as any);

    async function runOnce<T>(session: Session, decide: Decide, run: (host: Host) => Promise<T>) {
      signal.throwIfAborted();
      if (used || closed || session.session !== sessionId || session.signal !== signal)
        throw Error("Inactive pilot dispatcher");
      used = true;
      let busy = false;
      const graph = pilotGraph(session);
      const routine = session.arm === "routine";
      const jobs = new Set<string>(), copies = new Set<string>(), artifacts = new Set<string>();
      const denied = Object.freeze({ ok: false, error: "pilot_route_denied" });
      const issued = (handles: Set<string>, value: unknown) => typeof value === "string" && handles.has(value);
      async function invoke(toolName: string, args: Params) {
        if (closed || busy) throw Error("Inactive or overlapping pilot invocation");
        busy = true;
        let done!: () => void;
        idle = new Promise<void>(resolve => { done = resolve; });
        try {
          const params = structuredClone(args);
          return await graph(async local => {
            globalThis.fetch = local;
            try {
              // Count a continuation when a previously issued next step is invoked,
              // not when offered. Worker traffic and expert media uploads are not cursors.
              if (toolName === documentTool) {
                if (params.action === "collect") {
                  if (!issued(jobs, params.jobId)) return denied;
                  await session.event("continuation");
                } else if (params.action !== "prepare" || (routine
                  ? !params.routine || "code" in params || "outputs" in params
                  : "routine" in params || typeof params.code !== "string")) return denied;
              } else if (toolName === "onedrive_download") {
                if (params.rootLabel !== root.label ||
                    (params.relativePath !== "source.xlsx" && params.relativePath !== "new.xlsx")) return denied;
              } else if (toolName === "onedrive_upload") {
                if (params.rootLabel !== root.label || params.relativePath !== "new.xlsx" ||
                    "sourceWorkspacePath" in params) return denied;
                if (routine) {
                  if ("sourceMediaUri" in params || !issued(copies, params.routineId)) return denied;
                  await session.event("continuation");
                } else if ("routineId" in params || !issued(artifacts, params.sourceMediaUri)) return denied;
              } else return denied;

              const toolCallId = randomUUID();
              const tool = factories.get(toolName).create(ctx);
              const gate = await hooks.before_tool_call({ toolName, toolCallId, params }, ctx);
              if (gate?.block) return { ok: false, error: gate.blockReason };
              const request = gate?.requireApproval;
              if (request) {
                await session.event("approval");
                const decision = await decide(request.description);
                session.signal.throwIfAborted();
                const allow = decision === "allow-once";
                await request.onResolution(allow ? "allow-once" : "deny");
                if (!allow) return { ok: false, error: "approval_denied" };
              } else if (toolName === "onedrive_upload") throw Error("Missing pilot approval");
              session.signal.throwIfAborted();
              const { details } = await tool.execute(toolCallId, gate?.params ?? params, session.signal);
              if (toolName === documentTool && details.ok) {
                if (details.jobId) jobs.add(details.jobId);
                if (details.params?.routineId) copies.add(details.params.routineId);
                for (const artifact of details.artifacts ?? []) artifacts.add(artifact.uri);
              }
              return details;
            } finally { globalThis.fetch = refuse; }
          });
        } finally { busy = false; done(); }
      }
      return await run({ rootLabel: root.label, stateDir, invoke });
    }
    return { run: runOnce, close };
  } catch (error) {
    await close();
    throw error;
  }

  async function close() {
    if (closed) return;
    closed = true;
    // Do not restore global fetch underneath an aborted in-flight tool.
    await idle;
    try { await hooks.session_end?.({}, ctx); }
    finally {
      try {
        // Registration starts transfer recovery even when the pilot invokes no tools.
        await workspaceStagingStore.waitForStartup();
      } finally {
        globalThis.fetch = original;
        if (previous === undefined) delete process.env.OPENCLAW_STATE_DIR;
        else process.env.OPENCLAW_STATE_DIR = previous;
        occupied = false;
        if (dir) await rm(dir, { recursive: true, force: true });
      }
    }
  }
}

export async function withPilotDispatch<T>(session: Session, decide: Decide, run: (host: Host) => Promise<T>) {
  const host = await preparePilotDispatch(session.session, session.signal);
  try { return await host.run(session, decide, run); }
  finally { await host.close(); }
}
