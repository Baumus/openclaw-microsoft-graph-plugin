import { createHash, randomBytes } from "node:crypto";
import { readFileSync } from "node:fs";
import { mkdir, mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { beforeEach, describe, expect, it, vi } from "vitest";

const mocks = vi.hoisted(() => ({ tokenForAuthorizedOperation: vi.fn() }));
vi.mock("./credential.js", async (importOriginal) => ({
  ...await importOriginal<typeof import("./credential.js")>(),
  tokenForAuthorizedOperation: mocks.tokenForAuthorizedOperation,
}));

import entry from "./index.js";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";

function key(): string { return randomBytes(32).toString("base64url"); }
function vaultPolicy() {
  const current = graphPolicyFixture();
  return { version: 2 as const, rules: current.rules, services: current.services };
}
function registeredTools(agentId: string, policy = vaultPolicy()) {
  const factories: Array<(context: any) => any> = [];
  entry.register({
    pluginConfig: { enabled: true, credentialVaultKey: key(), policy },
    runtime: { state: { resolveStateDir: () => "/synthetic-state-never-read-when-denied" } },
    registerTool: (factory: any) => factories.push(typeof factory === "function" ? factory : (factory as { create: any }).create), on: vi.fn(),
    logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() },
  } as any);
  return Object.fromEntries(factories.map((factory) => {
    const tool = factory({ agentId });
    return [tool.name, tool];
  }));
}

function registeredRuntime(agentId: string, workspaceDir?: string) {
  const factories: Array<(context: any) => any> = [];
  const hooks: Record<string, (...args: any[]) => Promise<any>> = {};
  entry.register({
    pluginConfig: { enabled: true, credentialVaultKey: key(), policy: vaultPolicy() },
    runtime: { state: { resolveStateDir: () => workspaceDir ?? "/synthetic-state-never-read-when-denied" } },
    registerTool: (factory: any) => factories.push(typeof factory === "function" ? factory : (factory as { create: any }).create), on: (name: string, handler: any) => { hooks[name] = handler; },
    logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() },
  } as any);
  return { hooks, tools: Object.fromEntries(factories.map((factory) => { const tool = factory({ agentId, sessionId: "denied-session", workspaceDir }); return [tool.name, tool]; })) };
}

beforeEach(() => mocks.tokenForAuthorizedOperation.mockReset());

describe("vault authorization ordering", () => {
  it("limits the listing agenda to one agent and the default calendar", async () => {
    const guide = readFileSync(new URL("../docs/OUTLOOK_AGENDA.md", import.meta.url), "utf8");
    const policy = JSON.parse(guide.split("```json\n")[1].split("```")[0]);
    const window = { action: "list_events", startDateTime: "2026-12-15T00:00:00+01:00",
      endDateTime: "2026-12-16T00:00:00+01:00", timeZone: "Europe/Berlin" };
    mocks.tokenForAuthorizedOperation.mockResolvedValue("synthetic-token");
    const fetchSpy = vi.spyOn(globalThis, "fetch").mockResolvedValue(Response.json({
      value: [{ id: "demo", subject: "Weekly planning" }],
    }));
    try {
      const read = registeredTools("main", policy).outlook_calendar_read;
      expect((await read.execute("agenda", window)).details).toMatchObject({ ok: true, items: [{ subject: "Weekly planning" }] });
      expect(String(fetchSpy.mock.calls[0][0])).toContain("/me/calendarView?");
      expect((await read.execute("other", { ...window, calendarId: "other" })).details.ok).toBe(false);
      const denied = registeredTools("ungranted", policy).outlook_calendar_read;
      expect((await denied.execute("denied", window)).details).toMatchObject({ error: "access_denied" });
      expect(fetchSpy).toHaveBeenCalledOnce();
      expect(mocks.tokenForAuthorizedOperation).toHaveBeenCalledOnce();
    } finally { fetchSpy.mockRestore(); }
  });
  it("denies before plugin-side key selection, vault access, decryption, or network", async () => {
    const fetchSpy = vi.spyOn(globalThis, "fetch");
    const response = await registeredTools("unauthorized-agent").outlook_calendar_read.execute("denied", { action: "list_calendars" });
    expect(response.details).toMatchObject({ ok: false, error: "access_denied" });
    expect(mocks.tokenForAuthorizedOperation).not.toHaveBeenCalled();
    expect(fetchSpy).not.toHaveBeenCalled();
    fetchSpy.mockRestore();
  });

  it("reaches vault credential access only after the exact operation is authorized", async () => {
    mocks.tokenForAuthorizedOperation.mockRejectedValueOnce(new Error("credential_vault_unavailable"));
    const response = await registeredTools("main").outlook_calendar_read.execute("authorized", { action: "list_calendars" });
    expect(response.details).toMatchObject({ ok: false, error: "credential_vault_unavailable" });
    expect(mocks.tokenForAuthorizedOperation).toHaveBeenCalledOnce();
    expect(mocks.tokenForAuthorizedOperation.mock.calls[0][0]).toMatchObject({ policy: { version: 2 } });
  });

  it.each([
    ["onedrive_upload", { rootLabel: "synthetic_documents", relativePath: "new.txt", sourceMediaUri: "media://inbound/new.txt" }],
    ["onedrive_update", { rootLabel: "synthetic_documents", relativePath: "existing.txt", sourceMediaUri: "media://inbound/existing.txt" }],
    ["onedrive_metadata_update", { rootLabel: "synthetic_documents", relativePath: "existing.txt", name: "renamed.txt" }],
    ["onedrive_create_folder", { rootLabel: "synthetic_documents", parentRelativePath: "", name: "new-folder" }],
    ["onedrive_delete", { rootLabel: "synthetic_documents", relativePath: "existing.txt" }],
  ])("denies %s before instruction credential access or Graph", async (toolName, params) => {
    const fetchSpy = vi.spyOn(globalThis, "fetch");
    const { hooks } = registeredRuntime("unauthorized-agent");
    await expect(hooks.before_tool_call({ toolName, params }, { agentId: "unauthorized-agent", sessionId: "denied-session", requester: { senderIsOwner: true, channel: "synthetic-channel" } }))
      .resolves.toEqual({ block: true, blockReason: "access_denied" });
    expect(mocks.tokenForAuthorizedOperation).not.toHaveBeenCalled();
    expect(fetchSpy).not.toHaveBeenCalled();
    fetchSpy.mockRestore();
  });

  it("requires separate read authority for instruction discovery after mutation authorization", async () => {
    const workspaceDir = await mkdtemp(join(tmpdir(), "microsoft-graph-vault-ordering-"));
    await mkdir(join(workspaceDir, "media", "inbound"), { recursive: true });
    const bytes = Buffer.from("n");
    await writeFile(join(workspaceDir, "media", "inbound", "new.txt"), bytes);
    const { hooks } = registeredRuntime("main", workspaceDir);
    const event = {
      toolName: "onedrive_upload",
      toolCallId: "instruction-read-authority",
      params: { rootLabel: "synthetic_documents", relativePath: "new.txt", sourceMediaUri: "media://inbound/new.txt", sourceSha256: createHash("sha256").update(bytes).digest("hex"), sourceByteSize: bytes.byteLength },
    };
    const context = { agentId: "main", sessionId: "denied-session", requester: { senderIsOwner: true, channel: "synthetic-channel" } };
    await expect(hooks.before_tool_call(event, context)).resolves.toEqual({ block: true, blockReason: "access_denied" });
    expect(mocks.tokenForAuthorizedOperation).not.toHaveBeenCalled();
    await (await import("./stage-workspace-file.js")).workspaceStagingStore.waitForStartup();
    await rm(workspaceDir, { recursive: true, force: true });
  });
});

describe("named connections", () => {
  const routes = [
    { agentId: "main", sessionKey: "agent:main:first", accountId: "work" },
    { agentId: "main", sessionKey: "agent:main:second", accountId: "personal" },
  ];
  function runtime(sessionAccounts?: typeof routes, sessionKey?: string) {
    const factories: Array<(context: any) => any> = [];
    const hooks: Record<string, (...args: any[]) => Promise<any>> = {};
    const first = graphPolicyFixture();
    const denied = graphPolicyFixture();
    denied.services.calendar.agents = {};
    denied.services.mail.agents = {};
    denied.services.contacts = { agents: {} };
    denied.services.todo.agents = {};
    denied.services.onedrive.allowed_roots = [];
    entry.register({
      pluginConfig: {
        enabled: true, credentialVaultKey: key(), policy: first, sessionAccounts,
        accounts: { work: first, personal: first, private: denied },
      },
      runtime: {
        state: { resolveStateDir: () => "/synthetic-graph-state" },
        agent: { session: { getSessionEntryAsync: async () => ({ sessionId: "account-session" }) } },
      },
      registerTool: (factory: any) => factories.push(typeof factory === "function" ? factory : (factory as { create: any }).create),
      on: (name: string, handler: any) => { hooks[name] = handler; },
      logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() },
    } as any);
    const context = { agentId: "main", sessionId: "account-session", sessionKey };
    const tools = Object.fromEntries(factories.map((factory) => {
      const tool = factory(context);
      return [tool.name, tool];
    }));
    return { tools, hooks, context };
  }

  it("selects just the bound account for discovery and concurrent implicit reads", async () => {
    mocks.tokenForAuthorizedOperation.mockResolvedValue("synthetic-token");
    const fetchSpy = vi.spyOn(globalThis, "fetch").mockImplementation(async () => Response.json({ value: [] }));
    try {
      const sessions = routes.map(route => runtime(routes, route.sessionKey));
      await Promise.all(sessions.map(async ({ tools }, i) => {
        const discovery = await tools.microsoft_graph_capabilities.execute("discover", {});
        expect(discovery.details.accountId).toBe(routes[i].accountId);
        expect(discovery.details).not.toHaveProperty("accounts");
        expect((await tools.microsoft_todo_read.execute("read", { action: "list_lists" })).details.ok).toBe(true);
      }));
      expect(mocks.tokenForAuthorizedOperation.mock.calls.map(([p]) => p.stateDir).sort()).toEqual([
        "/synthetic-graph-state/plugin-data/microsoft-graph/accounts/personal",
        "/synthetic-graph-state/plugin-data/microsoft-graph/accounts/work",
      ]);
    } finally { fetchSpy.mockRestore(); }
  });

  it("refuses ambiguous, missing, unauthorized and conflicting targets before default-list resolution and execution", async () => {
    const route = routes[0];
    for (const [bindings, sessionKey, accountId] of [
      [routes, undefined, "work"], [routes, "other", "work"], [[], route.sessionKey, undefined],
      [[route, route], route.sessionKey, undefined], [routes, route.sessionKey, "personal"],
      [[{ ...route, agentId: "other" }], route.sessionKey, undefined],
      [[{ ...route, accountId: "unknown" }], route.sessionKey, undefined],
      [[{ ...route, accountId: "private" }], route.sessionKey, undefined],
    ] as Array<[typeof routes, string | undefined, string | undefined]>) {
      const { tools, hooks, context } = runtime(bindings, sessionKey);
      const params = { action: "create_task", listSelector: "default", title: "Test", accountId };
      const gate = await hooks.before_tool_call({ toolName: "microsoft_todo_write", toolCallId: "deny", params }, context);
      expect(gate).toMatchObject({ block: true, blockReason: "access_denied" });
      expect((await tools.microsoft_graph_capabilities.execute("deny", { accountId })).details).toMatchObject({ ok: false, error: "access_denied" });
    }
    expect(mocks.tokenForAuthorizedOperation).not.toHaveBeenCalled();
  });

  it("binds default list discovery, native approval and task creation to the same implicit connection", async () => {
    const { tools, hooks, context } = runtime(routes, routes[0].sessionKey);
    const params = { action: "create_task", listSelector: "default", title: "Test" };
    mocks.tokenForAuthorizedOperation.mockResolvedValue("synthetic-token");
    const fetchSpy = vi.spyOn(globalThis, "fetch").mockImplementation(async (url, init) => {
      if (String(url).includes("/lists?")) return Response.json({ value: [{ id: "mine", displayName: "Tasks", wellknownListName: "defaultList", isOwner: true, isShared: false }] });
      return Response.json(init?.method === "POST" ? { id: "new" } : { isOwner: true, isShared: false });
    });
    try {
      const gate = await hooks.before_tool_call({ toolName: "microsoft_todo_write", toolCallId: "bound", params }, context);
      expect(gate.requireApproval.description).toContain("Connection: work");
      await gate.requireApproval.onResolution("allow-once");
      expect((await tools.microsoft_todo_write.execute("bound", params)).details.ok).toBe(true);
      expect(fetchSpy.mock.calls.some(([url, init]) => init?.method === "POST" && String(url).endsWith("/lists/mine/tasks"))).toBe(true);
      expect(new Set(mocks.tokenForAuthorizedOperation.mock.calls.map(([p]) => p.stateDir))).toEqual(new Set(["/synthetic-graph-state/plugin-data/microsoft-graph/accounts/work"]));
    } finally { fetchSpy.mockRestore(); }
  });

  it("discovers only granted connections and isolates concurrent credentials including legacy", async () => {
    const { tools } = runtime();
    const discovered = await tools.microsoft_graph_capabilities.execute("discover", {});
    expect(discovered.details.accounts.map((account: { accountId: string }) => account.accountId)).toEqual(["work", "personal"]);
    const calendar = tools.outlook_calendar_read;
    for (const accountId of ["private", "missing", "../work"]) {
      const response = await calendar.execute("denied", { action: "list_calendars", accountId });
      expect(response.details).toMatchObject({ ok: false, error: "access_denied" });
    }
    expect(mocks.tokenForAuthorizedOperation).not.toHaveBeenCalled();
    mocks.tokenForAuthorizedOperation.mockResolvedValue("synthetic-token");
    const fetchSpy = vi.spyOn(globalThis, "fetch").mockImplementation(async () => new Response(JSON.stringify({ value: [] })));
    try {
      const results = await Promise.all(["work", "personal", undefined].map((accountId) =>
        calendar.execute(`read-${accountId ?? "legacy"}`, { action: "list_calendars", accountId })));
      for (const response of results) expect(response.details).toMatchObject({ ok: true });
    } finally {
      fetchSpy.mockRestore();
    }
    expect(mocks.tokenForAuthorizedOperation.mock.calls.map(([input]) => input.stateDir).sort()).toEqual([
      "/synthetic-graph-state",
      "/synthetic-graph-state/plugin-data/microsoft-graph/accounts/personal",
      "/synthetic-graph-state/plugin-data/microsoft-graph/accounts/work",
    ]);
  });

  it("does not let an unchanged mutation reuse a native approval from another connection", async () => {
    const { tools, hooks, context } = runtime();
    const toolName = "outlook_mail_write";
    const toolCallId = "cross-account-approval";
    const params = { action: "send_draft", messageId: "synthetic", accountId: "work" };
    const gate = await hooks.before_tool_call({ toolName, toolCallId, params }, context);
    expect(gate.requireApproval.description).toContain("Connection: work");
    await gate.requireApproval.onResolution("allow-once");
    const result = await tools[toolName].execute(toolCallId, { ...params, accountId: "personal" });
    expect(result.details).toMatchObject({ ok: false, error: "approval_context_invalid_or_changed" });
    expect(mocks.tokenForAuthorizedOperation).not.toHaveBeenCalled();
  });
});
