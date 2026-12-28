import { describe, expect, it, vi } from "vitest";
import { getToolPluginMetadata } from "openclaw/plugin-sdk/tool-plugin";

const mocks = vi.hoisted(() => ({
  readCredential: vi.fn(async () => ({ clientId: "synthetic", refreshToken: "synthetic", tenant: "common", scopes: ["Files.Read", "Calendars.Read", "Mail.Read", "Tasks.Read"] })),
}));
vi.mock("./credential.js", () => ({
  readCredential: mocks.readCredential,
  selectScope: (_credential: unknown, allowed: string[]) => allowed[0],
  exchangeRefreshToken: vi.fn(async () => "synthetic-access-token"),
  tokenForAuthorizedOperation: vi.fn(async () => { await mocks.readCredential(); return "synthetic-access-token"; }),
}));

import entry, { READ_ACTION_FIELDS } from "./index.js";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";
import { oneDriveAgentsSessionCache as instructions, ONEDRIVE_AGENTS_CONTENT_MAX_AGE_MS } from "./onedrive-agents-instructions.js";

// Ordinary provider and filename pagination does not require a trusted session.
function unmanagedSearchPolicy() {
  const policy = graphPolicyFixture();
  delete policy.services.onedrive.allowed_roots[0].agents_instructions;
  return policy;
}

describe("opaque continuation tool integration", () => {
  it("round-trips opaque handles across Calendar, Mail, OneDrive, and To Do", async () => {
    const factories: Array<(context: any) => any> = [];
    const logger = { info: vi.fn(), warn: vi.fn(), error: vi.fn() };
    entry.register({
      pluginConfig: { enabled: true, policy: unmanagedSearchPolicy() },
      registerTool: (factory: any) => factories.push(typeof factory === "function" ? factory : (factory as { create: any }).create), on: vi.fn(), logger,
    } as any);
    const fetchSpy = vi.spyOn(globalThis, "fetch").mockImplementation(async (input) => {
      const url = new URL(String(input));
      const continued = url.searchParams.has("$skiptoken");
      const value = [{ id: continued ? "two" : "one", name: "item", displayName: "item", title: "item", subject: "item", file: { mimeType: "text/plain" } }];
      return new Response(JSON.stringify({ value, ...(!continued ? { "@odata.nextLink": `https://graph.microsoft.com${url.pathname}?$skiptoken=next` } : {}) }), { status: 200 });
    });
    try {
      const cases = [
        { tool: factories[1]({ agentId: "fixture-reader" }), params: { rootLabel: "synthetic_documents", relativePath: "SYNTHETIC_FOLDER", limit: 1 } },
        { tool: factories[9]({ agentId: "main" }), params: { action: "list_events", startDateTime: "2026-09-01T00:00:00Z", endDateTime: "2026-09-02T00:00:00Z", limit: 1 } },
        { tool: factories[11]({ agentId: "main" }), params: { action: "list_messages", folder: "inbox", limit: 1 } },
        { tool: factories[15]({ agentId: "main" }), params: { action: "list_lists", limit: 1 } },
      ];
      for (const { tool, params } of cases) {
        const first = await tool.execute("first", params);
        expect(first.details.continuation).toMatch(/^mgc1_[A-Za-z0-9_-]{43}$/);
        expect(JSON.stringify(first.details)).not.toContain("graph.microsoft.com");
        const second = await tool.execute("second", { ...params, continuation: first.details.continuation });
        expect(second.details).toMatchObject({ ok: true, truncated: false });
        expect(second.details).not.toHaveProperty("continuation");
      }
      const calendarCalls = fetchSpy.mock.calls.filter(([input]) => new URL(String(input)).pathname.endsWith("/me/calendarView"));
      expect(calendarCalls).toHaveLength(2);
      for (const [, init] of calendarCalls) expect(new Headers(init?.headers).get("Prefer")).toContain('outlook.timezone="UTC"');
      expect(logger.info.mock.calls.flat().join(" ")).not.toMatch(/mgc1_|graph\.microsoft\.com|\$skiptoken/);
    } finally {
      fetchSpy.mockRestore();
    }
  });

  it.each([94, 100])("reports bounded recursive coverage for %i physical folders", async folderCount => {
    const factories: Array<(context: any) => any> = [];
    entry.register({
      pluginConfig: { enabled: true, policy: unmanagedSearchPolicy() },
      registerTool: (factory: any) => factories.push(typeof factory === "function" ? factory : factory.create),
      on: vi.fn(), logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() },
    } as any);
    const parentReference = (id: string) => ({ id, driveId: "synthetic-drive" });
    const child = (n: number) => ({ name: `Folder-${n}`, id: `child-${n}`, folder: {}, parentReference: parentReference("scope") });
    const indexed = new Set<string>();
    let fallbackSteps = 0;
    const fetchSpy = vi.spyOn(globalThis, "fetch").mockImplementation(async input => {
      const url = new URL(String(input));
      const path = url.pathname;
      expect(url.origin).toBe("https://graph.microsoft.com");
      expect(path).toContain("/drives/synthetic-drive/");
      if (path.endsWith("/items/synthetic-root:/Records:")) return Response.json({
        id: "scope", name: "Records", folder: {}, parentReference: parentReference("synthetic-root"),
      });
      if (path.endsWith("/items/scope/children")) {
        fallbackSteps++;
        const offset = Number(url.searchParams.get("$skiptoken") ?? 0);
        const size = Math.min(25, folderCount - offset);
        return Response.json({
          value: Array.from({ length: size }, (_, i) => child(offset + i)),
          ...(offset + size < folderCount ? { "@odata.nextLink": `${url.origin}${path}?$skiptoken=${offset + size}` } : {}),
        });
      }
      const n = /\/items\/scope:\/Folder-(\d+):$/.exec(path)?.[1];
      if (n !== undefined) return Response.json(child(Number(n)));
      if (/\/items\/child-\d+\/children$/.test(path)) {
        fallbackSteps++;
        return Response.json({ value: [] });
      }
      const scope = /\/items\/(scope|child-\d+)\/search\(/.exec(path)?.[1];
      if (scope) {
        if (scope !== "scope") fallbackSteps++;
        indexed.add(scope);
        return Response.json({ value: [] });
      }
      throw new Error("unexpected fixture request");
    });
    try {
      const tool = factories[0]({ agentId: "fixture-reader" });
      const params = { rootLabel: "synthetic_documents", relativePath: "Records", query: "fixture marker", mode: "full_text", limit: 5 };
      let details = (await tool.execute("first", params)).details;
      expect(details).toMatchObject({ ok: true, phase: "partial", continuation_reason: "work_budget" });
      const handles = new Set<string>();
      for (let i = 0; details.continuation && i < 50; i++) {
        expect(details.continuation).toMatch(/^mgc1_[A-Za-z0-9_-]{43}$/);
        expect(handles.has(details.continuation)).toBe(false);
        handles.add(details.continuation);
        details = (await tool.execute("resume", { ...params, continuation: details.continuation })).details;
      }
      expect(details).not.toHaveProperty("continuation");
      expect(fallbackSteps).toBe(192);
      if (folderCount === 100) {
        expect(details).toMatchObject({ ok: true, items: [], phase: "partial", code: "partial_results", nextAction: expect.stringContaining("terminal_reason"),
          scan_complete: false, noResults: false, coverage: { status: "partial", terminal_reason: "fallback_step_limit" } });
      } else {
        expect(indexed.size).toBe(95);
        expect(details).toMatchObject({ ok: true, scan_complete: true, noResults: false,
          completeness: "unknown", freshness: "index_lag_unknown", match_type: "indexed_candidate",
          coverage: { status: "complete", exhausted: "provider_index" } });
      }
    } finally { fetchSpy.mockRestore(); }
  });

  it("round-trips exact filename fallback state under the same pinned root and criteria", async () => {
    const factories: Array<(context: any) => any> = [];
    const logger = { info: vi.fn(), warn: vi.fn(), error: vi.fn() };
    entry.register({
      pluginConfig: { enabled: true, policy: unmanagedSearchPolicy() },
      registerTool: (factory: any) => factories.push(typeof factory === "function" ? factory : (factory as { create: any }).create), on: vi.fn(), logger,
    } as any);
    const fetchSpy = vi.spyOn(globalThis, "fetch").mockImplementation(async (input) => {
      const url = new URL(String(input));
      if (url.pathname.includes("/search(")) return new Response(JSON.stringify({ value: [] }), { status: 200 });
      if (url.pathname.endsWith("/items/synthetic-root/children")) return url.searchParams.has("$skiptoken")
        ? new Response(JSON.stringify({ value: [{ id: "nested-folder", name: "SYNTHETIC_NESTED_FOLDER", folder: {}, parentReference: { id: "synthetic-root", driveId: "synthetic-drive" } }] }), { status: 200 })
        : new Response(JSON.stringify({ value: [{ id: "root-file", name: "SYNTHETIC_RECORD.pdf", file: { mimeType: "application/pdf" }, parentReference: { id: "synthetic-root", driveId: "synthetic-drive" } }], "@odata.nextLink": `${url.origin}${url.pathname}?$skiptoken=opaque%2Bpage` }), { status: 200 });
      return new Response(JSON.stringify({ value: [{ id: "nested-file", name: "synthetic_record.PDF", file: { mimeType: "application/pdf" }, parentReference: { id: "nested-folder", driveId: "synthetic-drive" } }] }), { status: 200 });
    });
    try {
      const tool = factories[0]({ agentId: "fixture-reader" });
      const params = { rootLabel: "synthetic_documents", query: "SYNTHETIC_RECORD.pdf", mode: "filename_exact", exhaustive: true, limit: 1 };
      const first = await tool.execute("first", params);
      expect(first.details).toMatchObject({ ok: true, items: [expect.objectContaining({ id: "root-file" })], truncated: true, scan_complete: false, match_satisfied: true });
      expect(first.details.nextAction).toMatch(/not proof of uniqueness.*exact path/);
      expect(first.details).not.toHaveProperty("fallback");
      expect(first.details.continuation).toMatch(/^mgc1_[A-Za-z0-9_-]{43}$/);
      expect(JSON.stringify(first.details)).not.toContain("graph.microsoft.com");

      const second = await tool.execute("second", { ...params, continuation: first.details.continuation });
      expect(second.details).toMatchObject({ ok: true, items: [expect.objectContaining({ id: "nested-file" })], truncated: false, scan_complete: true, match_satisfied: true });
      expect(second.details.nextAction).toMatch(/all pages.*ask for the exact path/);
      expect(fetchSpy.mock.calls.every(([input, init]) =>
        (init?.method ?? "GET") === "GET" && !String(input).includes("/content"))).toBe(true);
      expect(fetchSpy.mock.calls.some(([input]) => String(input).includes("/search("))).toBe(false);
      const credentialCalls = mocks.readCredential.mock.calls.length;
      const networkCalls = fetchSpy.mock.calls.length;
      const modified = await tool.execute("modified", { ...params, query: "Other.pdf", continuation: first.details.continuation });
      expect(modified.details).toMatchObject({ ok: false, error: "invalid_continuation" });
      const changedMode = await tool.execute("changed-mode", { ...params, mode: "filename_contains", continuation: first.details.continuation });
      expect(changedMode.details).toMatchObject({ ok: false, error: "invalid_continuation" });
      const changedExhaustive = await tool.execute("changed-exhaustive", { ...params, exhaustive: false, continuation: first.details.continuation });
      expect(changedExhaustive.details).toMatchObject({ ok: false, error: "invalid_continuation" });
      expect(mocks.readCredential).toHaveBeenCalledTimes(credentialCalls);
      expect(fetchSpy).toHaveBeenCalledTimes(networkCalls);
      expect(logger.info.mock.calls.flat().join(" ")).not.toMatch(/mgc1_|graph\.microsoft\.com|\$skiptoken/);
    } finally {
      fetchSpy.mockRestore();
    }
  });

  it.each([undefined, "full_text"])("binds indexed search continuation (%s) to agent, action, root, mode and query", async (mode) => {
    const factories: Array<(context: any) => any> = [];
    const logger = { info: vi.fn(), warn: vi.fn(), error: vi.fn() };
    entry.register({
      pluginConfig: { enabled: true, policy: unmanagedSearchPolicy() },
      registerTool: (factory: any) => factories.push(typeof factory === "function" ? factory : (factory as { create: any }).create), on: vi.fn(), logger,
    } as any);
    const query = mode ? "marker.txt" : "quarterly";
    const searchPath = `/v1.0/drives/synthetic-drive/items/synthetic-root/search(q='${query}')`;
    const next = `https://graph.microsoft.com${searchPath}?$skiptoken=A%2BB%252F&$top=1`;
    const fetchSpy = vi.spyOn(globalThis, "fetch").mockImplementation(async (input) => {
      const url = new URL(String(input));
      if (url.pathname.includes("/search(")) return url.searchParams.has("$skiptoken")
        ? new Response(JSON.stringify({ value: [{ id: "second", name: "Notes.pdf", file: { mimeType: "text/plain" } }] }), { status: 200 })
        : new Response(JSON.stringify({ value: [{ id: "first", name: "Overview.pdf", file: { mimeType: "text/plain" } }], "@odata.nextLink": next }), { status: 200 });
      const itemId = decodeURIComponent(url.pathname.split("/").at(-1)!);
      return new Response(JSON.stringify(itemId === "synthetic-root"
        ? { id: itemId }
        : { id: itemId, parentReference: { id: "synthetic-root", driveId: "synthetic-drive" } }), { status: 200 });
    });
    try {
      const params = { rootLabel: "synthetic_documents", query, ...(mode ? { mode } : {}), limit: 1 };
      const tool = factories[0]({ agentId: "fixture-reader" });
      const first = await tool.execute("first", params);
      expect(first.details).toMatchObject({ ok: true, items: [expect.objectContaining({ id: "first" })], truncated: true });
      expect(first.details.continuation).toMatch(/^mgc1_[A-Za-z0-9_-]{43}$/);
      expect(JSON.stringify(first.details)).not.toContain("graph.microsoft.com");

      const credentialCalls = mocks.readCredential.mock.calls.length;
      const networkCalls = fetchSpy.mock.calls.length;
      if (mode) expect(first.details).toMatchObject({ match_basis: "provider_index", scan_complete: false });
      const attacks = [
        [factories[0]({ agentId: "other-agent" }), { ...params, continuation: first.details.continuation }],
        [factories[0]({ agentId: "fixture-reader", sessionId: "another" }), { ...params, continuation: first.details.continuation }],
        [factories[1]({ agentId: "fixture-reader" }), { rootLabel: "synthetic_documents", relativePath: "", limit: 1, continuation: first.details.continuation }],
        [tool, { ...params, rootLabel: "other_root", continuation: first.details.continuation }],
        [tool, { ...params, query: "different", continuation: first.details.continuation }],
        [tool, { ...params, mode: mode ? "provider" : "full_text", continuation: first.details.continuation }],
      ] as const;
      for (const [attackedTool, attackedParams] of attacks) expect((await attackedTool.execute("attack", attackedParams)).details).toMatchObject({ ok: false, error: "invalid_continuation" });
      expect(mocks.readCredential).toHaveBeenCalledTimes(credentialCalls);
      expect(fetchSpy).toHaveBeenCalledTimes(networkCalls);

      const second = await tool.execute("second", { ...params, continuation: first.details.continuation });
      expect(second.details).toMatchObject({ ok: true, items: [expect.objectContaining({ id: "second" })], truncated: false });
      expect(fetchSpy.mock.calls.some(([input]) => String(input) === next)).toBe(true);
      expect(JSON.stringify(second.details)).not.toContain("graph.microsoft.com");
      const calls = fetchSpy.mock.calls.length;
      expect((await tool.execute("replay", { ...params, continuation: first.details.continuation })).details)
        .toMatchObject({ ok: false, error: "invalid_continuation" });
      expect(fetchSpy).toHaveBeenCalledTimes(calls);
      expect(logger.info.mock.calls.flat().join(" ")).not.toMatch(/mgc1_|graph\.microsoft\.com|\$skiptoken/);
    } finally {
      fetchSpy.mockRestore();
    }
  });

  it("checks trusted search identity and rechecks instructions before consuming a valid cursor", async () => {
    const factories: Array<(context: any) => any> = [];
    const policy = graphPolicyFixture();
    const root = policy.services.onedrive.allowed_roots[0];
    expect(root.agents_instructions).toBe("trusted");
    entry.register({
      pluginConfig: { enabled: true, policy },
      registerTool: (factory: any) => factories.push(typeof factory === "function" ? factory : factory.create),
      on: vi.fn(), logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() },
    } as any);
    const context = { agentId: "fixture-reader", sessionId: "trusted-cursor" };
    const params = { rootLabel: root.label, query: "marker.txt", mode: "full_text", limit: 1 };
    const now = Date.now();
    const clock = vi.spyOn(Date, "now").mockReturnValue(now);
    const fetchSpy = vi.spyOn(globalThis, "fetch").mockImplementation(async input => {
      const url = new URL(String(input));
      if (url.pathname.includes("/search(")) {
        const resumed = url.searchParams.has("$skiptoken");
        return Response.json({ value: [{ id: resumed ? "second" : "first", name: "Notes.pdf", file: {} }],
          ...(!resumed ? { "@odata.nextLink": url.origin + url.pathname + "?$skiptoken=next" } : {}) });
      }
      const id = url.pathname.split("/").at(-1);
      return Response.json({ id, ...(id === root.item_id ? {} :
        { parentReference: { id: root.item_id, driveId: root.drive_id } }) });
    });
    try {
      const before = mocks.readCredential.mock.calls.length;
      const anonymous = factories[0]({ agentId: context.agentId });
      expect((await anonymous.execute("missing", params)).details)
        .toMatchObject({ ok: false, error: "trusted_session_identity_required" });
      expect(mocks.readCredential).toHaveBeenCalledTimes(before);
      expect(fetchSpy).not.toHaveBeenCalled();

      const chain = { ...context, rootLabel: root.label, relativeDirectory: "",
        rootPin: JSON.stringify([root.drive_id, root.item_id]), load: async () => Buffer.from("initial") };
      // Expire the one-hour instruction chain while the five-minute cursor is still valid.
      const initial = await instructions.discover({ ...chain, now: now - ONEDRIVE_AGENTS_CONTENT_MAX_AGE_MS + 1000 });
      const tool = factories[0](context);
      const first = (await tool.execute("first", { ...params, agentsInstructionAck: initial.acknowledgement })).details;
      expect(first).toMatchObject({ ok: true, items: [{ id: "first" }], continuation: expect.any(String) });
      const resume = { ...params, continuation: first.continuation };
      const credentials = mocks.readCredential.mock.calls.length;
      const calls = fetchSpy.mock.calls.length;
      clock.mockReturnValue(now + 1001);
      expect((await tool.execute("wrong", { ...resume, query: "different" })).details)
        .toMatchObject({ ok: false, error: "invalid_continuation" });
      const changed = await instructions.discover({ ...chain, load: async () => Buffer.from("changed") });
      expect(changed.acknowledgement).toBeTruthy();
      expect((await tool.execute("expired", resume)).details)
        .toMatchObject({ ok: false, error: "onedrive_agents_instructions_required:" + JSON.stringify({
          rootLabel: root.label, relativeDirectories: [""], acknowledgement: changed.acknowledgement,
          instructions: changed.instructions,
        }) });
      expect(mocks.readCredential).toHaveBeenCalledTimes(credentials);
      expect(fetchSpy).toHaveBeenCalledTimes(calls);
      expect((await tool.execute("resume", { ...resume, agentsInstructionAck: changed.acknowledgement })).details)
        .toMatchObject({ ok: true, items: [{ id: "second" }] });
    } finally {
      instructions.clearSession(context.sessionId);
      clock.mockRestore();
      fetchSpy.mockRestore();
    }
  });

  it("blocks a modified calendarView range before another credential or network access", async () => {
    const factories: Array<(context: any) => any> = [];
    entry.register({ pluginConfig: { enabled: true, policy: graphPolicyFixture() }, registerTool: (factory: any) => factories.push(typeof factory === "function" ? factory : (factory as { create: any }).create), on: vi.fn(), logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() } } as any);
    const fetchSpy = vi.spyOn(globalThis, "fetch").mockResolvedValue(new Response(JSON.stringify({ value: [{ id: "one" }], "@odata.nextLink": "https://graph.microsoft.com/v1.0/me/calendarView?$skiptoken=next" }), { status: 200 }));
    try {
      const tool = factories[9]({ agentId: "main" });
      const original = { action: "list_events", startDateTime: "2026-09-01T00:00:00Z", endDateTime: "2026-09-02T00:00:00Z", limit: 1 };
      const first = await tool.execute("first", original);
      const credentialCalls = mocks.readCredential.mock.calls.length;
      const networkCalls = fetchSpy.mock.calls.length;
      const attacked = await tool.execute("attack", { ...original, startDateTime: "1900-01-01T00:00:00Z", endDateTime: "2100-01-01T00:00:00Z", continuation: first.details.continuation });
      expect(attacked.details).toMatchObject({ ok: false, error: "invalid_continuation" });
      expect(mocks.readCredential).toHaveBeenCalledTimes(credentialCalls);
      expect(fetchSpy).toHaveBeenCalledTimes(networkCalls);
    } finally {
      fetchSpy.mockRestore();
    }
  });

  it("rejects every schema-accepted field irrelevant to each read action before credentials or network", async () => {
    const factories: Array<(context: any) => any> = [];
    entry.register({ pluginConfig: { enabled: true }, registerTool: (factory: any) => factories.push(typeof factory === "function" ? factory : (factory as { create: any }).create), on: vi.fn(), logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() } } as any);
    const values: Record<string, unknown> = {
      sandboxCopy: true,
      calendarId: "calendar-id", startDateTime: "2026-09-07T09:00:00Z", endDateTime: "2026-09-07T10:00:00Z", eventId: "event-id",
      additionalCalendarIds: ["another-calendar"], bufferMinutes: 10, onsite: true, durationMinutes: 30,
      preferredStarts: ["2026-09-07T09:00:00Z"], optionalSchedules: ["optional@example.invalid"],
      schedules: ["person@example.invalid"], timeZone: "UTC", limit: 1, search: "needle", searchFields: ["subject"], eventType: "singleInstance",
      showAs: "busy", sensitivity: "normal", importance: "high", categories: ["Blue"], isAllDay: false, isCancelled: false, hasAttachments: false,
      isOnlineMeeting: false, organizer: "owner@example.invalid", attendee: "guest@example.invalid", includeBody: true, bodyContentType: "text",
      availabilityViewInterval: 30, changeType: "created", continuation: `mgc1_${"a".repeat(43)}`, checkpoint: `mgc1_${"b".repeat(43)}`,
      folder: "inbox", folderId: "folder-id", parentFolderId: "parent-id", recursive: true, includeHidden: true, messageId: "message-id", attachmentId: "attachment-id",
      searchKql: "subject:needle", receivedAfter: "2026-09-01T00:00:00Z", receivedBefore: "2026-09-02T00:00:00Z", sentAfter: "2026-09-01T00:00:00Z",
      sentBefore: "2026-09-02T00:00:00Z", createdAfter: "2026-09-01T00:00:00Z", modifiedAfter: "2026-09-01T00:00:00Z", isRead: false,
      isDraft: false, inferenceClassification: "focused", orderBy: "receivedDateTime", orderDirection: "asc", includeUniqueBody: true, includeHeaders: true,
      contactId: "contact-id", listId: "list-id", taskId: "task-id", status: "notStarted", isReminderOn: false,
    };
    const cases = [
      { service: "calendar" as const, factory: 9 },
      { service: "mail" as const, factory: 11 },
      { service: "contacts" as const, factory: 13 },
      { service: "todo" as const, factory: 15 },
    ];
    const credentialCalls = mocks.readCredential.mock.calls.length;
    const fetchSpy = vi.spyOn(globalThis, "fetch");
    try {
      for (const { service, factory } of cases) {
        const tool = factories[factory]({ agentId: "main" });
        const serviceFields = new Set(Object.values(READ_ACTION_FIELDS[service]).flat());
        for (const [action, allowed] of Object.entries(READ_ACTION_FIELDS[service])) {
          for (const field of serviceFields) {
            if (field === "action" || allowed.includes(field)) continue;
            const response = await tool.execute(`${service}:${action}:${field}`, { action, [field]: values[field] });
            const error = service === "calendar" && field === "calendarId" ? "invalid_calendar_target" : "invalid_read_parameter";
            expect(response.details, `${service}:${action}:${field}`).toMatchObject({ ok: false, error });
          }
        }
      }
      expect(mocks.readCredential).toHaveBeenCalledTimes(credentialCalls);
      expect(fetchSpy).not.toHaveBeenCalled();
    } finally {
      fetchSpy.mockRestore();
    }
  });

  it("assigns every shared-schema field to a consuming action and keeps OneDrive read schemas narrow", () => {
    const metadata = getToolPluginMetadata(entry)!;
    const shared = [
      ["calendar", "outlook_calendar_read"],
      ["mail", "outlook_mail_read"],
      ["todo", "microsoft_todo_read"],
    ] as const;
    for (const [service, toolName] of shared) {
      const schema = metadata.tools.find((tool) => tool.name === toolName)!.parameters as any;
      const schemaFields = Object.keys(schema.properties).filter((field) => field !== "accountId").sort();
      const routedFields = [...new Set(Object.values(READ_ACTION_FIELDS[service]).flat())].sort();
      expect(routedFields, service).toEqual(schemaFields);
    }

    const oneDriveSchemas = {
      onedrive_search: ["rootLabel", "location", "search_strategy", "findAll", "agentsInstructionAck", "relativePath", "directOnly", "fileName", "fileExtensions", "sortBy", "strategy", "includeRecentUnmatched", "fileExtension", "modifiedAfter", "modifiedBefore", "query", "variants", "mode", "exhaustive", "limit", "continuation"],
      onedrive_list: ["rootLabel", "relativePath", "agentsInstructionAck", "limit", "continuation"],
      onedrive_read: ["rootLabel", "relativePath", "agentsInstructionAck", "mode"],
      onedrive_download: ["rootLabel", "relativePath", "agentsInstructionAck", "bindVersion", "sandboxCopy"],
    };
    for (const [toolName, fields] of Object.entries(oneDriveSchemas)) {
      const schema = metadata.tools.find((tool) => tool.name === toolName)!.parameters as any;
      expect(Object.keys(schema.properties), toolName).toEqual([...fields, "accountId"]);
    }
    const searchTool = metadata.tools.find((tool) => tool.name === "onedrive_search")!;
    const searchSchema = searchTool.parameters as any;
    expect(searchSchema.required ?? []).not.toContain("rootLabel");
    expect(searchSchema.properties.location).toMatchObject({ type: "string", minLength: 1 });
    expect(searchSchema.properties.findAll.type).toBe("boolean");
    expect(searchSchema.required ?? []).not.toContain("search_strategy");
    expect(searchSchema.properties.search_strategy.anyOf.map((entry: any) => entry.const)).toEqual(["fast", "reliable", "exhaustive"]);
    expect(searchTool.description).toContain("location + query");
    expect(searchSchema.properties.mode.anyOf.map((entry: any) => entry.const)).toEqual(["provider", "full_text", "filename_exact", "filename_stem", "filename_contains", "auto", "filename_ranked"]);
    expect(searchSchema.properties.exhaustive).toMatchObject({ type: "boolean", default: false, description: expect.stringContaining("Filename modes only") });
    expect(searchTool.description).toContain("scan completion");
  });

  it("skips a fast empty filename batch, then resumes from the bounded cursor without a false miss", async () => {
    const factories: Array<(context: any) => any> = [];
    entry.register({
      pluginConfig: { enabled: true, policy: unmanagedSearchPolicy() },
      registerTool: (factory: any) => factories.push(typeof factory === "function" ? factory : factory.create),
      on: vi.fn(), logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() },
    } as any);
    const offsets: number[] = [];
    const fetchSpy = vi.spyOn(globalThis, "fetch").mockImplementation(async input => {
      const url = new URL(String(input));
      if (url.pathname.endsWith("/items/synthetic-root:/Records:")) return Response.json({
        id: "folder", name: "Records", folder: {}, parentReference: { driveId: "synthetic-drive", id: "synthetic-root" },
      });
      if (!url.pathname.endsWith("/items/folder/children")) throw new Error("unexpected fixture request");
      const offset = Number(url.searchParams.get("$skiptoken") ?? 0);
      offsets.push(offset);
      return Response.json({
        value: [{ id: `item-${offset}`, name: offset === 16 ? "Report.txt" : `Other-${offset}.txt`,
          file: {}, parentReference: { driveId: "synthetic-drive", id: "folder" } }],
        ...(offset < 16 ? { "@odata.nextLink": `${url.origin}${url.pathname}?$skiptoken=${offset + 1}` } : {}),
      });
    });
    try {
      const tool = factories[0]({ agentId: "fixture-reader" });
      const params = { rootLabel: "synthetic_documents", relativePath: "Records", directOnly: true,
        mode: "filename_exact", query: "Report.txt", limit: 1 };
      const first = (await tool.execute("first", params)).details;
      expect(offsets).toEqual(Array.from({ length: 16 }, (_, i) => i));
      expect(first).toMatchObject({ ok: true, items: [], phase: "partial", scan_complete: false,
        noResults: false, nextAction: expect.stringContaining("directOnly") });
      expect(first.continuation).toMatch(/^mgc1_[A-Za-z0-9_-]{43}$/);
      const last = (await tool.execute("resume", { ...params, continuation: first.continuation })).details;
      expect(offsets).toEqual(Array.from({ length: 17 }, (_, i) => i));
      expect(last).toMatchObject({ ok: true, items: [{ relative_path: "Records/Report.txt" }],
        scan_complete: true, match_satisfied: true });
      expect(last).not.toHaveProperty("continuation");
    } finally { fetchSpy.mockRestore(); }
  });

  it("returns folder paths and rejects changing a scoped continuation before credentials", async () => {
    const factories: Array<(context: any) => any> = [];
    entry.register({
      pluginConfig: { enabled: true, policy: unmanagedSearchPolicy() },
      registerTool: (factory: any) => factories.push(typeof factory === "function" ? factory : factory.create),
      on: vi.fn(), logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() },
    } as any);
    const folder = { id: "folder", name: "Records", folder: {}, parentReference: { driveId: "synthetic-drive", id: "synthetic-root" } };
    const file = { id: "document", name: "Report.txt", file: {}, parentReference: { driveId: "synthetic-drive", id: "folder" } };
    const other = { ...file, id: "other", name: "Other.txt" };
    const fetchSpy = vi.spyOn(globalThis, "fetch").mockImplementation(async (input) => {
      const url = new URL(String(input));
      if (url.pathname.endsWith("/items/synthetic-root:/Records:")) return Response.json(folder);
      if (url.pathname.endsWith("/items/folder/children")) return Response.json({ value: [] });
      if (url.pathname.endsWith("/items/folder:/Report.txt:")) return Response.json(file);
      if (url.pathname.endsWith("/items/folder:/Other.txt:")) return Response.json(other);
      if (url.pathname.includes("/items/folder/search(") && url.pathname.includes("targeted")) {
        return Response.json(url.searchParams.has("$skiptoken") ? { value: [file],
          "@odata.nextLink": url.origin + url.pathname + "?$skiptoken=last" } :
          { value: [other], "@odata.nextLink": url.origin + url.pathname + "?$skiptoken=target" });
      }
      if (url.pathname.includes("/items/folder/search(")) return Response.json(url.searchParams.has("$skiptoken") ? { value: [] } :
        { value: [file], "@odata.nextLink": url.origin + url.pathname + "?$skiptoken=more" });
      throw new Error("unexpected search target");
    });
    try {
      const tool = factories[0]({ agentId: "fixture-reader" });
      const params = { rootLabel: "synthetic_documents", relativePath: "Records", mode: "full_text", query: "fixture phrase", fileExtension: "txt", limit: 1 };
      const first = (await tool.execute("first", params)).details;
      expect(first).toMatchObject({ ok: true, items: [{ relative_path: "Records/Report.txt" }], coverage: { relative_path: "Records", status: "partial" }, match_basis: "provider_index" });
      const count = fetchSpy.mock.calls.length;
      const credentialCount = mocks.readCredential.mock.calls.length;
      for (const change of [{ relativePath: "Other" }, { fileExtension: "pdf" }, { directOnly: true }]) {
        expect((await tool.execute("wrong", { ...params, ...change, continuation: first.continuation })).details).toMatchObject({ ok: false, error: "invalid_continuation" });
      }
      expect(fetchSpy).toHaveBeenCalledTimes(count);
      expect(mocks.readCredential).toHaveBeenCalledTimes(credentialCount);
      expect((await tool.execute("next", { ...params, continuation: first.continuation })).details).toMatchObject({ ok: true, items: [], scan_complete: true, match_satisfied: true, noResults: false });
      const targeted = { ...params, query: "targeted", fileName: "REPORT.TXT", directOnly: true };
      const target = (await tool.execute("target", targeted)).details;
      expect(target).toMatchObject({ ok: true, items: [{ id: "document" }], match_satisfied: true,
        nextAction: expect.stringContaining("only if more results are needed") });
      expect(target.continuation).toMatch(/^mgc1_/);
      const targetRequests = fetchSpy.mock.calls.length;
      const targetCredentials = mocks.readCredential.mock.calls.length;
      for (const change of [{ fileName: "Other.txt" }, { fileName: undefined }]) {
        expect((await tool.execute("wrong-target", { ...targeted, ...change, continuation: target.continuation })).details)
          .toMatchObject({ ok: false, error: "invalid_continuation" });
      }
      expect(fetchSpy.mock.calls.length).toBe(targetRequests);
      expect(mocks.readCredential.mock.calls.length).toBe(targetCredentials);
    } finally { fetchSpy.mockRestore(); }
  });

  it("rejects ignored criterion modifiers before credentials", async () => {
    const factories: Array<(context: any) => any> = [];
    entry.register({ pluginConfig: { enabled: true }, registerTool: (factory: any) => factories.push(typeof factory === "function" ? factory : (factory as { create: any }).create), on: vi.fn(), logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() } } as any);
    const credentialCalls = mocks.readCredential.mock.calls.length;
    const cases = [
      [factories[0]({ agentId: "fixture-reader" }), { rootLabel: "synthetic_documents", query: "fixture", mode: "full_text", fileName: "Report.txt" }, "invalid_search"],
      [factories[0]({ agentId: "fixture-reader" }), { rootLabel: "synthetic_documents", query: "fixture", mode: "full_text", relativePath: "Records", fileName: "Other/Report.txt" }, "invalid_search"],
      [factories[0]({ agentId: "fixture-reader" }), { rootLabel: "synthetic_documents", query: "../README.md", mode: "filename_exact" }, "invalid_search"],
      [factories[0]({ agentId: "fixture-reader" }), { rootLabel: "synthetic_documents", query: "README", mode: "provider", exhaustive: true }, "invalid_search"],
      [factories[9]({ agentId: "main" }), { action: "search_events", startDateTime: "2026-09-07T09:00:00Z", endDateTime: "2026-09-07T10:00:00Z", searchFields: ["subject"], showAs: "busy" }, "invalid_search"],
      [factories[11]({ agentId: "main" }), { action: "list_messages", orderDirection: "asc" }, "invalid_order"],
      [factories[15]({ agentId: "main" }), { action: "search_tasks", listId: "list-id", searchFields: ["title"], status: "notStarted" }, "invalid_search"],
    ] as const;
    for (const [tool, params, error] of cases) expect((await tool.execute("dependency", params)).details).toMatchObject({ ok: false, error });
    expect(mocks.readCredential).toHaveBeenCalledTimes(credentialCalls);
  });
});

it("refuses direct sessionless trusted list execution before any credential or provider access", async () => {
  let list: any;
  entry.register({
    pluginConfig: { enabled: true, policy: graphPolicyFixture() },
    registerTool(factory: any) {
      const t = (typeof factory === "function" ? factory : factory.create)({ agentId: "fixture-reader" });
      if (t.name === "onedrive_list") list = t;
    },
    on: vi.fn(), logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() },
  } as any);
  const credentials = mocks.readCredential.mock.calls.length;
  const provider = vi.spyOn(globalThis, "fetch").mockRejectedValue(new Error("unexpected request"));
  try {
    expect((await list.execute("sessionless", { rootLabel: "synthetic_documents", relativePath: "SYNTHETIC_FOLDER", limit: 1 })).details)
      .toMatchObject({ ok: false, error: "trusted_session_identity_required" });
    expect(mocks.readCredential).toHaveBeenCalledTimes(credentials);
    expect(provider).not.toHaveBeenCalled();
  } finally { provider.mockRestore(); }
});
