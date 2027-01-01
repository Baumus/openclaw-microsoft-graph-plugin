import { checkFilingExamples, checkSyncGuide } from "./fixtures/capability-examples.js";
import { readFileSync } from "node:fs";
import { describe, expect, it, vi } from "vitest";
import { getToolPluginMetadata } from "openclaw/plugin-sdk/tool-plugin";

const credential = vi.hoisted(() => ({ tokenForAuthorizedOperation: vi.fn(async () => "synthetic-token") }));
vi.mock("./credential.js", async () => ({ ...await vi.importActual<typeof import("./credential.js")>("./credential.js"), ...credential }));

import { describeParameters } from "./agent-parameter-guidance.js";
import entry, { beforeMicrosoftGraphToolCall, callerCapabilities, lifecycleResult } from "./index.js";
import { planPolicyToolReconciliation } from "./control-ui-tool-exposure.js";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";

function runtime(policy = graphPolicyFixture(), agentId = "main", legacy: { oneDriveSemanticSearch?: boolean } = {}) {
  const factories: Array<(context: any) => any> = [];
  const hooks: Record<string, (...args: any[]) => any> = {};
  entry.register({ pluginConfig: { enabled: true, policy, ...legacy }, registerTool: (factory: any) => factories.push(typeof factory === "function" ? factory : (factory as { create: any }).create), on: (name: string, handler: any) => { hooks[name] = handler; }, logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() } } as any);
  const context = { agentId, sessionId: "agent-usability" };
  const tools = Object.fromEntries(factories.map((factory) => { const tool = factory(context); return [tool.name, tool]; }));
  return { tools, hooks, context };
}

function check(schema: any, path: string) {
  for (const [name, field] of Object.entries(schema.properties ?? {}) as Array<[string, any]>) {
    const location = `${path}.${name}`;
    expect(field.description?.trim(), `${location}: add schema help or shared parameter guidance`).toBeTruthy();
    if (name === "action") {
      for (const variant of field.anyOf ?? [field]) {
        expect(typeof variant.const, `${location}: expected a literal action`).toBe("string");
        expect(field.description.split(/[^A-Za-z0-9_]+/), `${location}: missing guidance for ${variant.const}`).toContain(variant.const);
      }
    }
    check(field, location);
  }
  for (const variant of [...(schema.anyOf ?? []), ...(schema.oneOf ?? []), ...(schema.allOf ?? [])]) check(variant, path);
  if (schema.items) check(schema.items, `${path}[]`);
}


describe("agent-facing Microsoft Graph contracts", () => {
  const startDateTime = "2026-10-25T00:30:00Z", endDateTime = "2026-10-25T01:00:00Z";
  const busy = { start: { dateTime: "2026-10-25T00:30:00", timeZone: "UTC" }, end: { dateTime: "2026-10-25T01:00:00", timeZone: "UTC" }, showAs: "busy", subject: "private" };
  const page = (value: any) => new Response(JSON.stringify(value), { headers: { "content-type": "application/json" } });
  it("keeps unchanged required gaps distinct from drift and permits a separate fixed request", async () => {
    const schedules = ["a", "b", "c", "d"].map(n => n + "@example.org");
    const optionalSchedules = ["e@example.org"];
    const window = { startDateTime, endDateTime, timeZone: "UTC" };
    const guests = [...schedules.map(address => ({ address, type: "required" })), { address: optionalSchedules[0], type: "optional" }];
    const fixed = { action: "create", subject: "Five", ...window, attendeeDetails: guests };
    const fetch = vi.spyOn(globalThis, "fetch").mockImplementation(async (url, init) => {
      if (String(url).endsWith("/events"))
        return page({ ...JSON.parse(String(init?.body)), id: "five", webLink: "https://outlook.office.com/calendar/item/five" });
      return page({ value: [] });
    });
    try {
      const result = (await runtime().tools.outlook_calendar_read.execute("five-find", {
        action: "find_slots", ...window, schedules, optionalSchedules, durationMinutes: 30 })).details;
      expect(result.options[0]).toMatchObject({ status: "unchecked", optionalConflicts: 1 });
      expect(await approved({ ...fixed, expectedOptionalConflicts: 1 }, "five-guard"))
        .toMatchObject({ error: "availability_unknown", writeAttempted: false });
      expect(fetch).toHaveBeenCalledTimes(4);
      const receipt = await approved(fixed, "five-fixed");
      expect(receipt).toMatchObject({ ok: true, event: { id: "five", webLink: "https://outlook.office.com/calendar/item/five" } });
      expect(fetch).toHaveBeenCalledTimes(5);
    } finally { fetch.mockRestore(); }
  });
  it.each(["guarded", "shared", "endpoints"])("reconciles before checking its own busy event, zones=%s", async variant => {
    const guarded = variant === "guarded";
    const params = { action: "create", subject: "Retry " + variant,
      ...(guarded ? { startDateTime, endDateTime, expectedOptionalConflicts: 0 } :
        { startDateTime: "2027-01-05T10:00:00", endDateTime: "2027-01-05T10:30:00",
          ...(variant === "shared" ? { timeZone: "Europe/Berlin" } : { startTimeZone: "Europe/Berlin", endTimeZone: "Europe/Berlin" }) }) };
    let saved: any;
    const fetch = vi.spyOn(globalThis, "fetch").mockImplementation(async (url, init) => {
      if (init?.method === "POST") {
        saved = { ...JSON.parse(String(init.body)), id: "retry", showAs: "busy" };
        if (!guarded) {
          saved.start = { dateTime: "2027-01-05T09:00:00", timeZone: "UTC" };
          saved.end = { dateTime: "2027-01-05T09:30:00", timeZone: "UTC" };
        }
        throw new DOMException("timeout", "TimeoutError");
      }
      if (!saved) return page({ value: [] });
      if (!String(url).includes("calendarView")) return page(saved);
      if (!guarded) expect(new URL(String(url)).searchParams.get("startDateTime")).toBe("2027-01-05T10:00:00+01:00");
      return page({ value: [saved] });
    });
    try {
      expect(await approved(params, "first-" + guarded)).toMatchObject({ ok: false });
      expect(await approved(params, "second-" + guarded)).toMatchObject({ ok: true, recovered: true });
      expect(fetch.mock.calls.filter(([, init]) => init?.method === "POST")).toHaveLength(1);
    } finally { fetch.mockRestore(); }
  });
  it("isolates concurrent requests, changed payloads and deliberate parallel events", async () => {
    const params = { action: "create", subject: "Parallel", startDateTime, endDateTime, transactionId: "one" };
    const fetch = vi.spyOn(globalThis, "fetch").mockImplementation(async (_, init) => {
      const body = JSON.parse(String(init?.body));
      await new Promise(resolve => setTimeout(resolve, 50));
      return page({ ...body, id: "created-" + body.transactionId });
    });
    try {
      const results = await Promise.all([approved(params, "p1"), approved(params, "p2")]);
      expect(results.filter(x => x.ok)).toHaveLength(1);
      expect(results.some(x => x.error === "mutation_outcome_unknown")).toBe(true);
      expect(await approved({ ...params, subject: "Changed" }, "p3")).toMatchObject({ error: "calendar_replay_mismatch" });
      expect(await approved({ ...params, transactionId: "two" }, "p4")).toMatchObject({ ok: true });
      expect(fetch).toHaveBeenCalledTimes(2);
    } finally { fetch.mockRestore(); }
  });

  it.each([0, 1])("requires complete guest coverage and compares optional count %i", async expectedOptionalConflicts => {
    const params = { action: "create", subject: "Guests", startDateTime, endDateTime, expectedOptionalConflicts,
      attendeeDetails: [{ address: "guest@example.org", type: "optional" }] };
    const fetch = vi.spyOn(globalThis, "fetch").mockResolvedValueOnce(page({ value: [] })).mockResolvedValueOnce(page({ value: [] }))
      .mockResolvedValueOnce(page({ id: "guests" })).mockResolvedValueOnce(page({ id: "guests", subject: "Guests", start: busy.start, end: busy.end,
        attendees: [{ emailAddress: { address: "guest@example.org" }, type: "optional" }] }));
    try {
      const result = await approved(params, "guest-" + expectedOptionalConflicts);
      expect(result).toMatchObject(expectedOptionalConflicts ? { ok: true } :
        { error: "availability_changed", reason: "optional_count_changed", expectedOptionalConflicts, observedOptionalConflicts: 1 });
      expect(fetch).toHaveBeenCalledTimes(expectedOptionalConflicts ? 4 : 2);
    } finally { fetch.mockRestore(); }
  });
  async function approved(params: any, id: string) {
    const { tools, hooks, context } = runtime();
    const toolName = "outlook_calendar_write";
    const gate = await hooks.before_tool_call({ toolName, toolCallId: id, params }, context);
    await gate.requireApproval.onResolution("allow-once");
    return (await tools[toolName].execute(id, params)).details;
  }
  it("reports organizer overlap without content and permits a confirmed fixed invitation", async () => {
    const { tools } = runtime();
    expect(tools.outlook_calendar_write.description).toContain("ask once");
    const params = { action: "create", subject: "Fixed", startDateTime, endDateTime, attendees: ["guest@example.org"] };
    const fetch = vi.spyOn(globalThis, "fetch").mockResolvedValueOnce(page({ value: [busy] }))
      .mockImplementationOnce(async (_, init) => page({ ...JSON.parse(String(init?.body)), id: "fixed" }));
    try {
      const result = (await tools.outlook_calendar_read.execute("overlap", { action: "find_slots", startDateTime, endDateTime, durationMinutes: 30, timeZone: "UTC" })).details;
      expect(result.warnings).toEqual([{ role: "organizer", code: "calendar_overlap", start: new Date(startDateTime).toISOString(), end: new Date(endDateTime).toISOString() }]);
      expect(JSON.stringify(result)).not.toContain("private");
      expect(await approved(params, "fixed")).toMatchObject({ ok: true, event: { id: "fixed" } });
      expect(fetch).toHaveBeenCalledTimes(2);
    } finally { fetch.mockRestore(); }
  });

  it.each(["unknown", "tentative", "failure"] as const)("distinguishes guarded %s from drift", async kind => {
    const fetch = vi.spyOn(globalThis, "fetch").mockResolvedValueOnce(page(kind === "failure" ? {} : { value: [{ ...busy, showAs: kind }] }));
    try {
      expect(await approved({ action: "create", subject: "Guard", startDateTime, endDateTime, expectedOptionalConflicts: 0 }, kind))
        .toMatchObject({ error: kind === "failure" ? "availability_check_failed" : "availability_" + kind, mutationApplied: false });
      expect(fetch).toHaveBeenCalledTimes(1);
    } finally { fetch.mockRestore(); }
  });

  it("reconciles a lost invitation response without a second POST", async () => {
    const params = { action: "create", subject: "Lost", startDateTime, endDateTime, attendees: ["guest@example.org"] };
    let saved: any;
    const fetch = vi.spyOn(globalThis, "fetch").mockImplementation(async (url, init) => {
      if (init?.method === "POST") {
        saved = { ...JSON.parse(String(init.body)), id: "lost-event" };
        throw new DOMException("timeout", "TimeoutError");
      }
      return page(String(url).includes("calendarView") ? { value: [saved] } : saved);
    });
    try {
      expect(await approved(params, "lost")).toMatchObject({ ok: false });
      expect(await approved(params, "recover")).toMatchObject({ ok: true, recovered: true, event: { id: "lost-event" } });
      expect(fetch.mock.calls.filter(([, init]) => init?.method === "POST")).toHaveLength(1);
    } finally { fetch.mockRestore(); }
  });
  it("finds slots across expanded pages without exposing titles or writing", async () => {
    const { tools } = runtime();
    const fetch = vi.spyOn(globalThis, "fetch")
      .mockResolvedValueOnce(page({ value: [], "@odata.nextLink": "https://graph.microsoft.com/v1.0/me/calendarView?$skiptoken=second" }))
      .mockResolvedValueOnce(page({ value: [busy] }));
    try {
      const result = (await tools.outlook_calendar_read.execute("find", { action: "find_slots", startDateTime,
        endDateTime: "2026-10-25T02:00:00Z", timeZone: "Europe/Berlin", durationMinutes: 30 })).details;
      expect(result).toMatchObject({ ok: true, reserved: false, excluded: 2 });
      expect(result.options[0]).toMatchObject({ status: "available", startDateTime: "2026-10-25T01:00:00.000Z" });
      expect(JSON.stringify(result)).not.toContain("private");
      expect(fetch).toHaveBeenCalledTimes(2);
    } finally { fetch.mockRestore(); }
  });

  it.each([true, false])("rechecks after approval, creates once and reads the exact event (blocked=%s)", async blocked => {
    const { tools, hooks, context } = runtime();
    const name = "outlook_calendar_write";
    const params = { action: "create", subject: "Review", startDateTime, endDateTime, calendarId: "synthetic-calendar", expectedOptionalConflicts: 0 };
    const fetch = vi.spyOn(globalThis, "fetch").mockResolvedValueOnce(page({ value: blocked ? [busy] : [] }))
      .mockResolvedValueOnce(page({ id: "created" })).mockResolvedValueOnce(page({ id: "created", subject: "Review", start: busy.start, end: busy.end }));
    try {
      const gate = await hooks.before_tool_call({ toolName: name, toolCallId: "book", params }, context);
      expect(fetch).not.toHaveBeenCalled();
      await gate.requireApproval.onResolution("allow-once");
      const result = (await tools[name].execute("book", params)).details;
      expect(result).toMatchObject(blocked ? { ok: false, error: "availability_changed", mutationApplied: false } : { ok: true, verification: { matched: true } });
      expect(fetch).toHaveBeenCalledTimes(blocked ? 1 : 3);
      if (!blocked) expect(String(fetch.mock.calls[2][0])).toContain("/calendars/synthetic-calendar/events/created");
    } finally { fetch.mockRestore(); }
  });

  it.each(["reply_draft", "reply_all_draft", "forward_draft", "update_draft", "prepend_reply_draft", "send_draft"])("stops %s on a changed reviewed message", async action => {
    const { tools, hooks, context } = runtime();
    const name = "outlook_mail_write";
    const params = { action, messageId: "reviewed", expectedChangeKey: "before", ...(action === "send_draft" ? {} : { bodyText: "New" }),
      ...(action === "forward_draft" ? { to: ["guest@example.org"] } : {}) };
    const fetch = vi.spyOn(globalThis, "fetch").mockResolvedValueOnce(page({ id: "reviewed", changeKey: "changed", isDraft: !["reply_draft", "reply_all_draft", "forward_draft"].includes(action) }));
    try {
      const gate = await hooks.before_tool_call({ toolName: name, toolCallId: action, params }, context);
      await gate.requireApproval.onResolution("allow-once");
      expect((await tools[name].execute(action, params)).details).toMatchObject({ ok: false, error: "item_conflict" });
      expect(fetch).toHaveBeenCalledTimes(1);
    } finally { fetch.mockRestore(); }
  });

  it("covers every registered tool, action and nested parameter without a parallel inventory", () => {
    const definitions = getToolPluginMetadata(entry)!.tools;
    const { tools } = runtime();
    expect(Object.keys(tools).sort()).toEqual(definitions.map((tool) => tool.name).sort());
    for (const definition of definitions) {
      expect(definition.description).not.toContain(`Microsoft Graph ${definition.name} operation.`);
      expect(tools[definition.name].parameters).toEqual(definition.parameters);
      check(definition.parameters, definition.name);
    }
  });

  it("accepts published 100-result list calls and still rejects invalid limits", async () => {
    const { hooks, context, tools } = runtime();
    for (const recursive of [undefined, true, false]) {
      const params = { action: "list_folders", limit: 100, ...(recursive === undefined ? {} : { recursive }) };
      expect(await hooks.before_tool_call({ toolName: "outlook_mail_read", params }, context)).not.toMatchObject({ block: true });
    }
    const params = { rootLabel: "synthetic", relativePath: "committees/2026", limit: 100 };
    // Instructions/policy may refuse the synthetic root, but schema admission must succeed.
    const gate = await hooks.before_tool_call({ toolName: "onedrive_list", params }, context);
    expect(gate?.blockReason).not.toBe("invalid_tool_parameters");
    for (const name of ["onedrive_list", "outlook_mail_read"]) {
      expect(tools[name].parameters.properties.limit.maximum).toBe(100);
      for (const limit of [0, 101, 1.5, "100"]) {
        const invalid = name === "onedrive_list" ? { ...params, limit } : { action: "list_folders", limit };
        expect(await hooks.before_tool_call({ toolName: name, params: invalid }, context)).toMatchObject({ block: true, blockReason: expect.stringContaining("invalid_tool_parameters:") });
      }
    }
  });

  it("rejects guessed To Do completion flags with actionable guidance before provider access", async () => {
    const { hooks, context, tools } = runtime();
    const fetchSpy = vi.spyOn(globalThis, "fetch");
    credential.tokenForAuthorizedOperation.mockClear();
    try {
      const params = { action: "search_tasks", listId: "private-owned-list", limit: 50, isCompleted: false };
      const before = structuredClone(params);
      const gate = await hooks.before_tool_call({ toolName: "microsoft_todo_read", params }, context);
      expect(gate).toEqual({ block: true, blockReason: expect.stringContaining("invalid_tool_parameters: Unsupported fields are not allowed.") });
      expect(gate.blockReason).toContain("tool_describe");
      expect(gate.blockReason).toContain("Do not retry unchanged");
      expect(gate.blockReason).not.toMatch(/private-owned-list|isCompleted|false/);
      expect(params).toEqual(before);
      expect(gate.requireApproval).toBeUndefined();
      expect(fetchSpy).not.toHaveBeenCalled();
      expect(credential.tokenForAuthorizedOperation).not.toHaveBeenCalled();

      for (const status of [undefined, "notStarted", "inProgress", "completed", "waitingOnOthers", "deferred"]) {
        expect(await hooks.before_tool_call({ toolName: "microsoft_todo_read", params: { action: "search_tasks", listId: params.listId, limit: 50, status } }, context)).not.toMatchObject({ block: true });
      }
      const definition = getToolPluginMetadata(entry)!.tools.find((tool) => tool.name === "microsoft_todo_read")!;
      for (const help of [definition.description, tools.microsoft_todo_read.description, tools.microsoft_todo_read.parameters.properties.action.description]) {
        expect(help).toMatch(/not isCompleted/);
        expect(help).toMatch(/notStarted\/inProgress\/completed\/waitingOnOthers\/deferred/);
        expect(help).toMatch(/not just notStarted/);
      }
    } finally { fetchSpy.mockRestore(); }
  });

  it("rejects undocumented new actions and nested fields", () => {
    expect(() => check({ properties: { action: { description: "read: no ID", anyOf: [{ const: "read" }, { const: "new_action" }] } } }, "synthetic")).toThrow();
    expect(() => check({ properties: { operations: { description: "Batch entries", items: { properties: { newField: { type: "string" } } } } } }, "synthetic")).toThrow();
  });

  it("reuses shared help without overwriting specific help or masking unknown fields", () => {
    const schema = { properties: { messageId: { type: "string", description: "Specific draft ID" }, entries: { description: "Entries", items: { anyOf: [{ properties: { taskId: { type: "string" }, unknownField: { type: "string" } } }] } } } };
    describeParameters(schema);
    expect(schema.properties.messageId.description).toBe("Specific draft ID");
    expect((schema.properties.entries.items.anyOf[0].properties.taskId as any).description).toContain("microsoft_todo_read");
    expect((schema.properties.entries.items.anyOf[0].properties.unknownField as any).description).toBeUndefined();
    expect(() => check(schema, "synthetic")).toThrow();
  });

  it("guides reply drafts to the original message instead of a standalone draft", () => {
    const mailTool = getToolPluginMetadata(entry)!.tools.find((tool) => tool.name === "outlook_mail_write")!;
    const actionGuidance = ((mailTool.parameters as any).properties.action as { description: string }).description;
    for (const guidance of [mailTool.description, actionGuidance]) {
      expect(guidance).toMatch(/reply_draft/);
      expect(guidance).toMatch(/reply_all_draft/);
      expect(guidance).toMatch(/create_draft/);
      expect(guidance).toMatch(/all recipients/);
      expect(guidance).toMatch(/new, independent message/);
      expect(guidance).toMatch(/ambiguous/);
      expect(guidance).toMatch(/ask the user/);
    }
  });

  it("guides agents through discovery, source selection, approval, and recovery for file replacements", () => {
    const definition = getToolPluginMetadata(entry)!.tools.find((tool) => tool.name === "onedrive_update")!;
    const { tools } = runtime();
    for (const guidance of [definition.description, tools.onedrive_update.description]) {
      expect(guidance).toMatch(/microsoft_graph_capabilities.*exact relativePath.*same connection/);
      expect(guidance).toMatch(/exactly one source.*sourceWorkspacePath.*sourceMediaUri/);
      expect(guidance).toMatch(/interactive run.*native approval.*Swarm collectors cannot prompt/);
      expect(guidance).toMatch(/Wait for the tool result.*read back.*uncertain timeout/);
    }

    expect(lifecycleResult("onedrive_update", { ok: false, error: "approval_context_invalid_or_changed" })).toMatchObject({
      mutationApplied: false,
      nextAction: expect.stringMatching(/No file was changed.*Verify the connection, exact destination, and finished source.*fresh call from an interactive run.*stop retrying/),
    });
    expect(lifecycleResult("onedrive_update", { ok: false, error: "request_timeout" })).toMatchObject({
      mutationApplied: "unknown",
      retrySafety: "readback_before_retry",
      nextAction: expect.stringContaining("Read back the exact target before retrying"),
    });
  });

  it("advertises concrete guidance for every runtime tool and action-specific schema hints", () => {
    const metadata = getToolPluginMetadata(entry)!;
    const { tools, context } = runtime();
    expect(metadata.tools.length).toBeGreaterThan(0);
    for (const definition of metadata.tools) {
      const concrete = tools[definition.name];
      expect(concrete.description, definition.name).toBeTruthy();
      expect(concrete.description.length, definition.name).toBeGreaterThan(90);
      expect(concrete.description, definition.name).not.toBe(`Microsoft Graph ${definition.name} operation.`);
      expect(definition.description).toBe(concrete.description);
      if (definition.name === "microsoft_graph_document_process") {
        expect(concrete.description).toContain("native exec");
        expect(concrete.description).toContain("collect immediately");
        expect(concrete.description).toContain("Never poll or wait for exit before collect");
        expect(concrete.description).toContain("No fallback on denial");
      }
      expect(concrete.name).toBe(definition.name);
      expect(context.agentId).toBe("main");
    }
    for (const name of ["outlook_calendar_read", "outlook_calendar_write", "outlook_mail_read", "outlook_mail_write", "outlook_contacts_read", "outlook_contacts_write", "microsoft_todo_read", "microsoft_todo_write"]) {
      const action = (metadata.tools.find((tool) => tool.name === name)!.parameters as any).properties.action;
      expect(action.description, name).toMatch(/(?:list|create|update|delete|send|search)/);
      expect(action.description, name).toMatch(/Id|ID/);
    }
    for (const definition of metadata.tools) {
      const schema = definition.parameters as any;
      const isWrite = ["microsoft_graph_document_process", "onedrive_upload", "onedrive_update", "onedrive_metadata_update", "onedrive_create_folder", "onedrive_delete", "outlook_calendar_write", "outlook_mail_write", "outlook_contacts_write", "microsoft_todo_write"].includes(definition.name);
      expect(Boolean(schema.properties?.timeoutMs), definition.name).toBe(isWrite);
      if (isWrite) expect(schema.properties.timeoutMs.maximum).toBe(600_000);
    }
  });

  it("strips timeout metadata before semantic approval binding and provider execution", async () => {
    const { tools, hooks, context } = runtime();
    const fetchSpy = vi.spyOn(globalThis, "fetch").mockResolvedValue(new Response(null, { status: 202 }));
    try {
      const params = { action: "send_draft", messageId: "draft-1", timeoutMs: 180_000 };
      const gate = await hooks.before_tool_call({ toolName: "outlook_mail_write", toolCallId: "budgeted-send", params }, context);
      expect(gate.params).toEqual({ action: "send_draft", messageId: "draft-1" });
      expect(gate.requireApproval).toMatchObject({ severity: "critical", timeoutMs: 120_000, allowedDecisions: ["allow-once", "deny"] });
      await gate.requireApproval.onResolution("allow-once");
      const response = (await tools.outlook_mail_write.execute("budgeted-send", params)).details;
      expect(response).toMatchObject({ ok: true, sent: true, deliveryStatus: "unknown", mutationApplied: true, retrySafety: "readback_before_retry" });
      expect(String(fetchSpy.mock.calls[0][0])).toContain("/messages/draft-1/send");
      expect(JSON.stringify(fetchSpy.mock.calls[0])).not.toContain("timeoutMs");
    } finally { fetchSpy.mockRestore(); }
  });

  it("rejects invalid transport, policy-denied delete, deny, and expiry before provider writes", async () => {
    const policy = graphPolicyFixture();
    const { hooks, tools, context } = runtime(policy);
    const fetchSpy = vi.spyOn(globalThis, "fetch");
    try {
      const invalid = await hooks.before_tool_call({ toolName: "outlook_mail_write", toolCallId: "invalid-budget", params: { action: "send_draft", messageId: "draft-1", timeoutMs: 600_001 } }, context);
      expect(invalid).toEqual({ block: true, blockReason: expect.stringContaining("invalid_tool_parameters:") });
      expect(invalid.requireApproval).toBeUndefined();

      const deniedDelete = await hooks.before_tool_call({ toolName: "onedrive_delete", toolCallId: "delete-denied", params: { rootLabel: "synthetic_documents", relativePath: "file.txt", timeoutMs: 180_000 } }, context);
      expect(deniedDelete).toEqual({ block: true, blockReason: "access_denied" });
      expect(deniedDelete.requireApproval).toBeUndefined();

      for (const decision of ["deny", "timeout"] as const) {
        const callId = `send-${decision}`;
        const params = { action: "send_draft", messageId: "draft-1", timeoutMs: 180_000 };
        const gate = await hooks.before_tool_call({ toolName: "outlook_mail_write", toolCallId: callId, params }, context);
        await gate.requireApproval.onResolution(decision);
        expect((await tools.outlook_mail_write.execute(callId, params)).details).toMatchObject({ ok: false, error: "approval_context_invalid_or_changed", mutationApplied: false });
      }
      expect(fetchSpy).not.toHaveBeenCalled();
      expect(credential.tokenForAuthorizedOperation).not.toHaveBeenCalled();
    } finally { fetchSpy.mockRestore(); }
  });

  it("keeps contacts denied by legacy policies and requires critical approval for deletion", async () => {
    credential.tokenForAuthorizedOperation.mockClear();
    const base = graphPolicyFixture();
    const denied = runtime(base);
    const fetchSpy = vi.spyOn(globalThis, "fetch");
    try {
      const params = { action: "delete", contactId: "contact-1", timeoutMs: 180_000 };
      expect(await denied.hooks.before_tool_call({ toolName: "outlook_contacts_write", toolCallId: "denied-contact", params }, denied.context)).toEqual({ block: true, blockReason: "access_denied" });
      expect((await denied.tools.outlook_contacts_read.execute("denied-read", { action: "list_contacts" })).details).toMatchObject({ ok: false, error: "access_denied" });
      expect(fetchSpy).not.toHaveBeenCalled();
      expect(credential.tokenForAuthorizedOperation).not.toHaveBeenCalled();

      base.services.contacts = { agents: { main: { operations: ["read", "create", "update", "delete"], resources: ["me"] } } };
      const allowed = runtime(base);
      const gate = await allowed.hooks.before_tool_call({ toolName: "outlook_contacts_write", toolCallId: "approved-contact", params }, allowed.context);
      expect(gate.requireApproval).toMatchObject({ severity: "critical", allowedDecisions: ["allow-once", "deny"] });
      expect(gate.requireApproval.description).toContain("contact-1");
      gate.requireApproval.onResolution("deny");
      expect((await allowed.tools.outlook_contacts_write.execute("approved-contact", params)).details).toMatchObject({ ok: false, error: "approval_context_invalid_or_changed", mutationApplied: false });
      expect(fetchSpy).not.toHaveBeenCalled();
    } finally { fetchSpy.mockRestore(); }
  });

  it("leaves unrelated host tools untouched", async () => {
    expect(await beforeMicrosoftGraphToolCall({ enabled: true, policy: graphPolicyFixture() }, { toolName: "unrelated_tool", params: { arbitrary: true } }, { agentId: "main", sessionId: "unrelated" })).toBeUndefined();
  });

  it("reports uncertainty, partial results, empty results, and send acceptance without delivery certainty", () => {
    expect(lifecycleResult("outlook_mail_write", { ok: false, error: "request_timeout" })).toMatchObject({ phase: "failed", mutationApplied: "unknown", retrySafety: "readback_before_retry" });
    const missingConsent = lifecycleResult("outlook_contacts_write", { ok: false, error: "credential_scope_missing" }) as Record<string, unknown>;
    expect(missingConsent).toMatchObject({ phase: "failed", mutationApplied: false, retrySafety: "safe_after_correction" });
    expect(String(missingConsent.nextAction)).toContain("reauthorization");
    const uncertainRefresh = lifecycleResult("outlook_contacts_write", { ok: false, error: "credential_reauthorization_required" }) as Record<string, unknown>;
    expect(uncertainRefresh).toMatchObject({ phase: "failed", mutationApplied: false, retrySafety: "safe_after_correction" });
    expect(String(uncertainRefresh.nextAction)).toContain("reviewed recovery");
    const providerDenied = lifecycleResult("outlook_contacts_write", { ok: false, error: "provider_error_403" }) as Record<string, unknown>;
    expect(providerDenied).toMatchObject({ mutationApplied: "unknown", retrySafety: "readback_before_retry" });
    expect(String(providerDenied.nextAction)).toContain("use guided Control UI reauthorization only if consent is missing");
    for (const error of ["workspace_file_unavailable", "workspace_file_changed", "workspace_context_unavailable", "exactly_one_source_required"]) {
      const result = lifecycleResult("onedrive_upload", { ok: false, error }) as Record<string, unknown>;
      expect(result).toMatchObject({ phase: "failed", mutationApplied: false, retrySafety: "safe_after_correction" });
      expect(String(result.nextAction).length).toBeGreaterThan(40);
    }

    expect(lifecycleResult("outlook_mail_read", { ok: true, items: [], truncated: true })).toMatchObject({ phase: "partial", noResults: false, code: "partial_results" });
    expect(lifecycleResult("outlook_mail_read", { ok: true, items: [], truncated: false })).toMatchObject({ phase: "complete", noResults: true, code: "ok" });
    expect(lifecycleResult("outlook_calendar_write", { ok: false, action: "multiwrite", outcome: "partial", operations: [{ applied: true }, { applied: false, status: 400 }] })).toMatchObject({ phase: "partial", mutationApplied: true, retrySafety: "readback_before_retry" });
  });

  it("keeps refresh deferral and accepted-fax readback guidance distinct after integration", () => {
    for (const error of ["credential_refresh_retry_later", "credential_refresh_temporarily_unavailable"]) {
      const deferred = lifecycleResult("outlook_contacts_write", { ok: false, error }) as Record<string, unknown>;
      expect(deferred).toMatchObject({ phase: "failed", mutationApplied: false });
      expect(String(deferred.nextAction)).toContain("no Graph request was sent");
      expect(String(deferred.nextAction).toLowerCase()).toContain("do not automatically replay data writes");
    }
    const accepted = lifecycleResult("outlook_contacts_write", { ok: true, action: "update", outcome: "applied_with_warning", appliedButUnverified: true, verification: "failed" }) as Record<string, unknown>;
    expect(accepted).toMatchObject({ phase: "partial", mutationApplied: true, retrySafety: "readback_before_retry" });
    expect(String(accepted.nextAction)).toContain("do not repeat the completed write");
  });

  it("exposes only effective caller grants and prerequisites without credentials or foreign grants", async () => {
    const policy = graphPolicyFixture();
    policy.services.mail.agents.foreign = { operations: ["send"], resources: ["private-mailbox"] };
    const result = callerCapabilities({ enabled: true, policy }, "main");
    expect(result).toMatchObject({ ok: true, roots: [{ rootLabel: "synthetic_documents", actions: ["write"] }], services: { mail: { actions: expect.arrayContaining(["send"]), resources: ["me"] } } });
    const serialized = JSON.stringify(result);
    expect(serialized).not.toMatch(/private-mailbox|foreign|synthetic-drive|synthetic-root|refreshToken|accessToken/);
    expect((await runtime(policy).tools.microsoft_graph_capabilities.execute("readiness", {})).details).toMatchObject({ ok: true, roots: expect.any(Array) });
  });

  it("omits non-me Mail and To Do grants that their handlers cannot execute", () => {
    const policy = graphPolicyFixture();
    policy.services.mail.agents.main = { operations: ["send"], resources: ["other-mailbox"] };
    policy.services.todo.agents.main = { operations: ["create"], resources: ["other-list"] };
    const result = callerCapabilities({ enabled: true, policy }, "main") as any;
    expect(result.services.mail).toMatchObject({ actions: [], resources: [], limitation: expect.stringContaining("me grant") });
    expect(result.services.todo).toMatchObject({ actions: [], resources: [], limitation: expect.stringContaining("me grant") });
    expect(JSON.stringify(result)).not.toMatch(/other-mailbox|other-list/);
  });

  it("projects only executable me resources from mixed Mail and To Do grants without disclosing foreign resources", () => {
    const policy = graphPolicyFixture();
    policy.services.mail.agents.main = { operations: ["read", "send"], resources: ["me", "other-mailbox"] };
    policy.services.todo.agents.main = { operations: ["read", "create"], resources: ["other-list", "me"] };
    policy.services.mail.agents.foreign = { operations: ["delete"], resources: ["foreign-mailbox"] };
    const result = callerCapabilities({ enabled: true, policy }, "main") as any;
    expect(result.services.mail).toMatchObject({ actions: ["read", "send", "delta_messages"], resources: ["me"], deltaScope: "mailbox", limitation: expect.stringContaining("other resource grants are unsupported") });
    expect(result.services.todo).toMatchObject({ actions: ["read", "create"], resources: ["me"], limitation: expect.stringContaining("other resource grants are unsupported") });
    expect(JSON.stringify(result)).not.toMatch(/other-mailbox|other-list|foreign-mailbox|foreign/);
  });
});


describe("discovery-first OneDrive journey", () => {
  it("maps a UI-generated root to its authorized caller, rejects guessed labels locally, then lists the exact root", async () => {
    const policy = graphPolicyFixture();
    const root = policy.services.onedrive.allowed_roots[0];
    root.label = "folder_42";
    root.path = "/Synthetic/Studio";
    delete root.agents_instructions;
    root.agents = { studio: { permissions: { read: true } } };
    policy.services.onedrive.allowed_roots.push({ ...structuredClone(root), label: "private_root", path: "/Private/Foreign", agents: { foreign: { permissions: { read: true } } } });
    const plan = planPolicyToolReconciliation(policy, { studio: {}, foreign: {}, main: {}, "secondary-agent": {} });
    expect(plan.patch.studio.tools.alsoAllow).toContain("microsoft_graph_capabilities");
    const { tools } = runtime(policy, "studio");
    credential.tokenForAuthorizedOperation.mockClear();
    const provider = vi.spyOn(globalThis, "fetch").mockResolvedValue(Response.json({ value: [] }));
    try {
      const discovery = (await tools.microsoft_graph_capabilities.execute("discover", {})).details;
      expect(discovery.roots).toEqual([{ rootLabel: "folder_42", rootPath: "/Synthetic/Studio", actions: ["read"], instructions: "none" }]);
      expect(JSON.stringify(discovery)).not.toMatch(/private_root|Private|foreign|synthetic-drive|synthetic-root/);
      expect(credential.tokenForAuthorizedOperation).not.toHaveBeenCalled();
      expect(provider).not.toHaveBeenCalled();
      for (const guessed of ["studio", "private_root", "unknown"]) {
        const denied = (await tools.onedrive_list.execute(`denied-${guessed}`, { rootLabel: guessed })).details;
        expect(denied).toMatchObject({ ok: false, error: "access_denied", mutationApplied: false });
        expect(denied.nextAction).toContain("microsoft_graph_capabilities");
        expect(JSON.stringify(denied)).not.toMatch(/folder_42|Private|Foreign/);
      }
      expect(provider).not.toHaveBeenCalled();
      expect(credential.tokenForAuthorizedOperation).not.toHaveBeenCalled();
      const listed = (await tools.onedrive_list.execute("exact-root", { rootLabel: discovery.roots[0].rootLabel })).details;
      expect(listed).toMatchObject({ ok: true, root_label: "folder_42", items: [] });
      expect(provider).toHaveBeenCalledTimes(1);
      expect(credential.tokenForAuthorizedOperation).toHaveBeenCalledTimes(1);
      expect((await runtime(policy, "ungranted").tools.microsoft_graph_capabilities.execute("none", {})).details.roots).toEqual([]);
      expect(() => callerCapabilities({ enabled: true, policy }, undefined)).toThrow("trusted_agent_identity_required");
    } finally { provider.mockRestore(); }
  });

  it("ships receipt search guidance on the tool independently of skill filters", () => {
    const search = getToolPluginMetadata(entry)!.tools.find(tool => tool.name === "onedrive_search")!;
    expect(search.description).toMatch(/latest_candidates.*directOnly.*excludes descendants.*recent_unmatched.*verify originals and coverage/);
  });

  it("guides agents to scope OneDrive search and distinguish partial results from misses", () => {
    const tools = getToolPluginMetadata(entry)!.tools;
    const search = tools.find(tool => tool.name === "onedrive_search")!;
    expect(search.description).toContain("With a continuation use unchanged criteria and cursor; do not restart.");
    expect(search.description).toMatch(/onedrive_list.*relativePath/);
    expect(search.description).toMatch(/onedrive_read mode metadata directly.*Retry-After.*Never list children before required acknowledgement.*four variants.*onedrive_list.*same scope.*uncertainty.*one safe next step.*unchanged criteria and cursor.*terminal_reason/);
    expect(search.description).toMatch(/filename_exact.*filename_ranked.*synonyms, abbreviations, translations.*variants in the same onedrive_search call.*names, numbers, years and scope/);
    expect(search.parameters).toMatchObject({ properties: { variants: { minItems: 1, maxItems: 4 } } });
    expect(search.description).toMatch(/filename_exact.*filename_contains.*full_text/);
    expect(search.description).toMatch(/empty partial page is not a confirmed miss/);
    expect(search.description).toMatch(/unchanged criteria and cursor.*without that cursor/);
    expect(search.description).toMatch(/not proof of a body match/);
  });

  it("keeps root discovery requirements in every OneDrive description and schema", () => {
    for (const definition of getToolPluginMetadata(entry)!.tools.filter(tool => tool.name.startsWith("onedrive_"))) {
      expect(definition.description).toMatch(/First call microsoft_graph_capabilities/);
      expect((definition.parameters as any).properties.rootLabel.description).toMatch(/never infer/);
    }
  });

  it("reports missing read prerequisites for trusted write-only roots without granting reads", () => {
    const policy = graphPolicyFixture();
    const discovery = callerCapabilities({ enabled: true, policy }, "main") as any;
    expect(discovery.roots[0]).toMatchObject({ actions: ["write"], instructionPrerequisite: expect.stringContaining("lacks") });
    const names = planPolicyToolReconciliation(policy, { main: {}, "fixture-reader": {}, "secondary-agent": {} }).patch.main.tools.alsoAllow!;
    expect(names).toContain("microsoft_graph_capabilities");
    expect(names).not.toContain("onedrive_agents_instructions");
    expect(names).not.toContain("onedrive_read");
  });
});

it("reports a provider lock separately from native approval and requires readback before retry", () => {
  expect(lifecycleResult("onedrive_update", { ok: false, error: "provider_error_423", httpStatus: 423 }))
    .toMatchObject({ httpStatus: 423, retrySafety: "readback_before_retry", nextAction: expect.stringContaining("checkout status") });
  expect(lifecycleResult("onedrive_upload", { ok: false, error: "access_denied_shortcut_binding_required" }))
    .toMatchObject({ mutationApplied: false, nextAction: expect.stringContaining("review and pin") });
});

it.each(["onedrive_update", "outlook_calendar_write", "outlook_contacts_write", "outlook_mail_write", "microsoft_todo_write"])("distinguishes write outcomes without blind retries for %s", name => {
  expect(lifecycleResult(name, { ok: true })).toMatchObject({ writeStatus: "accepted" });
  expect(lifecycleResult(name, { ok: false, error: "invalid_provider_response" })).toMatchObject({
    writeStatus: "uncertain", safeToRetry: false, mutationApplied: "unknown", retrySafety: "readback_before_retry",
  });
  expect(lifecycleResult(name, { ok: false, error: "item_conflict" })).toMatchObject({ writeStatus: "conflict", mutationApplied: false });
  expect(lifecycleResult(name, { ok: false, error: "access_denied" })).toMatchObject({ writeStatus: "failed", mutationApplied: false });
});

it("keeps the same model-free search contract when upgrading a legacy opt-in", () => {
  const clean = runtime().tools.onedrive_search;
  const upgraded = runtime(undefined, "main", { oneDriveSemanticSearch: true }).tools.onedrive_search;
  expect(upgraded.description).toEqual(clean.description);
  expect(upgraded.parameters).toEqual(clean.parameters);
  expect(upgraded.parameters.properties.variants).toMatchObject({
    minItems: 1, maxItems: 4, items: { minLength: 1, maxLength: 200 },
  });
  expect(upgraded.description).not.toMatch(/embedding|semantic_suggestion|model download/i);
});

it("409: exposes the three filename strategies on the registered tool", () => {
  const search = getToolPluginMetadata(entry)!.tools.find(tool => tool.name === "onedrive_search")!;
  expect(search.parameters).toMatchObject({ properties: { search_strategy: {
    anyOf: ["fast", "reliable", "exhaustive"].map(value => ({ const: value })),
  } } });
  expect(search.description).toMatch(/search_strategy.*fast.*reliable.*exhaustive/);
});

it("validates the shipped filing and Office replay against registered schemas", () => {
  const { tools } = runtime();
  const guide = readFileSync("skills/graph-onedrive-search/references/filing-and-office.md", "utf8");
  const calls = checkFilingExamples(guide, tools);
  expect(calls.map(({ name: tool, params: args }) => {
    return args.routine?.intent.action ?? args.action ?? tool;
  })).toEqual([
    "microsoft_graph_capabilities", "list_folders", "list_messages", "get_message", "export_message",
    "onedrive_upload", "onedrive_read", "onedrive_download", "replace_text", "collect",
    "onedrive_upload", "onedrive_read", "onedrive_download", "onedrive_download", "compare_xlsx",
    "set_values", "onedrive_update", "onedrive_download", "read_range",
  ]);
  checkSyncGuide(readFileSync("skills/graph-outlook-workflows/SKILL.md", "utf8"));
});

it("rejects stale action and missing version in shipped MIME examples", () => {
  const { tools } = runtime();
  const guide = readFileSync("skills/graph-onedrive-search/references/filing-and-office.md", "utf8");
  expect(() => checkFilingExamples(guide.replace('"export_message"', '"obsolete_export"'), tools))
    .toThrow("outlook_mail_read.obsolete_export");
  expect(() => checkFilingExamples(guide.replace(',"expectedChangeKey":"v1"', ""), tools))
    .toThrow("export_message requires expectedChangeKey");
});
