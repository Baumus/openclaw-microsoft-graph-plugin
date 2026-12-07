import { describe, expect, it, vi } from "vitest";

const credential = vi.hoisted(() => ({
  readCredential: vi.fn(async () => ({ clientId: "synthetic", refreshToken: "synthetic", tenant: "common", scopes: ["Calendars.ReadWrite"] })),
  exchangeRefreshToken: vi.fn(async () => "synthetic-token"),
  tokenForAuthorizedOperation: vi.fn(async () => "synthetic-token"),
}));

vi.mock("./credential.js", async () => {
  const actual = await vi.importActual<typeof import("./credential.js")>("./credential.js");
  return { ...actual, ...credential };
});

import entry, { planCalendarMultiwrite, verifiedEventReceipt } from "./index.js";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";

function calendarTool(config: Record<string, unknown> = {}) {
  const factories: Array<(context: any) => any> = [];
  const hooks: Record<string, (...args: any[]) => Promise<any> | any> = {};
  entry.register({
    pluginConfig: { enabled: true, policy: graphPolicyFixture(), ...config },
    registerTool: (factory: any) => factories.push(typeof factory === "function" ? factory : (factory as { create: any }).create),
    on: (name: string, handler: any) => { hooks[name] = handler; },
    logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() },
  } as any);
  const context = { agentId: "main", sessionId: "calendar-multiwrite" };
  const tool = factories.map((factory) => factory(context)).find((candidate) => candidate.name === "outlook_calendar_write");
  return { ...tool, async execute(toolCallId: string, params: Record<string, unknown>, signal?: AbortSignal) {
    const gate = await hooks.before_tool_call({ toolName: tool.name, toolCallId, params }, context);
    if (gate?.block) return { details: { ok: false, error: gate.blockReason } };
    await gate?.requireApproval?.onResolution("allow-once");
    return tool.execute(toolCallId, gate?.params ?? params, signal);
  } };
}

function createOperation(index: number) {
  return {
    operationId: `create-${index}`,
    kind: "create",
    ...(index % 2 ? { calendarId: "synthetic-calendar" } : {}),
    subject: `Synthetic ${index}`,
    startDateTime: `2026-10-${String((index % 20) + 1).padStart(2, "0")}T09:00:00`,
    endDateTime: `2026-10-${String((index % 20) + 1).padStart(2, "0")}T10:00:00`,
    timeZone: "UTC",
  };
}

function normalizedProviderEvent(body: Record<string, any>) {
  const withFraction = (value: any) => value && typeof value.dateTime === "string"
    ? { ...value, dateTime: `${value.dateTime}.0000000` }
    : value;
  const providerBody = body.body && typeof body.body.content === "string"
    ? { ...body.body, contentType: String(body.body.contentType).toLowerCase(), content: `<html><head><style>p { margin: 0; }</style></head><body>${body.body.content}</body></html>` }
    : body.body;
  return {
    ...body,
    ...(body.start ? { start: withFraction(body.start) } : {}),
    ...(body.end ? { end: withFraction(body.end) } : {}),
    ...(providerBody ? { body: providerBody } : {}),
    ...(Array.isArray(body.categories) ? { categories: [...body.categories].reverse() } : {}),
  };
}

describe("calendar multiwrite", () => {
  it("caps one confirmed multiwrite at 100 operations in schema and runtime", () => {
    const tool = calendarTool();
    expect(tool.parameters.properties.operations.maxItems).toBe(100);
    expect(planCalendarMultiwrite(Array.from({ length: 100 }, (_, index) => createOperation(index)))).toHaveLength(100);
    expect(() => planCalendarMultiwrite(Array.from({ length: 101 }, (_, index) => createOperation(index)))).toThrow("invalid_multiwrite");
  });

  it("validates, chunks above 20, tolerates out-of-order subresponses, and preserves operation order", async () => {
    const batches: any[] = [];
    const fetchSpy = vi.spyOn(globalThis, "fetch").mockImplementation(async (_input, init) => {
      const envelope = JSON.parse(String(init?.body));
      batches.push(envelope);
      return Response.json({
        responses: [...envelope.requests].reverse().map((request: any) => ({ status: 201, id: request.id, body: { id: `event-${batches.length}-${request.id}`, ...normalizedProviderEvent(request.body) } })),
      });
    });
    try {
      const operations = Array.from({ length: 21 }, (_, index) => createOperation(index));
      const response = await calendarTool().execute("multi", { action: "multiwrite", operations });
      expect(response.details).toMatchObject({ ok: true, action: "multiwrite", outcome: "succeeded", atomic: false, batchesIssued: 2, retryOperationIds: [] });
      expect(response.details.operations.map((entry: any) => entry.operationId)).toEqual(operations.map((entry) => entry.operationId));
      expect(response.details.operations.every((entry: any) => entry.ok && entry.verification.matched)).toBe(true);
      expect(Object.keys(response.details.dedupeTransactionIds)).toHaveLength(21);
      expect(batches.map((batch) => batch.requests.length)).toEqual([20, 1]);
      expect(fetchSpy).toHaveBeenCalledTimes(2);
      for (const batch of batches) for (const request of batch.requests) expect(request.body.transactionId).toMatch(/^openclaw-msgraph-v2-[a-f0-9]{64}$/);
    } finally {
      fetchSpy.mockRestore();
    }
  });

  it("returns partial outcomes with HTTP status, retry IDs, and stable create dedupe IDs", async () => {
    const seenTransactions: string[] = [];
    const fetchSpy = vi.spyOn(globalThis, "fetch").mockImplementation(async (_input, init) => {
      const requests = JSON.parse(String(init?.body)).requests;
      seenTransactions.push(requests[0].body.transactionId);
      return Response.json({ responses: [
        { id: "2", status: 409, body: { error: { code: "ErrorConflict", message: "provider detail must not escape" } } },
        { id: "1", status: 201, body: { id: "created", ...requests[0].body } },
      ] });
    });
    try {
      const operations = [createOperation(1), { operationId: "update-1", kind: "update", eventId: "event-1", subject: "Updated" }];
      const first = (await calendarTool().execute("partial", { action: "multiwrite", operations })).details;
      const second = (await calendarTool().execute("partial-retry", { action: "multiwrite", operations })).details;
      expect(first).toMatchObject({ ok: false, outcome: "partial", atomic: false, retryOperationIds: ["update-1"] });
      expect(first.operations[1]).toEqual({ operationId: "update-1", kind: "update", status: 409, ok: false, error: { code: "ErrorConflict" } });
      expect(JSON.stringify(first)).not.toContain("provider detail");
      expect(seenTransactions[0]).toBe(seenTransactions[1]);
      expect(first.dedupeTransactionIds["create-1"]).toBe(seenTransactions[0]);
    } finally {
      fetchSpy.mockRestore();
    }
  });

  it("fails a malformed response chunk closed and does not issue later chunks", async () => {
    const fetchSpy = vi.spyOn(globalThis, "fetch").mockResolvedValue(Response.json({ responses: [{ id: "1", status: 201, body: { id: "only-one" } }] }));
    try {
      const operations = Array.from({ length: 21 }, (_, index) => createOperation(index));
      const response = (await calendarTool().execute("malformed", { action: "multiwrite", operations })).details;
      expect(response).toMatchObject({ ok: false, outcome: "failed", atomic: false, batchesIssued: 1 });
      expect(response.operations.slice(0, 20).every((entry: any) => entry.error.code === "invalid_provider_response")).toBe(true);
      expect(response.operations[20]).toMatchObject({ status: 0, ok: false, error: { code: "not_attempted" } });
      expect(response.retryOperationIds).toEqual(operations.map((entry) => entry.operationId));
      expect(fetchSpy).toHaveBeenCalledTimes(1);
    } finally {
      fetchSpy.mockRestore();
    }
  });

  it("preserves completed receipts when a later batch transport fails", async () => {
    let calls = 0;
    const fetchSpy = vi.spyOn(globalThis, "fetch").mockImplementation(async (_input, init) => {
      calls += 1;
      if (calls === 2) throw new Error("synthetic transport failure");
      const requests = JSON.parse(String(init?.body)).requests;
      return Response.json({ responses: requests.map((request: any) => ({ id: request.id, status: 201, body: { id: `event-${request.id}`, ...request.body } })) });
    });
    try {
      const operations = Array.from({ length: 21 }, (_, index) => createOperation(index));
      const response = (await calendarTool().execute("transport", { action: "multiwrite", operations })).details;
      expect(response).toMatchObject({ ok: false, outcome: "partial", atomic: false, batchesIssued: 2, retryOperationIds: ["create-20"] });
      expect(response.operations.slice(0, 20).every((entry: any) => entry.ok)).toBe(true);
      expect(response.operations[20]).toMatchObject({ status: 0, ok: false, error: { code: "provider_unavailable" } });
      expect(fetchSpy).toHaveBeenCalledTimes(2);
    } finally {
      fetchSpy.mockRestore();
    }
  });

  it("applies one whole-operation deadline across all chunks within the operation cap", async () => {
    let calls = 0;
    const fetchSpy = vi.spyOn(globalThis, "fetch").mockImplementation(async (_input, init) => {
      calls += 1;
      const requests = JSON.parse(String(init?.body)).requests;
      if (calls === 1) return Response.json({ responses: requests.map((request: any) => ({ id: request.id, status: 201, body: { id: `event-${request.id}`, ...normalizedProviderEvent(request.body) } })) });
      return await new Promise<Response>((_resolve, reject) => {
        if (init?.signal?.aborted) reject(init.signal.reason);
        else init?.signal?.addEventListener("abort", () => reject(init.signal?.reason), { once: true });
      });
    });
    try {
      const operations = Array.from({ length: 21 }, (_, index) => createOperation(index));
      const response = (await calendarTool({ calendarMultiwriteTimeoutMs: 1000, requestTimeoutMs: 5000 }).execute("whole-timeout", { action: "multiwrite", operations })).details;
      expect(response).toMatchObject({ ok: false, outcome: "partial", atomic: false, batchesIssued: 2, retryOperationIds: ["create-20"] });
      expect(response.operations.slice(0, 20).every((entry: any) => entry.ok)).toBe(true);
      expect(response.operations[20]).toMatchObject({ status: 0, ok: false, error: { code: "request_timeout" } });
      expect(fetchSpy).toHaveBeenCalledTimes(2);
    } finally {
      fetchSpy.mockRestore();
    }
  });

  it("reports a semantically differing 201 create response as applied but unverified", async () => {
    const fetchSpy = vi.spyOn(globalThis, "fetch").mockImplementation(async (_input, init) => {
      const body = JSON.parse(String(init?.body));
      return Response.json({ id: "event-1", ...body, subject: "provider mismatch", providerOnly: "hidden" }, { status: 201 });
    });
    try {
      const operation = createOperation(1);
      const response = (await calendarTool().execute("single", { action: "create", ...operation, kind: undefined, operationId: undefined })).details;
      expect(response).toMatchObject({ ok: true, applied: true, appliedButUnverified: true, action: "create", warning: "response_verification_failed", verification: { matched: false, mismatches: ["subject"] } });
      expect(response.event).not.toHaveProperty("providerOnly");
      expect(fetchSpy).toHaveBeenCalledTimes(1);
    } finally {
      fetchSpy.mockRestore();
    }
  });

  it("accepts documented provider normalization in single and batched event receipts", async () => {
    const fetchSpy = vi.spyOn(globalThis, "fetch").mockImplementation(async (_input, init) => {
      const request = JSON.parse(String(init?.body));
      if (Array.isArray(request.requests)) return Response.json({ responses: request.requests.map((entry: any) => ({ id: entry.id, status: entry.method === "POST" ? 201 : 200, body: { id: `event-${entry.id}`, ...normalizedProviderEvent(entry.body) } })) });
      return Response.json({ id: "event-single", ...normalizedProviderEvent(request) }, { status: 201 });
    });
    try {
      const create = { ...createOperation(2), bodyHtml: "<p>Hello <strong>Recipient</strong></p>", categories: ["Blue", "Green"] };
      const single = (await calendarTool().execute("single-normalized", { action: "create", ...create, kind: undefined, operationId: undefined })).details;
      expect(single).toMatchObject({ ok: true, action: "create", verification: { matched: true, mismatches: [] } });

      const batch = (await calendarTool().execute("batch-normalized", { action: "multiwrite", operations: [create, { operationId: "update-normalized", kind: "update", eventId: "event-existing", bodyHtml: "<p>Updated</p>", categories: ["A", "B"] }] })).details;
      expect(batch).toMatchObject({ ok: true, outcome: "succeeded", atomic: false });
      expect(batch.operations.every((entry: any) => entry.verification.matched)).toBe(true);
    } finally {
      fetchSpy.mockRestore();
    }
  });

  it("reports meaningful HTML changes in a single create receipt as applied but unverified", async () => {
    const fetchSpy = vi.spyOn(globalThis, "fetch").mockImplementation(async (_input, init) => {
      const request = JSON.parse(String(init?.body));
      const provider = normalizedProviderEvent(request);
      provider.body.content = provider.body.content.replace("<strong>Recipient</strong>", "Recipient");
      return Response.json({ id: "event-html-mismatch", ...provider }, { status: 201 });
    });
    try {
      const create = { ...createOperation(3), bodyHtml: "<p>Hello <strong>Recipient</strong></p>" };
      const response = (await calendarTool().execute("single-html-mismatch", { action: "create", ...create, kind: undefined, operationId: undefined })).details;
      expect(response).toMatchObject({ ok: true, applied: true, appliedButUnverified: true, action: "create", warning: "response_verification_failed", verification: { matched: false, mismatches: ["body"] } });
    } finally {
      fetchSpy.mockRestore();
    }
  });

  it("keeps meaningful HTML changes visible without retrying an applied batch operation", async () => {
    const fetchSpy = vi.spyOn(globalThis, "fetch").mockImplementation(async (_input, init) => {
      const requests = JSON.parse(String(init?.body)).requests;
      return Response.json({ responses: requests.map((entry: any, index: number) => {
        const provider: any = normalizedProviderEvent(entry.body);
        if (Array.isArray(provider.attendees)) provider.attendees = [...provider.attendees].reverse().map((attendee: any) => ({ ...attendee, type: String(attendee.type).toUpperCase(), emailAddress: { ...attendee.emailAddress, address: String(attendee.emailAddress.address).toUpperCase() } }));
        if (index === 1) provider.body.content = provider.body.content.replace("<em>important</em>", "important");
        return { id: entry.id, status: entry.method === "POST" ? 201 : 200, body: { id: `event-${entry.id}`, ...provider } };
      }) });
    });
    try {
      const operations = [
        { ...createOperation(4), attendees: ["first@example.invalid", "second@example.invalid"] },
        { operationId: "update-html-mismatch", kind: "update", eventId: "event-existing", bodyHtml: "<p>This is <em>important</em></p>" },
      ];
      const response = (await calendarTool().execute("batch-html-mismatch", { action: "multiwrite", operations })).details;
      expect(response).toMatchObject({ ok: true, outcome: "applied_with_warning", retryOperationIds: [] });
      expect(response.operations[0]).toMatchObject({ ok: true, verification: { matched: true } });
      expect(response.operations[1]).toMatchObject({ ok: true, applied: true, appliedButUnverified: true, warning: "response_verification_failed", verification: { matched: false, mismatches: ["body"] } });
    } finally {
      fetchSpy.mockRestore();
    }
  });

  it("keeps escaped HTML text visible as an unverified applied single receipt", async () => {
    const fetchSpy = vi.spyOn(globalThis, "fetch").mockImplementation(async (_input, init) => {
      const request = JSON.parse(String(init?.body));
      const provider = normalizedProviderEvent(request);
      provider.body.content = provider.body.content.replace("<strong>Recipient</strong>", "&lt;strong&gt;Recipient&lt;/strong&gt;");
      return Response.json({ id: "event-escaped-html-mismatch", ...provider }, { status: 201 });
    });
    try {
      const create = { ...createOperation(5), bodyHtml: "<p>Hello <strong>Recipient</strong></p>" };
      const response = (await calendarTool().execute("single-escaped-html-mismatch", { action: "create", ...create, kind: undefined, operationId: undefined })).details;
      expect(response).toMatchObject({ ok: true, applied: true, appliedButUnverified: true, action: "create", warning: "response_verification_failed", verification: { matched: false, mismatches: ["body"] } });
    } finally {
      fetchSpy.mockRestore();
    }
  });

  it("keeps escaped HTML text visible as an unverified applied batch receipt", async () => {
    const fetchSpy = vi.spyOn(globalThis, "fetch").mockImplementation(async (_input, init) => {
      const requests = JSON.parse(String(init?.body)).requests;
      return Response.json({ responses: requests.map((entry: any) => {
        const provider: any = normalizedProviderEvent(entry.body);
        provider.body.content = provider.body.content.replace("<em>important</em>", "&lt;em&gt;important&lt;/em&gt;");
        return { id: entry.id, status: entry.method === "POST" ? 201 : 200, body: { id: `event-${entry.id}`, ...provider } };
      }) });
    });
    try {
      const operation = { operationId: "update-escaped-html-mismatch", kind: "update", eventId: "event-existing", bodyHtml: "<p>This is <em>important</em></p>" };
      const response = (await calendarTool().execute("batch-escaped-html-mismatch", { action: "multiwrite", operations: [operation] })).details;
      expect(response).toMatchObject({ ok: true, outcome: "applied_with_warning", retryOperationIds: [] });
      expect(response.operations[0]).toMatchObject({ ok: true, applied: true, appliedButUnverified: true, warning: "response_verification_failed", verification: { matched: false, mismatches: ["body"] } });
    } finally {
      fetchSpy.mockRestore();
    }
  });

  it("does not retry a 2xx batch mutation whose event body cannot be verified", async () => {
    const fetchSpy = vi.spyOn(globalThis, "fetch").mockResolvedValue(Response.json({ responses: [{ id: "1", status: 201, body: { subject: "omitted event id" } }] }));
    try {
      const operation = createOperation(6);
      const response = (await calendarTool().execute("batch-invalid-body", { action: "multiwrite", operations: [operation] })).details;
      expect(response).toMatchObject({ ok: true, outcome: "applied_with_warning", retryOperationIds: [] });
      expect(response.operations[0]).toMatchObject({ operationId: "create-6", status: 201, ok: true, applied: true, appliedButUnverified: true, warning: "invalid_provider_response", verification: { matched: false, responseValid: false } });
      expect(JSON.stringify(response)).not.toContain("omitted event id");
    } finally {
      fetchSpy.mockRestore();
    }
  });
});


describe("Exchange text body verification (#137)", () => {
  const fixture = '<html><head><!-- converted from text --></head><body><font size="2"><span style="font-size:11pt;"><div class="PlainText">Line one.<br> Line two.</div></span></font></body></html>';
  it.each([
    ["Line one.\n Line two.", fixture, true],
    ["one two", "<div>one</div><div>two</div>", true],
    ["foobar", "<span>foo</span><b>bar</b>", true],
    ["foo bar", "<span>foo</span><b>bar</b>", false],
    ["&amp;", "<div>&amp;amp;</div>", true],
    ["&amp;", "<div>&amp;</div>", false],
    ["<b>ä 😀</b>", "<div>&lt;b&gt;&#228; &#x1F600;&lt;/b&gt;</div>", true],
    ["", "<html><body><div><br /></div></body></html>", true],
    ["one", "<div>one extra</div>", false],
    ["one", "<div>One</div>", false],
    ["one", "<div style='display:none'>one</div>", false],
    ["one", "<div>one<img src='x'></div>", false],
    ["one", "<div>one", false],
    ["one", "<!-- converted from text --><div>two</div>", false],
  ] as const)("compares %s against provider HTML (%s)", (expected, actual, matched) => {
    for (const action of ["create", "update"] as const) {
      const receipt = verifiedEventReceipt(action, { body: { contentType: "Text", content: expected } }, { id: "event", body: { contentType: "HTML", content: actual } });
      expect(receipt.verification).toMatchObject({ matched, responseValid: true, mismatches: matched ? [] : ["body"] });
      if (matched) {
        expect(receipt).not.toHaveProperty("warning");
        expect(receipt).not.toHaveProperty("appliedButUnverified");
      } else {
        expect(receipt).toMatchObject({ appliedButUnverified: true, warning: "response_verification_failed" });
      }
    }
  });

  it("does not accept plain text for requested HTML or mask other mismatches", () => {
    expect(verifiedEventReceipt("update", { body: { contentType: "html", content: "<b>one</b>" } }, { id: "event", body: { contentType: "text", content: "one" } }).verification.mismatches).toEqual(["body"]);
    expect(verifiedEventReceipt("create", { subject: "expected", body: { contentType: "text", content: "Line one.\n Line two." } }, { id: "event", subject: "actual", body: { contentType: "html", content: fixture } }).verification.mismatches).toEqual(["subject"]);
  });
  it("verifies single and batch writes without extra requests or retries", async () => {
    const bodyText = "Line one.\n Line two.";
    const provider = (body: any) => ({ ...body, body: { contentType: "html", content: fixture } });
    const fetchSpy = vi.spyOn(globalThis, "fetch").mockImplementation(async (_input, init) => {
      const request = JSON.parse(String(init?.body));
      if (request.requests) return Response.json({ responses: request.requests.map((entry: any) => ({
        id: entry.id, status: entry.method === "POST" ? 201 : 200,
        body: { id: "event-" + entry.id, ...provider(entry.body) },
      })) });
      return Response.json({ id: "event-single", ...provider(request) }, { status: init?.method === "POST" ? 201 : 200 });
    });
    try {
      const create = { ...createOperation(3), bodyText };
      const update = { operationId: "update-exchange", kind: "update", eventId: "event-existing", bodyText };
      for (const operation of [create, update]) {
        const receipt = (await calendarTool().execute("single-" + operation.kind, { ...operation, action: operation.kind, kind: undefined, operationId: undefined })).details;
        expect(receipt.verification).toMatchObject({ matched: true, mismatches: [] });
        expect(receipt).not.toHaveProperty("warning");
      }
      const batch = (await calendarTool().execute("batch-exchange", { action: "multiwrite", operations: [create, update] })).details;
      expect(batch).toMatchObject({ ok: true, outcome: "succeeded", retryOperationIds: [] });
      expect(batch.operations.every((entry: any) => entry.verification.matched)).toBe(true);
      expect(fetchSpy).toHaveBeenCalledTimes(3);
    } finally {
      fetchSpy.mockRestore();
    }
  });

});
