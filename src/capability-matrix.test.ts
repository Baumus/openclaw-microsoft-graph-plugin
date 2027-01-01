import { readFileSync } from "node:fs";
import { inventory } from "./fixtures/capability-examples.js";
import * as graph from "./graph.js";
import * as downloads from "./attachment-download.js";
import * as mutations from "./onedrive-mutation.js";
import * as shortcuts from "./onedrive-shortcuts.js";
import * as documents from "./documents.js";
import * as sandbox from "./sandbox-transfer.js";
import * as aggregate from "./todo-aggregate.js";
import * as state from "./plugin-state.js";
import { afterEach, describe, expect, it, vi } from "vitest";
import { matrix, checkInventory, type Row } from "./capability-matrix.js";
import { authorizeOperation, authorizeRoot, GraphPolicySchema, mailDeltaResource, validatePolicy } from "./policy.js";
import { Value } from "typebox/value";
import * as authorization from "./policy.js";
import entry, { classifyApproval } from "./index.js";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";

function registry(config: object = { policy: graphPolicyFixture() }, agentId = "main") {
  const tools = new Map<string, any>();
  const hooks: Record<string, any> = {};
  const context = { agentId, sessionId: "matrix", sandbox: {}, assertInvocationCurrent: vi.fn() };
  entry.register({
    pluginConfig: { enabled: true, ...config },
    registerTool(factory: any) {
      const tool = (factory.create ?? factory)(context);
      tools.set(tool.name, tool);
    },
    on: (name: string, handler: any) => { hooks[name] = handler; }, logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() },
  } as any);
  return { tools, hooks, context };
}

const services = ["calendar", "mail", "todo", "contacts", "onedrive"] as const;
const implemented = matrix.filter((r): r is Row & { route: string } => !!r.route);
const grants = (service: string) => [...new Set(implemented.filter(r => r.service === service).flatMap(r => r.grants))].sort();
const folderId = "SyntheticFolder000001";
const label = "synthetic_documents";

function fixture(agent = "main") {
  const policy = graphPolicyFixture();
  const root = policy.services.onedrive.allowed_roots[0];
  delete root.agents_instructions;
  root.permissions = { read: true, write: true, delete: true };
  root.agents = { [agent]: { permissions: { ...root.permissions } } };
  for (const service of services) {
    if (service !== "onedrive") policy.services[service] = { agents: { [agent]: { operations: grants(service), resources: service === "mail" ? ["me", mailDeltaResource(folderId)] : ["me"] } } };
  }
  return validatePolicy(policy);
}

function checkDiscovery(result: any, allowed: boolean) {
  for (const service of services) {
    const actual = service === "onedrive" ? result.roots.flatMap((r: any) => r.actions) : result.services[service].actions;
    const expected = allowed ? grants(service) : [];
    for (const action of new Set<string>([...actual, ...expected])) {
      if (actual.includes(action) !== expected.includes(action)) throw Error(service + "." + action + ": discovery disagrees with caller grants");
    }
  }
}

describe("capability matrix", () => {
  it("accounts for every registered action and explicit exclusion", () => {
    checkInventory(matrix, inventory(registry().tools));
  });

  it("links every registered route to one decision owner, effect, test and unsafe case", () => {
    const section = readFileSync("docs/ARCHITECTURE.md", "utf8").split("### Registered routes")[1];
    const literals = (cell: string) => [...cell.matchAll(/`(\w+)`/g)].map(match => match[1]);
    const documented = section.split("\n").filter(line => line.startsWith("| `")).flatMap(line => {
      const [tools, actions, owner, effect, test, failure] = line.split("|").slice(1, -1).map(s => s.trim());
      for (const cell of [owner, effect, test, failure]) expect(cell, line).toBeTruthy();
      return literals(tools).flatMap(name => actions === "-" ? [name] : literals(actions).map(a => name + "." + a));
    });
    expect(documented.sort()).toEqual(inventory(registry().tools).sort());
  });

  it("rejects omitted lifecycle rows, phantom actions and unreasoned exclusions", () => {
    const routes = inventory(registry().tools);
    expect(() => checkInventory(matrix, routes.filter(r => r !== "outlook_mail_read.export_message")))
      .toThrow("missing or duplicate registration outlook_mail_read.export_message");
    const omitted = matrix.filter(r => r.resource !== "taskAttachment" || r.operation !== "update");
    expect(() => checkInventory(omitted, routes)).toThrow("taskAttachment.update");
    expect(() => checkInventory(matrix, [...routes, "outlook_mail_write.phantom"])).toThrow("outlook_mail_write.phantom");
    const blank = matrix.map(r => r.resource === "calendar" && r.operation === "delete" ? { ...r, exclusion: " " } : r);
    expect(() => checkInventory(blank, routes)).toThrow("calendar.delete");
  });

  it.each(services)("matches %s policy vocabulary and authorization in both directions", service => {
    const schema: any = GraphPolicySchema.properties.services.properties[service];
    const operations = service === "onedrive" ? Object.keys(schema.properties.allowed_roots.items.properties.permissions.properties)
      : (Object.values(schema.properties.agents.patternProperties)[0] as any).properties.operations.items.enum;
    expect([...operations].sort()).toEqual(grants(service));
    const policy = fixture();
    for (const action of grants(service)) {
      const probe = (agent: string) => service === "onedrive"
        ? authorizeRoot(policy, agent, label, action as "read" | "write" | "delete")
        : authorizeOperation(policy, agent, service, action, action === "delta_messages" ? mailDeltaResource(folderId) : "me");
      expect(() => probe("main"), service + "." + action).not.toThrow();
      expect(() => probe("other"), service + "." + action).toThrow("access_denied");
    }
  });

  it("distinguishes caller grants from implementation and catches denied advertising", async () => {
    const discover = async (agent: string) => (await registry({ policy: fixture() }, agent).tools
      .get("microsoft_graph_capabilities").execute("discover", {})).details;
    checkDiscovery(await discover("main"), true);
    const denied = await discover("other");
    checkDiscovery(denied, false);
    denied.services.mail.actions.push("send");
    expect(() => checkDiscovery(denied, false)).toThrow("mail.send");
  });

  it("omits another agent's connection and denies explicit selection", async () => {
    const tool = registry({ accounts: { work: fixture(), hidden: fixture("other") } }).tools.get("microsoft_graph_capabilities");
    const result = await tool.execute("accounts", {});
    expect(result.details.accounts.map((a: any) => a.accountId)).toEqual(["work"]);
    checkDiscovery(result.details.accounts[0], true);
    expect(JSON.stringify(result)).not.toMatch(/hidden|other-agent/);
    const denied = await tool.execute("restricted", { accountId: "hidden" });
    expect(denied.details).toMatchObject({ ok: false, error: "access_denied" });
    expect(denied.details.services).toBeUndefined();
  });
});

vi.mock("./credential.js", async importOriginal => ({
  ...await importOriginal<typeof import("./credential.js")>(),
  tokenForAuthorizedOperation: vi.fn(async () => "synthetic-token"),
}));
vi.mock("./service-health.js", async importOriginal => ({
  ...await importOriginal<typeof import("./service-health.js")>(),
  automaticServiceHealth: vi.fn(async () => ({ status: "unknown" })),
}));
vi.mock("./shortcut-upgrade.js", async importOriginal => ({
  ...await importOriginal<typeof import("./shortcut-upgrade.js")>(),
  effectiveLinks: (config: unknown) => config,
}));
// No disk-backed media. Exercise fingerprint binding with a single synthetic byte.
vi.mock("@openclaw/fs-safe/advanced", async original => ({
  ...await original<typeof import("@openclaw/fs-safe/advanced")>(),
  readLocalFileFromRoots: async () => ({ buffer: Buffer.from("x") }),
}));
vi.mock("@openclaw/fs-safe", async original => ({
  ...await original<typeof import("@openclaw/fs-safe")>(),
  root: async () => ({ open: async () => {
    const stat = { size: 1, isFile: () => true };
    return { stat, handle: { stat: async () => stat, close: async () => {},
      read: async (bytes: Buffer) => ({ bytesRead: bytes.write("x") }) } };
  } }),
}));
afterEach(() => { vi.restoreAllMocks(); vi.unstubAllGlobals(); });

const window = { startDateTime: "2026-10-25T00:30:00Z", endDateTime: "2026-10-25T01:00:00Z" };
const event = { ...window, subject: "Example" };
const message = { messageId: "message" };
const task = { listId: "list", taskId: "task" };
const search = { search: "Example" };
const title = { title: "Example" };
const link = { linkedResourceDisplayName: "Example", linkedResourceWebUrl: "https://example.org", linkedResourceApplicationName: "Example" };
const media = { attachmentMediaUri: "media://inbound/synthetic", attachmentName: "file.txt", attachmentContentType: "text/plain" };
const probes: Record<string, Record<string, object>> = {
  calendar: {
    list_events: window, search_events: { ...window, ...search }, get_event: { eventId: "event" },
    get_schedule: { ...window, schedules: ["guest@example.org"] }, find_slots: { ...window, durationMinutes: 15 },
    list_attachments: { eventId: "event" }, download_attachment: { eventId: "event", attachmentId: "file" },
    create: event, update: { eventId: "event", subject: "Updated" }, delete: { eventId: "event" },
    respond: { eventId: "event", response: "accept" }, attach: { eventId: "event", ...media },
    multiwrite: { operations: [{ operationId: "a", kind: "create", ...event },
      { operationId: "b", kind: "update", eventId: "event", subject: "Updated" }] },
  },
  mail: {
    delta_messages: { folderId }, search_messages: search, get_message: message,
    export_message: { ...message, expectedChangeKey: "v1" }, list_attachments: message,
    download_attachment: { ...message, attachmentId: "file" }, create_draft: { subject: "Example", bodyText: "Example" },
    update_draft: { ...message, bodyText: "Example" }, update_properties: { ...message, importance: "normal" },
    reply_draft: { ...message, bodyText: "Example" }, reply_all_draft: { ...message, bodyText: "Example" },
    prepend_reply_draft: { ...message, bodyText: "Example" },
    forward_draft: { ...message, bodyText: "Example", to: ["guest@example.org"] },
    copy: { ...message, destinationFolderId: "target" }, move: { ...message, destinationFolderId: "target" },
    mark_read: { ...message, isRead: true }, send_draft: message, delete: message,
    add_attachment: { ...message, ...media }, add_message_attachment: { ...message, sourceMessageId: "original" },
    sync_attachments: { ...message, expectedChangeKey: "v1", desired: { keep: ["file"], remove: [], uploads: [] } },
    replace_attachment: { ...message, ...media, expectedChangeKey: "v1", attachmentId: "file" },
    remove_attachment: { ...message, expectedChangeKey: "v1", attachmentId: "file" },
  },
  contacts: {
    get_contact: { contactId: "contact" }, search_contacts: search, create: { givenName: "Example" },
    update: { contactId: "contact", givenName: "Example" }, delete: { contactId: "contact" },
  },
  todo: {
    search_lists: search, list_tasks: { listId: "list" }, search_tasks: { listId: "list", ...search },
    get_task: task, list_checklist: task, list_linked_resources: task, list_attachments: task,
    get_attachment: { ...task, attachmentId: "file" }, create_list: title, update_list: { listId: "list", ...title },
    delete_list: { listId: "list" }, create_task: { listId: "list", ...title }, update_task: { ...task, ...title },
    delete_task: task, add_checklist: { ...task, ...title }, update_checklist: { ...task, checklistItemId: "item", ...title },
    delete_checklist: { ...task, checklistItemId: "item" }, add_linked_resource: { ...task, ...link },
    update_linked_resource: { ...task, linkedResourceId: "link", linkedResourceDisplayName: "Updated" },
    delete_linked_resource: { ...task, linkedResourceId: "link" }, add_attachment: { ...task, ...media },
    delete_attachment: { ...task, attachmentId: "file" },
  },
  onedrive: {
    onedrive_search: { query: "Example" }, onedrive_read: { relativePath: "file.txt", mode: "metadata" },
    onedrive_download: { relativePath: "file.txt" }, onedrive_delete: { relativePath: "file.txt" },
    onedrive_create_folder: { name: "Example" }, onedrive_metadata_update: { relativePath: "file.txt", name: "new.txt" },
    onedrive_upload: { sourceMediaUri: media.attachmentMediaUri, relativePath: "file.txt" }, onedrive_update: { sourceMediaUri: media.attachmentMediaUri, relativePath: "file.txt" },
  },
};

const lists = "/me/todo/lists";
const tasks = lists + "/list/tasks";
const child = tasks + "/task/";
const draft = "/me/messages/message";
const events = "/me/events";
const single = events + "/event";
const contacts = "/me/contacts";

// Independent terminal requests. A GET for ownership, version or approval
// cannot satisfy a mutation; shared endpoints have additional assertions below.
const requests: Record<string, Record<string, string>> = {
  calendar: {
    list_calendars: "GET /me/calendars", list_events: "GET /me/calendarView", search_events: "GET /me/calendarView",
    get_event: "GET " + single, get_schedule: "POST /me/calendar/getSchedule", find_slots: "GET /me/calendarView",
    list_attachments: "GET " + single + "/attachments", create: "POST " + events, update: "PATCH " + single,
    delete: "DELETE " + single, respond: "POST " + single + "/accept", attach: "POST " + single + "/attachments",
    multiwrite: "POST /$batch",
  },
  mail: {
    list_folders: "GET /me/mailFolders", list_messages: "GET /me/mailFolders/inbox/messages",
    search_messages: "GET /me/messages", get_message: "GET " + draft,
    delta_messages: "GET /me/mailFolders/" + folderId + "/messages/delta",
    list_attachments: "GET " + draft + "/attachments", create_draft: "POST /me/messages",
    update_draft: "PATCH " + draft, update_properties: "PATCH " + draft, mark_read: "PATCH " + draft,
    prepend_reply_draft: "PATCH " + draft, reply_draft: "POST " + draft + "/createReply",
    reply_all_draft: "POST " + draft + "/createReplyAll", forward_draft: "POST " + draft + "/createForward",
    copy: "POST " + draft + "/copy", move: "POST " + draft + "/move", send_draft: "POST " + draft + "/send",
    delete: "DELETE " + draft, add_attachment: "POST " + draft + "/attachments",
    sync_attachments: "GET " + draft + "/attachments",
    replace_attachment: "POST " + draft + "/attachments",
    add_message_attachment: "POST " + draft + "/attachments", remove_attachment: "DELETE " + draft + "/attachments/file",
  },
  contacts: {
    list_contacts: "GET " + contacts, search_contacts: "GET " + contacts, get_contact: "GET " + contacts + "/contact",
    create: "POST " + contacts, update: "PATCH " + contacts + "/contact", delete: "DELETE " + contacts + "/contact",
  },
  todo: {
    list_lists: "GET " + lists, search_lists: "GET " + lists, create_list: "POST " + lists,
    update_list: "PATCH " + lists + "/list", delete_list: "DELETE " + lists + "/list",
    list_tasks: "GET " + tasks, search_tasks: "GET " + tasks, get_task: "GET " + tasks + "/task",
    create_task: "POST " + tasks, update_task: "PATCH " + tasks + "/task", delete_task: "DELETE " + tasks + "/task",
    list_checklist: "GET " + child + "checklistItems", add_checklist: "POST " + child + "checklistItems",
    update_checklist: "PATCH " + child + "checklistItems/item", delete_checklist: "DELETE " + child + "checklistItems/item",
    list_linked_resources: "GET " + child + "linkedResources", add_linked_resource: "POST " + child + "linkedResources",
    update_linked_resource: "PATCH " + child + "linkedResources/link", delete_linked_resource: "DELETE " + child + "linkedResources/link",
    list_attachments: "GET " + child + "attachments", get_attachment: "GET " + child + "attachments/file",
    add_attachment: "POST " + child + "attachments", delete_attachment: "DELETE " + child + "attachments/file",
  },
};

function syntheticGraph(_token: string, raw: string, options: any = {}): any {
  const url = new URL(raw, "https://graph.invalid");
  const path = url.pathname;
  if (options.method && options.method !== "GET") throw Error("synthetic_stop");
  if (path === lists + "/list") return { id: "list", isOwner: true, isShared: false };
  if (path === draft) return { id: "message", changeKey: "v1", isDraft: true,
    body: { contentType: "HTML", content: "<html><body>History</body></html>" } };
  const file = { id: "file", name: "file.txt", isInline: false, "@odata.type": "#microsoft.graph.fileAttachment" };
  if (path === draft + "/attachments") return { value: [file] };
  if (path === draft + "/attachments/file") return file;
  if (path === "/me/messages/original/$value") return Buffer.from("Synthetic MIME");
  if (url.searchParams.get("$select") === "start,end,showAs,isCancelled") return { value: [] };
  if ([lists, tasks, contacts, "/me/calendarView"].includes(path)) {
    return { value: ["Example", "Other"].map(id => ({ id, displayName: id, subject: id, title: id })) };
  }
  throw Error("synthetic_stop");
}

function boundaries() {
  vi.stubGlobal("fetch", vi.fn(async () => { throw Error("unexpected network"); }));
  vi.spyOn(state, "getResolvePluginStateDir").mockReturnValue(() => "/synthetic");
  vi.spyOn(shortcuts, "resolvePinnedMutation").mockResolvedValue(undefined);
  vi.spyOn(shortcuts, "inspectDelete").mockResolvedValue({} as any);
  vi.spyOn(mutations, "planMutation").mockResolvedValue({ identity: "test", source: {}, destination: {} } as any);
  const stop = async (): Promise<never> => { throw Error("synthetic_stop"); };
  return {
    request: vi.spyOn(graph, "graphRequest").mockImplementation(async (token, path, options) => syntheticGraph(token, path, options)),
    onedrive_list: vi.spyOn(graph, "driveList").mockImplementation(stop),
    onedrive_search: vi.spyOn(graph, "driveSearchScoped").mockImplementation(stop),
    onedrive_read: vi.spyOn(graph, "driveRead").mockImplementation(stop),
    onedrive_download: vi.spyOn(downloads, "downloadOneDriveFile").mockImplementation(stop),
    write: vi.spyOn(graph, "driveWriteSource").mockImplementation(stop),
    onedrive_delete: vi.spyOn(graph, "driveDelete").mockImplementation(stop),
    onedrive_create_folder: vi.spyOn(mutations, "createVerifiedFolder").mockImplementation(stop),
    onedrive_metadata_update: vi.spyOn(mutations, "moveVerified").mockImplementation(stop),
    aggregate_open_tasks: vi.spyOn(aggregate, "readTodoAggregate").mockImplementation(stop),
    download_attachment: vi.spyOn(downloads, "downloadOutlookFileAttachment").mockImplementation(stop),
    export_message: vi.spyOn(downloads, "exportMessageMime").mockImplementation(stop),
    microsoft_graph_stage_sandbox_upload: vi.spyOn(sandbox, "openSandboxSnapshot").mockImplementation(stop),
    microsoft_graph_document_process: vi.spyOn(documents, "processDocument").mockImplementation(stop),
  };
}

function checkDispatch(route: string, service: Row["service"], spies: ReturnType<typeof boundaries>, details: any) {
  const [name, action] = route.split(".");
  const key = action ?? name;
  const diagnostic = route + ": missing dispatch (" + (details?.error ?? "no error") + ")";
  expect(details?.error, diagnostic).not.toBe("unsupported_action");
  expect(fetch, diagnostic).not.toHaveBeenCalled();
  if (name === "microsoft_graph_capabilities") {
    checkDiscovery(details, true);
    return;
  }
  if (name === "onedrive_agents_instructions") {
    expect(details, diagnostic).toMatchObject({ ok: true, managed: false, rootLabel: label, instructionsIncluded: false });
    return;
  }
  if (name === "onedrive_upload" || name === "onedrive_update") {
    expect(spies.write.mock.calls[0]?.[5], diagnostic).toBe(name === "onedrive_update");
    return;
  }
  if (name === "microsoft_graph_document_process") {
    expect(spies.microsoft_graph_document_process.mock.calls[0]?.[3], diagnostic).toMatchObject({ action });
    return;
  }
  if (key === "download_attachment") {
    const owner = service === "mail" ? { kind: "message", ...message } : { kind: "event", eventId: "event" };
    expect(spies.download_attachment.mock.calls[0]?.[0], diagnostic).toMatchObject({ owner, attachmentId: "file" });
    return;
  }
  const expected = requests[service]?.[key];
  if (!expected) {
    const spy = spies[key as keyof typeof spies];
    expect(spy, diagnostic).toHaveBeenCalledOnce();
    return;
  }
  const calls = spies.request.mock.calls.map(([, raw, options]) => {
    const url = new URL(raw, "https://graph.invalid");
    return { request: (options?.method ?? "GET") + " " + url.pathname, query: url.searchParams, body: options?.body as any };
  });
  const hit = calls.find(c => c.request === expected);
  expect(hit, diagnostic + " expected " + expected).toBeDefined();
  const { query, body } = hit!;
  if (/^(list|search)_(events|contacts|lists|tasks)$/.test(key)) {
    expect(details.items?.map((item: any) => item.id), diagnostic).toEqual(key.startsWith("search") ? ["Example"] : ["Example", "Other"]);
  }
  if (key === "find_slots") expect(details, diagnostic).toMatchObject({ ok: true, options: expect.any(Array) });
  if (key === "get_message") expect(query.get("$select"), diagnostic).toContain("subject");
  if (key === "search_messages") expect(query.get("$search"), diagnostic).toContain("Example");
  if (key === "mark_read") expect(body).toEqual({ isRead: true });
  if (key === "update_properties") expect(body).toMatchObject({ importance: "normal" });
  if (key === "update_draft" || key === "prepend_reply_draft") {
    expect(body.body.content).toContain("Example");
    expect(body.body.content.includes("History")).toBe(key === "prepend_reply_draft");
  }
  if (key === "sync_attachments") {
    expect(details).toMatchObject({ ok: true, preview: true, plan: { keep: ["file"] } });
    expect(calls.every(c => c.request.startsWith("GET "))).toBe(true);
  }
  if (key === "replace_attachment") {
    expect(calls.map(c => c.request)).toContain("GET " + draft + "/attachments/file");
    expect(details.action).toBe("replace_attachment");
  }
  if (key === "add_attachment" || key === "attach" || key === "replace_attachment") expect(body.name).toBe("file.txt");
  if (key === "add_message_attachment") {
    expect(calls.map(c => c.request)).toContain("GET /me/messages/original/$value");
    expect(body.contentType).toBe("message/rfc822");
  }
}

it.each(["missing", "unrelated request"])("detects one %s handler with unchanged schema and working sibling", async failure => {
  const spies = boundaries();
  const { tools } = registry({ policy: fixture() });
  const tool = tools.get("outlook_mail_read");
  const execute = tool.execute.bind(tool);
  tool.execute = (id: string, params: any) => params.action !== "get_message"
    ? execute(id, params) : failure === "missing" ? { details: { error: "unsupported_action" } }
      : execute(id, { action: "list_folders" });
  checkInventory(matrix, inventory(tools));
  const probe = async (action: string) => {
    spies.request.mockClear();
    const route = "outlook_mail_read." + action;
    const result = await tool.execute(route, { action, ...probes.mail[action] });
    checkDispatch(route, "mail", spies, result.details);
  };
  await probe("list_folders");
  await expect(probe("get_message")).rejects.toThrow("outlook_mail_read.get_message: missing dispatch");
});

function checkGrants(route: string, expected: string[], observed: string[]) {
  expect([...new Set(observed)].sort(), route + ": execution grants").toEqual([...expected].sort());
}

it("detects substituted permission even when both grants remain in policy", () => {
  const row = implemented.find(r => r.route === "outlook_mail_write.send_draft")!;
  expect(() => checkGrants(row.route, row.grants, ["draft"])).toThrow(row.route + ": execution grants");
});

it.each(implemented)("$resource / $operation dispatches $route", async ({ route, service, grants }) => {
  const [toolName, action] = route.split(".");
  const spies = boundaries();
  const policy = fixture();
  if (service === "onedrive") {
    // Include instruction preflight, but no unrelated root permissions.
    const permissions = policy.services.onedrive.allowed_roots[0].agents.main.permissions;
    for (const grant of ["read", "write", "delete"] as const) permissions[grant] = grants.includes(grant);
  }
  const { tools, hooks, context } = registry({ policy });
  const tool = tools.get(toolName);
  if (service === "host") {
    const params = action ? { action } : toolName === "microsoft_graph_stage_sandbox_upload"
      ? { relativePath: "graph-transfer/file.txt", target: "onedrive_upload" } : {};
    expect([...Value.Errors(tool.parameters, params)], route).toEqual([]);
    expect(classifyApproval(toolName, params)).toBe("none");
    const result = await tool.execute(route, params);
    checkDispatch(route, service, spies, result.details);
    return;
  }
  const params = { ...(action ? { action } : { rootLabel: label }), ...probes[service][action ?? toolName] };
  expect([...Value.Errors(tool.parameters, params)], route).toEqual([]);
  const mutation = toolName.endsWith("_write") || (service === "onedrive" && grants.some(g => g !== "read"));
  const level = !mutation || action === "sync_attachments" ? "none"
    : grants.some(g => ["send", "respond", "delete", "remove_attachment"].includes(g)) ? "critical" : "warning";
  expect(classifyApproval(toolName, params)).toBe(level);
  const call = { toolName, params, toolCallId: route };
  const roots = vi.spyOn(authorization, "authorizeRoot");
  const preflight: string[] = [];
  if (mutation) {
    // Drop each prerequisite separately. Denied probes never open media or reach Graph.
    for (const grant of grants) {
      const restricted = fixture();
      if (service === "onedrive") restricted.services.onedrive.allowed_roots[0].agents.main.permissions[grant as "read" | "write" | "delete"] = false;
      else {
        const agent = restricted.services[service]!.agents.main;
        agent.operations = agent.operations.filter(g => g !== grant);
      }
      const restrictedRegistry = registry({ policy: restricted });
      const gate = await restrictedRegistry.hooks.before_tool_call(call, context);
      if (toolName === "onedrive_delete" && grant === "read") {
        // Delete checks instruction access at execution, after approval.
        await gate.requireApproval.onResolution("allow-once");
        const denied = await restrictedRegistry.tools.get(toolName).execute(route, params);
        expect(denied.details.error).toBe("access_denied");
        expect(spies.onedrive_delete).not.toHaveBeenCalled();
        continue;
      }
      expect(gate, "missing " + grant).toMatchObject({ block: true });
      expect(gate.blockReason).toContain("access_denied");
      expect(fetch).not.toHaveBeenCalled();
    }
    roots.mockClear();
    const gate = await hooks.before_tool_call(call, context);
    preflight.push(...roots.mock.calls.map(([, , , grant]) => "onedrive." + grant));
    if (action === "sync_attachments") {
      // The inventory probe is deliberately read-only; apply is exercised separately.
      expect(gate).toBeUndefined();
    } else {
      expect(gate.block, gate.blockReason).not.toBe(true);
      expect(gate.requireApproval.severity).toBe(level);
      await gate.requireApproval.onResolution("allow-once");
    }
  }
  // Approval inspection must never count as execution evidence.
  vi.clearAllMocks();
  const operations = vi.spyOn(authorization, "authorizeOperation");
  const result = await tool.execute(route, params);
  checkGrants(route, grants.map(g => service + "." + g), [
    ...operations.mock.calls.map(([, , owner, grant]) => owner + "." + grant),
    ...preflight,
    ...roots.mock.calls.map(([, , , grant]) => "onedrive." + grant),
  ]);
  checkDispatch(route, service, spies, result.details);
});
