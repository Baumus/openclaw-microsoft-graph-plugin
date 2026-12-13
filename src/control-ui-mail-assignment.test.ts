// @vitest-environment happy-dom
import { describe, expect, it, vi } from "vitest";
import plugin from "./control-ui.js";
import { previewMailAssignment, explainSyntheticMailSelection } from "./mail-assignment-draft.js";
import { blankMailAssignmentDraft } from "./control-ui-mail-assignment.js";

const draft = { ...blankMailAssignmentDraft(), connectionKey: "named:work", agentId: "main", folderId: "opaque=1", folderPath: "Inbox/Property", assignment: "Find stated deadlines", expectedOutput: "Action and supporting text", recipient: "Private chat" };
const connections = [{ key: "named:work", label: "Work" }];
describe("assignment preview model", () => {
  it.each([
    [{ connectionKey: "" }, "connection"],
    [{ connectionKey: "named:other" }, "connection"],
    [{ agentId: "unknown" }, "agent"],
    [{ folderId: " opaque=1" }, "folder"],
    [{ folderId: ".." }, "folder"],
    [{ folderPath: " " }, "folder"],
    [{ expectedOutput: "" }, "assignment"],
    [{ recipient: "" }, "delivery"],
    [{ sender: "Display Name" }, "filters"],
  ])("rejects incomplete or invalid draft fields: %j", (change, error) => {
    expect(previewMailAssignment({ ...draft, ...change }, connections, ["main"])).toEqual({ ok: false, error });
  });
  it("defaults to every addition, preserves opaque ID, and applies both optional filters in a synthetic check", () => {
    expect(previewMailAssignment(draft, connections, ["main"])).toMatchObject({ ok: true, draft: { folderId: "opaque=1" }, analyzesEveryAddition: true });
    const filtered = previewMailAssignment({ ...draft, sender: " Building@Example.Test ", subjectContains: " update " }, connections, ["main"]);
    if (!filtered.ok) throw new Error(filtered.error);
    expect(filtered.analyzesEveryAddition).toBe(false);
    expect(explainSyntheticMailSelection(filtered.draft, { sender: "building@example.test", subject: "BUILDING UPDATE" })).toEqual({ selected: true, senderMatches: true, subjectMatches: true, agentExecution: "pending" });
    expect(explainSyntheticMailSelection(filtered.draft, { sender: "other@example.test", subject: "BUILDING UPDATE" }).selected).toBe(false);
    expect(explainSyntheticMailSelection(filtered.draft, { sender: "building@example.test", subject: "Notice" }).selected).toBe(false);
  });
});

it("wires a local-only editable preview and separate synthetic check into Agent access", async () => {
  type Page = { mount(container: HTMLElement, context: { host: unknown; signal: AbortSignal }): { dispose(): void } };
  let page!: Page;
  const policy = { version: 2, rules: { default: "deny" }, services: { onedrive: { allowed_roots: [] }, calendar: { agents: {} }, mail: { agents: {} }, todo: { agents: {} } } };
  const host = {
    locale: "en", connection: { connected: true, canAdmin: true }, agents: { rows: [{ id: "main" }] },
    subscribe: () => () => undefined,
    request: vi.fn(async (method: string) => {
      if (method === "microsoft-graph.assignments.manage") return { draftId: "a".repeat(32) };
      if (method === "config.get") return { hash: "test", config: { plugins: { entries: { "microsoft-graph": { enabled: true, config: { policy, accounts: { work: policy }, accountLabels: { work: "Work" } } } } } } };
      if (method === "microsoft-graph.credentials.status") return { ok: true, value: { policyVersion: 2, credential: { result: "missing" } } };
      if (method === "microsoft-graph.configuration.validate") return { valid: true, requiredScopes: [] };
      if (method === "microsoft-graph.configuration.applicationStatus") return { activePolicyHash: null };
      if (method === "microsoft-graph.updateStatus") return { updateAvailable: false };
      throw new Error(`Unexpected ${method}`);
    }),
    ui: { registerPage: (value: Page) => { page = value; return () => undefined; }, registerNavigation: () => () => undefined },
  };
  const stop = plugin.activate(host as never) as () => void;
  const container = document.createElement("div");
  const controller = new AbortController();
  const view = page.mount(container, { host, signal: controller.signal });
  try {
    const settle = async () => { for (let i = 0; i < 80; i++) await Promise.resolve(); };
    const click = (parent: HTMLElement, name: string) => {
      const button = [...parent.querySelectorAll("button")].find(node => node.textContent === name);
      expect(button).toBeDefined();
      button!.click();
    };
    await settle();
    click(container, "Agent access");
    await settle();
    const section = [...container.querySelectorAll("details")].find(node => node.querySelector("summary")?.textContent === "Outlook assignment draft")!;
    expect(section).toBeDefined();
    section.open = true;
    const set = (name: string, value: string) => {
      const control = [...section.querySelectorAll("label")].find(node => node.textContent?.startsWith(name))!.querySelector("input,textarea,select") as HTMLInputElement;
      control.value = value;
      control.dispatchEvent(new Event(control.tagName === "SELECT" ? "change" : "input", { bubbles: true }));
      return control;
    };
    host.request.mockClear();
    click(section, "Review assignment draft");
    expect(section.textContent).toContain("Choose an available Microsoft connection.");
    set("Microsoft connection", "named:work");
    set("Proposed agent", "main");
    const folder = set("Exact Outlook folder ID", "opaque=1");
    set("Full Outlook folder path", "Inbox/Property");
    set("What should the agent do?", "<img src=x>");
    set("What should it prepare?", "Action and supporting text");
    set("Proposed private recipient", "Private chat");
    set("Delivery", "digest");
    click(section, "Review assignment draft");
    expect(section.textContent).toContain("Work (work) · Inbox/Property (ID: opaque=1)");
    expect(section.textContent).toContain("Every message newly detected");
    expect(section.textContent).toContain("until revoked");
    expect(section.textContent).toContain("outlook_assignment_revoke");
    expect(section.textContent).toContain("Read/unread changes alone do not count.");
    expect(section.textContent).toContain("Private chat · Grouped in a digest. Recipient is not confirmed.");
    expect(section.textContent).toContain("<img src=x>");
    expect(section.querySelector("img")).toBeNull();
    set("Subject contains", "deadline");
    expect(section.textContent).not.toContain("Review draft (not active)");
    click(section, "Check synthetic sample selection");
    expect(section.textContent).toContain("Subject filter did not match.");
    expect(section.textContent).toContain("Agent sample execution is pending.");
    expect(host.request).not.toHaveBeenCalled();
    click(section, "Show request for private chat");
    const request = section.querySelector<HTMLTextAreaElement>("textarea[readonly]")!;
    expect(request.value).toContain("outlook_assignment_review only. Do not activate.");
    expect(JSON.parse(request.value.slice(request.value.indexOf("{")))).toEqual({
      connectionKey: "named:work", folderId: "opaque=1", assignment: "<img src=x>",
      expectedOutput: "Action and supporting text", sender: "", subjectContains: "deadline", delivery: "digest",
    });
    expect(section.querySelector("img")).toBeNull();
    set("Subject contains", "updated");
    expect(section.contains(request)).toBe(false);
    expect(host.request).not.toHaveBeenCalled();
    set("Subject contains", "deadline");
    click(section, "Prepare private review");
    await settle();
    expect(section.textContent).toContain("Review Outlook assignment draft " + "a".repeat(32));
    expect(host.request).toHaveBeenCalledExactlyOnceWith("microsoft-graph.assignments.manage", {
      action: "prepare", draft: {
        connectionKey: "named:work", agentId: "main", folderId: "opaque=1", assignment: "<img src=x>",
        expectedOutput: "Action and supporting text", sender: "", subjectContains: "deadline", delivery: "digest",
      },
    });
    host.request.mockClear();
    set("Microsoft connection", "default");
    expect(folder.value).toBe("");
    expect(section.textContent).not.toContain("Agent sample execution is pending.");
    expect(host.request).not.toHaveBeenCalled();
  } finally { view.dispose(); controller.abort(); stop(); }
});
