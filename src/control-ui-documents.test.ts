// @vitest-environment happy-dom
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import plugin from "./control-ui.js";

type Page = { mount(container: HTMLElement, context: { host: unknown; signal: AbortSignal }): { dispose(): void } };
const image = "a".repeat(64);
const tool = "microsoft_graph_document_process";
const setup = "microsoft-graph.documents.setup";
const ready = { state: "ready", image, supported: true, hardenedAvailable: true, version: "1" };
const saved = { trustedDedicatedHost: true, image, agents: ["alpha"] };
const settle = async () => { for (let i = 0; i < 50; i++) await Promise.resolve(); };
const cleanup: Array<() => void> = [];
beforeEach(() => { localStorage.clear(); vi.stubGlobal("confirm", vi.fn(() => true)); });
afterEach(() => {
  cleanup.splice(0).forEach(stop => stop());
  vi.restoreAllMocks(); vi.unstubAllGlobals(); vi.useRealTimers();
});

async function mount(options: {
  saved?: typeof saved; admin?: boolean; applied?: boolean; status?: Partial<typeof ready> & { reason?: string; storage?: { usedBytes: number | null; reclaimedBytes: number | null; lastSuccessAt: number | null } }; deny?: string[];
  tools?: { alsoAllow?: string[]; allow?: string[]; deny?: string[] }; ignoreTools?: boolean;
  duplicate?: boolean; locale?: string; extraAgents?: string[]; reject?: "plugins" | "agents";
  afterRuntime?: () => void; loseReply?: boolean;
} = {}) {
  let page!: Page;
  const config: Record<string, unknown> = {
    accounts: { work: { version: 2, rules: { default: "deny" }, services: {
      onedrive: { allowed_roots: [] }, calendar: { agents: {} }, mail: { agents: {} }, todo: { agents: {} },
    } } },
    ...(options.saved && { documentRuntime: options.saved }),
  };
  const entries = {
    alpha: { tools: options.tools ?? { allow: ["read"] } },
    beta: { tools: { alsoAllow: ["other"] } },
    ...Object.fromEntries((options.extraAgents ?? []).map(agent => [agent, {}])),
  };
  const snapshot = { hash: "before", configRevisionHash: "before", appliedConfigHash: options.applied === false ? "older" : "before",
    config: { agents: { entries }, tools: { deny: options.deny }, plugins: { entries: { "microsoft-graph": { enabled: true, config } } } } };
  const calls: Record<string, unknown>[] = [];
  const patches: Array<{ raw: string; baseHash: string; replacePaths: string[] }> = [];
  const status = { ...ready, ...options.status };
  const host = {
    locale: options.locale ?? "en", connection: { connected: true, canAdmin: options.admin ?? true },
    agents: { rows: [...Object.keys(entries), "unconfigured"].map(id => ({ id, name: (id === "alpha" || options.duplicate) ? "Ada" : undefined })) },
    subscribe: () => () => undefined,
    ui: { registerPage: (value: Page) => { page = value; return () => undefined; }, registerNavigation: () => () => undefined },
    request: async (method: string, params: Record<string, unknown>) => {
      switch (method) {
        case "config.get": return structuredClone(snapshot);
        case "microsoft-graph.configuration.validate": return { requiredScopes: [], policyHash: "c".repeat(64) };
        case "microsoft-graph.configuration.applicationStatus": return { activePolicyHash: "c".repeat(64) };
        case "microsoft-graph.configuration.activation": return null;
        case "microsoft-graph.credentials.status": return { ok: true, value: { credential: { result: "missing" } } };
        case "microsoft-graph.updateStatus": return { updateAvailable: false };
        case setup: calls.push(params); return { ...status };
        case "config.patch": {
          patches.push(params as typeof patches[number]);
          const payload = JSON.parse(String(params.raw));
          // config.get doesn't expose the authored include. Mixed writes still fail.
          if (payload.plugins && payload.agents) throw { code: "CONFIG_INCLUDE_OWNERSHIP" };
          if (params.baseHash !== snapshot.hash || (options.reject && payload[options.reject])) throw { code: "INVALID_REQUEST" };
          if (payload.plugins) {
            const runtime = payload.plugins.entries["microsoft-graph"].config.documentRuntime;
            if (runtime) config.documentRuntime = runtime; else delete config.documentRuntime;
            options.afterRuntime?.();
          } else if (!options.ignoreTools) Object.assign(entries, payload.agents.entries);
          snapshot.hash = snapshot.configRevisionHash = "after-" + patches.length;
          if (options.loseReply) throw Error("disconnected");
          return {};
        }
        default: throw new Error(method);
      }
    },
  };
  const stop = plugin.activate(host as never);
  const container = document.createElement("div");
  document.body.append(container);
  const view = page.mount(container, { host, signal: new AbortController().signal });
  cleanup.push(() => { view.dispose(); container.remove(); if (typeof stop === "function") stop(); });
  const button = (text: string) => [...container.querySelectorAll("button")].find(node => node.textContent === text)!;
  const check = (index: number) => container.querySelectorAll<HTMLInputElement>('.mg-documents input[type="checkbox"]')[index].click();
  const enter = (value: string) => {
    const input = container.querySelector<HTMLInputElement>(".mg-documents input:not([type=checkbox])")!;
    input.value = value; input.dispatchEvent(new Event("input", { bubbles: true }));
  };
  const save = () => button("Apply selection") ?? button("Finish setup");
  const start = async () => {
    button(host.locale === "de" ? "Jetzt einrichten" : "Get started").click();
    await settle();
  };
  const prepare = start;
  const choose = async () => {
    await prepare();
    button("Next").click();
  };
  await settle();
  if (host.connection.canAdmin) { button(host.locale === "de" ? "Dokumente" : "Documents").click(); await settle(); }
  return { start, prepare, choose, button, calls, check, container, enter, patches, save, snapshot, status, view };
}

describe("global document setup", () => {
  it("distinguishes duplicates without showing IDs and never treats the preference as consent", async () => {
    const ui = await mount({ saved, duplicate: true });
    ui.button("Change agents").click();
    expect([...ui.container.querySelectorAll(".mg-doc-list span")].map(node => node.textContent)).toEqual(["Ada · 1", "Ada · 2"]);
    const search = ui.container.querySelector<HTMLInputElement>("input[type=search]")!;
    search.value = "beta"; search.dispatchEvent(new Event("input", { bubbles: true }));
    expect(ui.container.querySelector(".mg-doc-list span")?.textContent).toBe("Ada · 2");
    ui.check(0);
    const confirm = vi.spyOn(window, "confirm").mockReturnValue(false);
    ui.save().click(); await settle();
    expect(confirm).toHaveBeenCalledWith(expect.stringContaining("dedicated user account"));
    expect(ui.patches).toEqual([]);
  });
  it("keeps the welcome, individual steps and saved controls distinct", async () => {
    const ui = await mount();
    expect(ui.calls).toEqual([]);
    expect(ui.container.querySelectorAll(".mg-doc-card")).toHaveLength(4);
    expect(ui.container.querySelector(".mg-documents input")).toBeNull();
    await ui.start();
    expect(ui.container.textContent).toContain("Step 1 of 2");
    expect(ui.button("Try again")).toBeUndefined();
    expect(ui.container.querySelector(".mg-doc-list")).toBeNull();
    expect(ui.button("Next").disabled).toBe(false);
    ui.button("Next").click();
    expect(ui.container.querySelector(".mg-doc-editor")).toBeNull();
    expect(ui.save().disabled).toBe(true);
    ui.check(0); ui.save().click(); await settle();
    expect(ui.container.querySelector(".mg-doc-progress")).toBeNull();
    expect(ui.container.querySelector(".mg-doc-list")).toBeNull();
    ui.button("Change agents").click();
    expect(ui.save()).toBeUndefined();
    ui.check(1);
    expect(ui.save().disabled).toBe(false);
    ui.button("Cancel").click();
    expect(ui.container.querySelector(".mg-doc-list")).toBeNull();
    ui.button("Change agents").click();
    expect(ui.container.querySelectorAll(".mg-doc-list input:checked")).toHaveLength(1);
    expect(ui.save()).toBeUndefined();
    expect(ui.patches).toHaveLength(2);
  });
  it("does not label a pending configuration active", async () => {
    const ui = await mount({ locale: "de", saved, applied: false });
    expect(ui.container.textContent).toContain("Aktivierung noch nicht bestätigt");
    expect(ui.container.textContent).not.toContain("Dokumentbearbeitung aktiv");
  });
  it("shows a compact saved view, localized storage and separate image status", async () => {
    const ui = await mount({ locale: "de", saved, status: { image: "b".repeat(64),
      storage: { usedBytes: 1536, reclaimedBytes: 0, lastSuccessAt: Date.UTC(2026, 6, 1, 12) } } });
    expect(ui.container.querySelector("details.mg-doc-editor")?.hasAttribute("open")).toBe(false);
    expect(ui.container.textContent).toContain("Ada");
    expect(ui.container.textContent).toContain("keine passende Prüfung");
    expect(ui.container.textContent).toContain("nicht getestet");
    const values = [...ui.container.querySelectorAll(".mg-documents dd")].map(node => node.textContent);
    expect(values).toEqual(["1,5 KiB", "0 B", expect.stringContaining("2026")]);
    expect(ui.container.textContent).toContain("24 Stunden");
    expect(ui.container.textContent).toContain("Dokumentbearbeitung aktiv");
    expect(ui.container.textContent).toContain("Bisher freigegebener Speicher");
    expect(ui.container.textContent).toContain("Die Sandbox darf unter demselben Benutzerkonto wie OpenClaw installiert werden.");
    expect(ui.container.textContent).toContain("könnten deine Dokumente lesen");
    expect(ui.container.textContent).toContain("frag den Betreiber");
  });
  it.each([undefined, { usedBytes: null, reclaimedBytes: null, lastSuccessAt: null }])("does not invent storage data: %j", async storage => {
    const ui = await mount({ saved, status: { storage } });
    expect([...ui.container.querySelectorAll(".mg-documents dd")].map(node => node.textContent))
      .toEqual(["Unknown", "Unknown", "No record available"]);
  });
  it("filters by friendly name, retaining hidden selections and summarizing removals", async () => {
    const ui = await mount({ saved });
    ui.button("Change agents").click();
    ui.check(1);
    const input = ui.container.querySelector<HTMLInputElement>('.mg-documents input[type="search"]')!;
    input.value = "ada"; input.dispatchEvent(new Event("input", { bubbles: true }));
    expect(ui.container.querySelector(".mg-doc-list span")?.textContent).toBe("Ada");
    ui.check(0);
    const summary = ui.container.querySelector(".mg-documents .mg-doc-tile")!;
    expect(summary.textContent).toContain("beta");
    expect(summary.textContent).toContain("No longer enabledAda");
    expect(ui.patches).toEqual([]);
  });
  it("tests only the image after trust and explicit confirmation", async () => {
    const ui = await mount({ saved });
    ui.check(0);
    expect(ui.button("Test local image").disabled).toBe(true);
    ui.check(0);
    vi.spyOn(window, "confirm").mockReturnValue(true);
    ui.button("Test local image").click(); await settle();
    expect(ui.calls).toEqual([{ action: "status" }, { action: "verify", confirm: true, image }]);
    expect(ui.container.textContent).toContain("does not test the launcher");
    expect(ui.patches).toEqual([]);
  });
  it("explains missing prerequisites without allowing installation", async () => {
    const ui = await mount({ status: { state: "error", reason: "podman", supported: false } });
    await ui.start();
    expect(ui.container.textContent).toContain("Install rootless Podman");
    expect(ui.button("Install or update workspace")).toBeUndefined();
    expect(ui.button("Next")).toBeUndefined();
    expect(ui.container.querySelector(".mg-doc-pass")).toBeNull();
    ui.status.supported = true;
    ui.status.state = "idle";
    ui.button("Try again").click(); await settle();
    expect(ui.button("Try again")).toBeUndefined();
    expect(ui.button("Install or update workspace").disabled).toBe(false);
  });
  it("allows explicit recovery after a failed image job on a supported host", async () => {
    const ui = await mount({ status: { state: "error", reason: "office_build" } });
    await ui.start();
    expect(ui.container.textContent).toContain("Check disk space");
    expect(ui.button("Install or update workspace").disabled).toBe(false);
    ui.check(0);
    expect(ui.button("Install or update workspace").disabled).toBe(true);
    expect(ui.calls).toEqual([{ action: "status" }]);
  });
  it("does not expose setup to non-admins", async () => {
    const ui = await mount({ admin: false });
    expect(ui.button("Documents")).toBeUndefined();
    expect(ui.calls).toEqual([]);
  });
  it("keeps status global, requires confirmation, polls and never auto-activates", async () => {
    vi.useFakeTimers();
    const ui = await mount({ status: { state: "idle" } });
    expect(ui.container.querySelector(".mg-account-select")).toBeNull();
    expect(ui.container.textContent).not.toContain("unconfigured");
    await ui.prepare();
    const build = () => ui.button("Install or update workspace");
    ui.check(0);
    expect(build().disabled).toBe(true);
    ui.check(0);
    const confirm = vi.spyOn(window, "confirm").mockReturnValueOnce(false).mockReturnValue(true);
    build().click();
    expect(confirm).toHaveBeenCalledWith(expect.stringContaining("Download the required components"));
    expect(ui.calls).toEqual([{ action: "status" }]);
    ui.status.state = "running"; build().click(); await settle();
    expect(build().disabled).toBe(true);
    ui.status.state = "ready";
    await vi.advanceTimersByTimeAsync(2100);
    expect(ui.calls).toEqual([{ action: "status" }, { action: "install", confirm: true }, { action: "status" }]);
    expect(ui.container.textContent).toContain("Local test passed");
    expect(ui.container.textContent).toContain("off in saved settings");
    expect(ui.patches).toEqual([]);
  });
  it("requires a trusted host, valid verified ID and selected agents, preserving unrelated tools", async () => {
    const ui = await mount({ status: { state: "idle" } });
    await ui.prepare();
    expect(ui.save()).toBeUndefined();
    ui.enter("A".repeat(64));
    expect(ui.button("Verify local image").disabled).toBe(true);
    ui.enter(image);
    expect(ui.button("Next")).toBeUndefined();
    vi.spyOn(window, "confirm").mockReturnValue(true);
    ui.status.state = "ready"; ui.button("Verify local image").click(); await settle();
    expect(ui.calls.at(-1)).toEqual({ action: "verify", confirm: true, image });
    expect(ui.save().disabled).toBe(true);
    ui.check(0); ui.check(1); ui.button("Back").click();
    ui.enter("b".repeat(64)); expect(ui.button("Next")).toBeUndefined();
    ui.enter(image); ui.button("Next").click(); ui.save().click(); await settle();
    expect(ui.patches).toHaveLength(2);
    expect(ui.patches[0]).toMatchObject({ baseHash: "before", replacePaths: [] });
    expect(ui.patches[1]).toMatchObject({ baseHash: "after-1", replacePaths: ["agents.entries.alpha.tools.allow", "agents.entries.beta.tools.alsoAllow"] });
    expect(JSON.parse(ui.patches[0].raw)).toEqual({
      plugins: { entries: { "microsoft-graph": { config: { documentRuntime: { ...saved, agents: ["alpha", "beta"], launcher: "packaged" } } } } },
    });
    expect(JSON.parse(ui.patches[1].raw)).toEqual({
      agents: { entries: { alpha: { tools: { allow: ["read", tool] } }, beta: { tools: { alsoAllow: ["other", tool] } } } },
    });
    expect(ui.container.textContent).toContain("Document settings saved.");
    expect(ui.container.textContent).toContain("Activation not yet confirmed");
  });
  it("does not advance on mismatched verification or a missing selected launcher", async () => {
    const ui = await mount({ status: { state: "idle", hardenedAvailable: false } });
    await ui.prepare();
    vi.spyOn(window, "confirm").mockReturnValue(true);
    ui.enter("b".repeat(64));
    ui.status.state = "ready";
    ui.button("Verify local image").click(); await settle();
    expect(ui.save()).toBeUndefined();
    expect(ui.container.textContent).toContain("not ready");
    ui.enter(image);
    const launcher = ui.container.querySelector("select")!;
    launcher.value = "hardened";
    launcher.dispatchEvent(new Event("change"));
    ui.button("Verify local image").click(); await settle();
    expect(ui.save()).toBeUndefined();
    expect(ui.button("Next").disabled).toBe(true);
    expect(ui.container.textContent).toContain("Install the hardened launcher");
    expect(ui.patches).toEqual([]);
  });
  it("preserves hardened legacy defaults and removes only exact grants on deselection", async () => {
    const ui = await mount({ saved, tools: { allow: ["read", tool] } });
    expect(ui.container.querySelector("select")?.value).toBe("hardened");
    ui.button("Change agents").click();
    ui.check(0); ui.check(1);
    ui.save().click(); await settle();
    expect(ui.patches[0].replacePaths).toContain("plugins.entries.microsoft-graph.config.documentRuntime.agents");
    expect(JSON.parse(ui.patches[0].raw)).toMatchObject({
      plugins: { entries: { "microsoft-graph": { config: { documentRuntime: { ...saved, agents: ["beta"], launcher: "hardened" } } } } },
    });
    expect(JSON.parse(ui.patches[1].raw)).toEqual({
      agents: { entries: { alpha: { tools: { allow: ["read"] } }, beta: { tools: { alsoAllow: ["other", tool] } } } },
    });
  });
  it("saves nine packaged agents despite lost replies without replaying either write", async () => {
    const extraAgents = Array.from({ length: 7 }, (_, index) => "extra-" + index);
    const ui = await mount({ extraAgents, loseReply: true });
    await ui.choose();
    for (let i = 0; i < 9; i++) ui.check(i);
    ui.save().click(); await settle();
    const agents = ["alpha", "beta", ...extraAgents];
    expect(ui.patches.map(p => p.baseHash)).toEqual(["before", "after-1"]);
    expect(JSON.parse(ui.patches[0].raw).plugins.entries["microsoft-graph"].config.documentRuntime)
      .toEqual({ ...saved, agents, launcher: "packaged" });
    expect(Object.keys(JSON.parse(ui.patches[1].raw).agents.entries)).toEqual(agents);
    expect(ui.container.textContent).toContain("Document settings saved.");
  });
  it("never adds tools after a rejected runtime write", async () => {
    const ui = await mount({ reject: "plugins" });
    await ui.choose(); ui.check(0); ui.save().click(); await settle();
    expect(ui.patches).toHaveLength(1);
    expect(JSON.parse(ui.patches[0].raw).agents).toBeUndefined();
    expect(ui.container.textContent).toContain("Changes rejected");
  });
  it("replans tool changes against the fresh revision and skips no-op saves", async () => {
    const ui = await mount({ afterRuntime: () => { ui.snapshot.config.agents.entries.beta.tools.alsoAllow.push("concurrent"); } });
    await ui.choose(); ui.check(1); ui.save().click(); await settle();
    expect(ui.snapshot.config.agents.entries.beta.tools.alsoAllow).toEqual(["other", "concurrent", tool]);
    ui.button("Change agents").click();
    expect(ui.save()).toBeUndefined();
    expect(ui.patches).toHaveLength(2);
    expect(ui.container.textContent).not.toContain("Document settings saved.");
  });
  it("checks runtime and denials again before dispatching tools", async () => {
    const ui = await mount({ afterRuntime: () => { ui.snapshot.config.tools.deny = [tool]; } });
    await ui.choose(); ui.check(0); ui.save().click(); await settle();
    expect(ui.patches).toHaveLength(1);
    expect(ui.container.textContent).not.toContain("Document settings saved.");
  });
  it("does not grant tools if the runtime changed before readback", async () => {
    const ui = await mount({ afterRuntime: () => { delete ui.snapshot.config.plugins.entries["microsoft-graph"].config.documentRuntime; } });
    await ui.choose(); ui.check(0); ui.save().click(); await settle();
    expect(ui.patches).toHaveLength(1);
    expect(ui.container.textContent).toContain("Could not verify");
  });
  it("recovers both stale and missing grants on explicit save after an interrupted switch", async () => {
    const options = { saved, tools: { allow: ["read", tool] }, reject: "agents" as "agents" | undefined };
    const ui = await mount(options);
    ui.button("Change agents").click();
    ui.check(0); ui.check(1); ui.save().click(); await settle();
    expect(ui.patches).toHaveLength(2);
    expect(ui.container.textContent).toContain("Could not verify");
    expect(ui.snapshot.config.agents.entries.beta.tools.alsoAllow).toEqual(["other"]);
    options.reject = undefined;
    ui.button("Change agents").click();
    ui.save().click(); await settle();
    expect(ui.patches).toHaveLength(3);
    expect(ui.patches[2].baseHash).toBe("after-1");
    expect(ui.snapshot.config.agents.entries.alpha.tools.allow).toEqual(["read"]);
    expect(ui.snapshot.config.agents.entries.beta.tools.alsoAllow).toEqual(["other", tool]);
    expect(ui.container.textContent).toContain("Document settings saved.");
  });
  it("disables first, then permits explicit cleanup even after reloading without a runtime", async () => {
    const tools = { alsoAllow: ["other", tool, "microsoft_graph_*"] };
    const ui = await mount({ saved, tools, reject: "agents" });
    vi.spyOn(window, "confirm").mockReturnValue(true);
    ui.button("Disable for all agents").click(); await settle();
    expect(ui.patches).toHaveLength(2);
    expect(ui.snapshot.config.plugins.entries["microsoft-graph"].config.documentRuntime).toBeUndefined();
    expect(ui.container.textContent).toContain("Could not verify");
    const reloaded = await mount({ tools });
    reloaded.button("Disable for all agents").click(); await settle();
    expect(reloaded.patches).toHaveLength(1);
    expect(JSON.parse(reloaded.patches[0].raw)).toEqual({ agents: { entries: { alpha: { tools: { alsoAllow: ["other", "microsoft_graph_*"] } } } } });
    expect(reloaded.container.textContent).toContain("Document settings saved.");
  });
  it("allows disabling without verification but never clears the last restrictive allow", async () => {
    const ui = await mount({ saved, tools: { allow: [tool] }, status: { state: "error", supported: false } });
    vi.spyOn(window, "confirm").mockReturnValue(true);
    ui.button("Disable for all agents").click(); await settle();
    expect(JSON.parse(ui.patches[0].raw)).toEqual({ plugins: { entries: { "microsoft-graph": { config: { documentRuntime: null } } } } });
    expect(ui.container.textContent).toContain("off in saved settings");
  });
  it.each([{ deny: ["group:plugins"] }, { tools: { deny: ["microsoft_graph_*"] } }, { tools: { allow: ["other"], alsoAllow: ["x"] } }])("honors existing restrictions: %j", async options => {
    const ui = await mount(options);
    await ui.choose(); ui.check(0); ui.save().click(); await settle();
    expect(ui.patches).toEqual([]);
    expect(ui.container.textContent).toContain("tool denials");
  });
  it("rejects a stale hash and a changed setup state before patch", async () => {
    const ui = await mount();
    await ui.choose(); ui.check(0); ui.snapshot.hash = "changed";
    ui.save().click(); await settle();
    expect(ui.container.textContent).toContain("Reload");
    ui.snapshot.hash = "before"; ui.status.state = "error"; ui.save().click(); await settle();
    expect(ui.patches).toEqual([]);
    expect(ui.save().disabled).toBe(true);
  });
  it("does not confirm incomplete readback", async () => {
    const ui = await mount({ ignoreTools: true });
    await ui.choose(); ui.check(0); ui.save().click(); await settle();
    expect(ui.container.textContent).toContain("Could not verify");
  });
  it("stops background polling on navigation", async () => {
    vi.useFakeTimers();
    const ui = await mount({ locale: "de", status: { state: "running" } });
    await ui.start();
    expect(ui.button("Weiter")).toBeUndefined();
    ui.button("Übersicht").click();
    await vi.advanceTimersByTimeAsync(4000);
    expect(ui.calls).toEqual([{ action: "status" }]);
  });
});
