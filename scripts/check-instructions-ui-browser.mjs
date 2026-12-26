// Synthetic native-browser regression and screenshots. No Gateway/provider access.
// PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH=/path/to/chrome node scripts/check-instructions-ui-browser.mjs
import assert from "node:assert/strict";
import { mkdir, writeFile } from "node:fs/promises";
import path from "node:path";
import { build } from "esbuild";
import { chromium } from "playwright-core";

const output = path.resolve(process.env.UI_EVIDENCE_DIR ?? "/tmp/msgraph-instructions-ui-evidence");
await mkdir(output, { recursive: true });
const bundle = await build({ entryPoints: ["src/control-ui.ts"], bundle: true, write: false, format: "iife", globalName: "GraphFixture", platform: "browser", loader: { ".css": "text" }, plugins: [{ name: "synthetic-host-contract", setup(builder) {
  builder.onResolve({ filter: /^openclaw\/plugin-sdk\/control-ui$/ }, () => ({ path: "control-ui", namespace: "synthetic-host" }));
  builder.onLoad({ filter: /.*/, namespace: "synthetic-host" }, () => ({ contents: "export const defineControlUiPlugin = plugin => plugin;", loader: "js" }));
} }] });
const browser = await chromium.launch({ headless: true, ...(process.env.PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH ? { executablePath: process.env.PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH } : {}) });
const report = [];
try {
  for (const [name, viewport, mobile] of [["desktop", { width: 1280, height: 1000 }, false], ["mobile", { width: 390, height: 844 }, true]]) {
    const context = await browser.newContext({ viewport, isMobile: mobile, hasTouch: mobile });
    // Fixtures are entirely local. Reject every accidental network request.
    await context.route("**/*", route => route.abort());
    const page = await context.newPage(); page.setDefaultTimeout(5000); const errors = [];
    console.log(`Checking ${name} native popover interactions`);
    page.on("pageerror", error => errors.push(error.message));
    await page.setContent('<!doctype html><html lang="de"><meta name="viewport" content="width=device-width,initial-scale=1"><style>body{margin:0;background:#f7f6f3;font:16px/1.4 system-ui,sans-serif}#fixture{height:100vh;overflow:auto}</style><div id="fixture"></div></html>');
    await page.addScriptTag({ content: bundle.outputFiles[0].text });
    await page.evaluate(() => {
      const root = (label, trusted = false) => ({ label, path: `/Synthetic/${label}`, drive_id: "synthetic-drive", item_id: label, include_descendants: true, ...(trusted ? { agents_instructions: "trusted" } : {}), permissions: { read: true, write: true, delete: false }, agents: { reader: { permissions: { read: true } }, editor: { permissions: { read: true, write: true } } } });
      const policy = { version: 2, rules: { default: "deny" }, services: { onedrive: { allowed_roots: [root("foo"), root("help-foo", true)] }, calendar: { agents: {} }, mail: { agents: {} }, todo: { agents: {} } } };
      const second = structuredClone(policy);
      second.services.onedrive.allowed_roots = [root("private-folder")];
      const calls = [];
      const disabled = new Set();
      const accountConfig = { credentialVaultKey: "synthetic-ref", policy, accounts: { privat: second } };
      let pageDefinition; let listener; let delayedStatus;
      const host = { locale: "de", connection: { connected: true, canAdmin: true }, agents: { rows: [{ id: "reader", name: "Reader" }, { id: "editor", name: "Editor" }] }, subscribe: fn => { listener = fn; return () => {}; },
        request: async (method, params) => {
          calls.push({ method, params });
          if (method === "config.get") return { hash: "fixture", configRevisionHash: "fixture", appliedConfigHash: "fixture", config: { plugins: { entries: { "microsoft-graph": { enabled: true, config: structuredClone(accountConfig) } } } } };
          if (method === "config.patch") {
            const change = JSON.parse(params.raw).plugins.entries["microsoft-graph"].config;
            Object.assign(accountConfig.accounts, change.accounts);
            accountConfig.accountLabels = change.accountLabels;
            return { ok: true };
          }
          if (method === "microsoft-graph.credentials.status") return { ok: true, value: { policyVersion: 2, credential: { result: params?.accountId ? "missing" : "valid" } } };
          if (method === "microsoft-graph.search.setup") {
            if (params.action === "status" && !window.releaseSearch)
              await new Promise(resolve => { window.releaseSearch = resolve; });
            const key = JSON.stringify([params.accountId, params.agentId, params.rootLabel]);
            if (params.action === "disable") {
              await new Promise(resolve => { window.finishDisable = resolve; });
              disabled.add(key);
            } else if (params.action === "enable") {
              if (window.denyEnable) return { status: "degraded", reason: "access_denied" };
              disabled.delete(key);
              return { status: "preparing" };
            } else if (params.action !== "status") throw Error("Unexpected search action");
            if (disabled.has(key)) return { status: "disabled" };
          }
          if (method === "microsoft-graph.search.setup" && params.action === "status") return {
            status: "degraded", reason: "catalog_not_ready", protection: "private-key",
            activity: window.activity, catalog: window.searchHealth ?? { state: "ready", complete: false, lastSync: 1700000000000, freshness: "fresh", files: 8 },
          };
          if (method === "microsoft-graph.updateStatus") return { updateAvailable: false };
          if (method === "microsoft-graph.documents.setup" && params.action === "status") return { state: "idle", supported: true, hardenedAvailable: false, version: "1" };
          if (method === "microsoft-graph.configuration.validate") return { requiredScopes: [], policyHash: "a".repeat(64) };
          if (method === "microsoft-graph.configuration.activation") return null;
          if (method === "microsoft-graph.configuration.applicationStatus") { if (delayedStatus) await delayedStatus; return { activePolicyHash: "a".repeat(64) }; }
          throw new Error(`Disallowed fixture RPC: ${method}`);
        }, ui: { registerPage: definition => { pageDefinition = definition; return () => {}; }, registerNavigation: () => () => {} } };
      const stop = GraphFixture.default.activate(host); const controller = new AbortController();
      const view = pageDefinition.mount(document.querySelector("#fixture"), { host, signal: controller.signal });
      window.fixture = { calls, notify: () => listener(), delay: () => { delayedStatus = new Promise(resolve => { window.fixture.finish = resolve; }); }, dispose: () => { view.dispose(); controller.abort(); stop(); } };
    });
    const info = page.locator(".mg-instructions-info"); const inputs = page.locator(".mg-instructions-control input");
    const settleRender = () => page.evaluate(() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))));
    await page.getByRole("heading", { name: "Übersicht", exact: true }).waitFor();
    assert.equal(await page.locator(".mg-summary-row").count(), 5);
    assert.equal(await page.locator(".mg-add-folder").count(), 0);
    assert.equal(await page.locator(".mg-account-context").count(), 1);
    const layout = await page.locator(".mg-shell").evaluate(shell => {
      const nav = shell.querySelector("nav").getBoundingClientRect();
      const body = shell.querySelector(".mg-content").getBoundingClientRect();
      return { sideBySide: nav.right <= body.left, stacked: nav.bottom <= body.top };
    });
    assert.equal(layout.stacked, true); // Both breakpoints use top navigation.
    const navigation = page.getByRole("navigation", { name: "Microsoft Graph" });
    assert.deepEqual(await navigation.getByRole("button").allTextContents(), ["Übersicht", "Konten", "Agent-Zugriff", "OneDrive-Ordner", "Dokumente", "Freigaberegeln"]);
    await navigation.getByRole("button", { name: "Dokumente", exact: true }).click();
    await page.getByRole("heading", { name: "Dokumente intelligent bearbeiten", exact: true }).waitFor();
    assert.equal(await page.evaluate(() => window.fixture.calls.some(c => c.method === "microsoft-graph.documents.setup")), false);
    await page.getByRole("button", { name: "Jetzt einrichten", exact: true }).click();
    await page.waitForFunction(() => window.fixture.calls.some(c => c.method === "microsoft-graph.documents.setup" && c.params.action === "status"));
    await page.screenshot({path: path.join(output, name + "-documents.png"), fullPage: true});
    await navigation.getByRole("button", { name: "Übersicht", exact: true }).click();
    const account = page.locator("select.mg-account-select");
    await account.selectOption("1");
    await page.locator(".mg-account-context > span").filter({ hasText: /Kein Microsoft-Konto verbunden|No Microsoft account connected/ }).waitFor();
    await navigation.getByRole("button", { name: "Agent-Zugriff", exact: true }).click();
    await page.getByText("\\Synthetic\\private-folder", { exact: true }).waitFor();
    assert.equal(await page.getByText("\\Synthetic\\foo", { exact: true }).count(), 0);
    await page.waitForFunction(() => window.fixture.calls.some(call => call.method.endsWith(".calendars") && call.params.accountId === "privat"));
    await page.screenshot({ path: path.join(output, name + "-named-access.png"), fullPage: true });
    await account.selectOption("0");
    await page.getByRole("heading", { name: "Übersicht", exact: true }).waitFor();
    await page.screenshot({ path: path.join(output, name + "-overview.png") });
    await page.getByRole("navigation", { name: "Microsoft Graph" }).getByRole("button", { name: "Agent-Zugriff", exact: true }).click();
    await page.getByRole("button", { name: "Ordner öffnen: /Synthetic/foo", exact: true }).click();
    assert.equal(await page.locator(".mg-root-card h3[data-folder=foo]").evaluate(node => document.activeElement === node), true);
    await inputs.first().waitFor(); await settleRender();
    assert.equal(await inputs.count(), 2); assert.equal(await inputs.nth(0).isChecked(), false); assert.equal(await inputs.nth(1).isChecked(), true);
    const switches = page.getByRole("switch", { name: /Suchindex/ });
    const toggle = page.getByRole("switch", { name: /Reader.*help-foo/ });
    await page.waitForFunction(() => !!window.releaseSearch);
    assert.equal(await switches.count(), 4);
    assert.equal(await toggle.isDisabled(), true);
    assert.match(await toggle.innerText(), /unbekannt/);
    await page.evaluate(() => window.releaseSearch());
    await page.waitForFunction(() => document.querySelectorAll('[role="switch"][aria-checked="true"]:enabled').length === 4);
    assert.equal(await toggle.isEnabled(), true);
    const initial = await page.evaluate(() => window.fixture.calls.filter(c => c.method === "microsoft-graph.search.setup").map(c => c.params));
    assert.deepEqual(initial.map(p => JSON.stringify(p)).sort(), ["foo", "help-foo"].flatMap(rootLabel =>
      ["reader", "editor"].map(agentId => JSON.stringify({ action: "status", accountId: "@legacy", agentId, rootLabel }))).sort());
    await page.getByRole("button", { name: "Suchindex prüfen: Reader" }).last().click();
    const panel = page.locator(".mg-search-setup");
    await panel.getByText("Rangfolge bereit. Abdeckung ist unvollständig.").waitFor();
    assert.match(await panel.innerText(), /2023-11-14T22:13:20.000Z · Stand: aktuell · Autorisierte Dateien: 8/);
    assert.deepEqual(await page.evaluate(() => window.fixture.calls.filter(c => c.method === "microsoft-graph.search.setup").map(c => c.params)),
      [...initial, { action: "status", accountId: "@legacy", agentId: "reader", rootLabel: "help-foo" }]);
    for (const [state, label] of [["awaiting-session", "Keine Suchsitzung"], ["missing", "Kein rekursiver Katalog"], ["incomplete", "Unvollständiger Zwischenstand"]]) {
      await page.evaluate(value => { window.searchHealth = { state: value }; }, state);
      await page.getByRole("button", { name: "Suchindex prüfen: Reader" }).last().click();
      await panel.getByText(label, { exact: false }).waitFor();
      assert.doesNotMatch(await panel.innerText(), /Im Aufbau/);
    }
    const check = page.getByRole("button", { name: "Suchindex prüfen: Reader" });
    for (const [state, label] of [["refreshing", "Katalog belegt"], ["stale", "Veraltet:"], ["failed", "Fehler:"]]) {
      await page.evaluate(state => { window.searchHealth = { state, lastSync: 1700000000000 }; }, state);
      await check.last().click();
      await panel.getByText(label, { exact: false }).waitFor();
      assert.match(await panel.innerText(), /2023-11-14T22:13:20.000Z/);
      assert.equal(await toggle.getAttribute("aria-checked"), "true");
    }
    for (const [liveness, label] of [["overdue","Überfällig"], ["backoff","Geplante Pause"], ["secret-fixture","Aktivität unbekannt"]]) {
      await page.evaluate(liveness => { window.searchHealth = { state:"queued" }; window.activity = { liveness, observedAt:1700000000000 }; }, liveness);
      await check.last().click();
      await panel.getByText(label, { exact:false }).waitFor();
      assert.match(await panel.innerText(), /Beobachtet: 2023-11-14T22:13:20.000Z/);
      assert.doesNotMatch(await panel.innerText(), /secret-fixture/);
    }
    await page.evaluate(() => { delete window.searchHealth; delete window.activity; });
    await toggle.click();
    await page.waitForFunction(() => !!window.finishDisable);
    assert.equal(await toggle.isDisabled(), true);
    assert.equal(await toggle.getAttribute("aria-checked"), "true");
    await page.evaluate(() => window.finishDisable());
    await panel.getByText("Deaktiviert", { exact: true }).waitFor();
    await check.first().click();
    assert.equal(await page.getByRole("switch", { name: /Reader.* · foo$/ }).getAttribute("aria-checked"), "true");
    await check.last().click();
    assert.equal(await toggle.getAttribute("aria-checked"), "false");
    await page.evaluate(() => { window.denyEnable = true; });
    await toggle.click();
    await panel.getByText("Blockiert:", { exact: false }).waitFor();
    assert.equal(await toggle.getAttribute("aria-checked"), "false");
    await page.evaluate(() => { window.denyEnable = false; });
    await toggle.click();
    await panel.getByText("In Vorbereitung", { exact: true }).waitFor();
    assert.equal(await toggle.getAttribute("aria-checked"), "true");
    await check.last().click();
    await panel.getByText("Rangfolge bereit. Abdeckung ist unvollständig.").waitFor();
    assert.equal(await toggle.getAttribute("aria-checked"), "true");
    // R-001: these exact labels formerly aliased the first info button and
    // second checkbox. Each control must retain its own focus on rerender.
    for (const index of [0, 1]) {
      for (const controls of [inputs, info]) {
        await controls.nth(index).focus();
        await page.evaluate(() => window.fixture.notify()); await settleRender();
        assert.equal(await controls.nth(index).evaluate(node => node === document.activeElement), true);
      }
    }
    await info.first().scrollIntoViewIfNeeded();
    await page.screenshot({ path: path.join(output, `${name}-closed.png`), fullPage: true });
    const open = page.locator(".mg-instructions-help:popover-open");
    const checkOpen = async index => { await open.waitFor(); await page.evaluate(() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))); assert.equal(await info.nth(index).getAttribute("aria-expanded"), "true"); };
    const checkClosed = async () => { await open.waitFor({ state: "hidden" }); assert.equal(await info.first().getAttribute("aria-expanded"), "false"); };
    await info.first().focus(); await page.keyboard.press("Enter"); await checkOpen(0);
    await page.mouse.move(1, 1); await page.waitForTimeout(50); assert.equal(await open.count(), 1);
    assert.equal(await open.getAttribute("role"), "note"); assert.ok(await info.first().getAttribute("aria-label"));
    const bounds = await open.boundingBox();
    assert.ok(bounds.x >= 0 && bounds.y >= 0 && bounds.x + bounds.width <= viewport.width && bounds.y + bounds.height <= viewport.height, JSON.stringify(bounds));
    assert.equal(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth), true);
    assert.equal(await open.evaluate(node => node.scrollWidth <= node.clientWidth), true);
    await page.screenshot({ path: path.join(output, `${name}-open.png`), fullPage: true });
    await page.keyboard.press("Escape"); await checkClosed(); assert.equal(await info.first().evaluate(node => node === document.activeElement), true);
    await page.keyboard.press("Space"); await checkOpen(0);
    await page.keyboard.press("Space"); await checkClosed();
    await info.first().click(); await checkOpen(0); await page.mouse.click(2, 2); await checkClosed();
    if (mobile) { await info.first().tap(); await checkOpen(0); await info.first().tap(); await checkClosed(); }
    // Opening the other root dismisses the first and background renders retain
    // the correct root's popup/focus, not the first matching glyph/checkbox.
    await info.first().click(); await checkOpen(0);
    await info.nth(1).scrollIntoViewIfNeeded(); await info.nth(1).click(); await checkOpen(1);
    assert.equal(await open.count(), 1); assert.equal(await info.first().getAttribute("aria-expanded"), "false");
    await page.evaluate(() => window.fixture.notify()); await checkOpen(1);
    assert.equal(await info.nth(1).evaluate(node => node === document.activeElement), true);
    await page.keyboard.press("Escape");
    // A delayed status completion must not steal newer semantic focus.
    await page.evaluate(() => { window.fixture.delay(); window.fixture.notify(); });
    await inputs.nth(1).focus(); await page.evaluate(() => window.fixture.finish());
    await page.waitForTimeout(50); assert.equal(await inputs.nth(1).evaluate(node => node === document.activeElement), true);
    // Exercise native keyboard toggling and root-specific focus restoration.
    await page.keyboard.press("Space"); await settleRender(); assert.equal(await inputs.nth(1).isChecked(), false);
    assert.equal(await inputs.nth(1).evaluate(node => node === document.activeElement), true);
    await page.keyboard.press("Space"); await settleRender(); assert.equal(await inputs.nth(1).isChecked(), true);
    // Short viewport still permits all help text through its own scroller.
    await page.setViewportSize({ width: viewport.width, height: 420 });
    await info.first().scrollIntoViewIfNeeded(); await info.first().click(); await checkOpen(0);
    const smallBounds = await open.boundingBox(); assert.ok(smallBounds.y >= 0 && smallBounds.y + smallBounds.height <= 420, JSON.stringify(smallBounds));
    await open.evaluate(node => { node.scrollTop = node.scrollHeight; });
    assert.equal(await open.evaluate(node => node.scrollTop + node.clientHeight >= node.scrollHeight - 1), true);
    await page.keyboard.press("Escape");
    await page.setViewportSize(viewport); await settleRender();
    const menus = page.locator(".mg-agent-menu-trigger");
    const agentMenu = page.locator(".mg-agent-menu:popover-open");
    await menus.first().scrollIntoViewIfNeeded(); await menus.first().focus();
    await page.keyboard.press("ArrowDown"); await agentMenu.waitFor();
    assert.equal(await agentMenu.locator("[role=menuitem]").evaluate(node => node === document.activeElement), true);
    await page.screenshot({ path: path.join(output, `${name}-agent-menu.png`), fullPage: true });
    const menuBounds = await agentMenu.boundingBox();
    assert.ok(menuBounds.x >= 0 && menuBounds.x + menuBounds.width <= viewport.width && menuBounds.y + menuBounds.height <= viewport.height);
    await page.keyboard.press("Escape"); await agentMenu.waitFor({ state: "hidden" });
    assert.equal(await menus.first().evaluate(node => node === document.activeElement), true);
    await menus.first().click(); await agentMenu.waitFor(); await page.mouse.click(2, 2);
    await agentMenu.waitFor({ state: "hidden" });
    await menus.first().click(); await agentMenu.waitFor(); await page.keyboard.press("Tab");
    await agentMenu.waitFor({ state: "hidden" });
    await menus.first().click(); await agentMenu.waitFor();
    page.once("dialog", async dialog => {
      assert.ok(dialog.message().includes("Reader auf /Synthetic/foo"));
      assert.ok(dialog.message().includes("übergeordnete Ordner bleiben wirksam"));
      await dialog.dismiss();
    });
    await agentMenu.getByRole("menuitem").click();
    assert.equal(await menus.count(), 4);
    assert.equal(await menus.first().evaluate(node => node === document.activeElement), true);
    await menus.first().click(); await agentMenu.waitFor();
    page.once("dialog", dialog => dialog.accept());
    await agentMenu.getByRole("menuitem").click(); await settleRender();
    assert.equal(await menus.count(), 3);
    assert.equal(await page.locator(".mg-root-card").count(), 2);
    assert.equal(await page.locator(".mg-root-card").first().locator(".mg-agent-name").innerText(), "Editor");
    assert.equal(await page.locator(".mg-add-agent").first().evaluate(node => node === document.activeElement), true);
    await menus.first().click(); await agentMenu.waitFor(); page.once("dialog", dialog => dialog.accept());
    await agentMenu.getByRole("menuitem").click(); await settleRender();
    assert.equal(await menus.count(), 2);
    assert.ok(await page.locator(".mg-root-card").first().innerText().then(text => text.includes("Noch kein Agent berechtigt.")));
    assert.equal(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth), true);
    await page.screenshot({ path: path.join(output, `${name}-agent-removed.png`), fullPage: true });
    await navigation.getByRole("button", { name: "Konten", exact: true }).click();
    page.once("dialog", dialog => dialog.accept());
    await page.getByRole("button", { name: "Änderungen verwerfen", exact: true }).click();
    const displayName = page.getByLabel("Anzeigename");
    await displayName.fill("Büro");
    await displayName.press("Enter");
    await page.waitForFunction(() => document.querySelector(".mg-account-context select")?.selectedOptions[0]?.textContent.includes("Büro"));
    await page.getByRole("button", { name: "Zugriff festlegen", exact: true }).waitFor();
    assert.equal(await page.getByRole("button", { name: "Änderungen prüfen" }).count(), 0);
    assert.equal(await page.evaluate(() => window.fixture.calls.filter(call => call.method === "config.patch").length), 1);
    assert.deepEqual(errors, []);
    report.push({ viewport: name, checks: "default/preexisting; native Enter/Space/Escape; outside/same-button/touch; persistence; correct-root/delayed focus; R-001 foo/help-foo all-control focus; bounded top layer; short viewport scrolling", screenshots: [`${name}-closed.png`, `${name}-open.png`, `${name}-agent-menu.png`, `${name}-agent-removed.png`], agentRemoval: "ArrowDown/Escape/Tab/outside dismissal; cancel/confirm with ancestor wording; exact agent removal; last-agent empty root; add-agent focus; no overflow", consoleErrors: errors });
    await page.evaluate(() => window.fixture.dispose()); await context.close();
  }
  await writeFile(path.join(output, "report.json"), JSON.stringify(report, null, 2) + "\n");
  console.log(JSON.stringify({ result: "PASS", output, report }, null, 2));
} finally { await browser.close(); }
