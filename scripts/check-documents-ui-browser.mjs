// Synthetic native-browser regression and screenshots. No Gateway/provider access.
// PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH=/path/to/chrome node scripts/check-documents-ui-browser.mjs
import assert from "node:assert/strict";
import { mkdir } from "node:fs/promises";
import path from "node:path";
import { build } from "esbuild";
import { chromium } from "playwright-core";

const output = path.resolve(process.env.UI_EVIDENCE_DIR ?? "/tmp/msgraph-documents-ui-evidence");
await mkdir(output, { recursive: true });
const bundle = await build({ entryPoints: ["src/control-ui.ts"], bundle: true, write: false, format: "iife", globalName: "GraphFixture", platform: "browser", loader: { ".css": "text" }, plugins: [{ name: "synthetic-host-contract", setup(builder) {
  builder.onResolve({ filter: /^openclaw\/plugin-sdk\/control-ui$/ }, () => ({ path: "control-ui", namespace: "synthetic-host" }));
  builder.onLoad({ filter: /.*/, namespace: "synthetic-host" }, () => ({ contents: "export const defineControlUiPlugin = plugin => plugin;", loader: "js" }));
} }] });
const browser = await chromium.launch({ headless: true, ...(process.env.PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH ? { executablePath: process.env.PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH } : {}) });

try {
  for (const locale of ["en", "de"]) for (const dark of [false, true]) for (const mobile of [false, true]) {
    const viewport = mobile ? { width: 360, height: 800 } : { width: 1280, height: 1050 };

    const page = await browser.newPage({ viewport, colorScheme: dark ? "dark" : "light" });
    page.setDefaultTimeout(5000);
    await page.route("**/*", route => route.abort());
    const errors = [];
    page.on("pageerror", error => errors.push(error.message));
    await page.route("https://fixture.invalid/", route => route.fulfill({ contentType: "text/html", body: `<!doctype html><html lang="${locale}"><style>
      body {margin:0;font:16px/1.45 system-ui;background:var(--bg,#f7f6f3)}
      @media(prefers-color-scheme:dark){body{--bg:#181a1d;--text:#eee;--muted:#c0c6ce;--card:#25282c;--border:#505660;color-scheme:dark}}
    </style><div id="fixture"></div></html>` }));
    await page.goto("https://fixture.invalid/");
    const mount = async () => {
    await page.addScriptTag({ content: bundle.outputFiles[0].text });
    await page.evaluate(({ locale }) => {
      const image = "a".repeat(64);
      const policy = { version: 2, rules: { default: "deny" }, services: { onedrive: { allowed_roots: [] }, calendar: { agents: {} }, mail: { agents: {} }, todo: { agents: {} } } };
      const config = JSON.parse(sessionStorage.getItem("mock-config") ?? "null") ?? { accounts: { work: policy } };
      const entries = { alpha: { tools: { allow: ["read"] } }, beta: {} };
      let revision = "fixture";
      window.state = config.documentRuntime ? "ready" : "missing";
      let definition;
      window.actions = [];
      const host = { locale, recoveryStorage: {
          version: 1, assertCurrent() {},
          getItem: key => sessionStorage.getItem("gateway/operator/plugin/" + key),
          setItem: (key, value) => sessionStorage.setItem("gateway/operator/plugin/" + key, value),
        }, connection: { connected: true, canAdmin: true },
        agents: { rows: [{ id: "alpha", name: "Ada" }, { id: "beta" }] }, subscribe: () => () => {},
        ui: { registerPage: value => { definition = value; return () => {}; }, registerNavigation: () => () => {} },
        request: async (method, params) => {
          if (method === "config.get") return { hash: revision, configRevisionHash: revision, appliedConfigHash: "fixture",
            config: { agents: { entries }, plugins: { entries: { "microsoft-graph": { enabled: true, config } } } } };
          if (method === "microsoft-graph.credentials.status") return { ok: true, value: { credential: { result: "missing" } } };
          if (method === "microsoft-graph.updateStatus") return { updateAvailable: false };
          if (method === "microsoft-graph.configuration.validate") return { requiredScopes: [], policyHash: "c".repeat(64) };
          if (method === "microsoft-graph.configuration.activation") return null;
          if (method === "microsoft-graph.configuration.applicationStatus") return { activePolicyHash: "c".repeat(64) };
          if (method === "microsoft-graph.documents.setup") {
            window.actions.push(params.action);
            if (params.action !== "status") {
              if (!params.confirm || (params.action === "verify" && params.image !== image)) throw Error("approval");
              window.state = "ready";
            }
            if (window.state === "missing") return { state: "error", reason: "podman", supported: false, version: "1" };
            return { state: window.state, image: window.state === "ready" ? image : undefined, supported: true, version: "1",
              storage: { usedBytes: 1536, reclaimedBytes: 0, lastSuccessAt: 1760000000000 } };
          }
          if (method === "config.patch" && params.baseHash === revision) {
            const patch = JSON.parse(params.raw);
            if (patch.plugins) Object.assign(config, patch.plugins.entries["microsoft-graph"].config);
            else Object.assign(entries, patch.agents.entries);
            window.actions.push(patch.plugins ? "runtime" : "tools");
            sessionStorage.setItem("mock-config", JSON.stringify(config));
            revision += "-saved";
            return {};
          }
          window.actions.push(method);
          throw Error(method);
        } };
      GraphFixture.default.activate(host);
      definition.mount(document.querySelector("#fixture"), { host, signal: new AbortController().signal });
    }, { locale });
    await page.getByRole("button", { name: locale === "de" ? "Dokumente" : "Documents", exact: true }).click();
    };
    await mount();
    const root = page.locator(".mg-documents");
    const name = [locale, viewport.width, dark ? "dark" : "light"].join("-");
    const capture = async step => {
      await root.waitFor();
      assert.ok(await root.evaluate(node => document.documentElement.scrollWidth <= innerWidth &&
        [node, ...node.querySelectorAll(".mg-section, .mg-doc-card, .mg-doc-actions")].every(el => el.scrollWidth <= el.clientWidth + 1)), name + step);
      assert.doesNotMatch(await root.innerText(), /documents\./);
      await page.screenshot({ path: path.join(output, name + "-" + step + ".png"), fullPage: true });
    };
    const button = (en, de) => root.getByRole("button", { name: locale === "de" ? de : en, exact: true });
    const next = button("Next", "Weiter");
    assert.equal(await root.locator(".mg-doc-card").count(), 4);
    assert.equal(await root.locator("button").count(), 1);
    await capture("welcome");
    await button("Get started", "Jetzt einrichten").click();
    assert.equal(await next.count(), 0);
    assert.equal(await root.locator(".mg-doc-pass").count(), 0);
    await root.locator("summary").last().click();
    assert.match(await root.innerText(), /podman/);
    await capture("error");
    await page.evaluate(() => { window.state = "idle"; });
    await button("Try again", "Erneut versuchen").click();
    assert.equal(await button("Try again", "Erneut versuchen").count(), 0);
    assert.equal(await root.locator(".mg-doc-progress span").count(), 2);
    assert.equal(await root.locator(".mg-doc-list").count(), 0);
    assert.ok(await root.getByRole("checkbox").isChecked());
    await root.getByRole("checkbox").uncheck();
    assert.ok(await root.locator(".mg-button.primary").isDisabled());
    await root.getByRole("checkbox").check();
    await capture("workspace");
    page.once("dialog", dialog => dialog.accept());
    await root.locator(".mg-button.primary").click();
    const search = root.getByRole("searchbox");
    await search.waitFor();
    assert.ok(await root.locator("h1").evaluate(h => h === document.activeElement));
    await search.pressSequentially("ada");
    assert.equal(await root.locator(".mg-doc-list span").innerText(), "Ada");
    await root.locator(".mg-doc-list input").check();
    await search.fill("");
    await capture("agents");
    assert.equal(await root.locator(".mg-doc-roster li").innerText(), "Ada");
    page.once("dialog", dialog => dialog.accept());
    await button("Finish setup", "Einrichtung abschließen").click();
    await root.locator("dd").first().waitFor();
    assert.equal(await root.locator("dd").count(), 3);
    assert.equal(await root.locator(":scope > .mg-section").count(), 3);
    assert.equal(await root.locator(".mg-doc-progress").count(), 0);
    assert.equal(await root.locator(".mg-doc-editor").evaluate(node => node.open), false);
    assert.equal(await root.getByRole("checkbox").count(), 0);
    assert.equal(await root.locator("dd:visible").count(), 1);
    await capture("saved");
    const edit = button("Change agents", "Agenten ändern");
    await edit.click();
    assert.equal(await button("Apply selection", "Auswahl übernehmen").count(), 0);
    await root.locator(".mg-doc-list input").first().uncheck();
    await root.locator(".mg-doc-list input").last().check();
    await capture("changes");
    await button("Cancel", "Abbrechen").click();
    await edit.click();
    assert.ok(await root.locator(".mg-doc-list input").first().isChecked());
    assert.ok(!await root.locator(".mg-doc-list input").last().isChecked());
    await button("Cancel", "Abbrechen").click();
    await root.locator(".mg-doc-editor > summary").click();
    const test = button("Test local image", "Lokales Image testen");
    assert.ok(await test.isEnabled());
    assert.equal(await root.locator(".mg-doc-roster li").innerText(), "Ada");
    assert.doesNotMatch(await root.innerText(), /alpha|a{64}/);
    page.once("dialog", dialog => dialog.dismiss());
    await test.click();
    assert.ok(!await page.evaluate(() => window.actions.includes("verify")));
    page.once("dialog", dialog => dialog.accept());
    await test.click();
    await capture("advanced");
    assert.deepEqual(await page.evaluate(() => window.actions), ["status", "status", "install", "status", "runtime", "tools", "verify"]);
    await root.getByRole("checkbox").uncheck();
    await page.locator(".mg-steps button").first().click();
    assert.equal(await root.count(), 0);
    await page.locator(".mg-doc-tab").click();
    await root.locator("dd").first().waitFor();
    assert.equal(await root.locator(".mg-doc-progress").count(), 0);
    assert.equal(await root.locator(".mg-doc-list").count(), 0);
    assert.equal(await root.locator(".mg-doc-roster li").innerText(), "Ada");
    assert.ok(await root.locator(".mg-doc-editor button").first().isDisabled());
    await capture("reopened");
    assert.deepEqual(await page.evaluate(() => window.actions.slice(7)), ["status"]);
    for (const checked of [false, true]) {
      await page.reload();
      await mount();
      await root.locator("dd").first().waitFor();
      await root.locator(".mg-doc-editor > summary").click();
      assert.equal(await root.getByRole("checkbox").isChecked(), checked);
      assert.equal(await test.isEnabled(), checked);
      assert.deepEqual(await page.evaluate(() => window.actions), ["status"]);
      await capture("reload-" + checked);
      if (!checked) await root.getByRole("checkbox").check();
    }
    assert.deepEqual(errors, []);
    console.log(name, "passed");
    await page.close();
  }
} finally { await browser.close(); }
