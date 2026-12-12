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
  for (const locale of ["en", "de"]) for (const saved of [false, true]) for (const mobile of [false, true]) {
    const viewport = mobile ? { width: 360, height: 800 } : { width: 1280, height: 1050 };
    const dark = mobile === (locale === "en");
    const page = await browser.newPage({ viewport, colorScheme: dark ? "dark" : "light" });
    page.setDefaultTimeout(5000);
    await page.route("**/*", route => route.abort());
    const errors = [];
    page.on("pageerror", error => errors.push(error.message));
    await page.setContent(`<!doctype html><html lang="${locale}"><style>
      body {margin:0;font:16px/1.45 system-ui;background:var(--bg,#f7f6f3)}
      @media(prefers-color-scheme:dark){body{--bg:#181a1d;--text:#eee;--muted:#c0c6ce;--card:#25282c;--border:#505660;color-scheme:dark}}
    </style><div id="fixture"></div></html>`);
    await page.addScriptTag({ content: bundle.outputFiles[0].text });
    await page.evaluate(({ locale, saved }) => {
      const image = "a".repeat(64);
      const policy = { version: 2, rules: { default: "deny" }, services: { onedrive: { allowed_roots: [] }, calendar: { agents: {} }, mail: { agents: {} }, todo: { agents: {} } } };
      const config = { accounts: { work: policy }, ...(saved && { documentRuntime: { trustedDedicatedHost: true, image, agents: ["alpha"], launcher: "packaged" } }) };
      let definition;
      window.actions = [];
      const host = { locale, connection: { connected: true, canAdmin: true },
        agents: { rows: [{ id: "alpha", name: "Ada" }, { id: "beta" }] }, subscribe: () => () => {},
        ui: { registerPage: value => { definition = value; return () => {}; }, registerNavigation: () => () => {} },
        request: async (method, params) => {
          if (method === "config.get") return { hash: "fixture", configRevisionHash: "fixture", appliedConfigHash: "fixture",
            config: { agents: { entries: { alpha: {}, beta: {} } }, plugins: { entries: { "microsoft-graph": { enabled: true, config } } } } };
          if (method === "microsoft-graph.credentials.status") return { ok: true, value: { credential: { result: "missing" } } };
          if (method === "microsoft-graph.updateStatus") return { updateAvailable: false };
          if (method === "microsoft-graph.configuration.validate") return { requiredScopes: [], policyHash: "c".repeat(64) };
          if (method === "microsoft-graph.configuration.activation") return null;
          if (method === "microsoft-graph.configuration.applicationStatus") return { activePolicyHash: "c".repeat(64) };
          if (method === "microsoft-graph.documents.setup" && params.action === "status") return {
            state: saved ? "ready" : "idle", image, supported: true, version: "1",
            storage: { usedBytes: 1536, reclaimedBytes: 0, lastSuccessAt: 1760000000000 } };
          window.actions.push(method);
          throw Error(method);
        } };
      GraphFixture.default.activate(host);
      definition.mount(document.querySelector("#fixture"), { host, signal: new AbortController().signal });
    }, { locale, saved });
    await page.getByRole("button", { name: locale === "de" ? "Dokumente" : "Documents", exact: true }).click();
    const editor = page.locator(".mg-doc-editor");
    await editor.waitFor();
    assert.equal(await editor.evaluate(node => node.open), false);
    if (!saved) {
      await page.getByRole("button", { name: locale === "de" ? "Jetzt einrichten" : "Get started", exact: true }).click();
      assert.equal(await editor.evaluate(node => node.open), true);
    }
    assert.equal(await page.locator(".mg-documents dd").count(), saved ? 3 : 0);
    const fits = () => page.evaluate(() => document.documentElement.scrollWidth <= innerWidth &&
      [...document.querySelectorAll(".mg-documents")].every(node => node.scrollWidth <= node.clientWidth + 1));
    assert.ok(await fits());
    const name = [locale, viewport.width, saved ? "saved" : "setup"].join("-");
    await page.screenshot({ path: path.join(output, name + ".png"), fullPage: true });
    if (saved) await editor.locator(":scope > summary").click();
    await editor.getByRole("searchbox").pressSequentially("ada");
    assert.equal(await editor.locator(".mg-doc-list").innerText(), "Ada (alpha)");
    await editor.locator(".mg-doc-list input").click();
    await editor.locator("details summary").click();
    assert.ok(await fits());
    assert.deepEqual(await page.evaluate(() => window.actions), []);
    assert.deepEqual(errors, []);
    console.log(name, "passed");
    await page.close();
  }
} finally { await browser.close(); }
