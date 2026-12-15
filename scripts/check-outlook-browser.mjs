import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { chromium } from "playwright-core";
import { guide, intent } from "./outlook-fixture.mjs";

export async function checkExamples(installed, manifest, description) {
  const read = path => readFileSync(join(installed, path), "utf8");
  const decide = guide(read("skills/graph-outlook-workflows/SKILL.md"));
  const browser = await chromium.launch({ executablePath: process.env.PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH });
  try {
    for (const locale of ["de", "en"]) {
      const page = await browser.newPage();
      page.setDefaultTimeout(5000);
      await page.route("**/*", route => route.abort());
      await page.setContent('<main id="root"></main>');
      await page.evaluate(async ({ code, locale }) => {
        const { default: plugin } = await import(URL.createObjectURL(new Blob([code], { type: "text/javascript" })));
        window.copied = [];
        window.calls = [];
        Object.defineProperty(navigator, "clipboard", { value: { writeText: async text => window.copied.push(text) } });
        let definition;
        const host = {
          locale, connection: { connected: true, canAdmin: true }, agents: { rows: [] },
          subscribe: () => () => {},
          ui: { registerPage(value) { definition = value; return () => {}; }, registerNavigation: () => () => {} },
          async request(method) {
            window.calls.push(method);
            // Model a settled configuration so status polling cannot replace the focused panel.
            if (method === "microsoft-graph.configuration.validate") return { requiredScopes: [], policyHash: "a".repeat(64) };
            if (method === "microsoft-graph.configuration.applicationStatus") return { activePolicyHash: "a".repeat(64) };
            if (method === "microsoft-graph.configuration.activation") return null;
            if (method === "config.get") return { hash: "fixture", config: { plugins: { entries: { "microsoft-graph": { enabled: true, config: {} } } } } };
            if (method === "microsoft-graph.updateStatus") return { updateAvailable: false };
            if (method === "microsoft-graph.credentials.status") return { ok: true, value: { credential: { result: "missing" } } };
            throw new Error("Unexpected RPC: " + method);
          },
        };
        plugin.activate(host);
        definition.mount(document.querySelector("#root"), { host, signal: new AbortController().signal });
      }, { code: read(manifest.controlUi.entry), locale });
      const panel = page.locator(".mg-outlook-examples");
      if (!await panel.count()) await page.getByText(locale === "de" ? "Konten" : "Accounts", { exact: true }).first().click();
      await panel.locator("summary").press("Enter");
      assert.equal(await panel.locator("button").count(), 3);
      assert.ok((await panel.locator("a").getAttribute("href")).endsWith("#outlook-chat"));
      assert.equal(await panel.locator("summary").textContent(), locale === "de" ? "Outlook im Chat ausprobieren" : "Try Outlook in chat");
      const before = await page.evaluate(() => window.calls);
      for (let i = 0; i < 3; i++) {
        await page.keyboard.press("Tab");
        assert.ok(await panel.locator("button").nth(i).evaluate(el => el === el.getRootNode().activeElement));
        await page.keyboard.press(i === 1 ? "Space" : "Enter");
      }
      const { copied, calls } = await page.evaluate(() => ({ copied: window.copied, calls: window.calls }));
      assert.deepEqual(calls, before);
      assert.equal(copied.length, 3);
      for (const text of copied) assert.ok(read("README.md").includes("- " + text));
      // Feed the clipboard to the same synthetic chat adapter as the mail tests.
      const actions = copied.map(prompt => {
        const kind = intent(prompt, decide);
        assert.ok(kind && description.includes("Outlook"));
        return kind === "slot" ? decide("book", { "suggestion or no booking authority": true })
          : decide("compose", { "forward requested": kind === "forward" });
      });
      assert.deepEqual(actions, ["reply_draft", "forward_draft", "suggestion only, nothing reserved"]);
      for (const unrelated of ["Reply to the chat", "Wie ist das Wetter?", "Outlook task reminder", "Outlook calendar colour", "Outlook-Kalenderfarbe ändern"]) {
        assert.equal(intent(unrelated, decide), "outside scope");
      }
      await page.evaluate(() => { navigator.clipboard.writeText = async () => { throw new Error("blocked"); }; });
      await panel.locator("button").first().press("Enter");
      assert.equal(await panel.getByRole("status").textContent(), locale === "de" ? "Bitte den Text manuell kopieren." : "Please copy the text manually.");
      assert.deepEqual(await page.evaluate(() => window.calls), before);
      console.log(locale, actions);
      await page.close();
    }
  } finally {
    await browser.close();
  }
}
