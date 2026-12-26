import assert from "node:assert/strict";
import { readFileSync, realpathSync } from "node:fs";
import { join } from "node:path";
import { prepareSkillCommandsForAgents } from "openclaw/plugin-sdk/skill-commands-runtime";

const cfg = JSON.parse(readFileSync(process.env.OPENCLAW_CONFIG_PATH, "utf8"));
const installed = process.argv[2];
const names = ["graph-onedrive-search", "graph-outlook-workflows"];
for (const agent of ["eligible", "limited"]) {
  const start = performance.now();
  const commands = await prepareSkillCommandsForAgents({ cfg, agentIds: [agent] });
  const selected = commands.filter(c => names.includes(c.skillName));
  assert.deepEqual(selected.map(c => c.skillName).sort(), agent === "eligible" ? names : [],
    "unexpected host skill filtering for " + agent);
  if (agent === "limited") {
    const expected = JSON.parse(readFileSync(new URL("./workflow-m1.json", import.meta.url),"utf8"));
    assert.deepEqual(selected.length ? ["visible"] : ["excluded","stop","Skill excluded; no tool access inferred",0], expected.restricted);
    console.log(JSON.stringify({id:"restricted",calls:1,graph:0,latencyMs:Math.round(performance.now()-start),
      failures:0,retries:0,unnecessaryQuestions:0}));
  }
  for (const command of selected) {
    const file = join(process.env.OPENCLAW_STATE_DIR, "plugin-skills", command.skillName, "SKILL.md");
    assert.equal(realpathSync(file), join(installed, "skills", command.skillName, "SKILL.md"));
    assert.ok(readFileSync(file, "utf8").includes("name: " + command.skillName));
  }
}

const { Check } = await import("typebox/value");
const { pathToFileURL } = await import("node:url");
const { default: entry } = await import(pathToFileURL(join(installed, "dist/index.js")));
const { graphPolicyFixture } = await import("../src/fixtures/graph-access-policy.ts");
const tools = new Map();
entry.register({
  pluginConfig: { enabled: true, policy: graphPolicyFixture() },
  runtime: { state: { resolveStateDir: () => process.env.OPENCLAW_STATE_DIR } },
  registerTool(factory) {
    const tool = (typeof factory === "function" ? factory : factory.create)({ agentId: "fixture-reader", sessionId: "examples" });
    tools.set(tool.name, tool);
  },
  on() {}, registerGatewayMethod() {}, logger: { info() {}, warn() {}, error() {} },
});
const guide = name => readFileSync(join(installed, "skills", name, "SKILL.md"), "utf8");
const outlook = guide("graph-outlook-workflows");
for (const [intent, action] of Object.entries({
  Reply: "reply_draft", Forward: "forward_draft", Revise: "update_draft", "Meeting lookup": "list_events",
})) {
  const name = action === "list_events" ? "outlook_calendar_read" : "outlook_mail_write";
  const prefix = "- " + intent + " via " + name + ": ";
  const args = JSON.parse(outlook.split("\n").find(line => line.startsWith(prefix)).slice(prefix.length));
  const tool = tools.get(name);
  assert.equal(args.action, action);
  assert.ok(Check(tool.parameters, args), intent);
  assert.ok(tool.description.includes(action), action);
  if (action !== "list_events") {
    assert.equal(args.messageId, action === "update_draft" ? "draft" : "original");
    assert.ok(args.expectedChangeKey && args.bodyText);
    assert.equal(Boolean(args.to?.length), action === "forward_draft");
  }
}
const recovery = guide("graph-onedrive-search").match(/try_literal_filename.*?Example: (\{[^}]+\})/);
const args = JSON.parse(recovery[1]);
const search = tools.get("onedrive_search");
assert.ok(search.description.includes("try_literal_filename"));
assert.ok(Check(search.parameters, args));
assert.deepEqual(args, { location: "Docs", relativePath: "Expenses", mode: "filename_contains", query: "parking" });
