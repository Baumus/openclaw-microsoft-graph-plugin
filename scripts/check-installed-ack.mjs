import assert from "node:assert/strict";
import { pathToFileURL } from "node:url";
import { join } from "node:path";
import { graphPolicyFixture } from "../src/fixtures/graph-access-policy.ts";

let requests = 0;
globalThis.fetch = async () => { requests++; throw Error("offline fixture"); };
const { default: entry, oneDriveAgentsInstructions } = await import(pathToFileURL(join(process.argv[2], "dist/index.js")));
const config = { enabled: true, policy: graphPolicyFixture() };
const rootLabel = "synthetic_documents";
const logs = [];
const log = (...args) => logs.push(args);
for (const name of ["onedrive_list", "onedrive_search"]) {
  const context = { agentId: "fixture-reader", sessionId: name };
  const tools = new Map();
  entry.register({ pluginConfig: config, runtime: { state: { resolveStateDir: () => process.env.OPENCLAW_STATE_DIR } },
    registerTool(factory) {
      const t = (typeof factory === "function" ? factory : factory.create)(context);
      tools.set(t.name, t);
    }, on() {}, registerGatewayMethod() {}, logger: { info: log, warn: log, error: log } });
  const directory = { rootLabel, relativeDirectory: "Local" };
  await oneDriveAgentsInstructions(config, context, directory, undefined, {
    credentialReader: async () => ({ clientId: "fixture", refreshToken: "fixture", tenant: "fixture", scopes: ["Files.Read", "offline_access"] }),
    tokenExchange: async () => "fixture", candidateReader: async () => Buffer.from("fixture-only-rule"),
  });
  const call = async (tool, args) => (await tools.get(tool).execute("fixture", args)).details;
  const args = { rootLabel, relativePath: "Local", limit: 1, ...(name === "onedrive_search" && { mode: "filename_ranked", query: "sample" }) };
  const denial = await call(name, args);
  assert.equal(denial.ok, false);
  assert.equal(denial.retry?.tool, name);
  const challenge = JSON.parse(denial.error.slice("onedrive_agents_instructions_required:".length));
  assert.deepEqual(challenge.instructions.map(i => i.relativePath), ["AGENTS.md", "Local/AGENTS.md"]);
  const receipt = challenge.acknowledgement;
  assert.ok(Object.keys(denial.retry.patch).length === 1 && denial.retry.patch.agentsInstructionAck === receipt);
  if (name === "onedrive_list") {
    const accepted = await call("onedrive_agents_instructions", { ...directory, acknowledgement: receipt });
    assert.equal(accepted.acknowledgementRequired, false);
  }
  const result = await call(name, name === "onedrive_list" ? args : { ...args, ...denial.retry.patch });
  assert.equal(result.ok, false);
  assert.ok(result.error === "credential_vault_unavailable", result.code?.split(":")[0]);
  assert.ok(!JSON.stringify(logs).includes(receipt) && !JSON.stringify(logs).includes("fixture-only-rule"));
}
assert.equal(requests, 0);
console.log("Installed acknowledgement checks passed; no network, stopped at credential gate.");
