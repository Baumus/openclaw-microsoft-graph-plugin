// Native storage regression only: no Gateway, document runner or provider calls.
import assert from "node:assert/strict";
import fs from "node:fs/promises";
import { createRequire } from "node:module";
import os from "node:os";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";

const pluginRoot = fileURLToPath(new URL("../", import.meta.url));
const sdk = process.env.OPENCLAW_CONFIG_MUTATION_SDK ||
  createRequire(import.meta.url).resolve("openclaw/plugin-sdk/config-mutation");
const dir = await fs.mkdtemp(path.join(os.tmpdir(), "graph-document-include-"));
const root = path.join(dir, "openclaw.json");
const included = path.join(dir, "plugins.json");
const ownership = { $include: "plugins.json" };
const tool = "microsoft_graph_document_process";
const ids = Array.from({ length: 9 }, (_, i) => "synthetic" + i);
const entries = Object.fromEntries(ids.map(id => [id, { tools: { alsoAllow: ["read", "extra_" + id] } }]));
const plugins = {
  load: { paths: [pluginRoot] },
  entries: { "microsoft-graph": { enabled: false, config: { warningApprovalsRequired: true } } },
};
function expected(selected) {
  const agents = { ownership: "explicit", entries: structuredClone(entries) };
  const pluginSection = structuredClone(plugins);
  if (selected.length) {
    pluginSection.entries["microsoft-graph"].config.documentRuntime = {
      trustedDedicatedHost: true, image: "a".repeat(64), launcher: "packaged", agents: selected,
    };
    for (const id of selected) agents.entries[id].tools.alsoAllow.push(tool);
  }
  return { agents, plugins: pluginSection };
}

try {
  Object.assign(process.env, {
    OPENCLAW_STATE_DIR: dir, OPENCLAW_CONFIG_PATH: root, OPENCLAW_TEST_FAST: "1",
    HOME: dir, OPENCLAW_HOME: dir, XDG_CACHE_HOME: dir,
  });
  const { replaceConfigFile, readConfigFileSnapshotForWrite: read } = await import(pathToFileURL(sdk).href);
  await fs.writeFile(root, JSON.stringify({ agents: { ownership: "explicit", entries }, plugins: ownership }));
  await fs.writeFile(included, JSON.stringify(plugins));

  async function check(agents, section) {
    const disk = JSON.parse(await fs.readFile(root, "utf8"));
    assert.deepEqual(disk.plugins, ownership);
    assert.deepEqual(disk.agents, agents);
    assert.deepEqual(JSON.parse(await fs.readFile(included, "utf8")), section);
  }
  function save({ snapshot, writeOptions }, patch) {
    assert.ok(snapshot.hash);
    return replaceConfigFile({
      sourceConfig: { ...structuredClone(snapshot.sourceConfig), ...structuredClone(patch) },
      baseHash: snapshot.hash, writeOptions: { ...writeOptions, skipOutputLogs: true },
      afterWrite: { mode: "none", reason: "synthetic document include regression" },
    });
  }

  let previous = expected([]);
  for (const [label, selected] of [["grant", ids], ["change", [ids[2], ids[8]]], ["revoke", []]]) {
    const next = expected(selected);
    const before = await read();
    await assert.rejects(save(before, next), { code: "CONFIG_INCLUDE_OWNERSHIP" });
    await check(previous.agents, previous.plugins);
    await save(before, { plugins: next.plugins });
    await check(previous.agents, next.plugins);
    const fresh = await read();
    assert.notEqual(fresh.snapshot.hash, before.snapshot.hash);
    await assert.rejects(save(before, { agents: next.agents }), /hash|conflict|changed/i);
    await check(previous.agents, next.plugins);
    await save(fresh, { agents: next.agents });
    await check(next.agents, next.plugins);
    console.log(label, "PASS: combined rejected, stale hash rejected, exact split state retained");
    previous = next;
  }
} finally {
  await fs.rm(dir, { recursive: true, force: true });
}
