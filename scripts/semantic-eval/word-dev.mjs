// Development-only rank experiment. No vector export or caller-supplied corpus.
import assert from "node:assert/strict";
import { mkdtempSync, openAsBlob, readFileSync, rmSync } from "node:fs";
import { join } from "node:path";
import { build } from "esbuild";
import { artifacts } from "../../src/onedrive-semantic-release.ts";
import { filenameIndex } from "../../src/onedrive-filename-index.ts";
import { fixture } from "./phase5-installed.mjs";
import { compare } from "./word-report.mjs";

const data = fixture("dev");
const labels = JSON.parse(readFileSync(new URL("./phase5-dev.json", import.meta.url)));
const cases = data.cases.filter(c => ["semantic", "stress"].includes(c.kind));
const find = filenameIndex([...data.files].map(([id, { item, path }]) => ({
  identity: { drive: item.parentReference.driveId, item: id }, kind: "file", name: item.name, aliases: [path],
})));
const clean = s => s.replace(/[_.-]+/g, " ").trim().slice(0, 512);
const titles = new Map([...data.files].map(([id, { path }]) => {
  const parts = path.split("/");
  const name = parts.pop().replace(/\.[^.]+$/, "");
  const folder = parts.reverse().join(" ");
  return [id, [clean(name + " " + folder), clean(name), clean(folder)]];
}));
const words = s => s.match(/\p{L}{3,}/gu) ?? [];
const texts = [...new Set([...cases.flatMap(c => [c.query, ...words(c.query)]), ...[...titles.values()].flatMap(([title,name]) => [title, ...words(name)])])];
const vectors = new Map();
const bundle = await build({ entryPoints: ["src/onedrive-semantic-setup.ts"], bundle: true,
  write: false, platform: "node", format: "esm", target: "node24" });
const setup = await import("data:text/javascript;base64," + Buffer.from(bundle.outputFiles[0].contents).toString("base64"));
const root = mkdtempSync("/tmp/dev253-");
const lifetime = new AbortController();
try {
  globalThis.fetch = async url => {
    const [name] = artifacts.find(([, source]) => source === String(url));
    return new Response(await openAsBlob(join(process.argv[2], name)));
  };
  assert((await setup.provisionSemanticRuntime(root, true)).ready);
  const embed = setup.managedSemanticEmbed(root, lifetime.signal);
  for (let i = 0; i < texts.length; i += 96) {
    const batch = texts.slice(i, i + 96);
    const rows = await embed(batch, AbortSignal.timeout(12000));
    assert.equal(rows.length, batch.length);
    batch.forEach((text, j) => vectors.set(text, Float32Array.from(rows[j])));
  }
} finally {
  lifetime.abort();
  rmSync(root, { recursive: true, force: true });
}

console.log(JSON.stringify(compare({ cases, labels, find, titles, vectors }), null, 2));
