import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { copyFileSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join, resolve } from "node:path";

import { compact, modelHash } from "./compare-probe.mjs";
import { digest } from "./phase5-corpus.mjs";
import { artifacts } from "../../src/onedrive-semantic-release.ts";

const [, , model, output, archive, source, e5] = process.argv;
assert(["minilm", "e5"].includes(model) && archive && source);
assert(artifacts.some(([name]) => name === "model.onnx"), "Use the historical MiniLM checkout at 9ec25d5");
const home = mkdtempSync("/tmp/dev252-");
try {
  if (model === "e5") {
    const bytes = readFileSync(join(e5, "model_qint8_avx512_vnni.onnx"));
    assert.equal(digest(bytes), modelHash);
    writeFileSync(join(home, "model.onnx"), bytes);
    writeFileSync(join(home, "tokenizer.json"), compact(readFileSync(join(e5, "tokenizer.json"))));
    for (const [name] of artifacts) if (!["model.onnx", "tokenizer.json"].includes(name))
      copyFileSync(join(source, name), join(home, name));
  }
  execFileSync(process.execPath, [join(import.meta.dirname, "installed-search.mjs"), resolve(archive), model === "e5" ? home : resolve(source)], {
    stdio: "inherit", env: { PATH: process.env.PATH, HOME: home, SEARCH_251_SPLIT: "dev",
      SEARCH_251_MODE: "hybrid", SEARCH_251_OUTPUT: resolve(output), SEARCH_252_MODEL: model },
  });
} finally { rmSync(home, { recursive: true, force: true }); }
