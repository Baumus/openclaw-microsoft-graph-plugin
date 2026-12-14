// GRAPH_DOCUMENT_IMAGE=<local image ID> npm test -- src/excel-pilot-native.test.ts
// Registered tools and real offline worker; synthetic Graph and scripted approval.
import { execFileSync, spawn } from "node:child_process";
import { createHash, randomUUID } from "node:crypto";
import { once } from "node:events";
import { existsSync } from "node:fs";
import { readFile } from "node:fs/promises";
import { setTimeout as sleep } from "node:timers/promises";
import { fileURLToPath } from "node:url";
import { afterEach, beforeAll, describe, expect, it, vi } from "vitest";
import { withPilotDispatch } from "../scripts/excel-pilot-dispatch.js";
import type { Session } from "../scripts/excel-pilot-supervisor.js";
import { documentTool } from "./documents.js";
import entry from "./index.js";

const image = process.env.GRAPH_DOCUMENT_IMAGE;
const runner = fileURLToPath(new URL("../documents/runner.mjs", import.meta.url));
const hash = (data: Buffer | string) => createHash("sha256").update(data).digest("hex");
const python = (program: string, input?: Buffer) =>
  execFileSync("python3", ["-ISB", "-c", program], { input, timeout: 5000 });

const expert = `from zipfile import ZipFile
with ZipFile(inputs[0]) as src, ZipFile(outputs[0], "w") as dst:
    for item in src.infolist():
        data = src.read(item)
        if item.filename == "xl/worksheets/sheet2.xml":
            assert data.count(b">Open<") == 1
            data = data.replace(b">Open<", b">Paid<")
        dst.writestr(item, data)
result = {"changed": True}`;

function fixture(arm: Session["arm"], source: Buffer) {
  const events: string[] = [];
  const initial = hash(source);
  let copy: Buffer | null = null;
  const version = () => copy ? hash(copy) : initial;
  const create = vi.fn(async (data: Buffer, expected: string) => {
    expect(expected).toBe(initial);
    expect(copy).toBeNull();
    events.push("create");
    copy = Buffer.from(data);
    return { version: version() };
  });
  const session: Session = {
    session: randomUUID(), arm, signal: AbortSignal.timeout(150_000), context: Buffer.alloc(0),
    async event(kind) { events.push(kind); },
    async waitStart() { throw Error("No human wait"); },
    async waitEnd() { throw Error("No human wait"); },
    async tool(invoke) {
      events.push("tool");
      // A bound download can fetch content more than once within one call.
      let readBack = false;
      return invoke({
        create,
        async metadata(name) {
          const data = name === "source.xlsx" ? source : copy;
          return data && { size: data.length, eTag: hash(data) };
        },
        async read(name) {
          if (name === "new.xlsx" && copy && !readBack) {
            readBack = true;
            events.push("readback");
          }
          return { data: name === "source.xlsx" ? source : copy, version: version() };
        },
      });
    },
  };
  return { session, events, create, persisted: () => copy };
}

async function launch(job: Record<string, any>, collect: (id: string) => Promise<Record<string, any>>) {
  const { jobId, command } = job;
  expect(jobId).toMatch(/^[a-f0-9]{64}$/);
  expect(command).toBe("/usr/local/bin/graph-document-run " + jobId);
  // Authentication closes the listener. Wait for unlink rather than issuing
  // extra registered collect calls (each would count as a continuation).
  const socket = "/run/user/" + process.getuid!() + "/graph-" + hash(jobId);
  expect(existsSync(socket)).toBe(true);
  const child = spawn("/usr/bin/env", ["-i", "/usr/bin/node", runner, jobId], { stdio: "ignore" });
  const exit = once(child, "exit");
  try {
    for (let i = 0; i < 150 && existsSync(socket) && child.exitCode === null; i++) await sleep(30);
    expect(existsSync(socket)).toBe(false);
    const result = await collect(jobId);
    expect(result).toMatchObject({ ok: true });
    expect((await exit)[0]).toBe(0);
    return result;
  } finally {
    if (child.exitCode === null) child.kill();
    await exit;
  }
}

describe.skipIf(!image)("native registered Excel pilot", () => {
  let source: Buffer;
  beforeAll(async () => {
    expect(image).toMatch(/^[a-f0-9]{64}$/);
    const documents = await readFile(new URL("./documents.ts", import.meta.url), "utf8");
    expect(hash(await readFile(runner))).toBe(documents.match(/const runnerSha256 = "([a-f0-9]{64})"/)?.[1]);
    source = python(`import io, runpy, sys
helpers = runpy.run_path("scripts/test_excel.py")
out = io.BytesIO()
helpers["save"](out, helpers["fixture"]())
sys.stdout.buffer.write(out.getvalue())`);
  });
  afterEach(() => vi.restoreAllMocks());

  it.each(["routine", "expert"] as const)("%s edits, approves and persists Sales!B2", async arm => {
    // Replace only the dispatcher's placeholder image, retaining real registration.
    const register = entry.register;
    vi.spyOn(entry, "register").mockImplementationOnce(api => {
      Object.assign(api.pluginConfig!.documentRuntime as object, { image });
      return register(api);
    });
    const { session, events, create, persisted } = fixture(arm, Buffer.from(source));
    const routine = arm === "routine";
    await withPilotDispatch(session, async description => {
      expect(description).toContain("new.xlsx");
      expect(create).not.toHaveBeenCalled();
      events.push("allow-once");
      return "allow-once";
    }, async ({ invoke, rootLabel }) => {
      const download = (relativePath: string) => invoke("onedrive_download", { rootLabel, relativePath, bindVersion: true });
      const file = await download("source.xlsx");
      expect(file).toMatchObject({ ok: true, sha256: hash(source) });
      const copy = { rootLabel, relativePath: "new.xlsx" };
      const intent = { action: "set_values", sheet: "Sales", range: "B2",
        expected: [[{ type: "text", value: "Open" }]], values: [[{ type: "text", value: "Paid" }]] };
      const job = await invoke(documentTool, {
        action: "prepare", inputs: [{ name: "source.xlsx", documentId: file.documentId }],
        ...(routine ? { routine: { intent, copy } } :
          { code: expert, outputs: [{ name: "new.xlsx", preserveFrom: 0 }] }),
      });
      const collect = (jobId: string) => invoke(documentTool, { action: "collect", jobId });
      const edited = await launch(job, collect);
      const done = routine ? await launch(edited, collect) : edited;
      expect(done).toMatchObject({ validation: routine ? "verified_locally" : "reopened", result: { changed: true } });
      const saved = await invoke("onedrive_upload", routine ? done.params :
        { ...copy, sourceMediaUri: done.artifacts[0].uri });
      expect(saved).toMatchObject(routine ? { ok: true, verification: "verified" } : { ok: true, size_match: true });
      if (!routine) expect((await download("new.xlsx")).sha256).toBe(done.artifacts[0].sha256);
    });
    expect(create).toHaveBeenCalledTimes(1);
    expect(events).toEqual(["tool", "tool", "tool", "continuation",
      ...(routine ? ["tool", "continuation", "tool", "continuation"] : ["tool"]),
      "approval", "allow-once", "create", ...(routine ? [] : ["tool"]), "readback"]);
    // Reopen store bytes independently of both tool receipts and worker output.
    expect(JSON.parse(python(`import io, json, sys, zipfile, xml.etree.ElementTree as ET
with zipfile.ZipFile(io.BytesIO(sys.stdin.buffer.read())) as z:
    sheet = ET.fromstring(z.read("xl/worksheets/sheet2.xml"))
    print(json.dumps([sheet.find(".//{*}c[@r='%s']/{*}is/{*}t" % addr).text
                      for addr in ["A2", "B2", "A4", "B4"]]))`, persisted()!).toString()))
      .toEqual(["0017", "Paid", "0018", "Closed"]);
  }, 180_000);
});
