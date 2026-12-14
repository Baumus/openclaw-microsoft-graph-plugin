// GRAPH_DOCUMENT_IMAGE=<local image ID> npm test -- src/routine.native.test.ts
import { execFileSync, spawn } from "node:child_process";
import { createHash } from "node:crypto";
import { once } from "node:events";
import { readFile } from "node:fs/promises";
import { setTimeout as sleep } from "node:timers/promises";
import { fileURLToPath } from "node:url";
import { afterEach, beforeAll, describe, expect, it, vi } from "vitest";
import { admitDownload, endDocuments, processDocument, type Pin } from "./documents.js";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";

const media = vi.hoisted(() => new Map<string, Buffer>());
vi.mock("openclaw/plugin-sdk/media-store", async (original) => ({
  ...(await original<typeof import("openclaw/plugin-sdk/media-store")>()),
  async saveMediaStream(stream: AsyncIterable<Buffer>, contentType: string, dir: string,
                        _max: number, name: string) {
    const chunks = [];
    for await (const chunk of stream) chunks.push(chunk);
    const data = Buffer.concat(chunks);
    const id = media.size + "-" + name;
    media.set("media://" + dir + "/" + id, data);
    return { id, size: data.length, contentType };
  },
}));

const image = process.env.GRAPH_DOCUMENT_IMAGE;
const cfg = {
  enabled: true, policy: graphPolicyFixture(),
  documentRuntime: {
    agents: ["main"], image: image ?? "", trustedDedicatedHost: true as const,
  },
};
const ctx = {
  agentId: "main", requesterProfile: { id: "synthetic" },
  sessionKey: "agent:main:native", sessionId: "native-routines", runId: "test",
  assertInvocationCurrent: vi.fn(),
};
const runner = fileURLToPath(new URL("../documents/runner.mjs", import.meta.url));
const fixtures = new Map<string, Buffer>();
const text = (value: string) => ({ type: "text", value });

async function routine(names: string[], intent: object, write = false) {
  const pins: Pin[] = [];
  const inputs = names.map((name) => {
    const bytes = fixtures.get(name)!;
    const uri = "media://inbound/" + name;
    media.set(uri, bytes);
    const pin = { rootLabel: "docs", relativePath: name, drive: "drive", root: "root", id: name, etag: "v1" };
    pins.push(pin);
    return { name, ...admitDownload(cfg, ctx, undefined, { name, uri, sizeBytes: bytes.length },
      createHash("sha256").update(bytes).digest("hex"), pin) };
  });
  const recheck = vi.fn(async (pin: Pin) => { expect(pins).toContainEqual(pin); });
  const invoke = (params: object) => processDocument(cfg, ctx, undefined, params,
    async (uri) => Buffer.from(media.get(uri)!), undefined, recheck);

  async function launch({ jobId, command }: { jobId: string; command: string }) {
    expect(jobId).toMatch(/^[a-f0-9]{64}$/);
    expect(command).toBe("/usr/local/bin/graph-document-run " + jobId);
    // As in documents.test.ts, exercise the actual repo runner, not a system installation.
    const child = spawn("/usr/bin/env", ["-i", "/usr/bin/node", runner, jobId], { stdio: "ignore" });
    const exit = once(child, "exit");
    try {
      for (let attempt = 0; attempt < 150; attempt++) {
        await sleep(30);
        try {
          const value = await invoke({ action: "collect", jobId });
          expect((await exit)[0]).toBe(0);
          return value;
        } catch (error) {
          if ((error as Error).message !== "invalid_document_runner_not_connected") throw error;
          if (child.exitCode !== null) throw error;
        }
      }
      throw Error("launcher did not connect");
    } finally {
      if (child.exitCode === null) child.kill();
    }
  }

  const prepared = await invoke({ action: "prepare", inputs, routine: { intent } });
  let response = await launch(prepared);
  if (write) {
    expect(response.jobId).not.toBe(prepared.jobId);
    response = await launch(response);
    expect(response).toMatchObject({ validation: "verified_locally", preview: true, result: { changed: true } });
  }
  expect(response.ok).toBe(true);
  expect(response.nextAction).toBeUndefined();
  expect(recheck).toHaveBeenCalledTimes(names.length * (write ? 3 : 2));
  expect(media.size).toBe(names.length + Number(write));
  return response.result;
}

describe.skipIf(!image)("native Podman routines", () => {
  beforeAll(async () => {
    const source = await readFile(new URL("./documents.ts", import.meta.url), "utf8");
    const pin = source.match(/const runnerSha256 = "([a-f0-9]{64})"/)?.[1];
    expect(createHash("sha256").update(await readFile(runner)).digest("hex")).toBe(pin);
    expect(image).toMatch(/^[a-f0-9]{64}$/);
    // Generate valid synthetic packages with the image's own libraries, no mounts.
    const data = execFileSync("/usr/bin/podman", [
      "run", "--pull=never", "--rm", "--network=none", "--read-only", "--http-proxy=false",
      "--cap-drop=ALL", "--security-opt=no-new-privileges", "--user", "1000:1000",
      "--entrypoint", "/usr/bin/python3", image!, "-IB", "-c", `
import base64, io, json
from openpyxl import Workbook
from openpyxl.worksheet.table import Table
from docx import Document
from reportlab.pdfgen.canvas import Canvas
book, doc = io.BytesIO(), io.BytesIO()
wb = Workbook()
wb.security = None  # Omit even an empty workbookProtection element.
sheet = wb.active
sheet.title = "Sales"
sheet.append(["ID", "Status"])
sheet.append(["0017", "Open"])
sheet.add_table(Table(displayName="Orders", ref="A1:B2"))
wb.save(book)
letter = Document()
paragraph = letter.add_paragraph()
paragraph.add_run("prefix{{").bold = True
paragraph.add_run("x}}tail").italic = True
letter.save(doc)
def page(text):
    data = io.BytesIO()
    canvas = Canvas(data, pagesize=(300, 300))
    canvas.drawString(10, 260, text)
    canvas.save()
    return data
files = {"orders.xlsx":book, "letter.docx":doc, "a.pdf":page("Alpha"), "b.pdf":page("Bravo")}
print(json.dumps({k:base64.b64encode(v.getvalue()).decode() for k,v in files.items()}))
`], { encoding: "utf8", timeout: 20000 });
    for (const [name, value] of Object.entries<string>(JSON.parse(data))) {
      fixtures.set(name, Buffer.from(value, "base64"));
    }
  }, 25000);

  afterEach(() => {
    endDocuments(ctx.sessionId);
    media.clear();
  });

  it("reads a typed Excel range", async () => {
    expect(await routine(["orders.xlsx"], { action: "read_range", sheet: "Sales", range: "A2:B2" }))
      .toMatchObject({ complete: true, cells: [text("0017"), text("Open")] });
  }, 120_000);

  it("edits an Excel cell with a prior-value check", async () => {
    expect(await routine(["orders.xlsx"], {
      action: "set_values", sheet: "Sales", range: "B2",
      expected: [[text("Open")]], values: [[text("Paid")]],
    }, true)).toMatchObject({ count: 1, differences: [{ before: text("Open"), after: text("Paid") }] });
  }, 180_000);

  it("appends a keyed Excel table row", async () => {
    expect(await routine(["orders.xlsx"], {
      action: "append_rows", table: "Orders", columns: ["ID", "Status"],
      uniqueKey: "ID", rows: [[text("0019"), text("New")]],
    }, true)).toMatchObject({ count: 1, differences: [{ after: text("0019") }, { after: text("New") }] });
  }, 180_000);

  it("replaces a split-run DOCX placeholder", async () => {
    expect(await routine(["letter.docx"], {
      action: "replace_text", scope: "body", find: "{{x}}", replacement: "A & B", expectedCount: 1,
    }, true)).toMatchObject({ scope: "body", matchCount: 1 });
  }, 180_000);

  it("extracts embedded PDF text", async () => {
    expect(await routine(["a.pdf"], { action: "extract_pdf" }))
      .toMatchObject({ totalPages: 1, pages: [{ page: 1, method: "embedded", text: "Alpha" }] });
  }, 120_000);

  it("merges two PDFs in reverse order", async () => {
    expect(await routine(["a.pdf", "b.pdf"], {
      action: "merge_pdf", parts: [{ source: 2 }, { source: 1 }],
    }, true)).toMatchObject({ pageCount: 2 });
  }, 180_000);
});
