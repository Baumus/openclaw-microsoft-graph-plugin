import { createHash } from "node:crypto";
import { describe, expect, it } from "vitest";
import { admitDownload, endDocuments } from "./documents.js";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";

const image = process.env.GRAPH_DOCUMENT_IMAGE;
const MiB = 1024 ** 2;
const fileLimit = 16 * MiB;
const directionLimit = 24 * MiB;
const resultLimit = 16_384;

it("admits a 16 MiB download but issues no document ID for one extra byte", () => {
  const config = {
    enabled: true,
    policy: graphPolicyFixture(),
    documentRuntime: {
      agents: ["main"],
      image: image ?? "a".repeat(64),
      trustedDedicatedHost: true as const,
    },
  };
  const ctx = {
    agentId: "main",
    requesterProfile: { id: "synthetic" },
    sessionKey: "agent:main:boundaries",
    sessionId: "document-boundaries",
    runId: "boundary-run",
    assertInvocationCurrent() {},
  };
  const bytes = Buffer.alloc(fileLimit + 1, 0x61);
  function admit(sizeBytes: number) {
    const source = { name: "source.txt", uri: "media://inbound/source.txt", sizeBytes };
    const hash = createHash("sha256").update(bytes.subarray(0, sizeBytes)).digest("hex");
    return admitDownload(config, ctx, undefined, source, hash);
  }
  try {
    expect(admit(fileLimit)).toMatchObject({ documentId: expect.stringMatching(/^[a-f0-9]{64}$/) });
    expect(admit(fileLimit + 1)).toEqual({});
  } finally {
    endDocuments(ctx.sessionId);
  }
});

type Job = {
  inputs: { name: string; data: string }[];
  outputs: { name: string }[];
  code: string;
};

// Use the shipped runner, including the independent validate container for outputs.
// Keep directions separate and generate payloads only inside the current test.
async function run(job: Job): Promise<{ files: string[]; result: unknown }> {
  const path = "../documents/runner.mjs";
  const { runJob } = await import(path);
  return runJob(image, job);
}

function inputJob(sizes: number[]) {
  return run({
    inputs: sizes.map((size, i) => ({
      name: `in${i}.txt`,
      data: Buffer.alloc(size, 0x61).toString("base64"),
    })),
    outputs: [],
    code: "import os\nresult = [os.path.getsize(path) for path in inputs]",
  });
}

function outputJob(sizes: number[]) {
  return run({
    inputs: [],
    outputs: sizes.map((_, i) => ({ name: `out${i}.txt` })),
    code: `from pathlib import Path
for path, size in zip(outputs, ${JSON.stringify(sizes)}):
    Path(path).write_bytes(b'a' * size)`,
  });
}

describe.skipIf(!image)("native document byte limits", { concurrent: false }, () => {
  // At the aggregate boundary neither member exceeds the individual limit.
  // Change only one byte in each negative control; never assert on a large payload.
  for (const [label, exact] of [
    ["16 MiB per file", [fileLimit]],
    ["24 MiB combined", [directionLimit / 2, directionLimit / 2]],
  ] as const) {
    const sizes = [...exact];
    const over = [...sizes];
    over[0] += 1;

    it(`accepts ${label} on input and rejects one byte over`, async () => {
      expect((await inputJob(sizes)).result).toEqual(sizes);
      await expect(inputJob(over)).rejects.toThrow("document_runtime_failed");
    }, 180_000);

    it(`reopens ${label} on output and rejects one byte over`, async () => {
      const lengths = (await outputJob(sizes)).files.map((data) => Buffer.byteLength(data, "base64"));
      expect(lengths).toEqual(sizes);
      await expect(outputJob(over)).rejects.toThrow("document_runtime_failed");
    }, 240_000);
  }

  it("counts UTF-8 bytes including JSON quotes at 16384 and 16385", async () => {
    const chars = (resultLimit - 2) / 2;
    const value = "é".repeat(chars);
    const resultJob = (suffix: string) =>
      run({ inputs: [], outputs: [], code: `result = 'é' * ${chars} + '${suffix}'` });
    expect(Buffer.byteLength(JSON.stringify(value))).toBe(resultLimit);
    expect(Buffer.byteLength(JSON.stringify(value + "x"))).toBe(resultLimit + 1);
    expect((await resultJob("")).result).toBe(value);
    await expect(resultJob("x")).rejects.toThrow("document_runtime_failed");
  }, 180_000);
});
