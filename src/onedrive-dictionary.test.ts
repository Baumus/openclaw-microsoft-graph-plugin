import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { expect, it } from "vitest";
import { dictionaryBonus, loadDictionary, makeIndex } from "./onedrive-dictionary.js";

it("rejects a truncated or substituted dictionary before decompression", async () => {
  const signal = new AbortController().signal;
  for (const size of [0,6363590]) await expect(makeIndex(Buffer.alloc(size),signal)).rejects.toThrow();
  await expect(makeIndex(Buffer.alloc(0),AbortSignal.abort())).rejects.toMatchObject({name:"AbortError"});
});

it("does not score from an unverified index", async () => {
  const dir = await mkdtemp(join(tmpdir(),"dictionary-test-"));
  try {
    await writeFile(join(dir,"terms.txt"),"haus house");
    await expect(loadDictionary(dir,new AbortController().signal)).rejects.toThrow();
    expect(dictionaryBonus("Haus")("house.txt")).toBe(0);
  } finally { await rm(dir,{recursive:true,force:true}); }
});
