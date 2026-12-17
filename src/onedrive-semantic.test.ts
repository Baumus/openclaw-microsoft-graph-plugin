import { expect, it, vi } from "vitest";
import { filenameIndex } from "./onedrive-filename-index.js";
import { embedLocal, hybridRank, maxSemanticFiles } from "./onedrive-semantic.js";

const unit = (index: number) => Array.from({ length: 1408 }, (_, i) => Number(i === index || i === 384 + index));
const signal = new AbortController().signal;
const query = "trip.pdf";
const candidates = filenameIndex(["trip.pdf", "holiday.pdf", "other.pdf", "trip.csv", "old.pdf"].map((name, i) => ({
  identity: { drive: "drive", item: String(i) }, parent: { drive: "drive", item: "parent" },
  name, version: "v1", kind: "file", modifiedAt: i === 4 ? 1 : 1000,
  aliases: ["outside/" + name, "scope/sub/" + name, "scope/" + name],
})))("filename_candidates", query, "scope", { directOnly: true, fileExtension: "pdf", modifiedAfter: new Date(500).toISOString() });

it("embeds only scoped logical titles and ranks exact before cross-language suggestions", async () => {
  const embed = vi.fn(async (texts: string[]) => texts.map(t => unit(t === query || t === "holiday\0scope" ? 0 : 1)));
  const result = await hybridRank(query, candidates, signal, embed);
  expect(embed.mock.calls.map(([texts]) => texts)).toEqual([["trip\0scope", "holiday\0scope", "other\0scope"], [query]]);
  expect(result.available).toBe(true);
  expect(result.hits.map(h => [h.path, h.semantic])).toEqual([["scope/trip.pdf", undefined], ["scope/holiday.pdf", true]]);
});

it.each(["Z/TRIP.pdf", "/Z/TRIP.pdf"])("matches only eligible aliases for %s even on worker failure", async query => {
  const item = candidates[0].item;
  const find = filenameIndex([{ ...item, aliases: ["a/trip.pdf", "z/trip.pdf"] }, candidates[1].item]);
  for (const mode of ["filename_ranked", "filename_candidates"]) {
    const hits = find(mode, query, "", {});
    expect(hits[0]).toMatchObject({ path: "z/trip.pdf", score: -1 });
    expect(find(mode, query, "a", {}).some(h => h.score === -1)).toBe(false);
    expect(find(mode, query, "", { directOnly: true })).toEqual([]);
    expect(find(mode, "../z/trip.pdf", "", {}).some(h => h.score === -1)).toBe(false);
    for (const embed of [async (texts: string[]) => texts.map(() => unit(0)), async () => { throw Error("busy"); }])
      expect((await hybridRank(query, hits, signal, embed)).hits[0].path).toBe("z/trip.pdf");
  }
  expect(find("filename_exact", query, "", {})).toEqual([]);
});

it("has no semantic cutoff and removing a non-disclosed record cannot reorder survivors", async () => {
  const rows = Array.from({ length: 25 }, (_, i) => ({
    ...candidates[1], key: String(i), path: "file" + i + ".pdf", score: i < 4 ? i + 2 : Infinity,
  }));
  const embed = async (texts: string[]) => texts.map(text => {
    const x = text === "topic" ? 1 : 0.4 + Number(text.split("\0")[0].slice(4)) / 50;
    return unit(0).map((_, i) => i === 0 || i === 384 ? Math.round(100*x) : i === 1 || i === 385 ? Math.round(100*Math.sqrt(1-x*x)) : 0).map(v => text.includes("\0") ? v : v/100);
  });
  const rank = async (items: typeof rows) => (await hybridRank("topic", items, signal, embed)).hits.map(h => h.key);
  const all = await rank(rows);
  expect(all).toHaveLength(25);
  expect(await rank(rows.filter(h => h.key !== "8"))).toEqual(all.filter(k => k !== "8"));
});

it("keeps path, filename and stem precedence with stable alias and physical-key ties", async () => {
  const names = ["memo.pdf", "memo.txt", "other.txt", "other.txt", "a.txt"];
  const items = names.map((name, i) => ({ ...candidates[0].item, name,
    identity: { drive: "D", item: String(i) }, aliases: ["work/" + name] }));
  for (const order of [items, [...items].reverse()]) {
    const find = filenameIndex(order);
    for (const q of ["work/memo.pdf", "memo.pdf", "memo"]) {
      const hits = find("filename_candidates", q, "", {});
      const result = await hybridRank(q, hits, signal, async texts =>
        texts.map(t => unit(t.startsWith("memo\0work") ? 1 : 0)));
      const ids = result.hits.map(h => h.item.identity.item);
      expect(ids[0]).toBe("0");
      if (q === "memo") expect(ids[1]).toBe("1");
      expect(ids.slice(-3)).toEqual(["4", "2", "3"]);
    }
  }
});

it("discounts conflicting number runs without excluding strong or low-scoring suggestions", async () => {
  const names = ["A-7.txt", "B-007.txt", "C-00-7.txt", "D.mp3", "E-99.txt"];
  const find = filenameIndex(names.map((name, i) => ({ ...candidates[0].item, name,
    identity: { drive: "D", item: String(i) }, aliases: ["2026/" + name] })));
  const rank = async (q: string) => {
    const hits = find("filename_candidates", q, "", {});
    const result = await hybridRank(q, hits, signal, async texts => texts.map(text => {
      const x = text === q ? 1 : text.startsWith("E ") ? 0.75 : text.startsWith("A ") ? 0.50 : 0.40;
      return unit(0).map((_, i) => i === 0 || i === 384 ? Math.round(100*x) : i === 1 || i === 385 ? Math.round(100*Math.sqrt(1-x*x)) : 0).map(v => text.includes("\0") ? v : v/100);
    }));
    expect(result.hits.every(hit => hit.semantic)).toBe(true);
    return result.hits.map(hit => hit.item.name);
  };
  expect(await rank("invoice 007")).toEqual(["E-99.txt", "B-007.txt", "A-7.txt", "C-00-7.txt", "D.mp3"]);
  expect(await rank("invoice")).toEqual(["E-99.txt", "D.mp3", "A-7.txt", "B-007.txt", "C-00-7.txt"]);
  expect((await rank("invoice 00 7"))[1]).toBe("C-00-7.txt");
});

it("aborts preparation at the operation deadline without scoring a partial set", async () => {
  const controller = new AbortController();
  const embed = vi.fn(async (texts: string[]) => {
    controller.abort();
    return texts.map(() => unit(0));
  });
  const result = await hybridRank(query, candidates, controller.signal, embed);
  expect(result).toEqual({ available: false, hits: [candidates[0]] });
  expect(embed).toHaveBeenCalledTimes(1);
});

it("retains lexical hits on unavailable, corrupt, cancelled or oversized inference", async () => {
  for (const embed of [async () => { throw Error("unavailable"); }, async () => [], async () => [[1],[NaN],[1],[1]]]) {
    expect(await hybridRank(query, candidates, signal, embed)).toEqual({ available: false, hits: [candidates[0]] });
  }
  const unused = vi.fn();
  await hybridRank(query, Array(maxSemanticFiles + 1).fill(candidates[1]), signal, unused);
  await hybridRank(query, candidates, AbortSignal.abort(), unused);
  expect(unused).not.toHaveBeenCalled();
  await expect(embedLocal([query], signal, "relative", "relative")).rejects.toThrow("semantic_unavailable");
});

it("rejects framing injection before inference", async () => {
  const infer = vi.fn();
  const fallback = { available: false, hits: [candidates[0]] };
  expect(await hybridRank("trip\0folder", candidates, signal, infer)).toEqual(fallback);
  const malformed = [candidates[0], { ...candidates[1], path: "scope/bad\0name.pdf" }];
  expect(await hybridRank(query, malformed, signal, infer)).toEqual(fallback);
  expect(infer).not.toHaveBeenCalled();
});

it("rejects corrupt or incomplete paired rows before storing a batch", async () => {
  for (const invalid of [unit(0).slice(0, 384), unit(0).fill(0, 384), unit(0).fill(0, 0, 384),
    ...[-128, 128, NaN, 0.5].map(x => unit(0).fill(x, 1, 2))]) {
    const cache = { read: () => new Map<number, Int8Array>(), write: vi.fn(), current: () => true };
    const infer = async (texts: string[]) => texts.map((_, i) => i === 1 ? invalid : unit(0));
    expect(await hybridRank(query, candidates, signal, infer, cache))
      .toEqual({ available: false, hits: [candidates[0]] });
    expect(cache.write).not.toHaveBeenCalled();
  }
});

it("requires both query channels to be independently normalized", async () => {
  for (const offset of [0, 384]) {
    const infer = async (texts: string[]) => texts.map(t => t === query
      ? unit(0).fill(0, offset, offset + 1) : unit(0));
    expect(await hybridRank(query, candidates, signal, infer))
      .toEqual({ available: false, hits: [candidates[0]] });
  }
});
