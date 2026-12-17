import { digits, stem } from "./onedrive-filename-index.js";
import { packDual, rankDual } from "./onedrive-dual-vector.js";
import { maxSemanticFiles, type DocumentCache, type Embed, type DiscoveryHit } from "./onedrive-semantic.js";

export const dualRevision = "1ec9243030a27d1a115d5c340572074c125b58b2-e5base-dual-i16le-v1";

function passages(path: string) {
  const parts = path.split("/");
  const title = parts.pop()!.replace(/\.[^.]+$/, "").replace(/[_.-]+/g, " ").trim();
  const folder = parts.pop();
  if (!title || path.includes("\0")) throw Error("semantic_unavailable");
  const bounded = (s: string) => ("passage: " + s).slice(0,512).replace(/[\uD800-\uDBFF]$/, "");
  return [bounded(title), bounded(folder ? folder + " / " + title : title)];
}

function unit(row: number[]) {
  if (row.length !== 768 || !row.every(Number.isFinite) ||
      Math.abs(row.reduce((n,x) => n+x*x,0)-1) > .001) throw Error("semantic_unavailable");
  return row;
}

// Input is the scoped filename index, never unverified model output.
// A partial build is resumable but must not produce a semantic ordering.
export async function dualRank(query: string, candidates: DiscoveryHit[], signal: AbortSignal,
  embed: Embed, cache: DocumentCache) {
  const fallback = {available:false, hits:candidates.filter(h => Number.isFinite(h.score))};
  const denied = {available:false, hits:[] as DiscoveryHit[]};
  const deadline = AbortSignal.any([signal, AbortSignal.timeout(12_000)]);
  const current = () => !deadline.aborted && cache.current();
  try {
    if (!current()) return denied;
    if (!query.trim() || query.includes("\0") || query.length > 505 ||
        !candidates.length || candidates.length > maxSemanticFiles) return fallback;
    const vectors = cache.read();
    const missing = candidates.flatMap((_,i) => vectors.has(i) ? [] : [i]);
    missing.sort((i,j) => candidates[i].key < candidates[j].key ? -1 :
      candidates[i].key > candidates[j].key ? 1 : 0);
    for (let start=0; start<missing.length && start<96; start+=8) {
      if (!current()) return denied;
      const indices = missing.slice(start,start+8);
      const rows = await embed(indices.flatMap(i => passages(candidates[i].path)), deadline);
      if (!current()) return denied;
      if (rows.length !== indices.length*2) return fallback;
      const batch = new Map(indices.map((i,j) => {
        const packed = packDual(unit(rows[2*j]),unit(rows[2*j+1]));
        return [i,new Int8Array(packed.buffer,packed.byteOffset,packed.byteLength)] as const;
      }));
      if (!cache.write(batch)) return current() ? fallback : denied;
      for (const [i,row] of batch) vectors.set(i,row);
    }
    if (!current()) return denied;
    if (vectors.size !== candidates.length) return fallback;
    const rows = await embed(["query: " + query], deadline);
    if (!current()) return denied;
    if (rows.length !== 1) return fallback;
    // Keep the existing nonliteral floor and numeric mismatch penalty.
    const numbers = digits(query);
    const minimum = (hit: DiscoveryHit) => numbers !== digits(stem(hit.item.name)) ? .35 : numbers ? .20 : .10;
    const hits = rankDual(candidates,vectors,unit(rows[0]),minimum).map(h =>
      Number.isFinite(h.score) ? h : {...h,semantic:true as const});
    return current() ? {available:true,hits} : denied;
  } catch {
    try { return current() ? fallback : denied; } catch { return denied; }
  }
}
