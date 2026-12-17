import { createHash } from "node:crypto";
import { zstdDecompressSync } from "node:zlib";
import { setImmediate } from "node:timers/promises";

export const archiveHash = "cb2d3117148304c83c43d3af8e2ebb6d9a053ef78b3acacf709c962040292196";
const digest = (bytes: Buffer) => createHash("sha256").update(bytes).digest("hex");
const terms = (s: string): string[] => s.toLowerCase().match(/\p{L}{3,}/gu) ?? [];

// Setup only. Fixed offsets valid ONLY for this exact Ubuntu trans-de-en
// 1.9-7 archive. Never interpret paths, install the deb or run its scripts.
export async function makeIndex(bytes: Buffer, signal: AbortSignal) {
  signal.throwIfAborted();
  if (bytes.length !== 6363590 || digest(bytes) !== archiveHash) throw Error();
  const tar = zstdDecompressSync(bytes.subarray(856, 856 + Number(bytes.toString("ascii",844,854))),
    { maxOutputLength: 26 << 20 });
  const source = tar.subarray(8192, 8192 + 25782727);
  if (digest(source) !== "3d35eb52adc0d98a4a299f5e0bb602bc552d727e7ddfb95396ad857dda99d451") throw Error();
  const rows = new Map<string, Set<string>>();
  let count = 0;
  for (const line of source.toString().split("\n")) {
    if (++count % 512 === 0) await setImmediate(undefined, { signal });
    if (line.startsWith("#")) continue;
    const sides = line.split(" :: ").map(s => s.split(" | "));
    if (sides.length !== 2) continue;
    for (let i = 0; i < Math.min(sides[0].length,sides[1].length); i++) {
      const forms = sides.flatMap(a => a[i].replace(/\{[^}]*\}|\[[^\]]*\]|\([^)]*\)/g," ").split(/[;/]/).map(terms));
      const values = forms.flat().filter(w => w.length >= 4);
      for (const f of forms) if (f.length === 1 && values.length) {
        const row = rows.get(f[0]) ?? new Set<string>();
        for (const v of values) row.add(v);
        rows.set(f[0], row);
      }
    }
  }
  signal.throwIfAborted();
  return Buffer.from([...rows.keys()].sort().map(k => [k,...rows.get(k)!].join(" ")).join("\n"));
}

import { constants } from "node:fs";
import { open } from "node:fs/promises";
import { join } from "node:path";

// Only immutable public dictionary data is shared. No query or catalog keys.
let index: string[] | undefined;
export async function loadDictionary(dir: string, signal: AbortSignal) {
  if (index) return;
  const fd = await open(join(dir,"terms.txt"), constants.O_RDONLY | constants.O_NOFOLLOW | constants.O_NONBLOCK);
  try {
    const stat = await fd.stat();
    if (!stat.isFile() || stat.nlink !== 1 || stat.uid !== process.getuid!() || stat.size !== 29362376) throw Error();
    const bytes = Buffer.alloc(stat.size);
    for (let at=0; at<bytes.length;) {
      signal.throwIfAborted();
      const { bytesRead } = await fd.read(bytes,at,Math.min(1<<20,bytes.length-at),at);
      if (!bytesRead) throw Error();
      at += bytesRead;
    }
    if (digest(bytes) !== "8035f70dd5358a4b1eece35c87e60d80572b2c6d709c5ab9d36f02349da14ceb") throw Error();
    index ??= bytes.toString().split("\n");
  } finally { await fd.close(); }
}

function lookup(key: string) {
  if (!index) return [];
  let lo=0, hi=index.length;
  const prefix=key+" ";
  while(lo<hi) {
    const mid=(lo+hi)>>>1;
    if(index[mid]<prefix) lo=mid+1;
    else hi=mid;
  }
  return index[lo]?.startsWith(prefix) ? index[lo].slice(prefix.length).split(" ") : [];
}

export function dictionaryBonus(query: string) {
  const groups = [...new Set(terms(query.slice(0,512)))].slice(0,16).map(w=>{
    const values = new Set(lookup(w));
    if (!values.size && w.length>=6 && w.length<=48) for(let i=0;i<w.length-1;i++){
      const k=w.slice(0,i)+w[i+1]+w[i]+w.slice(i+2);
      for(const x of lookup(k)) values.add(x);
    }
    return values;
  }).filter(a=>a.size && a.size<=80).map(a=>({a,long:[...a].filter(w=>w.length>=6)}));
  // Bound reuse to this query; only short tokens enter the memo.
  const memo = new Map<string, number>();
  return (filename: string) => {
    if (!groups.length) return 0;
    const tokens = terms(filename.replace(/\.[^.]+$/, "").slice(0,512));
    let matched = 0;
    for (const token of tokens) {
      let mask = memo.get(token);
      if (mask === undefined) {
        mask = 0;
        for (const [i, {a, long}] of groups.entries()) {
          if (a.has(token) || long.some(word => token.includes(word))) mask |= 1 << i;
        }
        if (token.length <= 64 && memo.size < 4096) memo.set(token, mask);
      }
      matched |= mask;
      if (matched & (matched - 1)) return .20;
    }
    return matched ? .10 : 0;
  };
}
