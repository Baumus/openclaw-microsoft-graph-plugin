import { expansionScore } from "./expansion-score.mjs";
// Development-only rank experiment. No vector export or caller-supplied corpus.
import { createHash } from "node:crypto";
import assert from "node:assert/strict";
import { mkdtempSync, openAsBlob, readFileSync, rmSync } from "node:fs";
import { join } from "node:path";
import { build } from "esbuild";
import { artifacts } from "../../src/onedrive-semantic-release.ts";
import { filenameIndex } from "../../src/onedrive-filename-index.ts";
import { fixture } from "./phase5-installed.mjs";
import { digits, stem } from "../../src/onedrive-filename-index.ts";

const data = fixture("dev");
const dictionary = readFileSync(process.argv[3]);
assert.equal(createHash("sha256").update(dictionary).digest("hex"),
  "3d35eb52adc0d98a4a299f5e0bb602bc552d727e7ddfb95396ad857dda99d451");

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
const terms = s => s.toLowerCase().match(/\p{L}{3,}/gu) ?? [];
const keys = new Map();
for(const [,name] of titles.values()) for(const w of terms(name)){
  keys.set(w,new Set());
  for(let i=4;i<=w.length-4;i++){
    keys.set(w.slice(0,i),new Set());
    keys.set(w.slice(i),new Set());
  }
}
for(const c of cases) for(const w of terms(c.query)){
  keys.set(w,new Set());
  if(w.length>=6) for(let i=0;i<w.length-1;i++)
    keys.set(w.slice(0,i)+w[i+1]+w[i]+w.slice(i+2), new Set());
}
for(const line of dictionary.toString("utf8").split("\n")){
  if(line.startsWith("#"))continue;
  const sides=line.split(" :: ").map(s=>s.split(" | "));
  if(sides.length!==2)continue;
  for(let i=0;i<Math.min(...sides.map(a=>a.length));i++){
    const forms=sides.flatMap(a=>a[i].replace(/\{[^}]*\}|\[[^\]]*\]|\([^)]*\)/g," ").split(/[;/]/).map(terms));

    for(const f of forms)if(f.length===1&&keys.has(f[0]))
      for(const v of forms.flat())if(v.length>=4)keys.get(f[0]).add(v);
  }
}
function expand(w){
  if(keys.get(w)?.size||w.length<6)return keys.get(w);
  const a=new Set();
  for(let i=0;i<w.length-1;i++){
    const k=w.slice(0,i)+w[i+1]+w[i]+w.slice(i+2);
    for(const x of keys.get(k)??[])a.add(x);
  }
  return a;
}

function enrich([title,name]){
  const extra=new Set();
  for(const w of terms(name)){
    if(w.length<4)continue;
    let parts=[w];
    for(let i=4;i<=w.length-4;i++){
      const left=w.slice(0,i), right=w.slice(i);
      if(keys.get(left)?.size && keys.get(right)?.size){parts.push(left,right);break;}
    }
    for(const part of parts){
      if(part!==w)extra.add(part);
      const alt=[...keys.get(part)].find(x=>x!==part);
      if(alt)extra.add(alt);
    }
  }
  return clean(title+" "+[...extra].slice(0,8).join(" "));
}
for(const t of titles.values())t.push(enrich(t));
function augmented(query,limit){
  const extra=terms(query).flatMap(w=>[...(expand(w)??[])].filter(t=>t!==w).slice(0,limit));
  return clean(query+" "+[...new Set(extra)].join(" "));
}
function content(q,n){
  return q.split(/\s+/u).filter(w=>w.length>=n || /\d/u.test(w) || w.toUpperCase()===w).join(" ") || q;
}
const queries = cases.map(({query:q}) => [q, augmented(q,1), augmented(q,3), content(q,4), content(q,5)]);
const texts = [...new Set([...queries.flat(), ...[...titles.values()].flatMap(t=>[t[0],t[3]])])];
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

const out = {};
for (const [index,c] of cases.entries()) {
  const nums = digits(c.query);
  const lookups = terms(c.query).map(expand).filter(a => a?.size && a.size <= 80);
  const qs = queries[index].map(text => vectors.get(text));
  const rows = find("filename_candidates",c.query,"",{}).map(hit => {
    const [title,name,,expanded] = titles.get(hit.item.identity.item);
    const raw = vectors.get(title);
    function dot(q,v) {
      let sum = 0;
      for(let i=0;i<q.length;i++) sum += q[i]*v[i];
      return sum;
    }
    const sims = qs.map(q => dot(q,raw));
    sims.push(dot(qs[0],vectors.get(expanded)));
    const tokens = terms(name);
    const compound = lookups.filter(a => tokens.some(t =>
      a.has(t) || [...a].some(w => w.length >= 6 && t.includes(w)))).length;
    const literal = Number.isFinite(hit.score);
    const offset = literal ? 2/(2+hit.score) : nums !== digits(stem(hit.item.name)) ? -0.15 : 0;
    return {hit,sims,literal,offset,compound};
  });
  assert.equal(rows.length,10000);
  for (const [i,label] of ["original","extra1","extra3","min4","min5","title"].entries()) {
    for (const fusion of i ? ["direct","max","mean","bounded"] : ["direct"]) {
      for (const mode of ["none","admit","rerank","strict"]) {
        const g = out[[label,fusion,mode].join(":")] ??= {first:0,top5:0,absent:0,misses:[]};
        const ranked = [];
        for (const row of rows) {
          const score = expansionScore(row, i, fusion, mode);
          if (score !== null) ranked.push({
            tier: Math.min(row.hit.score, 2), score, id: row.hit.item.identity.item,
          });
        }
        ranked.sort((a,b) => a.tier-b.tier || b.score-a.score);
        const rank = ranked.findIndex(r=>c.targets.includes(r.id))+1;
        if(c.kind==="stress") { g.stress=rank||null; continue; }
        if(!rank || rank>5) g.misses.push([index+1,rank||null]);
        g.first += +(rank===1);
        g.top5 += +(rank>0 && rank<=5);
        g.absent += +!rank;
      }
    }
  }
}
assert.equal(cases.filter(c=>c.kind==="semantic").length,40);
console.log(JSON.stringify(out));
