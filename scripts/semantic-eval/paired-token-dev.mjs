// Offline development screen only. No installed state or held-out input.
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { join, resolve } from "node:path";
import { spawnSync } from "node:child_process";
import { runtimeDigest } from "../../src/onedrive-semantic-integrity.ts";
import { fixture } from "./phase5-installed.mjs";

const runtime = resolve(process.argv[2]);
const artifacts = resolve(process.argv[3]);
const data = fixture("dev");
const ids = [...data.files.keys()];
const names = ids.map(id => data.files.get(id).item.name.replace(/\.[^.]+$/, "")
  .replace(/[_.-]+/g, " ").trim().slice(0, 512));
const folders = ids.map(id=> data.files.get(id).path.split("/").slice(0,-1).reverse().join(" ").replace(/[_.-]+/g," ").trim().slice(0,512));
const cases = data.cases.filter(c => c.kind === "semantic")
  .map(c => [c.query, c.targets.map(id => ids.indexOf(id))]);
assert.equal(names.length, 10000);
assert.equal(cases.length, 40);
assert(cases.every(([, targets]) => targets.length && targets.every(i => i >= 0)));
const source = readFileSync(new URL("../../src/onedrive-semantic.ts", import.meta.url), "utf8");
const prefix = source.split("const worker = String.raw`")[1].split("import numpy as np")[0] + String.raw`
import numpy as np, onnxruntime as rt, tokenizers
if (np.__version__,rt.__version__,tokenizers.__version__) != ("2.5.5","1.32.0","0.23.3"): raise ValueError()
rt.disable_telemetry_events()
`;
assert(prefix.includes("sc.seccomp_load(ctx)") && prefix.endsWith("rt.disable_telemetry_events()\n"));
const dir=process.argv[4];
import { createHash } from "node:crypto";
const sha = data => createHash("sha256").update(data).digest("hex");
const rawTexts = readFileSync(join(dir,"texts"));
assert.equal(sha(rawTexts),"ea1e745b161d47471b75e5b1a63241580526fd1ef0be1f2507bd315441a6d6a4");
const texts=JSON.parse(rawTexts);
const v=readFileSync(join(dir,'vectors'));
assert.equal(sha(v),"f864cb34d538399b5ff80f8e3669445ac4b2aa4507189108df8497759a05dbb1");
assert.equal(v.length,texts.length*6144);
const map=new Map(texts.map((t,i)=>[t,v.subarray(i*6144,i*6144+1536)]));
const mini=Buffer.concat([...cases.map(([q])=>q),...ids.map(id=>{const p=data.files.get(id).path.split("/");return [p.pop().replace(/\.[^.]+$/,""),...p.reverse()].join(" ").replace(/[_.-]+/g," ").trim().slice(0,512)})].map(x=>map.get(x)));
const worker = prefix + String.raw`
tok = tokenizers.Tokenizer.from_buffer(load("static.json",10<<20,"11aaf894a4ccf3d95e8830e27c0f8152791fbbff2b988e29a265580b86edd216"))
tok.enable_truncation(max_length=64)
opts = rt.SessionOptions()
opts.intra_op_num_threads = opts.inter_op_num_threads = 1
session = rt.InferenceSession(load("model_int8.onnx",120<<20,"9eaf678438a0c2669e7388e90fd8ef25c3138dd3155cb0d62fd8114760405a3a"),opts,providers=["CPUExecutionProvider"])
def encode(x):
    ids = np.array([tok.encode(x,add_special_tokens=False).ids],dtype=np.int64)
    return session.run(None,dict(input_ids=ids,attention_mask=np.ones_like(ids)))[0][0]
def unit(x):
    norm = np.linalg.norm(x,axis=1,keepdims=True)
    if not np.all(np.isfinite(norm) & (norm > 0)): raise ValueError()
    return x/norm
import base64
names, qs, folders, raw, group = json.load(sys.stdin)
m=np.frombuffer(base64.b64decode(raw),dtype="<f4").reshape(-1,384)
assert np.allclose(np.linalg.norm(m,axis=1),1,atol=.001)
def quant(x):
    return unit(np.rint(127*x/np.abs(x).max(axis=1,keepdims=True)))
mini=m[:40]@quant(m[40:]).T
queries = np.stack([encode(q) for q,t in qs])
docs = np.empty((len(names),1024),dtype=np.float32)
for i,n in enumerate(names): docs[i] = encode(n)
import re
def digits(x): return re.findall(r"\d+",x)
nums = [digits(n) for n in names]
diff = np.array([[x != y for x in nums] for y in map(digits,[q for q,t in qs])])
def words(x): return re.findall(r"[^\W\d_]{2,}",re.sub(r"([a-z])([A-Z])",r"\1 \2",x).lower())[:16]
from collections import defaultdict
vocab = defaultdict(lambda:len(vocab))
def index(x): return [vocab[w] for w in words(x)]
nw = [index(n) for n in names]
fw = [index(n) for n in folders]
qw = [index(q) for q,t in qs]
tokens = unit(np.stack([encode(w) for w in vocab]))
def table(rows):
    return np.array([r+[-1]*(maxlen-len(r)) for r in rows])
maxlen = max(map(len,nw+fw))
nt,ft = table(nw),table(fw)
def match(q):
    sim = np.maximum(tokens[q] @ tokens.T,0)
    sim = np.pad(sim,((0,0),(0,1)))
    n = sim[:,nt].max(axis=2)
    f = sim[:,ft].max(axis=2)
    reverse = sim[:,nt].max(axis=0).sum(axis=1)/np.maximum((nt>=0).sum(axis=1),1)
    return np.stack([n.mean(axis=0),reverse,(reverse+n.mean(axis=0))/2,
        np.sqrt(reverse*n.mean(axis=0)),np.sqrt((n*n).mean(axis=0)),
        n.max(axis=0),np.maximum(n,f).mean(axis=0)])
sl=slice(*group)
qw,qs,mini,queries,diff=qw[sl],qs[sl],mini[sl],queries[sl],diff[sl]
late = np.stack([match(q) for q in qw],axis=1)
base = unit(queries) @ quant(docs).T
for w in (.3,.5):
    for i in range(7):
        for a in (0,.25,.5):
            scores=w*mini+(1-w)*((1-a)*base+a*late[i])-.15*diff
            order=np.argsort(-scores,axis=1,kind="stable")
            ranks=[next((j+1 for j,k in enumerate(row[:5]) if k in targets),6)
                 for row,(_,targets) in zip(order,qs)]
            print(w,i,a,ranks.count(1),sum(r<=5 for r in ranks),flush=True)
`;
assert.equal(await runtimeDigest(runtime, AbortSignal.timeout(10000)),
  "ed243b6df45c7a9c9f3f859e723e37c1a1840f228920ec28c85222b3ac35de1e");
const totals = new Map();
for (const group of Array.from({length:8},(_,i)=>[5*i,5*i+5])) {
const result = spawnSync(join(runtime, "python/bin/python3.12"),
  ["-IBS", "-c", worker, artifacts, join(runtime, "packages")], {
    input: JSON.stringify([names,cases,folders,mini.toString('base64'),group]), timeout: 12000, cwd: "/", encoding: "utf8",
    env: { OPENBLAS_NUM_THREADS: "1", OMP_NUM_THREADS: "1", TOKENIZERS_PARALLELISM: "false" },
  });
assert.equal(result.status, 0, result.signal ?? "static screen failed");
const rows = result.stdout.trim().split("\n");
assert.equal(rows.length, 42);
const seen = new Set();
for (const row of rows) {
  const [w,i,a,first,five] = row.split(" ").map(Number);
  const key = [w,i,a].join("/");
  assert(!seen.has(key) && first >= 0 && first <= five && five <= group[1]-group[0]);
  seen.add(key);
  const total = totals.get(key) ?? {first:0, five:0, n:0};
  total.first += first;
  total.five += five;
  total.n += group[1]-group[0];
  totals.set(key,total);
}
}
assert.equal(totals.size,42);
for (const total of totals.values()) assert.equal(total.n,cases.length);
console.log(JSON.stringify(Object.fromEntries(totals)));
