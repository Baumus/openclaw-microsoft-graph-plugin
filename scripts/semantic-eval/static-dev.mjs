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
const cases = data.cases.filter(c => c.kind === "semantic")
  .map(c => [c.query, c.targets.map(id => ids.indexOf(id))]);
assert.equal(names.length, 10000);
assert.equal(cases.length, 40);
assert(cases.every(([, targets]) => targets.length && targets.every(i => i >= 0)));
const source = readFileSync(new URL("../../src/onedrive-semantic.ts", import.meta.url), "utf8");
const prefix = source.split("const worker = String.raw`")[1].split("tok = tokenizers.")[0];
assert(prefix.includes("sc.seccomp_load(ctx)") && prefix.endsWith("rt.disable_telemetry_events()\n"));
const worker = prefix + String.raw`
tok = tokenizers.Tokenizer.from_buffer(load("tokenizer.json",10<<20,"11aaf894a4ccf3d95e8830e27c0f8152791fbbff2b988e29a265580b86edd216"))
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
names, qs = json.load(sys.stdin)
queries = np.stack([encode(q) for q,t in qs])
docs = np.empty((len(names),1024),dtype=np.float32)
for i,n in enumerate(names): docs[i] = encode(n)
import re
def digits(x): return re.findall(r"\d+",x)
nums = [digits(n) for n in names]
diff = np.array([[x != y for x in nums] for y in map(digits,[q for q,t in qs])])
for width in (384,512,1024):
    scores = unit(queries[:,:width]) @ unit(docs[:,:width]).T
    for penalty in (0,.15):
        order = np.argsort(-(scores - penalty*diff),axis=1,kind="stable")
        ranks = [next((j+1 for j,k in enumerate(row[:5]) if k in targets),6)
                 for row,(_,targets) in zip(order,qs)]
        print(width,penalty,ranks.count(1),sum(r<=5 for r in ranks),flush=True)
`;
assert.equal(await runtimeDigest(runtime, AbortSignal.timeout(10000)),
  "4d4828125b580644755dc7ec4cc59ef2fe8522d349eb461e843bfce256bd72b2");
const result = spawnSync(join(runtime, "python/bin/python3.12"),
  ["-IBS", "-c", worker, artifacts, join(runtime, "packages")], {
    input: JSON.stringify([names,cases]), timeout: 5000, cwd: "/", encoding: "utf8",
    env: { OPENBLAS_NUM_THREADS: "1", OMP_NUM_THREADS: "1", TOKENIZERS_PARALLELISM: "false" },
  });
assert.equal(result.status, 0, result.signal ?? "static screen failed");
const lines = result.stdout.trim().split("\n");
assert.equal(lines.length, 6);
assert(lines.every(line => /^(384|512|1024) (0|0\.15) \d{1,2} \d{1,2}$/.test(line)));
console.log(result.stdout.trim());
