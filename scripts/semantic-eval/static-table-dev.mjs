// Offline equivalence probe only. Offsets apply ONLY to this exact model SHA.
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { join, resolve } from "node:path";
import { spawnSync } from "node:child_process";
import { runtimeDigest } from "../../src/onedrive-semantic-integrity.ts";
const runtime = resolve(process.argv[2]);
const source = readFileSync(new URL("../../src/onedrive-semantic.ts", import.meta.url), "utf8");
const prefix = source.split("const worker = String.raw`")[1].split("import numpy as np")[0] + String.raw`
import numpy as np, onnxruntime as rt, tokenizers
if (np.__version__,rt.__version__,tokenizers.__version__) != ("2.5.5","1.32.0","0.23.3"): raise ValueError()
rt.disable_telemetry_events()
`;
assert(prefix.includes("sc.seccomp_load(ctx)") && prefix.endsWith("rt.disable_telemetry_events()\n"));
const worker = prefix + String.raw`
tok = tokenizers.Tokenizer.from_buffer(load("static.json",10<<20,"11aaf894a4ccf3d95e8830e27c0f8152791fbbff2b988e29a265580b86edd216"))
tok.enable_truncation(max_length=64)
opts = rt.SessionOptions()
opts.intra_op_num_threads = opts.inter_op_num_threads = 1
blob = load("model_int8.onnx",120<<20,"9eaf678438a0c2669e7388e90fd8ef25c3138dd3155cb0d62fd8114760405a3a")
ref = rt.InferenceSession(blob,opts,providers=["CPUExecutionProvider"])
table = np.frombuffer(blob,dtype=np.uint8,count=105879*1024,offset=3826).reshape(105879,1024)
scale = np.frombuffer(blob,dtype="<f4",count=1,offset=3714)[0]
def direct(ids):
    if not 1 <= len(ids) <= 64 or min(ids)<0 or max(ids)>=len(table): raise ValueError()
    return ((table[ids].astype(np.float32)-131)*scale).mean(axis=0)
def check(ids):
    x=np.array([ids],dtype=np.int64)
    expected=ref.run(None,dict(input_ids=x,attention_mask=np.ones_like(x)))[0][0]
    actual=direct(ids)
    if not np.all(np.isfinite(actual)) or actual.tobytes()!=expected.tobytes(): raise ValueError()
rng=np.random.default_rng(255)
for n in range(1,65):
    for _ in range(8): check(rng.integers(0,len(table),n).tolist())
check([0,len(table)-1])
for invalid in ([],[-1],[len(table)],[1]*65):
    try: direct(invalid)
    except ValueError: continue
    raise ValueError()
empty=0
for name in ("", "  ", "\u200b", "ÄÖß_2026", "東京", "📁", "e\u0301", "x "*256, "a"*512):
    ids=tok.encode(name,add_special_tokens=False).ids
    if ids: check(ids)
    else: empty+=1
print(json.dumps([513,4,9-empty,empty]),flush=True)
`;
assert.equal(await runtimeDigest(runtime, AbortSignal.timeout(10000)),
  "ed243b6df45c7a9c9f3f859e723e37c1a1840f228920ec28c85222b3ac35de1e");
const result = spawnSync(join(runtime,"python/bin/python3.12"),
  ["-IBS","-c",worker,runtime,join(runtime,"packages")], {
    timeout:5000,cwd:"/",encoding:"utf8",
    env:{OPENBLAS_NUM_THREADS:"1",OMP_NUM_THREADS:"1",TOKENIZERS_PARALLELISM:"false"},
  });
assert.equal(result.status,0,result.signal ?? "equivalence probe failed");
const [matched,rejected,names,empty] = JSON.parse(result.stdout);
assert(matched===513 && rejected===4 && names+empty===9 && empty>=2 && names>=5);
console.log({matched,rejected,names,empty});
