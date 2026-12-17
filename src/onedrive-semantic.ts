import { dictionaryBonus } from "./onedrive-dictionary.js";
import { spawn } from "node:child_process";
import { isAbsolute } from "node:path";
import { digits, stem, type filenameIndex } from "./onedrive-filename-index.js";

export const semanticRevision = "e8f8c211226b894fcb81acc59f3b34ba3efd5f42-dual-0ff89815-int8-v1";
export const maxSemanticFiles = 25_000;
const workerRows = 96;
type Hit = ReturnType<ReturnType<typeof filenameIndex>>[number];
export type DiscoveryHit = Hit & { semantic?: true };
export type Embed = (texts: string[], signal: AbortSignal) => Promise<number[][]>;

// No application environment, query arguments, disk outputs, Hub client or model code.
// Verify the very bytes consumed (including the tokenizer), not a mutable pathname.
const worker = String.raw`
import os, sys, resource, json, hashlib, stat
resource.setrlimit(resource.RLIMIT_CORE, (0,0))
resource.setrlimit(resource.RLIMIT_AS, (1536<<20,1536<<20))
resource.setrlimit(resource.RLIMIT_CPU, (4,4))
resource.setrlimit(resource.RLIMIT_FSIZE, (0,0))
def load(name, limit, digest):
    fd = os.open(os.path.join(sys.argv[1],name), os.O_RDONLY|os.O_NOFOLLOW|os.O_NONBLOCK)
    with os.fdopen(fd,"rb") as f:
        info = os.fstat(fd)
        if not stat.S_ISREG(info.st_mode) or info.st_size > limit: raise ValueError()
        data = f.read(limit+1)
        if hashlib.sha256(data).hexdigest() != digest: raise ValueError()
        return data
if len(sys.argv) >= 3:
    # Managed CPython starts with -I -S, before site or third-party imports.
    # No inherited network descriptors. Deny new sockets, connecting via
    # stdio socketpairs, and the asynchronous syscall interface in descendants.
    import ctypes as c, socket, errno
    sc = c.CDLL("libseccomp.so.2")
    sc.seccomp_init.restype = c.c_void_p
    ctx = c.c_void_p(sc.seccomp_init(0x7fff0000)) # SCMP_ACT_ALLOW
    if not ctx: raise ValueError()
    for name in (b"socket", b"socketpair", b"connect", b"io_uring_setup"):
        nr = sc.seccomp_syscall_resolve_name(name)
        if nr < 0 or sc.seccomp_rule_add(ctx, 0x50000 | errno.EPERM, nr, 0): raise ValueError()
    if sc.seccomp_load(ctx): raise ValueError()
    sc.seccomp_release(ctx)
    try: socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    except OSError as e:
        if e.errno != errno.EPERM: raise
    else: raise ValueError()
    sys.path.append(sys.argv[2])
import numpy as np, onnxruntime as rt, tokenizers
if (np.__version__,rt.__version__,tokenizers.__version__) != ("2.5.5","1.32.0","0.23.3"): raise ValueError()
rt.disable_telemetry_events()
tok = tokenizers.Tokenizer.from_buffer(load("tokenizer.json",10<<20,"2c3387be76557bd40970cec13153b3bbf80407865484b209e655e5e4729076b8"))
tok.enable_truncation(max_length=64)
tok.enable_padding(pad_id=1,pad_token="<pad>")
opts = rt.SessionOptions()
opts.intra_op_num_threads = opts.inter_op_num_threads = 1
session = rt.InferenceSession(load("model.onnx",120<<20,"98a01d88b7de996cdea58c32ca71208c09968d143798814b2ea09d3439dc334f"),opts,providers=["CPUExecutionProvider"])

second = tokenizers.Tokenizer.from_buffer(load("static.json",10<<20,"11aaf894a4ccf3d95e8830e27c0f8152791fbbff2b988e29a265580b86edd216"))
second.enable_truncation(max_length=64)
blob=load("model_int8.onnx",120<<20,"9eaf678438a0c2669e7388e90fd8ef25c3138dd3155cb0d62fd8114760405a3a")
table=np.frombuffer(blob,dtype=np.uint8,count=105879*1024,offset=3826).reshape(105879,1024)
scale=np.frombuffer(blob,dtype='<f4',count=1,offset=3714)[0]

def encode(x):
    ids=second.encode(x,add_special_tokens=False).ids
    if not 1 <= len(ids) <= 64 or min(ids)<0 or max(ids)>=len(table): raise ValueError()
    return ((table[ids].astype(np.float32)-131)*scale).mean(axis=0)
def compact(v):
    v=np.asarray(v,dtype=np.float32)
    if not np.all(np.isfinite(v)) or not np.abs(v).max(): raise ValueError()
    return np.rint(v*127/np.abs(v).max()).astype(np.int8).tolist()
def infer(texts):
    result = []
    # Do not share dynamic quantization ranges across inputs.
    for text in texts:
        name,sep,folder=text.partition(chr(0))
        if sep: text=(name+" "+folder).strip()
        rows = [tok.encode(text)]
        mask = np.array([r.attention_mask for r in rows],dtype=np.int64)
        inputs = dict(input_ids=np.array([r.ids for r in rows],dtype=np.int64),attention_mask=mask,token_type_ids=np.zeros_like(mask))
        hidden = session.run(["last_hidden_state"],inputs)[0]
        pooled = (hidden*mask[:,:,None]).sum(axis=1)/mask.sum(axis=1,keepdims=True)
        a=pooled[0]/np.linalg.norm(pooled[0])
        b=encode(name)
        b=b/np.linalg.norm(b)
        result.append(compact(a)+compact(b) if sep else a.tolist()+b.tolist())
    return result
if len(sys.argv) == 4:
    # Preserve cumulative CPU hard limit; retire early with headroom.
    import time
    def respond(seq, line):
        result = infer(json.loads(line))
        retire = time.process_time() >= 2.8 or seq >= 31
        print(json.dumps([seq, retire, result], allow_nan=False,separators=(",",":")), flush=True)
        return retire
    for seq in range(32):
        if respond(seq, sys.stdin.buffer.readline()): break
else:
    json.dump(infer(json.load(sys.stdin.buffer)),sys.stdout,allow_nan=False,separators=(",",":"))
`;

type Scope = { lifetime: AbortSignal };
let busy = false;
let idle: { scope: Scope; key: string; run: Embed; stop: () => void } | undefined;

export function hasIdleSemanticWorker(scope: Scope) {
  return !busy && idle?.scope === scope && !scope.lifetime.aborted;
}

export function discardSemanticWorker(scope: Scope) {
  if (idle?.scope === scope) idle.stop();
}

function valid(rows: unknown, count: number): rows is number[][] {
  return Array.isArray(rows) && rows.length === count &&
    rows.every(row => Array.isArray(row) && row.length === 1408 && row.every(Number.isFinite));
}

export async function embedLocal(texts: string[], signal: AbortSignal,
  python = process.env.MS_GRAPH_SEMANTIC_PYTHON, directory = process.env.MS_GRAPH_SEMANTIC_MODEL,
  packages?: string, scope?: Scope): Promise<number[][]> {
  const unavailable = Error("semantic_unavailable");
  if ((scope && (!packages || scope.lifetime.aborted)) || busy || signal.aborted || !python || !directory || !isAbsolute(python) || !isAbsolute(directory) ||
      !texts.length || texts.length > workerRows || texts.some(t => !t || t.length > 512)) throw unavailable;
  busy = true;
  try {
    const key = JSON.stringify([python, directory, packages]);
    if (idle && idle.scope === scope && idle.key === key) return await idle.run(texts, signal);
    idle?.stop();
    return await startWorker(python, directory, packages, scope, key)(texts, signal);
  } finally { busy = false; }
}

function startWorker(python: string, directory: string, packages: string | undefined,
  scope: Scope | undefined, key: string): Embed {
  const args = packages ? ["-IBS", "-c", worker, directory, packages] : ["-IB", "-c", worker, directory];
  if (scope) args.push("stream");
  const child = spawn(python, args, {
    cwd: "/", stdio: ["pipe", "pipe", "ignore"],
    env: { OPENBLAS_NUM_THREADS: "1", OMP_NUM_THREADS: "1", TOKENIZERS_PARALLELISM: "false" },
  });
  let seq = 0, output = "", stopped = false;
  let timer: NodeJS.Timeout;
  let pending: { count: number; signal: AbortSignal; finish: (rows?: number[][]) => void } | undefined;
  function finish(rows?: number[][]) {
    clearTimeout(timer);
    pending?.signal.removeEventListener("abort", stop);
    pending?.finish(rows);
    pending = undefined;
    output = "";
  }
  function stop() {
    if (stopped) return;
    stopped = true;
    if (idle?.run === run) idle = undefined;
    scope?.lifetime.removeEventListener("abort", stop);
    finish();
    child.kill("SIGKILL");
  }
  const run: Embed = (texts, signal) => new Promise((resolve, reject) => {
    idle = undefined;
    clearTimeout(timer);
    pending = { count: texts.length, signal,
      finish: rows => rows ? resolve(rows) : reject(Error("semantic_unavailable")) };
    timer = setTimeout(stop, 5000);
    signal.addEventListener("abort", stop, { once: true });
    try {
      if (scope) child.stdin.write(JSON.stringify(texts) + "\n");
      else child.stdin.end(JSON.stringify(texts));
    } catch { stop(); }
  });
  scope?.lifetime.addEventListener("abort", stop, { once: true });
  child.on("error", stop);
  child.stdin.on("error", stop);
  child.stdout.on("error", stop);
  child.stdout.on("data", chunk => {
    if (!pending || output.length + chunk.length > 1024 * 1024) return stop();
    output += chunk;
    if (!scope || !output.includes("\n")) return;
    try {
      const frame = JSON.parse(output);
      if (output.indexOf("\n") !== output.length - 1 || !Array.isArray(frame) || frame.length !== 3 ||
          frame[0] !== seq++ || typeof frame[1] !== "boolean" || !valid(frame[2], pending.count)) return stop();
      finish(frame[2]);
      if (frame[1]) return stop();
      idle = { scope, key, run, stop };
      timer = setTimeout(stop, 10000);
    } catch { stop(); }
  });
  child.on("close", code => {
    if (!scope && pending && code === 0) {
      try {
        const rows = JSON.parse(output);
        if (valid(rows, pending.count)) finish(rows);
      } catch { /* Never disclose child errors or output. */ }
    }
    stop();
  });
  return run;
}

function title(path: string) {
  const parts = path.split("/");
  const name = parts.pop()!.replace(/\.[^.]+$/, "");
  const clean = (value: string) => value.replace(/[_.-]+/g, " ").trim();
  const base = clean(name).slice(0,511).replace(/[\uD800-\uDBFF]$/, "");
  const folders = clean(parts.reverse().join(" ")).slice(0,511-base.length).replace(/[\uD800-\uDBFF]$/, "");
  if (!base || base.includes("\0") || folders.includes("\0")) throw Error("semantic_unavailable");
  return base + "\0" + folders;
}

export type DocumentCache = {
  current(): boolean;
  read(): Map<number, Int8Array>;
  write(rows: Map<number, Int8Array>): boolean;
};

function normalized(row: number[]) {
  if(row.length!==1408 || !row.every(x=>Number.isInteger(x)&&Math.abs(x)<=127)) throw Error();
  if (!row.slice(0,384).some(Boolean) || !row.slice(384).some(Boolean)) throw Error("semantic_unavailable");
  return Int8Array.from(row);
}
function paired(row:Int8Array,q:number[]){
  const bytes = row;
  let a=0,b=0,c=0,d=0;
  for(let i=0;i<384;i++){const x=bytes[i];a+=x*q[i];b+=x*x;}
  for(let i=384;i<1408;i++){const x=bytes[i];c+=x*q[i];d+=x*x;}
  return .5*(a/Math.sqrt(b)+c/Math.sqrt(d));
}

export async function hybridRank(query: string, candidates: Hit[], signal: AbortSignal,
  embed: Embed = embedLocal, cache?: DocumentCache) {
  const lexical = candidates.filter(hit => Number.isFinite(hit.score));
  const fallback = { hits: lexical as DiscoveryHit[], available: false };
  if (query.includes("\0") || !candidates.length || candidates.length > maxSemanticFiles || signal.aborted) return fallback;
  try {
    const vectors = cache?.read() ?? new Map<number, Int8Array>();
    const missing = candidates.flatMap((_, i) => vectors.has(i) ? [] : [i]);
    // Do not write document rows in query-dependent lexical rank order.
    missing.sort((a, b) => candidates[a].key < candidates[b].key ? -1 : candidates[a].key > candidates[b].key ? 1 : 0);
    const deadline = AbortSignal.any([signal, AbortSignal.timeout(12_000)]);
    const budget = cache ? 12 * workerRows : missing.length;
    for (let start = 0; start < missing.length && start < budget; start += workerRows) {
      deadline.throwIfAborted();
      const indices = missing.slice(start, start + workerRows);
      const rows = await embed(indices.map(i => title(candidates[i].path)), deadline);
      deadline.throwIfAborted();
      if (rows.length !== indices.length) return fallback;
      const batch = new Map(indices.map((i, j) => [i, normalized(rows[j])] as const));
      if (cache && !cache.write(batch)) return fallback;
      for (const [i, vector] of batch) vectors.set(i, vector);
    }
    if (vectors.size !== candidates.length) return fallback;
    deadline.throwIfAborted();
    const result = await embed([query], deadline);
    deadline.throwIfAborted();
    if (result.length !== 1 || (cache && !cache.current())) return fallback;
    const q=result[0];
    if(q.length!==1408 || !q.every(Number.isFinite) || [q.slice(0,384),q.slice(384)].some(v=>Math.abs(v.reduce((a,x)=>a+x*x,0)-1)>.001)) return fallback;
    const numbers = digits(query);
    const bonus = dictionaryBonus(query);
    const fused: { hit: DiscoveryHit; value: number }[] = [];
    for (const [i, hit] of candidates.entries()) {
      const row = vectors.get(i)!;
      // Preserve the same accumulation order without a callback per component.
      const similarity=paired(row,q);
      if(!Number.isFinite(similarity))return fallback;
      const literal=Number.isFinite(hit.score);
      const mismatch=!literal && numbers!==digits(stem(hit.item.name));
      const value=similarity+bonus(hit.item.name)+(literal?2/(2+hit.score):0)-(mismatch?.15:0);
      if(!literal && value<.20)continue;
      fused.push({hit:literal?hit:{...hit,semantic:true},value});
    }
    // Stable sort retains lexical score/path/physical-key ties.
    fused.sort((a, b) => Math.min(a.hit.score, 2) - Math.min(b.hit.score, 2) || b.value - a.value);
    return { hits: fused.map(row => row.hit), available: true };
  } catch { return fallback; }
}
