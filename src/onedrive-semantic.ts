import { spawn } from "node:child_process";
import { isAbsolute } from "node:path";
import type { filenameIndex } from "./onedrive-filename-index.js";

export const semanticRevision = "e8f8c211226b894fcb81acc59f3b34ba3efd5f42-pointwise-v2";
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
if len(sys.argv) == 3:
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
texts = json.load(sys.stdin.buffer)
result = []
# Do not share dynamic quantization ranges across inputs.
for text in texts:
    rows = [tok.encode(text)]
    mask = np.array([r.attention_mask for r in rows],dtype=np.int64)
    inputs = dict(input_ids=np.array([r.ids for r in rows],dtype=np.int64),attention_mask=mask,token_type_ids=np.zeros_like(mask))
    hidden = session.run(["last_hidden_state"],inputs)[0]
    pooled = (hidden*mask[:,:,None]).sum(axis=1)/mask.sum(axis=1,keepdims=True)
    result.extend((pooled/np.linalg.norm(pooled,axis=1,keepdims=True)).tolist())
json.dump(result,sys.stdout,allow_nan=False)
`;

let busy = false;
export async function embedLocal(texts: string[], signal: AbortSignal,
  python = process.env.MS_GRAPH_SEMANTIC_PYTHON, directory = process.env.MS_GRAPH_SEMANTIC_MODEL,
  packages?: string): Promise<number[][]> {
  const unavailable = Error("semantic_unavailable");
  if (busy || signal.aborted || !python || !directory || !isAbsolute(python) || !isAbsolute(directory) ||
      !texts.length || texts.length > workerRows || texts.some(t => !t || t.length > 512)) throw unavailable;
  busy = true;
  try {
    return await new Promise<number[][]>((resolve, reject) => {
      const child = spawn(python, packages ? ["-IBS", "-c", worker, directory, packages] : ["-IB", "-c", worker, directory], {
        cwd: "/", stdio: ["pipe", "pipe", "ignore"],
        env: { OPENBLAS_NUM_THREADS: "1", OMP_NUM_THREADS: "1", TOKENIZERS_PARALLELISM: "false" },
      });
      let failed = false, output = "";
      const stop = () => { failed = true; child.kill("SIGKILL"); };
      const timer = setTimeout(stop, 5000);
      signal.addEventListener("abort", stop, { once: true });
      child.on("error", () => { failed = true; });
      child.stdin.on("error", stop);
      child.stdout.on("error", stop);
      child.stdout.on("data", chunk => {
        if (output.length + chunk.length > 1024 * 1024) stop();
        else output += chunk;
      });
      child.on("close", code => {
        clearTimeout(timer);
        signal.removeEventListener("abort", stop);
        if (!failed && code === 0) {
          try {
            const rows = JSON.parse(output);
            if (Array.isArray(rows) && rows.length === texts.length &&
                rows.every(row => Array.isArray(row) && row.length === 384 && row.every(Number.isFinite))) return resolve(rows);
          } catch { /* Never disclose child errors or output. */ }
        }
        reject(unavailable);
      });
      child.stdin.end(JSON.stringify(texts));
    });
  } finally { busy = false; }
}

function title(path: string) {
  const parts = path.split("/");
  const name = parts.pop()!.replace(/\.[^.]+$/, "");
  return [name, ...parts.reverse()].join(" ").replace(/[_.-]+/g, " ").trim().slice(0, 512);
}

export type DocumentCache = {
  current(): boolean;
  read(): Map<number, Float32Array>;
  write(rows: Map<number, Float32Array>): boolean;
};

function normalized(row: number[]) {
  if (row.length !== 384 || !row.every(Number.isFinite) ||
      Math.abs(row.reduce((n, x) => n + x * x, 0) - 1) > 0.001) throw Error("invalid_embedding");
  return Float32Array.from(row);
}

// Cache indices are invocation-local; durable keys bind each specific alias.
// Never score a partially prepared candidate set.
export async function hybridRank(query: string, candidates: Hit[], signal: AbortSignal,
  embed: Embed = embedLocal, cache?: DocumentCache) {
  const lexical = candidates.filter(hit => Number.isFinite(hit.score));
  const fallback = { hits: lexical as DiscoveryHit[], available: false };
  if (!candidates.length || candidates.length > maxSemanticFiles || signal.aborted) return fallback;
  try {
    const vectors = cache?.read() ?? new Map<number, Float32Array>();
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
    const q = normalized(result[0]);
    const fused: { hit: DiscoveryHit; value: number }[] = [];
    for (const [i, hit] of candidates.entries()) {
      const row = vectors.get(i)!;
      const similarity = row.reduce((sum, x, j) => sum + x * q[j], 0);
      if (row.length !== q.length || !Number.isFinite(similarity)) return fallback;
      // Absolute evidence only: removing a sibling cannot reorder two survivors.
      const semantic = similarity >= 0.30 ? similarity : 0;
      const literal = Number.isFinite(hit.score);
      if (!literal && !semantic) continue;
      fused.push({ hit: literal ? hit : { ...hit, semantic: true },
        value: (literal ? 2 / (2 + hit.score) : 0) + semantic });
    }
    // Stable sort retains lexical score/path/physical-key ties.
    fused.sort((a, b) => Math.min(a.hit.score, 2) - Math.min(b.hit.score, 2) || b.value - a.value);
    return { hits: fused.map(row => row.hit), available: true };
  } catch { return fallback; }
}
