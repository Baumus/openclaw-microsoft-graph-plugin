import { loadDictionary, makeIndex } from "./onedrive-dictionary.js";
import { preflightDigest } from "./onedrive-integrity-preflight.js";
import { execFile } from "node:child_process";
import { createHash } from "node:crypto";
import { writeFile, lstat, mkdtemp, open, readFile, rename, rm } from "node:fs/promises";
import { dirname, join, resolve } from "node:path";
import { promisify } from "node:util";
import { runtimeDigest } from "./onedrive-semantic-integrity.js";
import { artifacts } from "./onedrive-semantic-release.js";
import { discardSemanticWorker, hasIdleSemanticWorker, embedLocal } from "./onedrive-semantic.js";

const interpreter = "python/bin/python3.12";
const pythonHash = "5ff15141db8d01de88f025dbc6679e20c0676a5851bcc8a09aec25ae9959d00e";
const release = "aae8e21d3037b17c7d8ac143a2ff4108e0b10d6bbc97f9ae0a7fd1966816a2af";
// SHA-256 of ordered lowercase model, remainder and Python tree digests.
const parallelRelease = "e7e73200f818199c402bb5c5472fddb7898c3980ec09ee68f5580bd58d7a4c86";
const run = promisify(execFile);

// The caller supplies a dedicated, existing 0700 directory, never agent input.
// The service uid, root and OS libraries are trusted. A sticky root-owned
// temporary parent cannot replace an existing uid-owned directory.
async function destination(root: string) {
  if (resolve(root) !== root || root === "/") throw Error();
  for (let path = root; path !== "/"; path = dirname(path)) {
    const s = await lstat(path);
    const own = s.uid === process.getuid!();
    if (!s.isDirectory() || (path === root ? !own || (s.mode & 0o777) !== 0o700 :
      (!own && s.uid !== 0) || ((s.mode & 0o022) && !(s.uid === 0 && (s.mode & 0o1000))))) throw Error();
  }
  return join(root, "semantic-" + release);
}

async function supported() {
  return process.platform === "linux" && process.arch === "x64" &&
    /\bavx2\b/.test(await readFile("/proc/cpuinfo", "utf8"));
}

async function download(stage: string, [name, source, digest, mib]: typeof artifacts[number], signal: AbortSignal) {
  let url = new URL(source);
  for (let hop = 0; hop <= 3; hop++) {
    const response = await fetch(url, { signal, redirect: "manual", credentials: "omit", referrerPolicy: "no-referrer" });
    if (response.status !== 200 || !response.body) {
      await response.body?.cancel();
      const next = response.headers.get("location");
      if (!next || ![301, 302, 303, 307, 308].includes(response.status)) throw Error();
      const target = new URL(next, url);
      if (target.protocol !== "https:" || target.port || target.username || target.password ||
          !(target.origin === url.origin ||
            (url.hostname === "github.com" && target.hostname === "release-assets.githubusercontent.com") ||
            (url.hostname === "huggingface.co" && target.hostname.endsWith(".cdn.hf.co")))) throw Error();
      url = target;
      continue;
    }
    const file = await open(join(stage, name), "wx", 0o600);
    const hash = createHash("sha256");
    let left = mib << 20;
    try {
      for await (const chunk of response.body) {
        if ((left -= chunk.length) < 0) throw Error();
        hash.update(chunk);
        await file.writeFile(chunk);
      }
      if (hash.digest("hex") !== digest) throw Error();
      return;
    } finally { await file.close(); }
  }
  throw Error();
}

async function unpack(stage: string, dir: string, signal: AbortSignal) {
  const options = { cwd: dir, env: { PATH: "/usr/bin:/bin" }, timeout: 30000, signal };
  await run("/usr/bin/tar", ["-xzf", join(stage, "python.tar.gz"), "--no-same-owner", "--no-same-permissions",
    "--exclude=python/lib/python3.12/site-packages", "python/bin/python3.12", "python/lib/libpython3.12.so.1.0",
    "python/lib/python3.12"], options);
  if (await runtimeDigest(dir, signal) !== pythonHash) throw Error();
  const wheels = artifacts.map(([name]) => name).filter(n => n.endsWith(".whl"));
  await run(join(dir, interpreter), ["-IBS", "-c",
    'import sys,zipfile; [zipfile.ZipFile(w).extractall("packages") for w in sys.argv[1:]]',
    ...wheels.map(n => join(stage, n))], options);
  for (const [name] of artifacts) {
    if (name === "ding.deb") {
      const index = await makeIndex(await readFile(join(stage,name)),signal);
      await writeFile(join(dir,"terms.txt"),index,{flag:"wx",mode:0o600,signal});
      continue;
    }
    if (!name.endsWith(".whl") && name !== "python.tar.gz") await rename(join(stage, name), join(dir, name));
  }
}

async function verifiedEmbed(dir: string, texts: string[], signal: AbortSignal, scope?: { lifetime: AbortSignal }, current?: () => boolean) {
  if (await runtimeDigest(dir, signal) !== release) throw Error();
  await loadDictionary(dir,signal);
  if (signal.aborted || (current && !current())) throw Error();
  return embedLocal(texts, signal, join(dir, interpreter), dir, join(dir, "packages"), scope);
}

// Search path: no downloads, no fallback to environment-provided interpreters.
// Retain one factory result per authorized scope; abort lifetime on revocation
// or shutdown. Without an explicit lifetime, preserve one-shot behavior.
type CheckedEmbed = (texts: string[], signal: AbortSignal, current?: () => boolean) => Promise<number[][]>;
type ManagedEmbed = CheckedEmbed & { prepare?: (signal: AbortSignal, authorized: () => boolean) => CheckedEmbed | undefined };
export function managedSemanticEmbed(root: string, lifetime?: AbortSignal): ManagedEmbed {
  const scope = lifetime && { lifetime };
  const infer: ManagedEmbed = async (texts, signal, current) => {
    try {
      const request = lifetime ? AbortSignal.any([signal, lifetime]) : signal;
      if (await supported()) return await verifiedEmbed(await destination(root), texts, request, scope, current);
    } catch { /* No local paths, worker output or network diagnostics. */ }
    if (scope) discardSemanticWorker(scope);
    throw Error("semantic_unavailable");
  };
  // Only overlap local hashing for an already resident worker. No input,
  // inference, spawn or reusable digest is produced during preflight.
  if (scope) infer.prepare = (signal, authorized) => {
    if (!hasIdleSemanticWorker(scope)) return;
    const check = AbortSignal.any([signal, scope.lifetime]);
    const proof = (async () => {
      if (!await supported()) return;
      const dir = await destination(root);
      if (await preflightDigest(dir, check) === parallelRelease) return dir;
    })().catch(() => undefined);
    let used = false;
    return async (texts, deadline, current) => {
      const valid = () => !check.aborted && authorized() && (!current || current());
      if (used) return infer(texts, deadline, valid);
      used = true;
      const dir = await proof;
      if (!dir || deadline.aborted || !valid()) {
        discardSemanticWorker(scope);
        throw Error("semantic_unavailable");
      }
      // No await between idle check and dispatch. A retired worker must
      // go through normal just-in-time verification before any new spawn.
      if (!hasIdleSemanticWorker(scope)) return infer(texts, deadline, valid);
      return embedLocal(texts, AbortSignal.any([check, deadline]), join(dir, interpreter), dir, join(dir, "packages"), scope);
    };
  };
  return infer;
}

type Setup = { ready: true; reused: boolean } |
  { ready: false; reason: "disabled" | "unsupported_host" | "unsafe_storage" | "download_failed" | "verification_failed" };

// Setup only: call from the authorized enable action, never startup or search.
export async function provisionSemanticRuntime(root: string, enable: boolean,
  signal = AbortSignal.timeout(180000)): Promise<Setup> {
  if (enable !== true) return { ready: false, reason: "disabled" };
  let stage: string | undefined;
  let reason: Extract<Setup, { ready: false }>["reason"] = "unsupported_host";
  try {
    if (!await supported()) return { ready: false, reason };
    reason = "unsafe_storage";
    const target = await destination(root);
    const exists = await lstat(target).catch(e => {
      if (e.code !== "ENOENT") throw e;
      return null;
    });
    let dir = target;
    if (!exists) {
      stage = await mkdtemp(join(root, ".install-"));
      dir = await mkdtemp(join(stage, "payload-"));
      reason = "download_failed";
      const deadline = AbortSignal.any([signal, AbortSignal.timeout(180000)]);
      for (const artifact of artifacts) await download(stage, artifact, deadline);
      reason = "verification_failed";
      await unpack(stage, dir, deadline);
    }
    reason = "verification_failed";
    await verifiedEmbed(dir, ["synthetic readiness check"], signal);
    signal.throwIfAborted();
    if (!exists) {
      const reused = await publishRuntime(dir, target, signal, verifiedEmbed);
      return { ready: true, reused };
    }
    return { ready: true, reused: !!exists };
  } catch { return { ready: false, reason }; }
  finally { if (stage) await rm(stage, { recursive: true, force: true }).catch(() => {}); }
}

// Another scope (possibly in another process) may have published first.
// Never accept its bytes based solely on a directory collision.
export async function publishRuntime(dir: string, target: string, signal: AbortSignal,
  verify: typeof verifiedEmbed): Promise<boolean> {
  signal.throwIfAborted();
  try {
    await rename(dir, target);
    return false;
  } catch (error) {
    const code = (error as NodeJS.ErrnoException).code;
    if (code !== "ENOTEMPTY" && code !== "EEXIST") throw error;
    signal.throwIfAborted();
    await verify(target, ["synthetic readiness check"], signal);
    signal.throwIfAborted();
    return true;
  }
}
