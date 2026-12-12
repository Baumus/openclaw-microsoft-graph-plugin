// Packaged or operator-installed executable. Never imported or spawned by the Gateway.
import { spawn, execFile } from "node:child_process";
import { createHash, randomUUID } from "node:crypto";
import { connect } from "node:net";
import { userInfo } from "node:os";
import { lstat } from "node:fs/promises";
import { pathToFileURL } from "node:url";
import { promisify } from "node:util";

const hash = (data) => createHash("sha256").update(data).digest("hex");
const binary = "/usr/bin/podman";
const MiB = 1024 ** 2;
const error = () => new Error("document_runtime_failed");
function check(value) {
  if (!value) throw error();
}

function environment() {
  const { uid, homedir } = userInfo();
  check(uid > 0 && process.platform === "linux");
  return { PATH: "/usr/bin:/bin", HOME: homedir, XDG_RUNTIME_DIR: "/run/user/" + uid };
}

async function container(image, mode, body, signal) {
  signal.throwIfAborted();
  const env = environment();
  const name = "graph-document-" + randomUUID();
  const args = [
    "run",
    "--pull=never",
    "--rm",
    "-i",
    "--name",
    name,
    "--network=none",
    "--no-hosts",
    "--http-proxy=false",
    "--read-only",
    "--read-only-tmpfs=false",
    "--image-volume=ignore",
    "--tmpfs",
    "/tmp:rw,noexec,nosuid,nodev,size=256m,mode=1777",
    "--user",
    "1000:1000",
    "--cap-drop=ALL",
    "--security-opt=no-new-privileges",
    "--pids-limit=96",
    "--cpus=1",
    "--memory=1g",
    "--memory-swap=1g",
    "--ulimit",
    "fsize=33554432:33554432",
    "--ulimit",
    "core=0:0",
    "--timeout=60",
    "--stop-timeout=1",
    "--log-driver=none",
    "--env",
    "HOME=/tmp",
    "--env",
    "OPENBLAS_NUM_THREADS=1",
    "--entrypoint",
    "/usr/bin/python3",
    image,
    "-I",
    "/opt/graph/run.py",
    mode,
  ];
  const child = spawn(binary, args, { env, cwd: "/", stdio: ["pipe", "pipe", "ignore"] });
  const chunks = [];
  let length = 0,
    failed = false;
  function cancel() {
    failed = true;
    child.kill("SIGKILL");
  }
  signal.addEventListener("abort", cancel, { once: true });
  const timer = setTimeout(cancel, 70000);
  try {
    const status = new Promise((resolve, reject) => {
      child.on("error", () => reject(error()));
      child.on("close", resolve);
    });
    child.stdout.on("data", (chunk) => {
      length += chunk.length;
      if (length > (mode === "run" ? 33 * MiB : 4096)) cancel();
      else chunks.push(chunk);
    });
    child.stdout.on("error", cancel);
    child.stdin.on("error", cancel);
    child.stdin.end(JSON.stringify(body));
    const code = await status;
    check(!failed && code === 0);
    signal.throwIfAborted();
    try {
      return JSON.parse(Buffer.concat(chunks).toString());
    } catch {
      throw error();
    }
  } finally {
    clearTimeout(timer);
    signal.removeEventListener("abort", cancel);
    // --timeout and --rm also bound the container if the launcher itself dies.
    if (failed || child.exitCode !== 0) {
      await promisify(execFile)(binary, ["rm", "--force", "--ignore", name], {
        env,
        cwd: "/",
        timeout: 10000,
      }).catch(() => {
        throw error();
      });
    }
  }
}

function inspect(files, count) {
  check(Array.isArray(files) && files.length === count);
  let bytes = 0;
  return files.map((value) => {
    check(typeof value === "string" && value.length <= 22 * MiB);
    const data = Buffer.from(value, "base64");
    bytes += data.length;
    check(
      data.length > 0 &&
        data.length <= 16 * MiB &&
        bytes <= 24 * MiB &&
        data.toString("base64") === value,
    );
    return hash(data);
  });
}

export async function runJob(image, job, signal = new AbortController().signal) {
  signal.throwIfAborted();
  check(typeof image === "string" && /^[a-f0-9]{64}$/.test(image));
  const { inputs, outputs, code } = job;
  check(typeof code === "string" && Buffer.byteLength(code) <= 32768);
  check(
    Array.isArray(inputs) && inputs.length <= 12 && Array.isArray(outputs) && outputs.length <= 8,
  );
  for (const list of [inputs, outputs]) {
    check(list.every((f) => /^[A-Za-z0-9][A-Za-z0-9_-]{0,62}\.[a-z0-9]{1,6}$/.test(f.name)));
    check(new Set(list.map((f) => f.name)).size === list.length);
  }
  inspect(
    inputs.map((f) => f.data),
    inputs.length,
  );
  const { files, result } = await container(image, "run", { inputs, outputs, code }, signal);
  check(
    Buffer.byteLength(
      JSON.stringify(result, (_, value) => {
        if (typeof value === "number")
          check(
            Number.isFinite(value) && (!Number.isInteger(value) || Number.isSafeInteger(value)),
          );
        return value;
      }),
    ) <= 16384,
  );
  const digests = inspect(files, outputs.length);
  if (files.length) {
    // Never let the agent's interpreter attest to its own output.
    const receipt = await container(image, "validate", { inputs, outputs, files }, signal).catch(() => {
      throw Object.assign(error(), { validationFailed: true });
    });
    check(receipt.ok === true && JSON.stringify(receipt.sha256) === JSON.stringify(digests));
  }
  signal.throwIfAborted();
  return { files, result };
}

async function main(id) {
  const [major, minor] = process.versions.node.split(".").map(Number);
  check(major > 26 || (major === 26 && minor >= 1));
  check(process.argv.length === 3 && /^[0-9a-f]{64}$/.test(id));
  const dir = environment().XDG_RUNTIME_DIR;
  const st = await lstat(dir);
  check(st.isDirectory() && st.uid === process.getuid() && !(st.mode & 0o077));
  const socket = connect({ path: dir + "/graph-" + hash(id), allowHalfOpen: true });
  socket.write(Buffer.from(id, "hex"));
  const abort = new AbortController();
  const stop = () => {
    abort.abort();
    socket.destroy();
  };
  process.once("SIGTERM", stop);
  process.once("SIGINT", stop);
  socket.on("error", stop);
  socket.on("close", stop);
  socket.on("end", stop);
  socket.setTimeout(155000, stop);
  try {
    const chunks = [];
    let n = 0;
    for await (const chunk of socket.iterator({ destroyOnReturn: false })) {
      n += chunk.length;
      check(n <= 33 * MiB);
      chunks.push(chunk);
      if (chunk.at(-1) === 10) break;
    }
    const payload = Buffer.concat(chunks);
    check(hash(payload) === id);
    const { image, job } = JSON.parse(payload.toString());
    const reply = await runJob(image, job, abort.signal).catch((err) => {
      if (!err.validationFailed || abort.signal.aborted) throw err;
      process.exitCode = 1;
      return { validationFailed: true };
    });
    await new Promise((resolve, reject) => {
      socket.once("error", reject);
      socket.end(JSON.stringify(reply), resolve);
    });
  } catch {
    stop();
    throw error();
  }
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  main(process.argv[2]).catch(() => {
    console.error("Document job failed or expired");
    process.exitCode = 1;
  });
}
