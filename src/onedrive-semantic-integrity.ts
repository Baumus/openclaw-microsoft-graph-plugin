import { createHash } from "node:crypto";
import { closeSync, constants, fstatSync, lstatSync, openSync, readSync, readdirSync } from "node:fs";
import { join } from "node:path";
import { setImmediate } from "node:timers/promises";

// Bind every importable path, not just expected files. No writable local receipts.
// Bound the buffer and yield between short slices instead of queueing a thread
// pool task for each small file. Only the local, managed runtime is read here.
export async function runtimeDigest(root: string, signal: AbortSignal, lane?: number) {
  const hash = createHash("sha256");
  const buffer = Buffer.alloc(512 * 1024);
  // Partition top-level names only. Unknown names always enter lane 1.
  // Aggregate byte and entry budgets never exceed the serial walk.
  let remaining = (lane === undefined ? 512 : [180, 162, 170][lane]) << 20;
  let entries = lane === undefined ? 8000 : [2, 3500, 4498][lane];
  let until = performance.now() + 4;
  async function checkpoint() {
    signal.throwIfAborted();
    if (performance.now() >= until) {
      await setImmediate(undefined, { signal });
      until = performance.now() + 4;
    }
  }
  async function visit(name: string) {
    await checkpoint();
    if (--entries < 0 || name.length > 512) throw Error();
    const path = join(root, name);
    const info = lstatSync(path);
    if (info.uid !== process.getuid!()) throw Error();
    if (info.isDirectory()) {
      hash.update(JSON.stringify([name, "dir"]));
      const children = readdirSync(path).sort();
      if (children.length > 8000) throw Error();
      for (const child of children) {
        const part = (child === "model_int8.onnx" || child === "model_quantized.onnx") ? 0 : child === "python" ? 2 : 1;
        if (name || lane === undefined || part === lane || (lane === 2 && child === "model_quantized.onnx")) await visit(join(name, child));
      }
    } else {
      const split = lane !== undefined && name === "model_quantized.onnx";
      const boundary = 180 << 20;
      const start = split && lane === 2 ? boundary : 0;
      const end = split && lane === 0 ? boundary : info.size;
      if (split && info.size !== 278647662) throw Error();
      if (!info.isFile() || info.nlink !== 1 || (remaining -= end - start) < 0) throw Error();
      const fd = openSync(path, constants.O_RDONLY | constants.O_NOFOLLOW | constants.O_NONBLOCK);
      try {
        const opened = fstatSync(fd);
        if (opened.dev !== info.dev || opened.ino !== info.ino || opened.size !== info.size ||
            opened.uid !== info.uid || opened.nlink !== 1 || !opened.isFile()) throw Error();
        hash.update(JSON.stringify([name, info.size]));
        if (split) hash.update(JSON.stringify([start,end]));
        for (let left = end - start; left > 0;) {
          await checkpoint();
          const n = readSync(fd, buffer, 0, Math.min(left, buffer.length), end - left);
          if (!n) throw Error();
          hash.update(buffer.subarray(0, n));
          left -= n;
        }
        if (readSync(fd, buffer, 0, 1, info.size)) throw Error();
      } finally { closeSync(fd); }
    }
  }
  await visit("");
  signal.throwIfAborted();
  return hash.digest("hex");
}
