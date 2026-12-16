import { createHash } from "node:crypto";
import { closeSync, constants, fstatSync, lstatSync, openSync, readSync, readdirSync } from "node:fs";
import { join } from "node:path";
import { setImmediate } from "node:timers/promises";

// Bind every importable path, not just expected files. No writable local receipts.
// Bound the buffer and yield between short slices instead of queueing a thread
// pool task for each small file. Only the local, managed runtime is read here.
export async function runtimeDigest(root: string, signal: AbortSignal) {
  const hash = createHash("sha256");
  const buffer = Buffer.alloc(512 * 1024);
  let remaining = 512 << 20, entries = 8000;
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
      for (const child of readdirSync(path).sort()) await visit(join(name, child));
    } else {
      if (!info.isFile() || info.nlink !== 1 || (remaining -= info.size) < 0) throw Error();
      const fd = openSync(path, constants.O_RDONLY | constants.O_NOFOLLOW | constants.O_NONBLOCK);
      try {
        const opened = fstatSync(fd);
        if (opened.dev !== info.dev || opened.ino !== info.ino || opened.size !== info.size ||
            opened.uid !== info.uid || opened.nlink !== 1 || !opened.isFile()) throw Error();
        hash.update(JSON.stringify([name, info.size]));
        for (let left = info.size; left > 0;) {
          await checkpoint();
          const n = readSync(fd, buffer, 0, Math.min(left, buffer.length), null);
          if (!n) throw Error();
          hash.update(buffer.subarray(0, n));
          left -= n;
        }
        if (readSync(fd, buffer, 0, 1, null)) throw Error();
      } finally { closeSync(fd); }
    }
  }
  await visit("");
  signal.throwIfAborted();
  return hash.digest("hex");
}
