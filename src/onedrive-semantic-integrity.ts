import { createHash } from "node:crypto";
import { lstat, readFile, readdir } from "node:fs/promises";
import { join } from "node:path";

// Bind every importable path, not just expected files. No writable local receipts.
export async function runtimeDigest(root: string, signal: AbortSignal) {
  const hash = createHash("sha256");
  let remaining = 512 << 20, entries = 8000;
  async function visit(name: string) {
    signal.throwIfAborted();
    if (--entries < 0 || name.length > 512) throw Error();
    const path = join(root, name);
    const info = await lstat(path);
    if (info.uid !== process.getuid!()) throw Error();
    if (info.isDirectory()) {
      hash.update(JSON.stringify([name, "dir"]));
      for (const child of (await readdir(path)).sort()) await visit(join(name, child));
    } else {
      if (!info.isFile() || info.nlink !== 1 || (remaining -= info.size) < 0) throw Error();
      hash.update(JSON.stringify([name, info.size]));
      hash.update(await readFile(path, { signal }));
    }
  }
  await visit("");
  return hash.digest("hex");
}
