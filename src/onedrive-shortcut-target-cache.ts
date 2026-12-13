import { createHash, randomUUID } from "node:crypto";
import { link, mkdir, open, unlink, writeFile } from "node:fs/promises";
import { constants } from "node:fs";
import { join } from "node:path";

export function shortcutCacheFile(stateDir: string, scope: readonly string[]) {
  return join(stateDir, "onedrive-shortcut-targets-v1", createHash("sha256").update(JSON.stringify(scope)).digest("hex"));
}

export async function shortcutTargetKnown(file: string, identity: string) {
  const expected = createHash("sha256").update(identity).digest("hex");
  let handle;
  try {
    handle = await open(file, constants.O_RDONLY | constants.O_NOFOLLOW | constants.O_NONBLOCK);
    if (!(await handle.stat()).isFile()) throw Error("shortcut_target_cache_unavailable");
    const buffer = Buffer.alloc(65);
    const { bytesRead } = await handle.read(buffer);
    if (bytesRead !== 64 || buffer.subarray(0, 64).toString() !== expected)
      throw Error("shortcut_target_changed");
    return true;
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === "ENOENT") return false;
    if ((error as Error).message === "shortcut_target_changed") throw error;
    throw Error("shortcut_target_cache_unavailable");
  } finally { await handle?.close(); }
}

export async function rememberShortcutTarget(file: string, identity: string) {
  if (await shortcutTargetKnown(file, identity)) return;
  const temp = file + "." + randomUUID();
  await mkdir(join(file, ".."), { recursive: true, mode: 0o700 });
  await writeFile(temp, createHash("sha256").update(identity).digest("hex"), { mode: 0o600, flag: "wx" });
  try {
    try { await link(temp, file); }
    catch (error) { if ((error as NodeJS.ErrnoException).code !== "EEXIST") throw error; }
    if (!await shortcutTargetKnown(file, identity)) throw Error("shortcut_target_cache_unavailable");
  } finally { await unlink(temp).catch(() => undefined); }
}
