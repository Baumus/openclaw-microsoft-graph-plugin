import { createHash, randomBytes } from "node:crypto";
import { closeSync, constants, fstatSync, lstatSync, mkdirSync, openSync, readSync, realpathSync,
  rmdirSync, unlinkSync, writeFileSync } from "node:fs";
import { isAbsolute, join } from "node:path";
import { manageOneDriveCatalog } from "./onedrive-catalog.js";
import { tpmCredential } from "./onedrive-search-tpm.js";

type Scope = { stateDir: string; account: string; root: string; agent: string };
type Result = { status: "enabled"; protection: "system-bound" | "private-key" }
  | { status: "disabled" | "unavailable" };

function check(condition: unknown): asserts condition {
  if (!condition) throw Error("storage_unavailable");
}

const stat = (path: string) => lstatSync(path, { throwIfNoEntry: false });
function privateDirectory(path: string) {
  const info = lstatSync(path);
  check(info.isDirectory() && info.uid === process.getuid?.() &&
    (info.mode & 0o7777) === 0o700 && realpathSync(path) === path);
}

function paths({ stateDir, account, root, agent }: Scope) {
  check(isAbsolute(stateDir) && [account, root, agent].every(v => typeof v === "string" && v.trim()));
  privateDirectory(stateDir);
  const id = createHash("sha256").update(JSON.stringify([account, root, agent])).digest("hex");
  const directory = join(stateDir, "onedrive-catalog-" + id);
  return { id, directory, raw: directory + ".key", wrapped: directory + ".tpm2",
    feed: directory + ".subtree-v1", pin: join(directory, "protection") };
}

export function protectedBytes(path: string, max: number) {
  const stat = lstatSync(path);
  if (!process.getuid || !stat.isFile() || stat.nlink !== 1 || stat.uid !== process.getuid() ||
      !stat.size || stat.size > max || (stat.mode & 0o7777) !== 0o600) return;
  const fd = openSync(path, constants.O_RDONLY | constants.O_NOFOLLOW | constants.O_NONBLOCK);
  try {
    const bytes = Buffer.alloc(stat.size);
    if (readSync(fd, bytes, 0, bytes.length, 0) !== bytes.length) return;
    const opened = fstatSync(fd);
    if (opened.dev === stat.dev && opened.ino === stat.ino && opened.ctimeMs === stat.ctimeMs) return bytes;
  } finally { closeSync(fd); }
}

// A pin inside the data directory survives a restore without the sibling key.
// Unpinned raw keys are the original installed format. Never try both modes.
function material(scope: Scope) {
  const { directory, raw, wrapped, pin, id } = paths(scope);
  privateDirectory(directory);
  const system = !!stat(pin);
  if (system) check(protectedBytes(pin, 5)?.equals(Buffer.from("tpm2")));
  check(!stat(system ? raw : wrapped));
  const bytes = protectedBytes(system ? wrapped : raw, system ? 16384 : 32);
  check(bytes && (system ? bytes.length > 32 : bytes.length === 32));
  return { directory, id, bytes, system };
}

export function installedStorage(scope: Scope) {
  const { directory, id, bytes, system } = material(scope);
  const key = system ? tpmCredential("decrypt", id, bytes) : bytes;
  check(key?.length === 32);
  return { directory, key, system, current() {
    // Re-open protected state on every grant check, but unseal only once per request.
    try {
      const now = material(scope);
      return system === now.system && now.bytes.equals(bytes);
    } catch { return false; }
  } };
}

// Trusted host only. Serialize maintenance per tuple. Never invoked by a search.
export function manageOneDriveSearchStorage(scope: Scope, action: "status" | "enable" | "purge"): Result {
  try {
    const { directory, raw, wrapped, pin, feed, id } = paths(scope);
    const storage = { directory, account: scope.account, root: scope.root };
    const present = !!stat(directory);
    if (present) privateDirectory(directory);
    const siblings = [raw, wrapped, feed];
    if (action === "purge") {
      const files = [...siblings, ...(present ? [pin] : [])].filter(path => stat(path));
      for (const path of files) {
        const info = lstatSync(path);
        check(info.isFile() && info.nlink === 1 && info.uid === process.getuid?.());
      }
      if (present) check(manageOneDriveCatalog(storage, "purge") === "disabled");
      for (const path of files) unlinkSync(path);
      if (present) rmdirSync(directory);
      return { status: "disabled" };
    }
    if (!present) {
      check(!siblings.some(path => stat(path)));
      if (action === "status") return { status: "disabled" };
      check(action === "enable");
      mkdirSync(directory, { mode: 0o700 });
      privateDirectory(directory);
      const key = randomBytes(32);
      const sealed = tpmCredential("encrypt", id, key);
      const options = { flag: "wx", mode: 0o600, flush: true };
      if (sealed && sealed.length > 32 && tpmCredential("decrypt", id, sealed)?.equals(key)) {
        writeFileSync(pin, "tpm2", options);
        writeFileSync(wrapped, sealed, options);
      } else {
        writeFileSync(raw, key, options);
      }
      check(installedStorage(scope).key.equals(key));
      check(manageOneDriveCatalog({ ...storage, key }, "enable") === "enabled");
    }
    const { key, system } = installedStorage(scope);
    check(manageOneDriveCatalog({ ...storage, key }, "status") === "enabled");
    return { status: "enabled", protection: system ? "system-bound" : "private-key" };
  } catch { return { status: "unavailable" }; }
}
