import { constants } from "node:fs";
import { lstat, open } from "node:fs/promises";
import { join } from "node:path";

export async function openOutlookAssignmentRuntimeFiles(stateDir: string, signal: AbortSignal) {
  const parent = join(stateDir, "plugin-data", "microsoft-graph", "assignments");
  const directory = await lstat(parent);
  if (!directory.isDirectory() || (directory.mode & 0o077)) throw Error("unsafe_assignment_runtime_directory");
  const read = async (name: string) => {
    signal.throwIfAborted();
    const file = await open(join(parent, name), constants.O_RDONLY | constants.O_NOFOLLOW);
    try {
      const stat = await file.stat();
      if (!stat.isFile() || stat.nlink !== 1 || (stat.mode & 0o077) || stat.size > 64_000) throw Error("unsafe_assignment_runtime_file");
      return await file.readFile("utf8");
    } finally { await file.close(); }
  };
  const [cert, key, ca, rawPins] = await Promise.all([read("server.pem"), read("server.key"), read("client-ca.pem"), read("client-pins.txt")]);
  const pins = rawPins.trim().split(/\s+/);
  if (pins.length > 8 || pins.some(pin => !/^(?:[\da-f]{2}:){31}[\da-f]{2}$/i.test(pin))) throw Error("invalid_assignment_mcp_pins");
  const path = join(parent, "assignments.sqlite");
  const stat = await lstat(path);
  if (!stat.isFile() || stat.nlink !== 1 || (stat.mode & 0o077)) throw Error("unsafe_assignment_runtime_db");
  const { DatabaseSync } = await import("node:sqlite");
  signal.throwIfAborted();
  const db = new DatabaseSync(path);
  return { tls: { cert, key, ca }, pins: () => pins, db, dispose: () => db.close() };
}
