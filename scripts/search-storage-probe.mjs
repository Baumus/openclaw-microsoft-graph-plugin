// Synthetic only. A negative control for #246, not a production preflight.
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { mkdtempSync, mkdirSync, readFileSync, rmSync, writeFileSync, existsSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { randomBytes, createHash } from "node:crypto";
import { manageOneDriveSearchStorage, manageOneDriveCatalog, replaceOneDriveCatalog, readOneDriveCatalog } from "../dist/index.js";

const root = mkdtempSync(join(tmpdir(), "catalog-probe-"));
try {
  // Seed the original private-key layout without probing a real TPM.
  const source = join(root, "source");
  const account = "example", label = "Documents", agent = "reader";
  const name = "onedrive-catalog-" + createHash("sha256").update(JSON.stringify([account, label, agent])).digest("hex");
  const keyName = name + ".key";
  const scope = { account, root: label, agent, principal: "fixture", policyRevision: "p1",
    bindingRevision: "b1", sessionGrant: "session", authorized: () => true };
  const directory = join(source, name);
  mkdirSync(directory, { recursive: true, mode: 0o700 });
  const key = randomBytes(32);
  writeFileSync(join(source, keyName), key, { mode: 0o600 });
  const snapshot = { items: [], targets: [{ identity: { drive: "drive", item: "item" },
    observedAt: 1, coverage: "partial", checkpoint: "synthetic-marker" }] };
  assert.equal(manageOneDriveCatalog({ ...scope, directory, key }, "enable"), "enabled");
  assert.equal(replaceOneDriveCatalog({ ...scope, directory, key }, snapshot), true);
  // Sidecar controls are synthetic sentinels, not active SQLite files.
  const controls = ["index.sqlite-wal", "index.sqlite-shm", "index.sqlite-journal", "staging.tmp"];
  for (const file of controls) writeFileSync(join(directory, file), "control", { mode: 0o600 });
  writeFileSync(join(source, "control"), "control");
  for (const kind of ["backup", "sync"]) {
    for (const mode of ["excluded", "no-key", "both"]) {
      const copy = join(root, kind + mode);
      const restored = copy + "-restore";
      mkdirSync(restored, { mode: 0o700 });
      const filters = mode === "both" ? [] : ["--exclude=" + keyName];
      if (mode === "excluded") filters.push("--exclude=" + name);
      if (kind === "backup") {
        execFileSync("tar", [...filters, "-cf", copy, "-C", source, "."], { env: { PATH: "/usr/bin:/bin" } });
        execFileSync("tar", ["-xf", copy, "-C", restored], { env: { PATH: "/usr/bin:/bin" } });
      } else {
        execFileSync("rsync", ["-a", ...filters, source + "/", copy + "/"]);
        execFileSync("rsync", ["-a", copy + "/", restored + "/"]);
      }
      assert.equal(readFileSync(join(restored, "control"), "utf8"), "control");
      const data = join(restored, name), sibling = join(restored, keyName);
      for (const file of controls) assert.equal(existsSync(join(data, file)), mode !== "excluded");
      assert.equal(existsSync(sibling), mode === "both");
      const tuple = { stateDir: restored, account, root: label, agent };
      const expected = mode === "both" ? "enabled" : mode === "excluded" ? "disabled" : "unavailable";
      assert.equal(manageOneDriveSearchStorage(tuple, "status").status, expected);
      if (mode !== "excluded") {
        assert.equal(manageOneDriveSearchStorage(tuple, "enable").status, expected);
        assert.equal(existsSync(sibling), mode === "both");
        const recovered = readOneDriveCatalog({ ...scope, directory: data,
          key: mode === "both" ? readFileSync(sibling) : randomBytes(32) });
        assert.deepEqual(recovered, mode === "both" ? snapshot : undefined);
      }
      console.log(kind, mode, expected);
    }
  }
} finally {
  rmSync(root, { recursive: true, force: true });
}
