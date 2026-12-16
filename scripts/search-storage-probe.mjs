// Synthetic only. A negative control for #246, not a production preflight.
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { mkdtempSync, mkdirSync, readFileSync, rmSync, writeFileSync, existsSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { randomBytes, createCipheriv, createDecipheriv } from "node:crypto";

const root = mkdtempSync(join(tmpdir(), "catalog-probe-"));
try {
  const source = join(root, "source");
  const files = ["catalog/index.sqlite", "catalog/index.sqlite-wal", "catalog/index.sqlite-shm",
    "catalog/index.sqlite-journal", "catalog/staging.tmp", "keys/catalog.key"];
  for (const dir of ["catalog", "keys", "ordinary"]) {
    mkdirSync(join(source, dir), { recursive: true, mode: 0o700 });
    if (dir !== "ordinary") writeFileSync(join(source, dir, "CACHEDIR.TAG"),
      "Signature: 8a477f597d28d172789f06886806bc55\n", { mode: 0o600 });
  }
  writeFileSync(join(source, "ordinary/control"), "control");
  const key = randomBytes(32), iv = randomBytes(12);
  const c = createCipheriv("aes-256-gcm", key, iv);
  const sealed = Buffer.concat([iv, c.update("synthetic"), c.final(), c.getAuthTag()]);
  for (const name of files) writeFileSync(join(source, name), name.endsWith(".key") ? key : sealed, { mode: 0o600 });
  for (const kind of ["backup", "sync"]) {
    for (const exclude of [true, false]) {
      const copy = join(root, kind + exclude);
      const restored = copy + "-restore";
      mkdirSync(restored, { mode: 0o700 });
      const filters = exclude ? ["--exclude=catalog", "--exclude=keys"] : [];
      if (kind === "backup") {
        execFileSync("tar", [...filters, "-cf", copy, "-C", source, "."], { env: { PATH: "/usr/bin:/bin" } });
        execFileSync("tar", ["-xf", copy, "-C", restored], { env: { PATH: "/usr/bin:/bin" } });
      } else {
        execFileSync("rsync", ["-a", ...filters, source + "/", copy + "/"]);
        execFileSync("rsync", ["-a", copy + "/", restored + "/"]);
      }
      assert.equal(readFileSync(join(restored, "ordinary/control"), "utf8"), "control");
      for (const name of files) assert.equal(existsSync(join(restored, name)), !exclude);
      if (!exclude) {
        const data = readFileSync(join(restored, files[0]));
        const d = createDecipheriv("aes-256-gcm", readFileSync(join(restored, files.at(-1))), data.subarray(0,12));
        d.setAuthTag(data.subarray(-16));
        assert.equal(Buffer.concat([d.update(data.subarray(12,-16)), d.final()]).toString(), "synthetic");
      }
      console.log(kind, exclude ? "explicit filter: protected files absent" : "same-user copy: restored and decrypted");
    }
  }
} finally {
  rmSync(root, { recursive: true, force: true });
}
