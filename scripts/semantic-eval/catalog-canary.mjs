import assert from "node:assert/strict";
import { lstatSync, readFileSync, readdirSync } from "node:fs";
import { join } from "node:path";
import { DatabaseSync } from "node:sqlite";

// Only for disposable lifecycle fixtures. Not a substitute for AEAD/tamper tests.
export function checkCatalog(directory, markers) {
  assert(lstatSync(directory).isDirectory());
  let databases = 0;
  for (const name of readdirSync(directory)) {
    const path = join(directory, name);
    const info = lstatSync(path);
    assert(info.isFile() && info.nlink === 1 && info.size <= 16 * 1024 * 1024, "unexpected fixture storage");
    const bytes = readFileSync(path);
    for (const marker of markers) {
      assert(!name.includes(marker) && !bytes.includes(marker) &&
        !bytes.includes(Buffer.from(marker, "utf16le")), "plaintext fixture in catalog");
    }
    if (!name.endsWith(".sqlite")) continue;
    databases++;
    const db = new DatabaseSync(path, { readOnly: true, defensive: true });
    try {
      db.exec("PRAGMA trusted_schema=OFF");
      for (const table of ["snapshots", "semantic_rows"]) {
        // GCM: 12-byte nonce, nonempty ciphertext, 16-byte tag.
        // The pinned encoder stores 1024 int8 values plus a 12-byte nonce and 16-byte tag.
        const size = table === "semantic_rows" ? "= 1052" : "> 28";
        const row = db.prepare(
          "SELECT count(*) AS n, count(*) FILTER (WHERE typeof(payload)='blob' AND length(payload) " +
          size + ") AS valid FROM " + table
        ).get();
        assert(row.n > 0, "missing populated " + table);
        assert.equal(row.valid, row.n, "invalid payload shape in " + table);
      }
    } finally { db.close(); }
  }
  assert.equal(databases, 1, "expected one fixture database");
}
