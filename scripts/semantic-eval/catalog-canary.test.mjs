import { expect, it } from "vitest";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { DatabaseSync } from "node:sqlite";
import { checkCatalog } from "./catalog-canary.mjs";

it("requires both payload types and detects UTF-8 and UTF-16LE leaks in sidecars", () => {
  const dir = mkdtempSync(join(tmpdir(), "catalog-canary-"));
  const check = () => checkCatalog(dir, ["private fixture"]);
  try {
    expect(check).toThrow("expected one fixture database");
    const db = new DatabaseSync(join(dir, "test.sqlite"));
    try {
      db.exec("CREATE TABLE snapshots(payload BLOB); CREATE TABLE semantic_rows(payload BLOB)");
      expect(check).toThrow("missing populated snapshots");
      db.exec("INSERT INTO snapshots VALUES(randomblob(64))");
      expect(check).toThrow("missing populated semantic_rows");
      db.exec("INSERT INTO semantic_rows VALUES(randomblob(1052))");
    } finally { db.close(); }
    expect(check).not.toThrow();
    for (const encoding of ["utf8", "utf16le"]) {
      writeFileSync(join(dir, "sidecar"), "private fixture", encoding);
      expect(check).toThrow("plaintext fixture in catalog");
    }
  } finally { rmSync(dir, { recursive: true, force: true }); }
});

it("rejects a marker inside a populated database without printing it", () => {
  const dir = mkdtempSync(join(tmpdir(), "catalog-canary-"));
  try {
    const db = new DatabaseSync(join(dir, "test.sqlite"));
    try {
      db.exec("CREATE TABLE snapshots(payload BLOB); CREATE TABLE semantic_rows(payload BLOB)");
      db.exec("INSERT INTO snapshots VALUES(randomblob(64))");
      db.prepare("INSERT INTO semantic_rows VALUES(?)").run(Buffer.alloc(1052, "sensitive fixture"));
    } finally { db.close(); }
    expect(() => checkCatalog(dir, ["sensitive fixture"])).toThrow(/^plaintext fixture in catalog$/);
  } finally { rmSync(dir, { recursive: true, force: true }); }
});

it.each(["snapshots", "semantic_rows"])("rejects mixed valid and malformed rows in %s", table => {
  const dir = mkdtempSync(join(tmpdir(), "catalog-canary-"));
  const db = new DatabaseSync(join(dir, "test.sqlite"));
  try {
    db.exec("CREATE TABLE snapshots(payload BLOB); CREATE TABLE semantic_rows(payload BLOB)");
    db.exec("INSERT INTO snapshots VALUES(randomblob(64)); INSERT INTO semantic_rows VALUES(randomblob(1052))");
    for (const bad of [...(table === "semantic_rows" ? [Buffer.alloc(1436), Buffer.alloc(1564)] : []), null, "x".repeat(1052), Buffer.alloc(table === "snapshots" ? 28 : 1051)]) {
      db.prepare("INSERT INTO " + table + " VALUES(?)").run(bad);
      expect(() => checkCatalog(dir, ["fixture"])).toThrow("invalid payload shape in " + table);
      db.exec("DELETE FROM " + table + " WHERE rowid > 1");
    }
  } finally {
    db.close();
    rmSync(dir, { recursive: true, force: true });
  }
});
