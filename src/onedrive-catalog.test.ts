import { randomBytes } from "node:crypto";
import { spawnSync } from "node:child_process";
import { chmodSync, mkdtempSync, readFileSync, readdirSync, realpathSync, rmSync, statSync, symlinkSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { DatabaseSync } from "node:sqlite";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import {
  manageOneDriveCatalog as manage, readOneDriveCatalog as read, replaceOneDriveCatalog as save,
  type CatalogAccess, type CatalogSnapshot,
} from "./onedrive-catalog.js";

let scope: CatalogAccess;
const identity = { drive: "drive-a", item: "item-a" };
const fixture: CatalogSnapshot = {
  items: [{
    identity, parent: { drive: "drive-b", item: "parent" }, name: "Synthetic.xlsx", kind: "file",
    aliases: ["Example/Synthetic.xlsx", "Other/Synthetic.xlsx"], version: "v1", modifiedAt: 123, vector: [1, 0],
  }],
  targets: [{ identity, observedAt: 234, coverage: "partial", checkpoint: "synthetic-cursor" }],
};
beforeEach(() => {
  scope = {
    directory: realpathSync(mkdtempSync(join(tmpdir(), "catalog-test-"))),
    key: randomBytes(32), account: "example", root: "root", agent: "agent-a",
    principal: "person-a", policyRevision: "p1", bindingRevision: "b1", sessionGrant: "grant-a",
    authorized: () => true,
  };
});
afterEach(() => {
  vi.useRealTimers();
  rmSync(scope.directory, { recursive: true, force: true });
});

function populate() {
  expect(manage(scope, "enable")).toBe("enabled");
  expect(save(scope, fixture)).toBe(true);
  expect(read(scope)).toEqual(fixture);
  return join(scope.directory, readdirSync(scope.directory)[0]);
}

it("does not create storage by default or on rebuild of a disabled root", () => {
  expect(manage(scope, "status")).toBe("disabled");
  expect(manage(scope, "rebuild")).toBe("unavailable");
  expect(read(scope)).toBeUndefined();
  expect(save(scope, fixture)).toBe(false);
  expect(readdirSync(scope.directory)).toEqual([]);
});

it("isolates accounts, roots, agents and session grants, even with a shared key", () => {
  const file = populate();
  for (const field of ["account", "root", "agent", "sessionGrant"]) {
    const other = { ...scope, [field]: "other" };
    expect(read(other)).toBeUndefined();
    expect(manage(other, "enable")).toBe("enabled");
    expect(save(other, { items: [], targets: [] })).toBe(true);
    expect(read(scope)).toEqual(fixture);
  }
  expect(statSync(file).mode & 0o777).toBe(0o600);
  for (const text of ["Synthetic.xlsx", "synthetic-cursor", "agent-a", "drive-a"]) {
    expect(readFileSync(file).includes(text)).toBe(false);
  }
  expect(read({ ...scope, key: randomBytes(32) })).toBeUndefined();
});

it.each(["principal", "policyRevision", "bindingRevision"])("invalidates old %s", field => {
  populate();
  expect(read({ ...scope, [field]: "changed" })).toBeUndefined();
  expect(read(scope)).toBeUndefined();
});

it("rejects revoked grants and individual aliases without returning partial information", () => {
  populate();
  expect(read({ ...scope, authorized: data => !data })).toBeUndefined();
  expect(read(scope)).toBeUndefined();
  expect(save({ ...scope, authorized: () => false }, fixture)).toBe(false);
  expect(read(scope)).toBeUndefined();
});

it("rejects extra fields, duplicate physical keys and expired snapshots", () => {
  populate();
  expect(save(scope, { ...fixture, query: "example" } as CatalogSnapshot)).toBe(false);
  expect(save(scope, { ...fixture, items: [...fixture.items, ...fixture.items] })).toBe(false);
  expect(save(scope, { ...fixture, targets: [
    { ...fixture.targets[0], checkpoint: "https://example.invalid/next" },
  ] })).toBe(false);
  expect(read(scope)).toEqual(fixture);
  vi.useFakeTimers();
  vi.setSystemTime(Date.now() + 86_400_000);
  expect(read(scope)).toBeUndefined();
});

it("refuses unavailable, permissive or linked storage and never repairs permissions", () => {
  expect(manage({ ...scope, directory: join(scope.directory, "missing") }, "enable")).toBe("unavailable");
  const file = populate();
  chmodSync(file, 0o644);
  expect(read(scope)).toBeUndefined();
  expect(manage(scope, "status")).toBe("unavailable");
  chmodSync(file, 0o600);
  symlinkSync(file, file + "-journal");
  expect(save(scope, fixture)).toBe(false);
  expect(manage(scope, "purge")).toBe("unavailable");
});

it("detects tampering and permits offline keyless purge of corrupt state", () => {
  const file = populate();
  const db = new DatabaseSync(file);
  db.exec("UPDATE snapshots SET payload=zeroblob(length(payload))");
  db.close();
  expect(read(scope)).toBeUndefined();
  writeFileSync(file, "invalid SQLite format");
  expect(read(scope)).toBeUndefined();
  expect(manage(scope, "status")).toBe("unavailable");
  expect(manage({ ...scope, key: undefined }, "purge")).toBe("disabled");
  expect(readdirSync(scope.directory)).toEqual([]);
});

it("recovers a hot journal after a writer exits before commit", () => {
  const file = populate();
  const result = spawnSync(process.execPath, ["-e", `
    const db = new (require("node:sqlite").DatabaseSync)(process.argv[1]);
    db.exec("PRAGMA cache_size=1; BEGIN IMMEDIATE; UPDATE snapshots SET payload=zeroblob(100000)");
    process.exit(17);
  `, file], { env: {} });
  expect(result.status).toBe(17);
  expect(statSync(file + "-journal").mode & 0o777).toBe(0o600);
  expect(read(scope)).toEqual(fixture);
});

it("rolls back failed migration, drops undated rows on success and refuses unknown versions", () => {
  const file = populate();
  const db = new DatabaseSync(file);
  db.exec("PRAGMA user_version=1");
  expect(manage(scope, "status")).toBe("migration_required");
  expect(read(scope)).toBeUndefined();
  expect(db.prepare("SELECT count(*) AS n FROM snapshots").get()?.n).toBe(1);
  db.exec("ALTER TABLE snapshots DROP COLUMN written");
  expect(read(scope)).toBeUndefined();
  expect(manage(scope, "status")).toBe("enabled");
  expect(save(scope, fixture)).toBe(true);
  db.exec("PRAGMA user_version=99");
  expect(read(scope)).toBeUndefined();
  expect(manage(scope, "enable")).toBe("unavailable");
  db.close();
});

it("rebuild clears derived data and disable purges all slots and checkpoints", () => {
  populate();
  expect(manage(scope, "rebuild")).toBe("enabled");
  expect(read(scope)).toBeUndefined();
  expect(save(scope, fixture)).toBe(true);
  expect(manage(scope, "disable")).toBe("disabled");
  expect(save(scope, fixture)).toBe(false);
  expect(readdirSync(scope.directory)).toEqual([]);
});
