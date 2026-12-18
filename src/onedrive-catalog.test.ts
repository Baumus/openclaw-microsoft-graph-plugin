import { randomBytes } from "node:crypto";
import { spawnSync } from "node:child_process";
import { chmodSync, mkdtempSync, readFileSync, readdirSync, realpathSync, rmSync, statSync, symlinkSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { DatabaseSync } from "node:sqlite";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import {
  manageOneDriveCatalog as manage, readOneDriveCatalog as read, replaceOneDriveCatalog as save,
  catalogVectors, loadCatalogProgress, saveCatalogProgress, catalogReadScope, rememberCatalogRead, type CatalogAccess, type CatalogSnapshot,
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

function searchReader() {
  return catalogReadScope({ ...scope, anchor: identity, grant: () => "root", contains: () => true });
}

it("shares only immutable authenticated search reads and rechecks authorization", () => {
  populate();
  const reader = searchReader();
  const first = read(reader)!;
  expect(read(reader)).toBe(first);
  expect(Object.isFrozen(first.items[0].aliases)).toBe(true);
  expect(Object.isFrozen(read(scope)!.items)).toBe(false);
  expect(save(scope, { ...fixture, items: [] })).toBe(true);
  expect(read(reader)?.items).toEqual([]);
  reader.authorized = snapshot => !snapshot;
  expect(read(reader)).toBeUndefined();
  expect(read(scope)).toBeUndefined();
});

it("isolates projected checkpoint fingerprints from sync and invalidates on change or denial", () => {
  populate();
  const index = {};
  const reader = catalogReadScope(searchReader(), index, true);
  const first = read(reader)!;
  expect(first.targets[0].checkpoint).toMatch(/^[a-f0-9]{64}$/);
  expect(first.targets[0].checkpoint).not.toBe(fixture.targets[0].checkpoint);
  rememberCatalogRead(reader, index);
  const warm = catalogReadScope(searchReader(), index, true);
  expect(read(warm)).toBe(first);
  expect(read(catalogReadScope(searchReader(), index))).toEqual(fixture);
  expect(read(scope)).toEqual(fixture);
  expect(save(scope, { ...fixture, targets: [{ ...fixture.targets[0], checkpoint: "changed" }] })).toBe(true);
  expect(read(warm)?.targets[0].checkpoint).not.toBe(first.targets[0].checkpoint);
  expect(read(scope)?.targets[0].checkpoint).toBe("changed");
  warm.authorized = snapshot => !snapshot;
  expect(read(warm)).toBeUndefined();
});

it("keeps feed tokens and trails exclusive to the original sync scope", () => {
  populate();
  const data: CatalogSnapshot = { ...fixture, sync: { started: Date.now(), running: false, units: [{
    identity, mode: "root", phase: "done", routes: [{ path: "" }], observedAt: Date.now(),
    delta: "private-delta", next: "private-next", trail: ["private-trail"], folders: [], rows: [],
  }] } };
  expect(saveCatalogProgress(scope, data)).toBe(true);
  const index = {};
  const reader = catalogReadScope(searchReader(), index, true);
  const projected = loadCatalogProgress(reader)!;
  expect(projected.sync?.units).toHaveLength(1);
  expect(JSON.stringify(projected)).not.toMatch(/private-|synthetic-cursor/);
  rememberCatalogRead(reader, index);
  expect(loadCatalogProgress(catalogReadScope(searchReader(), index, true))).toBe(projected);
  expect(loadCatalogProgress(scope)).toEqual(data);
});

it("only shares token-free authenticated rows within the same index lifetime", () => {
  populate();
  const index = {};
  const reader = searchReader();
  const tokenRow = read(reader)!;
  rememberCatalogRead(reader, index);
  expect(read(catalogReadScope(reader, index))).not.toBe(tokenRow);
  expect(save(scope, { ...fixture, targets: [] })).toBe(true);
  const plain = read(reader)!;
  rememberCatalogRead(reader, index);
  expect(read(catalogReadScope(reader, index))).toBe(plain);
  expect(read(catalogReadScope(reader, {}))).not.toBe(plain);
  expect(manage(scope, "rebuild")).toBe("enabled");
  expect(read(catalogReadScope(reader, index))).toBeUndefined();
});

it.each(["payload", "written"])("rejects changed %s on a repeated search read", field => {
  const file = populate();
  const reader = searchReader();
  expect(read(reader)).toEqual(fixture);
  const db = new DatabaseSync(file);
  try {
    if (field === "written") db.exec("UPDATE snapshots SET written=written-1");
    else {
      const row = db.prepare("SELECT payload FROM snapshots").get()!;
      const bytes = Buffer.from(row.payload as Uint8Array);
      bytes[12] ^= 1; // same nonce, length and tag
      db.prepare("UPDATE snapshots SET payload=?").run(bytes);
    }
  } finally { db.close(); }
  expect(read(reader)).toBeUndefined();
});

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

function expectEmptyCatalog(file: string) {
  const db = new DatabaseSync(file, { readOnly: true });
  try {
    expect(db.prepare("SELECT count(*) AS n FROM snapshots").get()?.n).toBe(0);
  } finally {
    db.close();
  }
}

it.each(["target", "parent", "alias"])("invalidates the entire slot on %s denial", field => {
  const file = populate();
  const authorized = vi.fn((data?: CatalogSnapshot) => {
    if (!data) return true;
    if (field === "target") {
      return !data.targets.some(({ identity }) => identity.drive === "drive-a" && identity.item === "item-a");
    }
    if (field === "parent") {
      return !data.items.some(({ parent }) => parent?.drive === "drive-b" && parent.item === "parent");
    }
    return !data.items.some(item => item.aliases.includes("Other/Synthetic.xlsx"));
  });
  const restricted = { ...scope, authorized };
  expect(read(restricted)).toBeUndefined();
  expectEmptyCatalog(file);
  expect(authorized).toHaveBeenCalledWith(fixture);
  expect(read(scope)).toBeUndefined();

  expect(save(scope, fixture)).toBe(true);
  authorized.mockClear();
  expect(save(restricted, fixture)).toBe(false);
  expectEmptyCatalog(file);
  expect(authorized).toHaveBeenCalledWith(fixture);
  expect(read(scope)).toBeUndefined();
});

it("rejects revoked grants and snapshot-wide denial", () => {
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

it("prunes expired slots when reading a still-valid grant", () => {
  const start = Date.UTC(2026, 0, 1);
  vi.useFakeTimers();
  vi.setSystemTime(start);
  const file = populate();
  const other = { ...scope, sessionGrant: "grant-b" };
  vi.setSystemTime(start + 43_200_000);
  expect(save(other, fixture)).toBe(true);
  const db = new DatabaseSync(file, { readOnly: true });
  try {
    const rows = db.prepare("SELECT written FROM snapshots ORDER BY written");
    expect(rows.all()).toEqual([{ written: start }, { written: start + 43_200_000 }]);
    vi.setSystemTime(start + 86_400_000 - 1);
    expect(read(scope)).toEqual(fixture);
    vi.setSystemTime(start + 86_400_000);
    expect(read(other)).toEqual(fixture);
    expect(rows.all()).toEqual([{ written: start + 43_200_000 }]);
    expect(read(scope)).toBeUndefined();
    expect(read(other)).toEqual(fixture);
  } finally {
    db.close();
  }
});

it("deletes a snapshot written even one millisecond in the future after clock rollback", () => {
  const start = Date.UTC(2026, 0, 1);
  vi.useFakeTimers();
  vi.setSystemTime(start);
  const file = populate();
  vi.setSystemTime(start - 1);
  expect(read(scope)).toBeUndefined();
  expectEmptyCatalog(file);
  vi.setSystemTime(start);
  expect(read(scope)).toBeUndefined();
});

it("fails closed under a concurrent writer lock without losing committed data", () => {
  const db = new DatabaseSync(populate());
  try {
    db.exec("BEGIN IMMEDIATE");
    expect(read(scope)).toBeUndefined();
    expect(save(scope, { items: [], targets: [] })).toBe(false);
  } finally {
    db.exec("ROLLBACK");
    db.close();
  }
  expect(read(scope)).toEqual(fixture);
});

it("protects the hot rollback journal and recovers after a writer exits before commit", () => {
  const file = populate();
  const db = new DatabaseSync(file, { readOnly: true });
  const payload = db.prepare("SELECT payload FROM snapshots").get()?.payload;
  db.close();
  if (!(payload instanceof Uint8Array) || !payload.length) throw new Error("Missing stored payload");
  const result = spawnSync(process.execPath, ["-e", `
    const db = new (require("node:sqlite").DatabaseSync)(process.argv[1]);
    db.exec("PRAGMA cache_size=1; BEGIN IMMEDIATE; UPDATE snapshots SET payload=zeroblob(100000)");
    process.exit(17);
  `, file], { env: {} });
  expect(result.status).toBe(17);
  const journal = readFileSync(file + "-journal");
  expect(statSync(file + "-journal").mode & 0o777).toBe(0o600);
  // Check SQLite's synced journal magic and the actual before-image before reopening.
  expect(journal.subarray(0, 8).toString("hex")).toBe("d9d505f920a163d7");
  expect(journal.readUInt32BE(8)).toBeGreaterThan(0);
  expect(journal.includes(payload)).toBe(true);
  for (const text of ["Synthetic.xlsx", ...fixture.items[0].aliases, "drive-a", "item-a",
    "drive-b", "parent", "synthetic-cursor"]) {
    expect(journal.includes(text)).toBe(false);
  }
  expect(read(scope)).toEqual(fixture);
  expect(statSync(file + "-journal", { throwIfNoEntry: false })).toBeUndefined();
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

it("isolates equal-width embeddings by encoder and alias across warm reuse and rollback", () => {
  populate();
  expect(saveCatalogProgress(scope, { ...fixture, sync: { started: Date.now(), running: false, units: [{
    identity, mode: "root", phase: "done", routes: [{ path: "" }], observedAt: Date.now(),
    delta: "synthetic-delta", trail: [], folders: [], rows: [],
  }] } })).toBe(true);
  const reader = searchReader();
  const item = loadCatalogProgress(reader)!.items[0];
  const cache = (encoder: string, alias: number) =>
    catalogVectors(reader, encoder, [{ item, path: item.aliases[alias] }], () => true);
  for (const [encoder, alias, value] of [["a", 0, 1], ["b", 0, 2], ["a", 1, 3]] as const) {
    const rows = cache(encoder, alias);
    expect(rows.read().size).toBe(0);
    expect(rows.write(new Map([[0, new Int8Array(1024).fill(value)]]))).toBe(true);
    expect(rows.read().get(0)?.[0]).toBe(value);
  }
  const dual = () => catalogVectors(reader, "a", [{ item, path: item.aliases[0] }], () => true, "dual-i16le");
  expect(dual().read().size).toBe(0);
  expect(dual().write(new Map([[0, new Int8Array(1024)]]))).toBe(false);
  const bytes = new Int8Array(1536).fill(-7);
  expect(dual().write(new Map([[0, bytes]]))).toBe(true);
  const result = dual().read().get(0)!;
  expect(result).toEqual(bytes);
  result.fill(0);
  expect(dual().read().get(0)).toEqual(bytes);
  expect(cache("a", 0).read().get(0)?.[0]).toBe(1);
  expect(cache("b", 0).read().get(0)?.[0]).toBe(2);
});

it("maps dense dual rows by fingerprint after reordering and isolates warm buffers", () => {
  populate();
  const items = Array.from({ length: 512 }, (_, i) => ({
    ...fixture.items[0], identity: { drive: identity.drive, item: String(i) },
    name: i + ".xlsx", aliases: ["Example/" + i + ".xlsx"],
  }));
  expect(saveCatalogProgress(scope, { ...fixture, items, sync: { started: Date.now(), running: false, units: [{
    identity, mode: "root", phase: "done", routes: [{ path: "" }], observedAt: Date.now(),
    delta: "synthetic-delta", trail: [], folders: [], rows: [],
  }] } })).toBe(true);
  const reader = searchReader();
  const candidates = loadCatalogProgress(reader)!.items.map(item => ({ item, path: item.aliases[0] }));
  const cache = () => catalogVectors(reader, "dual", candidates, () => true, "dual-i16le");
  expect(cache().read().size).toBe(0);
  expect(cache().write(new Map(candidates.map((_, i) => [i, new Int8Array(1536).fill(i % 127)])))).toBe(true);
  const first = cache().read();
  expect(first.size).toBe(512);
  first.get(0)!.fill(-1);
  candidates.reverse();
  const reversed = cache().read();
  expect(candidates.every((_, i) => reversed.get(i)?.[0] === (511 - i) % 127)).toBe(true);
});
