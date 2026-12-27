import { createCipheriv, createDecipheriv, createHash, createHmac, randomBytes } from "node:crypto";
import { closeSync, lstatSync, openSync, realpathSync, unlinkSync } from "node:fs";
import { isAbsolute, join } from "node:path";
import type { DatabaseSync } from "node:sqlite";
import { Type, type Static } from "typebox";
import { Compile } from "typebox/compile";

const id = Type.String({ minLength: 1, maxLength: 1024 });
const time = Type.Integer({ minimum: 0, maximum: Number.MAX_SAFE_INTEGER });
const strict = { additionalProperties: false };
const physical = Type.Object({ drive: id, item: id }, strict);
const token = Type.String({ minLength: 1, maxLength: 16384, pattern: "^[A-Za-z0-9._~+%=-]+$" });
const style = Type.Union([Type.Literal("skip"), Type.Literal("query"), Type.Literal("function"),
  Type.Literal("quoted"), Type.Literal("wrapped")]);
const unit = Type.Object({
  identity: physical,
  mode: Type.Union([Type.Literal("root"), Type.Literal("subtree"), Type.Literal("children")]),
  attemptOrder: Type.Optional(time), lastAttempt: Type.Optional(time), lastSuccess: Type.Optional(time),
  retryAt: Type.Optional(time), error: Type.Optional(Type.Literal("throttled")),
  phase: Type.Union([Type.Literal("pending"), Type.Literal("running"), Type.Literal("done")]),
  routes: Type.Array(Type.Object({
    path: Type.String({ maxLength: 4096 }), source: Type.Optional(physical),
  }, strict)),
  observedAt: time,
  delta: Type.Optional(token), next: Type.Optional(token),
  nextStyle: Type.Optional(style), deltaStyle: Type.Optional(style),
  trail: Type.Optional(Type.Array(id, { maxItems: 512 })),
  folders: Type.Array(id),
  rows: Type.Array(Type.Object({
    item: id, parent: id, name: id, folder: Type.Boolean(), remote: Type.Optional(physical),
    version: id, modifiedAt: time,
  }, strict)),
}, strict);
export type CatalogUnit = Static<typeof unit>;
export const catalogFreshMs = 300_000;

const snapshot = Type.Object({
  sync: Type.Optional(Type.Object({
    started: time, running: Type.Boolean(), units: Type.Array(unit, { maxItems: 256 }),
    retryAt: Type.Optional(time),
  }, strict)),
  items: Type.Array(Type.Object({
    identity: physical, parent: Type.Union([physical, Type.Null()]),
    name: id, kind: Type.Union([Type.Literal("file"), Type.Literal("folder")]),
    version: id, modifiedAt: time,
    aliases: Type.Array(Type.String({ minLength: 1, maxLength: 4096 })),
    vector: Type.Optional(Type.Array(Type.Number(), { maxItems: 4096 })),
  }, strict)),
  targets: Type.Array(Type.Object({
    identity: physical, observedAt: time,
    coverage: Type.Union([Type.Literal("partial"), Type.Literal("complete")]),
    // Store only the opaque token, never a provider continuation URL.
    checkpoint: Type.Optional(token),
  }, strict)),
}, strict);
export type CatalogSnapshot = Static<typeof snapshot>;
const valid = Compile(snapshot);
const day = 86_400_000;
const maxBytes = 16 * 1024 * 1024;

type Root = { directory: string; account: string; root: string };
type Storage = Root & { key: Buffer };
type Context = {
  agent: string; principal: string; policyRevision: string; bindingRevision: string;
  sessionGrant: string;
};
type Operation = "status" | "enable" | "rebuild" | "disable" | "purge";

function requireSafe(value: unknown): asserts value {
  if (!value) throw Error("catalog_unavailable");
}

function exists(path: string, directory = false) {
  const stat = lstatSync(path, { throwIfNoEntry: false });
  if (!stat) return false;
  requireSafe(stat.uid === process.getuid?.() &&
    (directory ? stat.isDirectory() : stat.isFile() && stat.nlink === 1) &&
    (stat.mode & 0o7777) === (directory ? 0o700 : 0o600));
  return true;
}

function location({ directory, account, root }: Root) {
  requireSafe(isAbsolute(directory) && realpathSync(directory) === directory && exists(directory, true));
  requireSafe(typeof account === "string" && account.trim() && typeof root === "string" && root.trim());
  const digest = createHash("sha256").update(JSON.stringify([account, root])).digest("hex");
  const file = join(directory, digest + ".sqlite");
  // Only DELETE-mode rollback journals are expected. Never follow an injected sidecar.
  requireSafe(!exists(file + "-wal") && !exists(file + "-shm"));
  const journal = exists(file + "-journal");
  return { file, journal, present: exists(file), digest };
}

function mac(key: Buffer, fields: unknown[]) {
  requireSafe(Buffer.isBuffer(key) && key.length === 32);
  return createHmac("sha256", key).update(JSON.stringify(fields)).digest();
}

function transact<T>(file: string, readonly: boolean, run: (db: DatabaseSync) => T): T {
  // Avoid loading SQLite during normal plugin registration or live searches.
  const { DatabaseSync } = process.getBuiltinModule("node:sqlite") as typeof import("node:sqlite");
  const db = new DatabaseSync(file, { readOnly: readonly, timeout: 500, defensive: true });
  try {
    db.exec("PRAGMA trusted_schema=OFF; PRAGMA temp_store=MEMORY; PRAGMA synchronous=FULL; PRAGMA secure_delete=ON");
    requireSafe(db.prepare("PRAGMA journal_mode").get()?.journal_mode === "delete");
    db.exec(readonly ? "BEGIN" : "BEGIN IMMEDIATE");
    const result = run(db);
    db.exec("COMMIT");
    return result;
  } finally { db.close(); } // rolls back an unfinished transaction
}

function schema(db: DatabaseSync, marker: string, create = false, readonly = false) {
  if (create) db.exec(`
    CREATE TABLE control (marker TEXT NOT NULL) STRICT;
    CREATE TABLE snapshots (slot TEXT PRIMARY KEY, revision TEXT NOT NULL, payload BLOB NOT NULL) STRICT;
    PRAGMA user_version=1;
  `);
  if (create) db.prepare("INSERT INTO control VALUES (?)").run(marker);
  requireSafe(db.prepare("SELECT marker FROM control").get()?.marker === marker);
  const version = db.prepare("PRAGMA user_version").get()?.user_version;
  requireSafe(version === 1 || version === 2);
  if (version === 1 && !readonly) {
    // No reliable age for legacy rows: discard rather than extend their lifetime.
    db.exec("DELETE FROM snapshots; ALTER TABLE snapshots ADD COLUMN written INTEGER NOT NULL DEFAULT 0; PRAGMA user_version=2");
  }
  return version;
}

// Offline local administration only. Removal does not need the key or a readable DB.
export function manageOneDriveCatalog(storage: Root & { key?: Buffer }, operation: Operation) {
  try {
    const { file, present, journal, digest } = location(storage);
    if (operation === "disable" || operation === "purge") {
      if (present) unlinkSync(file);
      if (journal) unlinkSync(file + "-journal");
      return "disabled";
    }
    if (!present && operation === "status" && !journal) return "disabled";
    requireSafe(storage.key);
    const marker = mac(storage.key, ["enabled", digest]).toString("hex");
    const create = operation === "enable" && !present && !journal;
    requireSafe(create || present);
    if (create) closeSync(openSync(file, "wx", 0o600));
    return transact(file, operation === "status", db => {
      const version = schema(db, marker, create, operation === "status");
      if (operation === "status") {
        requireSafe(db.prepare("PRAGMA quick_check").get()?.quick_check === "ok");
        if (version === 1) return "migration_required";
      }
      if (operation === "rebuild") db.exec("DELETE FROM snapshots");
      return "enabled";
    });
  } catch { return "unavailable"; }
}

// Trusted sync/retrieval boundary only, not a tool. Independently verify the
// current grant and every physical target and logical path before reuse.
export type CatalogAccess = Storage & Context & {
  authorized: (snapshot?: CatalogSnapshot) => boolean;
};

export type CatalogRoute = { target: CatalogUnit["identity"]; path: string; source?: CatalogUnit["identity"] };
export type SyncAccess = CatalogAccess & {
  anchor: CatalogUnit["identity"];
  // A non-recursive children feed rooted at this logical directory.
  directPath?: string;
  linkedChildrenOnly?: boolean;
  grant(route: CatalogRoute): CatalogUnit["mode"] | undefined;
  contains(route: CatalogRoute, folder: CatalogUnit["identity"], relativePath: string): boolean | Promise<boolean>;
};

export function routesAllowed(scope: CatalogAccess, units: CatalogUnit[]) {
  const access = scope as Partial<SyncAccess>;
  try {
    return !!access.anchor && units.every(unit => unit.routes.length > 0 && unit.routes.every(route =>
      (route.source || (access.anchor?.drive === unit.identity.drive && access.anchor.item === unit.identity.item))
      && access.grant?.({ ...route, target: unit.identity }) === unit.mode));
  } catch { return false; }
}

function decode(bytes: Buffer, writing = false): CatalogSnapshot {
  requireSafe(bytes.length <= maxBytes);
  const data = JSON.parse(bytes.toString("utf8"));
  requireSafe(valid.Check(data));
  const seen = new Set<string>();
  for (const item of data.items) {
    // Older authenticated snapshots remain readable. Do not propagate
    // obsolete derived data into projections or accept it in new writes.
    if ("vector" in item) {
      requireSafe(!writing);
      delete item.vector;
    }
    const { identity } = item;
    const key = JSON.stringify([identity.drive, identity.item]);
    requireSafe(!seen.has(key));
    seen.add(key);
  }
  return data;
}

// Search readers share one authenticated row within a request. Sync mutates
// progress and must keep using its own uncached scope.
type VerifiedRow = { revision: string; written: string; payload: Buffer; data: CatalogSnapshot };
const searchReads = new WeakMap<CatalogAccess, { row?: VerifiedRow; projection: boolean }>();

// The existing expiring index owns at most one token-free snapshot.
// Never retain a scope (its callbacks capture request credentials).
const indexedSnapshots = new WeakMap<object, VerifiedRow>();
const projectedSnapshots = new WeakMap<object, VerifiedRow>();

export function rememberCatalogRead(reader: SyncAccess, index: object) {
  const row = searchReads.get(reader)?.row;
  if (row && (searchReads.get(reader)?.projection || !row.data.targets.some(t => t.checkpoint)) && !row.data.sync?.units.some(u => u.next || u.delta || u.trail?.length))
    (searchReads.get(reader)?.projection ? projectedSnapshots : indexedSnapshots).set(index, row);
}

export function catalogReadScope(scope: SyncAccess, index?: object, projection = false): SyncAccess {
  const reader = { ...scope };
  searchReads.set(reader, { projection, row: index && (projection ? projectedSnapshots : indexedSnapshots).get(index) });
  return reader;
}

function freezeJson(value: unknown) {
  if (value && typeof value === "object") {
    for (const child of Object.values(value)) freezeJson(child);
    Object.freeze(value);
  }
}

function authenticatedSnapshot(scope: CatalogAccess, revision: string, secret: Buffer, written: string, payload: Buffer) {
  const cache = searchReads.get(scope);
  const row = cache?.row;
  // Revision binds the key and slot; written is GCM AAD. Compare all
  // ciphertext bytes including nonce and tag before reusing verified JSON.
  if (row && row.revision === revision && row.written === written && row.payload.equals(payload)) return row.data;
  const cipher = createDecipheriv("aes-256-gcm", secret, payload.subarray(0, 12));
  cipher.setAAD(Buffer.from(written));
  cipher.setAuthTag(payload.subarray(-16));
  const data = decode(Buffer.concat([cipher.update(payload.subarray(12, -16)), cipher.final()]));
  if (cache) {
    // Search never resumes a feed. Bind cursor changes into the generation
    // without retaining provider tokens in the expiring search index.
    // Sync always uses the separate unprojected scope and encrypted originals.
    if (cache.projection) {
      for (const target of data.targets) if (target.checkpoint)
        target.checkpoint = mac(secret, ["search-checkpoint", target.checkpoint]).toString("hex");
      for (const unit of data.sync?.units ?? []) {
        delete unit.next;
        delete unit.delta;
        delete unit.trail;
      }
    }
    freezeJson(data);
    cache.row = { revision, written, payload, data };
  }
  return data;
}

// Only a scan hint; never grants access. Losing it restarts the bounded scan.
const sweepPositions = new Map<string, bigint>();

function access(scope: CatalogAccess, update?: CatalogSnapshot, published = false, expected?: CatalogSnapshot) {
  try {
    const { file, present, digest } = location(scope);
    if (!present) return;
    const { key, agent, sessionGrant, principal, policyRevision, bindingRevision } = scope;
    requireSafe([agent, sessionGrant, principal, policyRevision, bindingRevision]
      .every(value => typeof value === "string" && value.trim()));
    const slot = mac(key, ["slot", digest, agent, sessionGrant]).toString("hex");
    const stage = mac(key, ["staging-v1", digest, agent, sessionGrant]).toString("hex");
    const revisionFor = (id: string) => mac(key, ["revision", id, principal, policyRevision, bindingRevision]).toString("hex");
    const now = Date.now();
    return transact(file, false, db => {
      schema(db, mac(key, ["enabled", digest]).toString("hex"));
      // Never let a backlog defer invalidation of the requested slot.
      for (const id of [slot, stage]) db.prepare("DELETE FROM snapshots WHERE slot = ? AND (revision <> ? OR written <= ? OR written > ?)")
        .run(id, revisionFor(id), now - day, now);
      // Scan metadata only, never infer expiry from discovery failures.
      const until = performance.now() + 25;
      const scan = db.prepare("SELECT rowid, written FROM snapshots WHERE rowid > ? ORDER BY rowid LIMIT 64");
      scan.setReadBigInts(true);
      const rows = scan.all(sweepPositions.get(digest) ?? 0n);
      const remove = db.prepare("DELETE FROM snapshots WHERE rowid = ?");
      let removed = 0;
      let position = 0n;
      for (const row of rows) {
        requireSafe(typeof row.rowid === "bigint" && typeof row.written === "bigint");
        position = row.rowid;
        if (row.written <= now - day || row.written > now) {
          remove.run(position);
          removed++;
        }
        if (removed >= 8 || performance.now() >= until) break;
      }
      sweepPositions.delete(digest);
      if (position && (rows.length === 64 || position !== rows.at(-1)?.rowid)) {
        if (sweepPositions.size >= 256) sweepPositions.delete(sweepPositions.keys().next().value!);
        sweepPositions.set(digest, position);
      }
      const forget = () => { db.prepare("DELETE FROM snapshots WHERE slot IN (?,?)").run(slot, stage); };
      if (scope.authorized() !== true) return forget();
      if (update !== undefined) {
        if (expected) {
          if (db.prepare("SELECT 1 FROM snapshots WHERE slot=?").get(stage)) return;
          const rev = revisionFor(slot);
          const row = db.prepare("SELECT written,payload FROM snapshots WHERE slot=? AND revision=? AND length(payload)<=?")
            .get(slot, rev, maxBytes + 28);
          if (!(row?.payload instanceof Uint8Array)) return;
          const original = authenticatedSnapshot(scope, rev, mac(key, ["snapshot", rev]), String(row.written), Buffer.from(row.payload));
          if (JSON.stringify(original) !== JSON.stringify(expected) || !scope.authorized(update)) return;
        }
        const bytes = Buffer.from(JSON.stringify(update));
        if (scope.authorized(decode(bytes, true)) !== true) return forget();
        const destination = update.sync?.running ? stage : slot;
        const revision = revisionFor(destination);
        const secret = mac(key, ["snapshot", revision]);
        const nonce = randomBytes(12);
        const cipher = createCipheriv("aes-256-gcm", secret, nonce);
        cipher.setAAD(Buffer.from(String(now)));
        const payload = Buffer.concat([nonce, cipher.update(bytes), cipher.final(), cipher.getAuthTag()]);
        db.prepare("INSERT OR REPLACE INTO snapshots(slot,revision,payload,written) VALUES(?,?,?,?)")
          .run(destination, revision, payload, now);
        if (destination === slot) db.prepare("DELETE FROM snapshots WHERE slot=?").run(stage);
        return true;
      }
      const lookup = db.prepare("SELECT written,payload FROM snapshots WHERE slot=? AND revision=? AND length(payload)<=?");
      for (const id of published ? [slot, stage] : [stage, slot]) {
        const revision = revisionFor(id);
        const row = lookup.get(id, revision, maxBytes + 28);
        if (!row) continue;
        requireSafe(row.payload instanceof Uint8Array);
        const payload = Buffer.from(row.payload.buffer, row.payload.byteOffset, row.payload.byteLength);
        const data = authenticatedSnapshot(scope, revision, mac(key, ["snapshot", revision]), String(row.written), payload);
        if (scope.authorized(data) !== true) return forget();
        return data;
      }
    });
  } catch { return undefined; }
}

export function loadCatalogProgress(scope: CatalogAccess): CatalogSnapshot | undefined {
  const value = access(scope, undefined, searchReads.has(scope));
  if (value && value !== true) return value;
}

export function readOneDriveCatalog(scope: CatalogAccess): CatalogSnapshot | undefined {
  const data = access(scope, undefined, true);
  if (!data || data === true) return;
  if (!data?.sync) return data;
  const now = Date.now();
  if (!routesAllowed(scope, data.sync.units) || data.sync.running || data.sync.started > now || now - data.sync.started >= catalogFreshMs) return;
  return { items: data.items, targets: data.targets };
}

export function forgetCatalogProgress(scope: CatalogAccess) {
  // Use the same transactional slot invalidation as a revoked local grant.
  access({ ...scope, authorized: () => false });
}

export function saveCatalogProgress(scope: CatalogAccess, data: CatalogSnapshot, expected?: CatalogSnapshot) {
  return access(scope, data, false, expected) === true;
}

export function replaceOneDriveCatalog(scope: CatalogAccess, data: CatalogSnapshot): boolean {
  return data !== undefined && data?.sync === undefined && access(scope, data) === true;
}
