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

function decode(bytes: Buffer): CatalogSnapshot {
  requireSafe(bytes.length <= maxBytes);
  const data = JSON.parse(bytes.toString("utf8"));
  requireSafe(valid.Check(data));
  const seen = new Set<string>();
  for (const { identity } of data.items) {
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

type SnapshotReader = (db: DatabaseSync, data: CatalogSnapshot, slot: string, revision: string) => void;

function access(scope: CatalogAccess, update?: CatalogSnapshot, inspect?: SnapshotReader) {
  try {
    const { file, present, digest } = location(scope);
    if (!present) return;
    const { key, agent, sessionGrant, principal, policyRevision, bindingRevision } = scope;
    requireSafe([agent, sessionGrant, principal, policyRevision, bindingRevision]
      .every(value => typeof value === "string" && value.trim()));
    const slot = mac(key, ["slot", digest, agent, sessionGrant]).toString("hex");
    const revision = mac(key, ["revision", slot, principal, policyRevision, bindingRevision]).toString("hex");
    const secret = mac(key, ["snapshot", revision]);
    const now = Date.now();
    return transact(file, false, db => {
      schema(db, mac(key, ["enabled", digest]).toString("hex"));
      db.prepare("DELETE FROM snapshots WHERE written <= ? OR written > ? OR (slot = ? AND revision <> ?)")
        .run(now - day, now, slot, revision);
      const forget = () => { db.prepare("DELETE FROM snapshots WHERE slot = ?").run(slot); };
      if (scope.authorized() !== true) return forget();
      if (update !== undefined) {
        const bytes = Buffer.from(JSON.stringify(update));
        if (scope.authorized(decode(bytes)) !== true) return forget();
        const nonce = randomBytes(12);
        const cipher = createCipheriv("aes-256-gcm", secret, nonce);
        cipher.setAAD(Buffer.from(String(now)));
        const payload = Buffer.concat([nonce, cipher.update(bytes), cipher.final(), cipher.getAuthTag()]);
        db.prepare("INSERT OR REPLACE INTO snapshots(slot,revision,payload,written) VALUES(?,?,?,?)")
          .run(slot, revision, payload, now);
        return true;
      }
      const row = db.prepare("SELECT written,payload FROM snapshots WHERE slot=? AND revision=? AND length(payload)<=?")
        .get(slot, revision, maxBytes + 28);
      if (!row) return;
      requireSafe(row.payload instanceof Uint8Array);
      const payload = Buffer.from(row.payload.buffer, row.payload.byteOffset, row.payload.byteLength);
      const data = authenticatedSnapshot(scope, revision, secret, String(row.written), payload);
      if (scope.authorized(data) !== true) return forget();
      inspect?.(db, data, slot, revision);
      return data;
    });
  } catch { return undefined; }
}

export function loadCatalogProgress(scope: CatalogAccess): CatalogSnapshot | undefined {
  const value = access(scope);
  if (value && value !== true) return value;
}

export function readOneDriveCatalog(scope: CatalogAccess): CatalogSnapshot | undefined {
  const data = loadCatalogProgress(scope);
  if (!data?.sync) return data;
  const now = Date.now();
  if (!routesAllowed(scope, data.sync.units) || data.sync.running || data.sync.started > now || now - data.sync.started >= catalogFreshMs) return;
  return { items: data.items, targets: data.targets };
}

// Optional additive v2 cache. Deleting a snapshot (including rebuild, expiry
// and grant invalidation) also deletes derived rows, even in older v2 readers.
// Rows are reusable only by exact fingerprint; membership is never read from
// this table. The authenticated current projection is the sole manifest.
// Bound to the lifetime of frozen filename-index items. Keep at most one
// alias per item, never a query, and never expose the cached vector itself.
type VectorEntry = {
  format: string; revision: string; encoder: string; path: string; key: string;
  verified?: { written: string; payload: Buffer; vector: Int8Array };
};
const indexedVectors = new WeakMap<CatalogSnapshot["items"][number], VectorEntry>();

export function catalogVectors(scope: SyncAccess, encoder: string,
  candidates: { item: CatalogSnapshot["items"][number]; path: string }[],
  current: (snapshot: CatalogSnapshot) => boolean,
  format: "static-i8" | "dual-i16le" = "static-i8") {
  // Opaque signed bytes; preserve the original key derivation on rollback.
  const width = format === "dual-i16le" ? 1536 : 1024;
  const domain = format === "dual-i16le" ? "semantic-dual-i16le-v1" : "semantic-static-i8-v1";
  const entries: VectorEntry[] = [];
  const transactRows = (run: (db: DatabaseSync, slot: string, secret: Buffer) => void) =>
    !!access(scope, undefined, (db, data, slot, revision) => {
      const now = Date.now();
      requireSafe(data.sync && !data.sync.running && data.sync.started <= now &&
        now - data.sync.started < catalogFreshMs && routesAllowed(scope, data.sync.units) &&
        current({ items: data.items, targets: data.targets }));
      const secret = mac(scope.key, [domain, revision, encoder]);
      if (!entries.length) for (const { item, path } of candidates) {
        let entry = indexedVectors.get(item);
        if (!entry || entry.format !== format || entry.revision !== revision || entry.encoder !== encoder || entry.path !== path) {
          const key = mac(secret, [item.identity, item.parent, item.version, item.modifiedAt, item.name, path]).toString("hex");
          entry = { format, revision, encoder, path, key };
          if (searchReads.has(scope) && Object.isFrozen(item) && Object.isFrozen(item.identity) && Object.isFrozen(item.parent))
            indexedVectors.set(item, entry);
        }
        entries.push(entry);
      }
      run(db, slot, secret);
    });
  return {
    read() {
      const vectors = new Map<number, Int8Array>();
      requireSafe(transactRows((db, slot, secret) => {
        db.exec(`CREATE TABLE IF NOT EXISTS semantic_rows (
          slot TEXT NOT NULL, fingerprint TEXT PRIMARY KEY, written INTEGER NOT NULL, payload BLOB NOT NULL
        ) STRICT;
        CREATE INDEX IF NOT EXISTS semantic_slot ON semantic_rows(slot);
        CREATE TRIGGER IF NOT EXISTS semantic_delete AFTER DELETE ON snapshots
          BEGIN DELETE FROM semantic_rows WHERE slot=OLD.slot; END;`);
        const now = Date.now();
        db.prepare("DELETE FROM semantic_rows WHERE written<=? OR written>?").run(now - day, now);
        // One private result buffer per search, not one allocation per hit.
        const result = new Int8Array(entries.length * width);
        const accept = (i: number, stamp: unknown, payload: unknown) => {
          const entry = entries[i];
          const { key, verified } = entry;
          const output = result.subarray(i * width, (i + 1) * width);
          requireSafe(payload instanceof Uint8Array);
          const written = String(stamp);
          if (verified && verified.written === written && verified.payload.equals(payload)) {
            output.set(verified.vector);
            vectors.set(i, output);
            return;
          }
          const bytes = Buffer.from(payload.buffer, payload.byteOffset, payload.byteLength);
          const cipher = createDecipheriv("aes-256-gcm", secret, bytes.subarray(0, 12));
          cipher.setAAD(Buffer.from(key + ":" + stamp));
          cipher.setAuthTag(bytes.subarray(-16));
          const plain = cipher.update(bytes.subarray(12, -16));
          // GCM emits no trailing plaintext. Authenticate before exposing any
          // vector, then copy the persisted signed bytes without conversion.
          requireSafe(cipher.final().length === 0 && plain.length === width);
          const vector = new Int8Array(width);
          new Uint8Array(vector.buffer).set(plain);
          entry.verified = { written, payload: bytes, vector };
          output.set(vector);
          vectors.set(i, output);
        };
        // For dense projections avoid thousands of random B-tree probes.
        // Never derive membership from storage; ignore unrelated fingerprints.
        const dense = entries.length >= 512 && Number(db.prepare(
          "SELECT count(*) AS n FROM semantic_rows WHERE slot=?").get(slot)?.n) <= entries.length * 2;
        if (dense) {
          const positions = new Map(entries.map(({ key }, i) => [key, i]));
          const scan = db.prepare("SELECT fingerprint,written,payload FROM semantic_rows WHERE slot=? AND length(payload)=?");
          scan.setReturnArrays(true);
          for (const [fingerprint, written, payload] of scan.iterate(slot, width + 28) as unknown as Iterable<unknown[]>) {
            const i = typeof fingerprint === "string" ? positions.get(fingerprint) : undefined;
            if (i !== undefined) accept(i, written, payload);
          }
        } else {
          const get = db.prepare("SELECT written,payload FROM semantic_rows WHERE slot=? AND fingerprint=? AND length(payload)=?");
          for (const [i, { key }] of entries.entries()) {
            const row = get.get(slot, key, width + 28);
            if (row) accept(i, row.written, row.payload);
          }
        }
      }));
      return vectors;
    },
    write(rows: Map<number, Int8Array>) {
      return transactRows((db, slot, secret) => {
        const now = Date.now();
        // Bound all grants together; evict oldest derived data, never metadata.
        const count = Number(db.prepare("SELECT count(*) AS n FROM semantic_rows").get()?.n);
        // Preserve the prior maximum payload budget even with mixed formats.
        const limit = 50_000;
        requireSafe(rows.size * (width + 28) <= limit * (1024 + 28));
        let excess = count + rows.size - limit;
        if ((count + rows.size) * (1536 + 28) > limit * (1024 + 28)) {
          const large = Number(db.prepare("SELECT count(*) AS n FROM semantic_rows WHERE length(payload)=1564").get()?.n);
          excess += Math.ceil((large + (width === 1536 ? rows.size : 0)) * 512 / 1052);
        }
        if (excess > 0) db.prepare("DELETE FROM semantic_rows WHERE rowid IN (SELECT rowid FROM semantic_rows ORDER BY written,rowid LIMIT ?)").run(excess);
        const put = db.prepare("INSERT OR REPLACE INTO semantic_rows VALUES(?,?,?,?)");
        for (const [i, vector] of rows) {
          const key = entries[i]?.key;
          requireSafe(key && vector instanceof Int8Array && vector.byteLength === width);
          const plain = Buffer.from(vector.buffer, vector.byteOffset, vector.byteLength);
          const nonce = randomBytes(12);
          const cipher = createCipheriv("aes-256-gcm", secret, nonce);
          cipher.setAAD(Buffer.from(key + ":" + now));
          put.run(slot, key, now, Buffer.concat([nonce, cipher.update(plain), cipher.final(), cipher.getAuthTag()]));
        }
      });
    },
  };
}

export function forgetCatalogProgress(scope: CatalogAccess) {
  // Use the same transactional slot invalidation as a revoked local grant.
  access({ ...scope, authorized: () => false });
}

export function saveCatalogProgress(scope: CatalogAccess, data: CatalogSnapshot) {
  return access(scope, data) === true;
}

export function replaceOneDriveCatalog(scope: CatalogAccess, data: CatalogSnapshot): boolean {
  return data !== undefined && data?.sync === undefined && access(scope, data) === true;
}
