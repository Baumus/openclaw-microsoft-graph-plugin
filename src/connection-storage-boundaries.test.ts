import { randomBytes } from "node:crypto";
import {
  chmodSync, existsSync, lstatSync, mkdtempSync, readFileSync, readdirSync, realpathSync,
  rmSync, symlinkSync, writeFileSync,
} from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { backup, DatabaseSync } from "node:sqlite";
import { afterEach, beforeEach, expect, it } from "vitest";
import { isolatedGeneration } from "./connection-host.js";
import { checkpointPage, feedUrl } from "./connection-page.js";
import { connectionQueue } from "./connection-queue.js";
import { retentionViews } from "./connection-retention.js";
import { openConnectionStorage } from "./connection-storage.js";
import { generationStore } from "./connection-store.js";
import { createVaultCredential } from "./credential-vault.js";
import { catalogPrincipal, tokenForAuthorizedOperation } from "./credential.js";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";
import {
  manageOneDriveCatalog, readOneDriveCatalog, replaceOneDriveCatalog, type CatalogSnapshot,
} from "./onedrive-catalog.js";

const key = randomBytes(32).toString("base64url");
const account = "work";
const principal = "a".repeat(64);
let state: string;
let dir: string;
beforeEach(() => {
  state = realpathSync(mkdtempSync(join(tmpdir(), "connection-boundaries-")));
  dir = join(state, "microsoft-graph-connections");
});
afterEach(() => rmSync(state, { recursive: true, force: true }));

const open = () => openConnectionStorage(state, account, key, principal);
function databasePath() {
  const files = readdirSync(dir);
  expect(files).toEqual([expect.stringMatching(/^[a-f0-9]{64}\.sqlite$/)]);
  return join(dir, files[0]);
}

it("452: creates a private directory, database and transient DELETE journal", () => {
  const storage = open();
  try {
    const file = databasePath();
    expect(lstatSync(dir).mode & 0o7777).toBe(0o700);
    expect(storage.db.prepare("PRAGMA journal_mode").get()?.journal_mode).toBe("delete");
    storage.db.exec("BEGIN IMMEDIATE; CREATE TABLE transient (id INTEGER)");
    try {
      for (const path of [file, file + "-journal"]) {
        const stat = lstatSync(path);
        expect(stat.isFile()).toBe(true);
        expect(stat.mode & 0o7777).toBe(0o600);
        expect(stat.nlink).toBe(1);
      }
      expect(storage.current(key)).toBe(true);
    } finally { storage.db.exec("ROLLBACK"); }
    expect(existsSync(file + "-journal")).toBe(false);
  } finally { storage.close(); }
});

it.each(["state", "directory", "database", "journal", "wal", "shm", "wal link", "shm link"])(
  "452: unsafe %s fences reads and publication and prevents reopening", kind => {
    const storage = open();
    const store = generationStore(storage.db, storage.key, { account, tenant: principal, principal, epoch: "v1" },
      () => storage.current(key));
    try {
      expect(store.publish(0, Buffer.from("synthetic-original"))).toBe(true);
      const file = databasePath();
      const original = readFileSync(file);
      const target = join(state, "sentinel");
      const sidecar = file + "-" + kind.split(" ")[0];
      if (kind === "directory" || kind === "state") chmodSync(kind === "directory" ? dir : state, 0o750);
      else if (kind === "database") chmodSync(file, 0o640);
      else if (kind.endsWith(" link")) {
        writeFileSync(target, "untouched", { mode: 0o600 });
        symlinkSync(target, sidecar);
      } else {
        writeFileSync(sidecar, "untouched", { mode: 0o600 });
        // Even private regular WAL/SHM files are forbidden in DELETE mode.
        if (kind === "journal") chmodSync(sidecar, 0o640);
      }
      expect(storage.current(key)).toBe(false);
      expect(() => store.read()).toThrow("obsolete_partition");
      expect(() => store.publish(1, Buffer.from("replacement"))).toThrow("obsolete_partition");
      expect(open).toThrow(kind === "state" ? "unsafe_connection_store" : "connection_store_unavailable");
      expect(readFileSync(file).equals(original)).toBe(true);
      if (kind.endsWith(" link")) expect(lstatSync(sidecar).isSymbolicLink()).toBe(true);
      if (["journal", "wal", "shm"].includes(kind.split(" ")[0]))
        expect(readFileSync(sidecar, "utf8")).toBe("untouched");
    } finally { store.close(); storage.close(); }
  },
);

async function authenticated() {
  const policy = graphPolicyFixture();
  const controller = new AbortController();
  const { signal } = controller;
  const client_info = Buffer.from(JSON.stringify({
    uid: "11111111-1111-1111-1111-111111111111", utid: "22222222-2222-2222-2222-222222222222",
  })).toString("base64url");
  const token = await tokenForAuthorizedOperation({
    stateDir: state, config: { credentialVaultKey: key }, policy, allowedScopes: ["Files.Read"], signal,
    fetchFn: async () => Response.json({ access_token: "synthetic-access", scope: "Files.Read", expires_in: 3600, client_info }),
  });
  const reader = retentionViews(policy.services.onedrive.allowed_roots)[0];
  const currentPrincipal = catalogPrincipal(signal, token)!;
  return { reader, currentPrincipal, signal, connect() {
    const lease = isolatedGeneration(state, account, undefined, key, { signal, token })!;
    const current = () => !signal.aborted && lease.valid!(key);
    const store = generationStore(lease.db, lease.key, lease, current);
    return { lease, store, current, close() { store.close(); lease.close?.(); controller.abort(); } };
  } };
}

async function provision() {
  await createVaultCredential(state, {
    clientId: "synthetic-client", refreshToken: "synthetic-refresh", tenant: "synthetic-tenant",
    scopes: ["Files.Read", "offline_access"],
  }, key);
}

it("452: a readable authenticated scoped snapshot cannot seed shared proof or receive shared updates", async () => {
  await provision();
  const { reader, currentPrincipal, signal, connect } = await authenticated();
  const { root } = reader;
  const scope = {
    directory: state, key: Buffer.from(key, "base64url"), account, root: "synthetic_documents",
    principal: currentPrincipal, agent: "fixture-reader", sessionGrant: "legacy-session",
    policyRevision: "p1", bindingRevision: "b1", authorized: () => true,
  };
  const legacy: CatalogSnapshot = {
    items: [{ identity: { drive: root.drive, item: "old" }, parent: root, name: "legacy-only.txt",
      kind: "file", version: "legacy-version", modifiedAt: Date.now(), aliases: ["legacy-only.txt"] }],
    targets: [{ identity: root, observedAt: Date.now(), coverage: "complete", checkpoint: "legacy-token" }],
  };
  expect(manageOneDriveCatalog(scope, "enable")).toBe("enabled");
  expect(replaceOneDriveCatalog(scope, legacy)).toBe(true);
  expect(readOneDriveCatalog(scope)).toEqual(legacy);
  const shared = connect();
  try {
    expect(shared.store.read().data).toBeUndefined();
    const cursors: (string | undefined)[] = [];
    const pass = connectionQueue([root], shared.current, async (_, cursor) => {
      cursors.push(cursor);
      return { changes: [], checkpoint: "shared-token" };
    }, shared.store, undefined, [reader], "synthetic-authority");
    const miss = () => pass.proveMiss(root, shared.current, reader.allowed, () => false);
    expect(miss()).toBeUndefined();
    await pass(signal);
    expect(cursors).toEqual([undefined]);
    expect(miss()).toBeDefined();
    const payload = shared.store.read().data!.toString();
    expect(payload).toContain("shared-token");
    expect(payload).not.toContain("legacy-");
  } finally { shared.close(); }
  expect(readOneDriveCatalog(scope)).toEqual(legacy);
  expect(manageOneDriveCatalog(scope, "status")).toBe("enabled");
});

it("452: minimizes authenticated blocks across reopen, reconfirmation and a host SQLite backup", async () => {
  await provision();
  // Enough actual projected metadata to spill beyond the compact 512 KiB representation.
  const names = Array.from({ length: 2400 }, (_, i) => "sync-name-" + i + "-" + "x".repeat(180));
  const cursors: (string | undefined)[] = [];
  for (const turn of [0, 1]) {
    const { reader, signal, connect } = await authenticated();
    const { root } = reader;
    const { store, current, lease, close } = connect();
    function inspect(source: typeof store, token: string) {
      const { revision, data } = source.read();
      const header = JSON.parse(data!.toString());
      expect(header.blocks).toBeGreaterThan(1);
      const id = JSON.stringify([root.drive, root.item]);
      expect(header).toEqual({
        format: 1, roots: [id], authority: "synthetic-authority", blocks: header.blocks,
        feeds: [], blockFeeds: [[id, token, names.length]],
      });
      expect(data!.toString()).not.toMatch(/excluded-|https:|sync-name-/);
      const rows = [...source.blocks(revision, header.blocks)].flatMap(bytes => JSON.parse(bytes.toString()));
      expect(rows).toEqual(names.map((name, i) => ({
        id: "file-" + i, parent: root.item, name, folder: false, version: "v1",
      })));
    }
    try {
      if (turn) inspect(store, "checkpoint-0");
      const pass = connectionQueue([root], current, async (target, cursor) => {
        cursors.push(cursor);
        return checkpointPage(target, {
          value: turn ? [] : names.map((name, i) => ({
            id: "file-" + i, name, eTag: "v1", file: { mimeType: "excluded-type" },
            parentReference: { driveId: root.drive, id: root.item, path: "/excluded-path", name: "excluded-parent" },
            webUrl: "https://example.invalid/excluded-web", content: "excluded-body",
            "@microsoft.graph.downloadUrl": "https://example.invalid/excluded-download",
            createdBy: { user: { displayName: "excluded-person" } },
          })),
          "@odata.deltaLink": feedUrl(target).split("?")[0] + "?token=checkpoint-" + turn,
        });
      }, store, undefined, [reader], "synthetic-authority");
      expect(pass.proveMiss(root, current, reader.allowed, () => false)).toBeUndefined();
      await pass(signal);
      inspect(store, "checkpoint-" + turn);
      const file = databasePath();
      const paths = [file];
      if (turn) {
        // Operator-owned destination, not a plugin export or a backup permission policy.
        const copy = join(state, "private-backup.sqlite");
        writeFileSync(copy, "", { mode: 0o600 });
        await backup(lease.db, copy);
        paths.push(copy);
        const db = new DatabaseSync(copy);
        try {
          const other = generationStore(db, randomBytes(32), lease, current);
          try { expect(other.read().data).toBeUndefined(); } finally { other.close(); }
          const restored = generationStore(db, lease.key, lease, current);
          try { inspect(restored, "checkpoint-1"); } finally { restored.close(); }
        } finally { db.close(); }
      }
      for (const path of paths)
        expect(readFileSync(path).toString("latin1")).not.toMatch(/excluded-|sync-name-|checkpoint-|synthetic-access/);
    } finally { close(); }
  }
  expect(cursors).toEqual([undefined, "checkpoint-0"]);
});
