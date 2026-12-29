import assert from "node:assert/strict";
import { it } from "vitest";
import { childrenUrl, connectionCatalogOracle, referenceFiles } from "./fixtures/connection-catalog-oracle.js";

it("446: handles no shortcuts, one target, and two aliases even with ancestor cycles", () => {
  for (const count of [0, 1, 2]) {
    const { root, pages } = connectionCatalogOracle(count, "initial", true);
    const files = referenceFiles(root, pages);
    assert.equal(files.length, 1 + 6 * count);
    assert.deepEqual(files.filter(f => f.itemId === "shared-id"), [
      { driveId: "home", itemId: "shared-id", path: "Local/Common.txt" },
      ...Array.from({ length: count }, (_, i) => ({
        driveId: "site-0", itemId: "shared-id", path: `Link ${i}/Common.txt`,
      })),
    ]);
    assert.deepEqual(files.filter(f => f.itemId === "hit").map(f => f.path),
      Array.from({ length: count }, (_, i) => `Link ${i}/Nested/Needle-site-0.txt`));
  }
});

it("446: reaches the final nested-only hit beyond sixteen root pages", () => {
  const { root, pages } = connectionCatalogOracle(65);
  let url = childrenUrl(root);
  for (let n = 0; n < 16; n++) url = pages.get(url)!["@odata.nextLink"]!;
  assert.equal(pages.get(url)!.value.at(-1)!.id, "link-64");
  assert.equal(pages.get(url)!["@odata.nextLink"], undefined);
  const files = referenceFiles(root, pages);
  assert.equal(files.length, 391);
  assert.equal(new Set(files.map(f => JSON.stringify([f.driveId, f.itemId]))).size, 385);
  assert.deepEqual(files.filter(f => f.path.endsWith("Needle-site-64.txt")), [
    { driveId: "deep-site-64", itemId: "hit", path: "Link 64/Nested/Needle-site-64.txt" },
  ]);
  const deep = childrenUrl({ driveId: "deep-site-64", itemId: "folder" });
  pages.delete(pages.get(deep)!["@odata.nextLink"]!);
  assert.throws(() => referenceFiles(root, pages), /Missing/);
});

it("446: replaces stale identities or paths while preserving the other alias", () => {
  for (const change of ["initial", "retarget", "move", "remove"] as const) {
    const { root, pages } = connectionCatalogOracle(2, change);
    const files = referenceFiles(root, pages);
    const drive = change === "retarget" ? "replacement" : "site-0";
    const prefix = change === "move" ? "Local/" : "";
    assert.equal(files.length, change === "remove" ? 7 : 13);
    assert.deepEqual(files.filter(f => f.itemId === "hit").sort((a, b) => a.path.localeCompare(b.path)), [
      { driveId: "deep-site-0", itemId: "hit", path: "Link 0/Nested/Needle-site-0.txt" },
      ...(change === "remove" ? [] : [{
        driveId: "deep-" + drive, itemId: "hit", path: prefix + "Link 1/Nested/Needle-" + drive + ".txt",
      }]),
    ]);
  }
});
