import { afterEach, expect, it, vi } from "vitest";
import { downloadOneDriveFile } from "./attachment-download.js";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";
import { createCopy, replaceOriginal, unchanged, version } from "./routine-drive.js";

afterEach(() => { vi.unstubAllGlobals(); });

function fixture() {
  const root = graphPolicyFixture().services.onedrive.allowed_roots[0];
  root.path = "/";
  const parentReference = {driveId:root.drive_id, id:root.item_id};
  const link = {id:"alias", name:"Link", parentReference,
    remoteItem:{id:"target", parentReference:{driveId:"library"}}};
  const file = {id:"file", name:"report.docx", file:{}, eTag:"revision",
    parentReference:{driveId:"library", id:"target"}};
  const fetch = vi.fn(async (url: string, init?: RequestInit) => {
    if (init?.method && init.method !== "GET") throw new Error("unexpected write");
    if (url.includes(":/Link:")) return Response.json(link);
    if (url.includes("/library/items/target?")) return Response.json({
      id:"target", name:"Folder", folder:{}, parentReference:{driveId:"library"}});
    if (url.includes(":/report.docx:")) return Response.json(file);
    throw new Error("unexpected URL");
  });
  vi.stubGlobal("fetch", fetch);
  const signal = new AbortController().signal;
  const read = () => version(root,"Link/report.docx","synthetic",signal);
  return {root, link, file, read, fetch, signal};
}

it("binds the whole legacy route even if a different alias leads to identical bytes and item", async () => {
  const {read,link,file} = fixture();
  const pin = await read();
  unchanged(pin, await read());
  link.id = "replacement";
  const moved = await read();
  expect(() => unchanged(pin,moved)).toThrow("document_version_conflict");
  link.id = "alias";
  file.eTag = "later";
  const changed = await read();
  expect(() => unchanged(pin,changed)).toThrow("document_version_conflict");
});

it("stops a transient alias swap before requesting content", async () => {
  const {root, read, link, fetch, signal} = fixture();
  const pin = await read();
  link.id = "different";
  await expect(downloadOneDriveFile({root, relativePath:pin.relativePath, expectedRoute:pin,
    token:"synthetic", signal})).rejects.toThrow("document_version_conflict");
  expect(fetch.mock.calls.some(([url]) => url.endsWith("/content"))).toBe(false);
});

it("resolves direct children of an explicitly empty inventory but refuses unbound links", async () => {
  const {root,read,file,signal} = fixture();
  root.shortcut_bindings = [];
  await expect(read()).rejects.toThrow("item_not_found");
  file.parentReference = {driveId:root.drive_id,id:root.item_id};
  await expect(version(root,file.name,"synthetic",signal)).resolves.toMatchObject({id:file.id});
});

it("refuses bad parentage and missing versions", async () => {
  const {file,read} = fixture();
  file.parentReference.id = "elsewhere";
  await expect(read()).rejects.toThrow("invalid_provider_response");
  file.parentReference.id = "target";
  file.eTag = "";
  await expect(read()).rejects.toThrow("invalid_document_version");
});

it("never authorizes replacement or creation through a resolved route", async () => {
  const {root,read,fetch,signal} = fixture();
  const pin = await read();
  fetch.mockClear();
  await expect(replaceOriginal(root,pin,"synthetic",signal,Buffer.alloc(1),vi.fn(),vi.fn())).resolves.toBe("failed");
  await expect(createCopy(root,"new.docx","synthetic",signal,Buffer.alloc(1))).rejects.toThrow("unsupported_document_destination");
  expect(fetch).not.toHaveBeenCalled();
});
