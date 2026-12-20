import { planMutation, resolveMutationRoute } from "./onedrive-mutation.js";
import { expect, it, vi } from "vitest";
import { driveCreateFolder, drivePath } from "./graph.js";
import { resolveOneDriveShortcutPath, resolvePinnedMutation } from "./onedrive-shortcuts.js";
import type { AllowedRoot } from "./policy.js";

const root: AllowedRoot = { label: "files", path: "/", drive_id: "home", item_id: "base",
  include_descendants: true, permissions: { read: true, write: true, delete: false }, agents: {} };
const pin = { path: "Link", alias_drive_id: "home", alias_item_id: "alias", drive_id: "lib", item_id: "docs" };
const home = "/drives/home/items/base";
const lib = "/drives/lib/items/docs";
const folder = (driveId: string, id: string, name: string, parent: string) =>
  ({ id, name, folder: {}, parentReference: { driveId, id: parent } });
function fixture() {
  const calls: string[] = [];
  const fetchFn = vi.fn<typeof fetch>(async (url, init) => {
    const path = new URL(String(url)).pathname.slice("/v1.0".length);
    calls.push((init?.method ?? "GET") + " " + path);
    if (path === home + ":/Link:") return Response.json({ ...folder("home","alias","Link","base"),
      remoteItem: folder("lib","docs","Documents","top") });
    if (path === lib) return Response.json(folder("lib","docs","Documents","top"));
    if (path === home + ":/Local:") return Response.json(folder("home","local","Local","base"));
    if (path === lib + ":/a.txt:") return Response.json({ id:"a", name:"a.txt", file:{}, eTag:'"v1"', parentReference:{driveId:"lib",id:"docs"} });
    throw Error("unexpected request");
  });
  return { calls, fetchFn };
}

it("contrasts legacy read and existing-file identity with the logical fallback path", async () => {
  const { calls, fetchFn } = fixture();
  const file = await resolveOneDriveShortcutPath(root,"Link/a.txt","test",undefined,fetchFn,undefined,undefined,undefined,false,true);
  expect(file.pathname).toBe("/drives/lib/items/a");
  expect(file.metadata.eTag).toBe('"v1"');
  expect(calls).toEqual(["GET "+home+":/Link:", "GET "+lib, "GET "+lib+":/a.txt:"]);
  expect(drivePath(root,"Link","/children")).toBe(home+":/Link:/children");
  expect(drivePath(root,"Link/a.txt")).toBe(home+":/Link/a.txt:");
});

it("distinguishes empty pins from legacy discovery", async () => {
  const { calls, fetchFn } = fixture();
  await expect(resolveOneDriveShortcutPath({...root,shortcut_bindings:[]},"Link","test",undefined,fetchFn)).rejects.toThrow("item_not_found");
  expect(calls).toEqual(["GET "+home+":/Link:"]);
});

it("resolves the bound parent and source independently by physical identity", async () => {
  const { calls, fetchFn } = fixture();
  const bound = {...root,shortcut_bindings:[pin]};
  for (const mode of ["item","update"] as const) {
    const source = await resolvePinnedMutation(bound,"Link/a.txt",mode,"test",undefined,fetchFn);
    expect(source?.pathname).toBe("/drives/lib/items/a");
    expect(calls.splice(0)).toEqual(["GET "+home+":/Link:", "GET "+lib, "GET "+lib+":/a.txt:"]);
  }
  expect((await resolvePinnedMutation(bound,"Link","folder","test",undefined,fetchFn))?.pathname).toBe(lib);
  expect(calls).toEqual(["GET "+home+":/Link:", "GET "+lib]);
});

it("distinguishes ordinary and direct-library boundaries", async () => {
  const { calls, fetchFn } = fixture();
  expect((await resolvePinnedMutation({...root,shortcut_bindings:[]},"Local","folder","test",undefined,fetchFn))?.pathname).toBe("/drives/home/items/local");
  expect(calls).toEqual(["GET "+home+":/Local:"]);
  const direct = {...root,drive_id:"lib",item_id:"docs",path:"/Documents"};
  expect(drivePath(direct,"","/children")).toBe(lib+"/children");
  expect(drivePath(direct,"a.txt")).toBe(lib+":/a.txt:");
});

it.each([
  ["existing name",lib,409,"item_conflict"],
  ["no visible duplicate",lib,409,"item_conflict"],
  ["wrong logical parent",home+":/Link:",409,"item_conflict"],
  ["missing provider grant",lib,403,"access_denied"],
] as const)("injected response: %s never triggers a second POST", async (scenario,parent,status,code) => {
  const children = scenario === "existing name" ? ["Year"] : [];
  const calls: string[] = [];
  const fetchFn = vi.fn<typeof fetch>(async (url,init) => {
    calls.push(init?.method+" "+new URL(String(url)).pathname);
    return Response.json({error:{code:children.includes("Year")?"nameAlreadyExists":"unknown"}},{status});
  });
  await expect(driveCreateFolder(root,"Link","Year","fail","test",undefined,fetchFn,parent)).rejects.toThrow(code);
  expect(calls).toEqual(["POST /v1.0"+parent+"/children"]);
});

it.each([root, {...root, shortcut_bindings: []}])("refuses unbound folder and file mutations before crossing a mount", async candidate => {
  for (const kind of ["folder", "item"] as const) {
    const { calls, fetchFn } = fixture();
    await expect(resolveMutationRoute(candidate,kind === "folder" ? "Link" : "Link/a.txt",kind,"test",undefined,fetchFn))
      .rejects.toThrow("access_denied_shortcut_binding_required");
    expect(calls).toEqual(["GET "+home+":/Link:"]);
  }
});

it("requires a unique pin and denies moving a boundary itself", async () => {
  const { calls, fetchFn } = fixture();
  const bound = {...root, shortcut_bindings:[pin]};
  await expect(resolveMutationRoute(bound,"Link","item","test",undefined,fetchFn)).rejects.toThrow("access_denied");
  await expect(resolveMutationRoute({...root,shortcut_bindings:[pin,{...pin,path:"link"}]},"Link","folder","test",undefined,fetchFn))
    .rejects.toThrow("ambiguous_shortcut_binding");
  expect(calls).toEqual([]);
  const file = await resolveMutationRoute(bound,"Link/a.txt","item","test",undefined,fetchFn);
  expect(file.pathname).toBe("/drives/lib/items/a");
  expect(file.eTag).toBe('"v1"');
});

it("rejects cross-drive moves and traversal without writes", async () => {
  const { calls, fetchFn } = fixture();
  const bound = {...root, shortcut_bindings:[pin]};
  await expect(planMutation(bound,"Link/a.txt","Local","test",undefined,fetchFn)).rejects.toThrow("invalid_destination");
  expect(calls.splice(0)).toEqual(["GET "+home+":/Link:", "GET "+lib, "GET "+lib+":/a.txt:", "GET "+home+":/Local:"]);
  await expect(planMutation(bound,"../a.txt","Link","test",undefined,fetchFn)).rejects.toThrow("invalid_relative_path");
  expect(calls).toEqual([]);
});

it("changes the approval identity when the source version changes", async () => {
  const { fetchFn } = fixture();
  const bound = {...root, shortcut_bindings:[pin]};
  const before = await planMutation(bound,"Link/a.txt","Link","test",undefined,fetchFn);
  const changed: typeof fetch = async (input,init) => {
    const response = await fetchFn(input,init);
    const item = await response.json();
    return Response.json(item.file ? {...item,eTag:'"v2"'} : item);
  };
  const after = await planMutation(bound,"Link/a.txt","Link","test",undefined,changed);
  expect(after.identity).not.toEqual(before.identity);
});
