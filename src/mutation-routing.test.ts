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

import { previewMoves } from "./onedrive-mutation.js";
it("previews only explicit files, with no writes or executable rows on conflict",async()=>{
  const files = ["a","b","c","d"];
  let occupied = false;
  const methods:string[]=[];
  const mock:typeof fetch = async(url,init)=>{
    methods.push(init?.method??"GET");
    const path = new URL(String(url)).pathname;
    if(path.endsWith("base:/year:")) return Response.json(folder("home","y","year","base"));
    const name=path.split("/").at(-1)!.slice(0,-1);
    const dest=path.includes("/y:/");
    if(dest && !(occupied && name==="b")) return new Response(null,{status:404});
    return Response.json({id:dest?"other":name,name,file:{},eTag:'"1"',parentReference:{driveId:"home",id:dest?"y":"base"}});
  };
  const preview=(paths:string[])=>previewMoves(root,paths,"year","test",undefined,mock);
  await expect(preview([...files,"e"])).rejects.toThrow("invalid_destination");
  expect(methods).toHaveLength(0);
  expect(await preview(files)).toMatchObject({blocked:false,rows:files.map(name=>({target:"year/"+name,expectedMove:expect.any(String)}))});
  expect((await preview(["a","a"])).rows.every(r=>r.duplicate)).toBe(true);
  occupied=true;
  const result=await preview(files);
  expect(result.blocked).toBe(true);
  expect(result.rows[1]?.collision).toBe(true);
  expect(result.rows.some(r=>"expectedMove" in r)).toBe(false);
  expect(new Set(methods)).toEqual(new Set(["GET"]));
});

it("reconciles an interrupted second move before resuming the untouched selection",async()=>{
  const applied:string[]=[];
  const files=["a","b","c","d"];
  const mock:typeof fetch=async(url,init)=>{
    const path=new URL(String(url)).pathname;
    if(path.endsWith("base:/year:")) return Response.json(folder("home","y","year","base"));
    const name=path.split("/").at(-1)!.replace(/:$/,"");
    if(init?.method==="PATCH"){
      applied.push(name);
      if(name==="b") throw Error("lost response");
    } else if(path.includes("/y:/")!==applied.includes(name)) return new Response(null,{status:404});
    return Response.json({id:name,name,file:{},eTag:'"1"',parentReference:{driveId:"home",id:applied.includes(name)?"y":"base"}});
  };
  const {moveVerified,moveFingerprint,inspectChild}=await import("./onedrive-mutation.js");
  async function run(paths:string[]){
    const preview=await previewMoves(root,paths,"year","test",undefined,mock);
    expect(preview.blocked).toBe(false);
    for(const row of preview.rows){
      const plan=await planMutation(root,row.relativePath,"year","test",undefined,mock);
      expect(row).toMatchObject({expectedMove:moveFingerprint(plan.identity)});
      const result=await moveVerified(root,row.relativePath,plan.source!,plan.destination,{destinationRelativePath:"year"},"test",undefined,mock);
      expect(result.verified).toBe(true);
    }
  }
  await expect(run(files)).rejects.toThrow("item_move_observed_after_uncertain_write");
  expect(applied).toEqual(["a","b"]);
  const year=await resolveMutationRoute(root,"year","folder","test",undefined,mock);
  expect((await inspectChild(year,"b","test",undefined,mock)).id).toBe("b");
  expect(await inspectChild({ref:{drive:"home",id:"base"},pathname:home},"b","test",undefined,mock)).toBeUndefined();
  await run(files.slice(2));
  expect(applied).toEqual(files);
});
