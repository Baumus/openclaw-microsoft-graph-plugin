import { expect, it, vi } from "vitest";
import { createVerifiedFolder, resolveMutationRoute } from "./onedrive-mutation.js";
import type { AllowedRoot } from "./policy.js";

const root: AllowedRoot = { label:"example", path:"/Docs", drive_id:"lib", item_id:"docs", include_descendants:true,
  permissions:{read:true,write:true,delete:false}, agents:{} };
const parent = { id:"docs", folder:{}, parentReference:{ driveId:"lib", id:"top" } };
const name = "Büro 2027";
const folder = { id:"new", name, folder:{}, parentReference:{driveId:"lib",id:"docs"} };
function setup(mode: string) {
  let writes = 0;
  let found: unknown = mode === "file" ? {...folder, folder:undefined,file:{}} : mode === "existing" ? folder : undefined;
  const fetchFn = vi.fn<typeof fetch>(async (url,init) => {
    const path = decodeURIComponent(new URL(String(url)).pathname);
    if (path === "/v1.0/drives/lib/items/docs") return Response.json(parent);
    if (init?.method === "POST") {
      writes++;
      expect(path).toBe("/v1.0/drives/lib/items/docs/children");
      expect(JSON.parse(String(init.body))["@microsoft.graph.conflictBehavior"]).toBe(mode === "rename" ? "rename" : "fail");
      if (mode === "denied") return new Response(null,{status:403});
      if (mode === "conflict") return new Response(null,{status:409});
      found = mode === "rename" ? {...folder,name:name+" 1"} : mode === "wrong" ? {...folder,id:"different"} : folder;
      if (mode === "race") return new Response(null,{status:409});
      if (mode === "lost") throw Error("disconnected");
      return Response.json(mode === "rename" ? found : folder,{status:201});
    }
    expect(path).toBe("/v1.0/drives/lib/items/docs:/"+name+(mode === "rename" ? " 1" : "")+":");
    return found ? Response.json(found) : new Response(null,{status:404});
  });
  return { writes:()=>writes, run:async (requested=name) => {
    const route = await resolveMutationRoute(root,"","folder","fixture",undefined,fetchFn);
    return createVerifiedFolder(root,"",route,requested,mode === "rename" ? "rename" : "fail","fixture",undefined,fetchFn);
  }};
}

it.each(["create","rename"])("verifies actual Unicode child for %s", async mode => {
  const f = setup(mode);
  expect(await f.run()).toMatchObject({verified:true,created:true,relative_path:mode === "rename" ? name+" 1" : name});
  expect(f.writes()).toBe(1);
});
it.each([["existing","item_folder_exists",0],["file","item_file_conflict",0],["race","item_folder_exists",1],
  ["conflict","item_conflict_unresolved",1],["lost","item_folder_observed_after_uncertain_write",1],
  ["denied","provider_access_denied",1]] as const)("reconciles %s without duplicate creation",async (mode,error,count)=>{
  const f = setup(mode);
  await expect(f.run()).rejects.toThrow(error);
  expect(f.writes()).toBe(count);
});
it("never verifies mismatched identities",async ()=>{
  const f = setup("wrong");
  expect(await f.run()).toMatchObject({verified:false,incomplete:true,appliedButUnverified:true});
  expect(f.writes()).toBe(1);
});
it.each(["..","NUL","aux.txt","a.","~$work"," a","a/b"])("rejects reserved %s",async bad=>{
  const f = setup("create");
  await expect(f.run(bad)).rejects.toThrow("invalid_drive_name");
  expect(f.writes()).toBe(0);
});
