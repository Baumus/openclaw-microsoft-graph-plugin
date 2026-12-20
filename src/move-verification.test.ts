import { it,expect,vi } from "vitest";
import { moveVerified,planMutation } from "./onedrive-mutation.js";
import type {AllowedRoot} from "./policy.js";

const root:AllowedRoot={label:"demo",drive_id:"d",item_id:"r",path:"/Demo",include_descendants:true,
  permissions:{read:true,write:true,delete:false},agents:{}};
const child=(id:string,name:string,parent:string)=>({id,name,parentReference:{driveId:"d",id:parent}});
function setup(mode:string) {
  const file={...child("f","a.txt","r"),file:{},eTag:'"v1"'};
  const dest={...child("b","B","r"),folder:{}};
  const patches:string[]=[];
  let moved: typeof file | undefined;
  const fetchFn=vi.fn<typeof fetch>(async (url,init)=>{
    const path=new URL(String(url)).pathname.replace("/v1.0/drives/d/items/","");
    if(init?.method==="PATCH"){
      patches.push(path);
      expect(new Headers(init.headers).get("If-Match")).toBe('"v1"');
      if(mode==="stale"||mode==="denied") return new Response(null,{status:mode==="stale"?412:403});
      const body=JSON.parse(String(init.body));
      moved={...file,...child("f",body.name??file.name,body.parentReference?.id??"r")};
      if(mode==="lost") throw Error("unavailable");
      return Response.json(moved);
    }
    if(path==="r:/a.txt:"&&!moved) return Response.json(file);
    if(path==="r:/B:") return Response.json(dest);
    if(mode==="collision") return Response.json({...file,...child("other","a.txt","b")});
    if(moved&&mode!=="unverified"&&path===moved.parentReference.id+":/"+moved.name+":") return Response.json(moved);
    return new Response(null,{status:404});
  });
  return {patches,run:async ()=>{
    const destinationRelativePath=mode==="rename"||mode==="same"?undefined:"B";
    const name=mode==="rename"||mode==="both"?"x.txt":mode==="same"?"a.txt":undefined;
    const plan=await planMutation(root,"a.txt",destinationRelativePath,"test",undefined,fetchFn);
    return moveVerified(root,"a.txt",plan.source!,plan.destination,{name,destinationRelativePath},"test",undefined,fetchFn);
  }};
}
it.each([["move","B/a.txt"],["rename","x.txt"],["both","B/x.txt"],["same","a.txt"]])("verifies %s",async(mode,path)=>{
  const f=setup(mode);
  expect(await f.run()).toMatchObject({verified:true,relative_path:path,item:{id:"f"}});
  expect(f.patches).toEqual(mode==="same"?[]:["f"]);
});
it.each([["collision","item_name_conflict"],["stale","item_version_changed"],["denied","provider_access_denied"],
  ["lost","item_move_observed_after_uncertain_write"]])("stops on %s",async(mode,error)=>{
  const f=setup(mode);
  await expect(f.run()).rejects.toThrow(error);
  expect(f.patches).toEqual(mode==="collision"?[]:["f"]);
});
it("marks failed readback partial",async()=>{
  const f=setup("unverified");
  expect(await f.run()).toMatchObject({verified:false,appliedButUnverified:true});
  expect(f.patches).toEqual(["f"]);
});
