import {it,expect,vi} from "vitest";
import {folderSnapshot} from "./connection-children.js";
const root={drive:"A",item:"a"};
const signal=new AbortController().signal;
const next="https://graph.microsoft.com/v1.0/drives/A/items/a/children?skip=2";
const child={id:"b",name:"B",folder:{},parentReference:{driveId:"A",id:"a"}};
it("450: stages all pages and nested folders before returning a snapshot",async()=>{
  const read=vi.fn().mockResolvedValueOnce({value:[child],"@odata.nextLink":next})
    .mockResolvedValueOnce({value:[]}).mockResolvedValueOnce({value:[
      {id:"c",name:"file",file:{},parentReference:{driveId:"A",id:"b"}}]});
  const pass=folderSnapshot(root,()=>true,read);
  expect(await pass(signal)).toBeUndefined();
  expect(await pass(signal)).toBeUndefined();
  expect((await pass(signal))?.map(x=>x.id)).toEqual(["b","c"]);
  expect(read.mock.calls[1]![0]).toBe(next);
  expect(read.mock.calls[2]![0]).toContain("/items/b/children?");
});
it.each([next.replace("/a/","/x/"),next.replace("graph.microsoft.com","example.org")])("rejects foreign snapshot cursors %s",async url=>{
  const pass=folderSnapshot(root,()=>true,async()=>({value:[],"@odata.nextLink":url}));
  await expect(pass(signal)).rejects.toThrow("invalid_cursor");
});
it("quarantines an in-flight snapshot on revocation",async()=>{
  let allowed=true;
  const pass=folderSnapshot(root,()=>allowed,async()=>{allowed=false;return {value:[child]};});
  await expect(pass(signal)).rejects.toThrow("obsolete_snapshot");
});
