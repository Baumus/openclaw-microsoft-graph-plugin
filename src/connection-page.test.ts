import {it,expect} from "vitest";
import {decodePage,feedUrl} from "./connection-page.js";
const t={drive:"A",item:"a"};
const page={value:[{id:"1",name:"Shared",parentReference:{driveId:"A",id:"a"},
  remoteItem:{folder:{},id:"b",parentReference:{driveId:"B"}}}], "@odata.deltaLink":feedUrl(t)+"&token=x"};
it("449: accepts only metadata and extracts physical targets",()=>{
  expect(decodePage(t,page).changes).toEqual([{id:"1",parent:"a",name:"Shared",folder:true,target:{drive:"B",item:"b"}}]);
});
it.each(["https://example.org/",feedUrl({drive:"B",item:"a"}),feedUrl(t)+"#other",""])("449: rejects foreign or malformed cursors %s",cursor=>{
  expect(()=>decodePage(t,{...page,"@odata.deltaLink":cursor})).toThrow();
});
it("449: rejects missing target identity",()=>{
  expect(()=>decodePage(t,{...page,value:[{...page.value[0],remoteItem:{folder:{}}}]})).toThrow();
});

import {boundedFeedBody} from "./connection-page.js";
it("limits actual bytes even without trustworthy content-length",async()=>{
  await expect(boundedFeedBody(new Response("{}",{headers:{"content-length":"1"}}),1)).rejects.toThrow("oversize_page");
  await expect(boundedFeedBody(new Response("{}"),2)).resolves.toEqual({});
});
it("449: only the feed folder can omit a parent",()=>{
  const anchor={id:t.item,folder:{},parentReference:{driveId:t.drive}};
  expect(decodePage(t,{...page,value:[anchor,...page.value]})).toEqual(decodePage(t,page));
  for(const other of [{...anchor,id:"other",name:"bad"},{...anchor,parentReference:{driveId:"B"}}])
    expect(()=>decodePage(t,{...page,value:[other]})).toThrow();
});
it("449: accepts the exact folder anchor without parentReference",()=>{
  expect(decodePage(t,{...page,value:[{id:t.item,folder:{}},...page.value]})).toEqual(decodePage(t,page));
});
