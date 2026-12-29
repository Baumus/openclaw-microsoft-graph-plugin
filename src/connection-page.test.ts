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
import {resumeFeedUrl,checkpointPage} from "./connection-page.js";
it("452: persists only an opaque token and reconstructs the bound endpoint",()=>{
  const terminal=checkpointPage(t,{...page,"@odata.deltaLink":feedUrl(t)+"&token=a%2Bb%2Fc%3D"});
  expect(terminal.checkpoint).toBe("a+b/c=");
  expect(resumeFeedUrl(t,terminal.checkpoint)).toBe("https://graph.microsoft.com/v1.0/drives/A/items/a/delta?token=a%2Bb%2Fc%3D");
});
it.each(["token=&token=x","token=x&next=y","token=https%3A%2F%2Fexample.org","token=%00","$skiptoken=x"])("452: rejects ambiguous terminal token %s",query=>{
  expect(()=>checkpointPage(t,{...page,"@odata.deltaLink":feedUrl(t)+"&"+query})).toThrow();
});
it("452: an unsupported terminal form yields hints without persisted evidence",()=>{
  expect(checkpointPage(t,{value:[],"@odata.deltaLink":feedUrl(t)+"&opaque=1"}))
    .toEqual({changes:[],partial:true});
});
