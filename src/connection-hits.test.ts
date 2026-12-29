import {it,expect,vi} from "vitest";
import {connectionQueue} from "./connection-queue.js";
import {exactConnectionHits} from "./connection-hits.js";
import {resolveOneDriveShortcutPath} from "./onedrive-shortcuts.js";
vi.mock("./onedrive-shortcuts.js",()=>({resolveOneDriveShortcutPath:vi.fn(async()=>({
  ref:{drive:"d",id:"f"},metadata:{id:"f",file:{},name:"hit",eTag:"v",parentReference:{id:"a"}}
}))}));
vi.mock("./graph.js",()=>({safeDriveItem:()=>({name:"hit"})}));
it.each([true,false])("preflights only relevant instruction paths, ready=%s",async ready=>{
  vi.clearAllMocks();
  const pass=connectionQueue([{drive:"d",item:"r"}],()=>true,async()=>({checkpoint:"done",changes:[
    ...["a","b"].flatMap(id=>[{id,name:id,parent:"r",folder:true},
      {id:id+"md",name:"AGENTS.md",parent:id,folder:false}]),
    {id:"f",parent:"a",name:"hit",version:"v",folder:false}
  ]}));
  const signal=new AbortController().signal;
  await pass(signal);
  const prepare=vi.fn(async()=>ready);
  const hits=await exactConnectionHits(pass,{drive_id:"d",item_id:"r",path:"/",label:"root",include_descendants:true,permissions:{read:true,write:false,delete:false},agents:{}},
    "mock",signal,"hit",()=>true,prepare);
  expect(prepare).toHaveBeenCalledWith(["","a"]);
  expect(resolveOneDriveShortcutPath).toHaveBeenCalledTimes(ready?1:0);
  expect(hits).toHaveLength(ready?1:0);
});
