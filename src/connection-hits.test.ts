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

it.each([false,true])("selects the strongest verified alias regardless of traversal order, reverse=%s",async reverse=>{
  vi.clearAllMocks();
  const paths=["Shared/hit","Shared Archive/hit"];
  if(reverse) paths.reverse();
  const queue={candidates:async (_root:unknown,view:any,match:(path:string)=>boolean)=>{
    const files=paths.map(path=>({path,driveId:"d",itemId:"f"}));
    for(const file of files) {
      expect(match(file.path)).toBe(true);
      view.allowed(file.path,{parent:"a",name:"hit",version:"v"});
      expect(await view.revalidate(file)).toBe(true);
    }
    return {files:files.slice(0,1)};
  }} as unknown as ReturnType<typeof connectionQueue>;
  const hits=await exactConnectionHits(queue,{drive_id:"d",item_id:"r",path:"/",label:"root",include_descendants:true,permissions:{read:true,write:false,delete:false},agents:{}},
    "mock",new AbortController().signal,"shared archive hit",()=>true,async()=>true,"",false,true);
  expect(resolveOneDriveShortcutPath).toHaveBeenCalledTimes(2);
  expect(hits).toMatchObject([{relative_path:"Shared Archive/hit",alias_paths:["Shared Archive/hit","Shared/hit"]}]);
});

it.each(["incomplete","ambiguous"] as const)("projection withholds %s hints before provider effects",async cause=>{
  const {scopedCandidates}=await import("./connection-view.js");
  const file={id:"f",parent:"r",name:"hit",version:"v",folder:false};
  const link={id:"l",parent:"r",name:"link",folder:true,target:{drive:"b",item:"missing"}};
  const candidates:ReturnType<typeof connectionQueue>["candidates"]=(root,gate,match,limit)=>
    scopedCandidates(root,{...gate,source:t=>t.item==="r"?
      [file,cause==="ambiguous"?{...file,id:"other"}:link]:undefined},match,limit);
  const prepare=vi.fn(async()=>true);
  vi.mocked(resolveOneDriveShortcutPath).mockClear();
  const phases:string[]=[];
  const hits=await exactConnectionHits({candidates} as ReturnType<typeof connectionQueue>,
    {drive_id:"d",item_id:"r",path:"/",label:"root",include_descendants:true,permissions:{read:true,write:false,delete:false},agents:{}},
    "mock",new AbortController().signal,"hit",()=>true,prepare,"",false,false,(p,reason)=>phases.push(reason??p));
  expect(hits).toEqual([]);
  expect(prepare).not.toHaveBeenCalled();
  expect(resolveOneDriveShortcutPath).not.toHaveBeenCalled();
  expect(phases).toEqual(["projection",cause==="ambiguous"?"ambiguous_alias":"incomplete_projection"]);
});
