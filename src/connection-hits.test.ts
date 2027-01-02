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

it.each(["incomplete","ambiguous"] as const)("M1-route: projection %s keeps identity proof mandatory",async cause=>{
  const {scopedCandidates}=await import("./connection-view.js");
  const file={id:"f",parent:"r",name:"hit",version:"v",folder:false};
  const link={id:"l",parent:"r",name:"link",folder:true,target:{drive:"b",item:"missing"}};
  const candidates:ReturnType<typeof connectionQueue>["candidates"]=(root,gate,match,limit)=>
    scopedCandidates(root,{...gate,source:t=>t.item==="r"?
      [file,cause==="ambiguous"?{...file,id:"other"}:link]:undefined},match,limit);
  const prepare=vi.fn(async()=>true);
  vi.mocked(resolveOneDriveShortcutPath).mockClear();
  const phases:string[]=[];
  if(cause==="incomplete") vi.mocked(resolveOneDriveShortcutPath).mockResolvedValueOnce({
    ref:{drive:"d",id:"f"},metadata:{id:"f",file:{},name:"hit",eTag:"v",parentReference:{id:"r"}}
  } as Awaited<ReturnType<typeof resolveOneDriveShortcutPath>>);
  const hits=await exactConnectionHits({candidates} as ReturnType<typeof connectionQueue>,
    {drive_id:"d",item_id:"r",path:"/",label:"root",include_descendants:true,permissions:{read:true,write:false,delete:false},agents:{}},
    "mock",new AbortController().signal,"hit",()=>true,prepare,"",false,false,(p,reason)=>phases.push(reason??p));
  if(cause==="incomplete"){
    expect(hits).toMatchObject([{relative_path:"hit",alias_paths:["hit"]}]);
    expect(prepare).toHaveBeenCalledWith([""]);
    expect(resolveOneDriveShortcutPath).toHaveBeenCalledTimes(1);
    expect(phases).toEqual(["projection","prepare","verify"]);
    return;
  }
  expect(hits).toEqual([]);
  expect(prepare).not.toHaveBeenCalled();
  expect(resolveOneDriveShortcutPath).not.toHaveBeenCalled();
  expect(phases).toEqual(["projection","ambiguous_alias"]);
});

it.each([true,false])("M1-route: missing instruction acknowledgement excludes only its path, reverse=%s",async reverse=>{
  const root={drive:"d",item:"r"},signal=new AbortController().signal;
  const aliases=["ready","pending"];
  if(reverse)aliases.reverse();
  const queue=connectionQueue([root],()=>true,async t=>({checkpoint:"done",changes:t.drive==="d"?
    aliases.map(id=>({id,name:id,parent:"r",folder:true,target:{drive:"b",item:"a"}})):
    [{id:"f",parent:"a",name:"hit",version:"v",folder:false}]}));
  await queue(signal);
  await queue(signal);
  const resolve=vi.mocked(resolveOneDriveShortcutPath);
  resolve.mockClear();
  resolve.mockResolvedValueOnce({ref:{drive:"b",id:"f"},metadata:{
    id:"f",file:{},name:"hit",eTag:"v",parentReference:{id:"a"}}} as Awaited<ReturnType<typeof resolveOneDriveShortcutPath>>);
  const prepare=vi.fn(async(dirs:string[])=>!dirs.includes("pending"));
  const hits=await exactConnectionHits(queue,{drive_id:"d",item_id:"r",path:"/",label:"root",include_descendants:true,
    permissions:{read:true,write:false,delete:false},agents:{}},"mock",signal,"hit",()=>true,prepare);
  expect(prepare).toHaveBeenCalledWith(["","pending"]);
  expect(prepare).toHaveBeenCalledWith(["","ready"]);
  expect(resolve.mock.calls.map(call=>call[1])).toEqual(["ready/hit"]);
  expect(hits).toMatchObject([{relative_path:"ready/hit",alias_paths:["ready/hit"]}]);
});

it.each([[100,false],[100,true],[200,false],[200,true]] as const)(
  "451: %i protected matches do not consume the physical or route budget, reverse=%s",async(count,reverse)=>{
  const root={drive:"d",item:"r"},signal=new AbortController().signal;
  const folders=["a","protected"];
  if(reverse) folders.reverse();
  const queue=connectionQueue([root],()=>true,async()=>({checkpoint:"done",changes:[
    ...folders.map(id=>({id,name:id,parent:"r",folder:true})),
    ...Array.from({length:count},(_,i)=>({id:"hidden"+i,name:"hit "+i,parent:"protected",version:"v",folder:false})),
    {id:"f",name:"hit",parent:"a",version:"v",folder:false},
  ]}));
  await queue(signal);
  const resolve=vi.mocked(resolveOneDriveShortcutPath);
  resolve.mockClear();
  const prepare=vi.fn(async(dirs:string[])=>!dirs.includes("protected"));
  const hits=await exactConnectionHits(queue,{drive_id:"d",item_id:"r",path:"/",label:"root",include_descendants:true,
    permissions:{read:true,write:false,delete:false},agents:{}},"mock",signal,"hit",()=>true,prepare,"",false,true);
  expect(hits).toMatchObject([{relative_path:"a/hit",alias_paths:["a/hit"]}]);
  expect(prepare).toHaveBeenCalledTimes(2);
  expect(prepare).toHaveBeenCalledWith(["","protected"]);
  expect(prepare).toHaveBeenCalledWith(["","a"]);
  expect(resolve.mock.calls.map(call=>call[1])).toEqual(["a/hit"]);
});
