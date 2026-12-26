import {afterEach, expect,it,vi} from "vitest";
import {checkRoutine,routineProgram} from "./routine-schema.js";
import {createCopy,unchanged,version,verifyBytes} from "./routine-drive.js";
import type {AllowedRoot} from "./policy.js";
import {createHash} from "node:crypto";

const root={label:"documents",drive_id:"drive",item_id:"root"} as AllowedRoot;
const pin={rootLabel:"documents",drive:"drive",root:"root",id:"original",etag:"A",relativePath:"Orders.xlsx"};
const metadata={id:"original",file:{},name:"Orders.xlsx",parentReference:{driveId:"drive"},eTag:"A"};
const signal=new AbortController().signal;
afterEach(()=>vi.unstubAllGlobals());

it.each([{etag:"B"},{id:"other"},{drive:"other"},{root:"other"},{relativePath:"renamed"}])("rejects changed source %j",delta=>{
  expect(()=>unchanged(pin,{...pin,...delta})).toThrow("document_version_conflict");
});
it("checks the original item bytes and brackets readback with version checks",async()=>{
  const mock=vi.fn().mockResolvedValueOnce(Response.json(metadata)).mockResolvedValueOnce(new Response("A"))
    .mockResolvedValueOnce(Response.json({...metadata,eTag:"B"}));
  vi.stubGlobal("fetch",mock);
  const a=await version(root,pin.relativePath,"synthetic",signal);
  await expect(verifyBytes(root,a,"synthetic",signal,createHash("sha256").update("A").digest("hex"))).rejects.toThrow("document_version_conflict");
  expect(mock.mock.calls[1][0]).toContain("/items/original/content");
});
it.each([201,409,412,504])("makes only one create attempt (%i)",async status=>{
  const mock=vi.fn(async(_url:string,_init:RequestInit)=>new Response(null,{status}));
  vi.stubGlobal("fetch",mock);
  const call=createCopy(root,"new.xlsx","synthetic",signal,Buffer.from("data"));
  if(status===504)await expect(call).rejects.toThrow("uncertain");
  else expect(await call).toBe(status===201?"accepted":"conflict");
  expect(mock).toHaveBeenCalledTimes(1);
  expect(mock.mock.calls[0][0]).toContain("/content?@microsoft.graph.conflictBehavior=fail");
  expect(mock.mock.calls[0][1]).toMatchObject({method:"PUT",redirect:"error",headers:{"if-none-match":"*"}});
});
const read={action:"read_range",sheet:"Orders",range:"A1"};
const copy={rootLabel:"documents",relativePath:"new.xlsx"};
it("rejects mixed actions, read destinations, bad shapes and invalid sources",()=>{
  for(const request of [{intent:read,copy},{intent:read,replaceOriginal:true},
    {intent:{...read,action:"set_values",values:[[{type:"clear"}]]},copy,replaceOriginal:true},
    {intent:{action:"replace_text",scope:"body",find:"x",replacement:"y",expectedCount:1},replaceOriginal:true},{intent:{...read,code:"data"}},{intent:{...read,table:"Orders"}},
    {intent:{...read,action:"set_values",values:[[{type:"clear"}],[{type:"clear"},{type:"clear"}]]}},
    {intent:{action:"merge_pdf",parts:[{source:2}]}},{intent:{action:"extract_pdf",ranges:[{start:2,end:1}]}}])
    expect(()=>checkRoutine(request,1)).toThrow();
});
it.each([read,{action:"extract_pdf"},{action:"replace_text",scope:"body",find:"marker",replacement:""}])("fits worker bounds: $action",async intent=>{
  expect(checkRoutine({intent},1).write).toBe(false);
  expect(Buffer.byteLength(await routineProgram(intent,false))).toBeLessThanOrEqual(32768);
});

it("restricts bounded Word reads to one input and no destination",async()=>{
  for(const intent of [{action:"outline"},{action:"read_body",limit:1},{action:"read_section",position:2}]){
    expect(checkRoutine({intent},1)).toEqual({extension:"docx",write:false});
    expect(()=>checkRoutine({intent},2)).toThrow();
    expect(()=>checkRoutine({intent,copy:{rootLabel:"A",relativePath:"copy.docx"}},1)).toThrow();
    expect(()=>checkRoutine({intent,replaceOriginal:true},1)).toThrow();
    expect(Buffer.byteLength(await routineProgram(intent,false))).toBeLessThanOrEqual(32768);
  }
  for(const intent of [{action:"read_section"},{action:"outline",limit:101},{action:"read_body",offset:-1}])
    expect(()=>checkRoutine({intent},1)).toThrow();
});

it("restricts Excel lookup to one read-only input and one operator per criterion",()=>{
  const intent={action:"find_rows",table:"Orders",criteria:[{column:"Status",blank:true}]};
  expect(checkRoutine({intent},1).write).toBe(false);
  expect(()=>checkRoutine({intent},2)).toThrow();
  expect(()=>checkRoutine({intent,replaceOriginal:true},1)).toThrow();
  expect(()=>checkRoutine({intent,copy:{rootLabel:"A",relativePath:"copy.xlsx"}},1)).toThrow();
  expect(()=>checkRoutine({intent:{...intent,criteria:[{column:"Status",blank:true,contains:"X"}]}},1)).toThrow();
});
