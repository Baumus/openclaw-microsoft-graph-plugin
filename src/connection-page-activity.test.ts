import {expect,it,vi} from "vitest";
import {stageFeed,FeedFailure,type Change} from "./connection-feed.js";
import {logInconclusive} from "./connection-diagnostic.js";

it("450: distinguish recent discoveries from replay without refreshing on throttle",async()=>{
  vi.useFakeTimers();
  try{
    const file={id:"private",name:"private",parent:"private",folder:false};
    const folder={...file,id:"dir",folder:true};
    const changed={...file,version:"2"};
    const deleted={id:file.id,deleted:true} as const;
    const pages:Change[][]=[[file],[folder],[folder],[changed],[deleted],[file,folder],
      [file,{...folder,id:"new"}],[],[{...file,id:"another"}]];
    let i=0,retry=true;
    const pass=stageFeed({current:()=>true,priorRow:id=>id===file.id?file:undefined,commit:()=>true,
      load:async()=>{
        if(i===1 && retry){retry=false;throw new FeedFailure(429,"60");}
        return {changes:pages[i++],next:String(i)};
      }},{revision:"1",checkpoint:"private"});
    const signal=new AbortController().signal;
    await pass(signal,1);
    vi.advanceTimersByTime(60_000);
    expect(await pass(signal,1)).toMatchObject({throttled:{status:429}});
    expect(pass.paging?.(Date.now())).toMatchObject({activity:"replay",last:"extended"});
    for(const activity of ["folder","replay","changed","deleted","mixed_known","mixed_new",undefined,"file"]){
      await pass(signal,1);
      const sample=pass.paging?.(Date.now());
      expect(sample?.activity).toBe(activity);
      const lines:string[]=[];
      logInconclusive(line=>lines.push(line),"projection","incomplete_projection","link_unconfirmed",sample);
      expect(lines[0]).not.toContain("private");
      expect(JSON.parse(lines[0]).page_age).toBe(activity?"recent":undefined);
      expect(JSON.parse(lines[0]).page_activity).toBe(activity);
    }
    const info=vi.fn();
    logInconclusive(info,"projection","incomplete_projection","link_unconfirmed",
      {pages:"many",age:"long",activity:"private",last:"recent"} as never);
    expect(info.mock.calls[0][0]).not.toMatch(/page_activity|page_age|private/);
  }finally{vi.useRealTimers();}
});
