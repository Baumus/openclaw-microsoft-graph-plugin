import {it,expect,vi,afterEach} from "vitest";
import {renameSync,copyFileSync,readFileSync,mkdirSync,mkdtempSync,realpathSync,rmSync,existsSync,readdirSync} from "node:fs";
import {inspect} from "node:util";
import {tmpdir} from "node:os";
import {join} from "node:path";
import {createVaultCredential} from "./credential-vault.js";
import {accountStateDir} from "./accounts.js";
import {graphPolicyFixture} from "./fixtures/graph-access-policy.js";
import {DatabaseSync} from "node:sqlite";
import {createDecipheriv,createHmac} from "node:crypto";
const entry=(await import(process.env.GRAPH_CONNECTION_ENTRY ?? "./index.js")).default;

// Read only the temporary synthetic service database, never host state.
function inspectFixture(path:string,key:string) {
  const db=new DatabaseSync(path,{readOnly:true});
  try {
    const principal=db.prepare("SELECT principal FROM connection_identity WHERE singleton=1").get()!.principal;
    const rows=db.prepare("SELECT id,rev,written,payload FROM connection_v1 WHERE payload IS NOT NULL").all();
    expect(rows).toHaveLength(1);
    const row=rows[0]!;
    const storage=createHmac("sha256",Buffer.from(key,"base64url"))
      .update(JSON.stringify(["msgraph-connection-storage-v1","work"])).digest();
    const secret=createHmac("sha256",storage)
      .update(JSON.stringify(["connection-v1","payload","work",principal,principal,"oauth-client-info-v1"])).digest();
    const blob=Buffer.from(row.payload as Uint8Array);
    const reader=createDecipheriv("aes-256-gcm",secret,blob.subarray(0,12));
    reader.setAAD(Buffer.concat([row.id as Uint8Array,Buffer.from(JSON.stringify([row.rev,row.written]))]));
    reader.setAuthTag(blob.subarray(12,28));
    const data=Buffer.concat([reader.update(blob.subarray(28)),reader.final()]).toString();
    expect(data).not.toContain("DISCARD_");
    return JSON.parse(data);
  } finally {db.close();}
}
const dirs:string[]=[];
afterEach(()=>{vi.useRealTimers();vi.unstubAllGlobals();vi.unstubAllEnvs();for(const d of dirs.splice(0))rmSync(d,{recursive:true,force:true});});
it.each(["active-invalid","disabled-retry","moved-db","failed-retirement","offline-reader","offline-route","offline-invalid","offline-malformed","readers","metadata","start","route-oauth","route-fetch","first-route","revoke-oauth","stop-oauth","revoke-fetch","stop-fetch","restart","drive-restart","drive-revoke-oauth","drive-revoke-proof"])("registered connection service: %s",async(mode)=>{
  const outer=realpathSync(mkdtempSync(join(process.platform==="linux"?"/tmp":tmpdir(),"connection-service-")));dirs.push(outer);
  const state=join(outer,"private");mkdirSync(state,{mode:0o700});
  vi.stubEnv("OPENCLAW_STATE_DIR",state);
  const key=Buffer.alloc(32,17).toString("base64url");
  const policy=graphPolicyFixture();
  const root=policy.services.onedrive.allowed_roots[0]!;
  root.path="/";delete root.agents_instructions;
  await createVaultCredential(accountStateDir(state,"work"),{clientId:"synthetic-client",tenant:"common",
    refreshToken:"synthetic-refresh",scopes:["Files.Read","offline_access"]},key);
  let service:any;
  const route={agentId:"fixture-reader",sessionKey:"synthetic",accountId:"work"};
  const config={sessionAccounts:mode==="first-route"?[]:mode.startsWith("route-")?[route]:undefined,enabled:true,credentialVaultKey:key,accounts:{work:policy}};
  const logs:string[]=[];
  const log=(...args:unknown[])=>{logs.push(inspect(args,{depth:null,maxStringLength:null,maxArrayLength:null}));};
  function checkMarkers(){
    const marker=/DISCARD_|keep\.xlsx/;
    expect(marker.test(logs.join("\n"))).toBe(false);
    const entries=readdirSync(outer,{recursive:true,withFileTypes:true});
    expect(entries.some(item=>item.isFile())).toBe(true);
    for(const item of entries){
      expect(item.isSymbolicLink()).toBe(false);
      expect(item.name).not.toMatch(marker);
      if(item.isFile())expect(marker.test(readFileSync(join(item.parentPath,item.name)).toString("latin1"))).toBe(false);
    }
  }
  const api={pluginConfig:config,runtime:{state:{resolveStateDir:()=>state}},
    registerService(s:any){if(s.id==="microsoft-graph-onedrive-catalog"){expect(service).toBeUndefined();service=s;}},registerGatewayMethod(){},registerTool(){},on(){},
    logger:{info:log,warn:log,error:log,debug:log,trace:log}};
  let entered=false,release!:()=>void;
  const gate=new Promise<void>(resolve=>{release=resolve;});
  let proofs=0;
  let requests=0,graphCalls=0,second=false;
  let unblock!:()=>void;
  const pending=new Promise<void>(resolve=>{unblock=resolve;});
  vi.stubGlobal("fetch",async(input:string)=>{
    requests++;
    const url=new URL(input);
    if(url.hostname==="login.microsoftonline.com"){
      entered=true;await gate;
      return Response.json({access_token:"synthetic-service-access",scope:"Files.Read",expires_in:30,
        client_info:mode.startsWith("drive-")?undefined:Buffer.from(JSON.stringify({uid:second?"33333333-3333-4333-8333-333333333333":"11111111-1111-4111-8111-111111111111",
          utid:"22222222-2222-4222-8222-222222222222"})).toString("base64url")});
    }
    if(url.pathname==="/v1.0/me/drive"){
      proofs++;
      if(mode==="drive-revoke-proof")config.enabled=false;
      return Response.json({id:"synthetic-drive",owner:{user:{id:second?"other":"original"}}});
    }
    if(mode==="readers" && !url.pathname.endsWith("/delta"))return Response.json({},{status:404});
    graphCalls++;
    if(mode.endsWith("-fetch") || (mode==="moved-db" && graphCalls===2))await pending;
    if(second)return Response.json({},{status:503});
    const value=mode.startsWith("offline-") || mode==="metadata" || mode==="readers"?[{id:"allowed",name:"keep.xlsx",file:{mimeType:"DISCARD_MIME"},
      parentReference:{driveId:"synthetic-drive",id:"synthetic-root",path:"DISCARD_PATH"},
      webUrl:"DISCARD_URL",description:"DISCARD_BODY",eTag:"v1"}]:[];
    url.searchParams.set("token","synthetic");
    return Response.json({value,"@odata.deltaLink":url.href});
  });
  entry.register(api as any);
  expect(service).toBeDefined();
  const sleep=setTimeout;
  vi.useFakeTimers({toFake:["readers","active-invalid","disabled-retry","moved-db","failed-retirement"].includes(mode)?["Date","setTimeout","clearTimeout"]:["setTimeout","clearTimeout"]});
  try {
    await service.start();
    if(mode==="first-route"){
      for(const routes of [[],[{...route,accountId:"other"}],[{...route,agentId:"main"}],[route,route]]) {
        config.sessionAccounts=routes;
        await vi.advanceTimersByTimeAsync(65000);
        expect(entered).toBe(false);
      }
      config.sessionAccounts=[route];
      await vi.advanceTimersToNextTimerAsync();
    }
    await vi.advanceTimersByTimeAsync(1000);
    for(let i=0;i<30&&!entered;i++)await new Promise(r=>sleep(r,20));
    expect(entered).toBe(true);
    let stopped:Promise<void>|undefined;
    if(mode==="route-oauth")config.sessionAccounts=[];
    if(mode==="revoke-oauth" || mode==="drive-revoke-oauth")config.enabled=false;
    if(mode==="stop-oauth")stopped=service.stop();
    release();
    const directory=join(state,"microsoft-graph-connections");
    const until=async(check:()=>boolean)=>{
      for(let i=0;i<150&&!check();i++)await new Promise(r=>sleep(r,20));
      expect(check()).toBe(true);
    };
    if(mode==="drive-revoke-proof")await until(()=>proofs>0);
    if(mode.endsWith("-oauth") || mode==="drive-revoke-proof"){
      expect(proofs).toBe(mode==="drive-revoke-proof"?1:0);
      await (stopped??service.stop());
      expect(graphCalls).toBe(0);
      expect(existsSync(directory)).toBe(false);
      return;
    }
    await until(()=>graphCalls>0);
    const files=readdirSync(directory).filter(x=>x.endsWith(".sqlite"));
    expect(files).toHaveLength(1);
    const count=()=>{
      const db=new DatabaseSync(join(directory,files[0]!),{readOnly:true});
      try {return Number(db.prepare("SELECT count(*) AS n FROM connection_v1 WHERE payload IS NOT NULL").get()?.n);}
      finally {db.close();}
    };
    if(mode.endsWith("-fetch")){
      if(mode==="route-fetch")config.sessionAccounts=[];
      else if(mode==="revoke-fetch")root.agents={};
      else stopped=service.stop();
      unblock();
      await new Promise(r=>sleep(r,50));
      await (stopped??service.stop());
      expect(count()).toBe(0);
      return;
    }
    await until(()=>count()===1);
    if(mode==="moved-db"){
      const file=join(directory,files[0]!);
      await service.stop();
      const prepare=vi.spyOn(DatabaseSync.prototype,"prepare");
      try {
        await service.start();
        await vi.advanceTimersByTimeAsync(1000);
        await until(()=>graphCalls===2);
        const handle=prepare.mock.contexts[prepare.mock.calls.findIndex(([sql])=>sql.includes("SELECT principal,epoch"))] as DatabaseSync;
        expect(handle.isOpen).toBe(true);
        renameSync(file,file+".moved");
        copyFileSync(file+".moved",file);
        const saved=readFileSync(file);
        prepare.mockClear();
        unblock();
        await until(()=>!handle.isOpen);
        expect(prepare.mock.calls.some(([sql])=>sql.endsWith("WHERE id=? AND payload IS NOT NULL"))).toBe(false);
        expect(readFileSync(file)).toEqual(saved);
        expect(readFileSync(file+".moved")).toEqual(saved);
        for(let i=0;i<8 && graphCalls===2;i++){
          await vi.advanceTimersByTimeAsync(15000);
          await new Promise(r=>sleep(r,50));
        }
        await until(()=>graphCalls>2);
        await service.stop();
        checkMarkers();
      } finally {prepare.mockRestore();}
      return;
    }
    if(mode==="active-invalid"){
      const file=join(directory,files[0]!);
      const saved=inspectFixture(file,key);
      const before=requests;
      Object.assign(policy.rules,{default:"allow"});
      await vi.advanceTimersByTimeAsync(65000);
      expect(requests).toBe(before);
      expect(count()).toBe(1);
      expect(inspectFixture(file,key)).toEqual(saved);
      checkMarkers();
      return;
    }
    if(mode==="failed-retirement" || mode==="disabled-retry"){
      const db=new DatabaseSync(join(directory,files[0]!));
      try {
        db.exec("CREATE TRIGGER reject_cleanup BEFORE UPDATE ON connection_v1 BEGIN SELECT RAISE(ABORT,'DISCARD'||'_RETIRE'); END");
        if(mode==="disabled-retry") config.enabled=false;
        else root.agents={};
        const before=requests;
        await vi.advanceTimersByTimeAsync(16000);
        expect(count()).toBe(1);
        expect(logs.join(" ")).toContain("storage");
        db.exec("DROP TRIGGER reject_cleanup");
        await vi.advanceTimersByTimeAsync(65000);
        expect(count()).toBe(0);
        expect(requests).toBe(before);
        checkMarkers();
      } finally {db.close();}
      return;
    }
    if(mode==="readers"){
      const file=join(directory,files[0]!);
      const original=inspectFixture(file,key);
      expect(JSON.stringify(original.feeds)).toContain("keep.xlsx");
      checkMarkers();
      const grant=root.agents["fixture-reader"]!;
      const changes: (typeof root.agents)[]=[{"fixture-reader":grant,"secondary-agent":grant},{"secondary-agent":grant}];
      for(const agents of changes){
        const before=graphCalls;
        const revision=()=>{
          const db=new DatabaseSync(file,{readOnly:true});
          try{return Number(db.prepare("SELECT rev FROM connection_v1 WHERE payload IS NOT NULL").get()?.rev);}
          finally{db.close();}
        };
        const previous=revision();
        root.agents={...agents};
        // Advance in worker-sized steps; allow real vault I/O to finish
        // before advancing the synthetic clock past a request deadline.
        for(let i=0;i<12 && graphCalls===before;i++){
          await vi.advanceTimersByTimeAsync(30000);
          await new Promise(r=>sleep(r,100));
        }
        expect(graphCalls).toBeGreaterThan(before);
        await until(()=>revision()>previous);
        expect(inspectFixture(file,key).authority).toEqual(original.authority);
        expect(inspectFixture(file,key).feeds).toEqual(original.feeds);
      }
      const atRevocation=requests;
      root.agents={};
      await vi.advanceTimersByTimeAsync(65000);
      await until(()=>!existsSync(file)||count()===0);
      await service.stop();
      const before=graphCalls;
      // Optional release qualification: boot the previous distribution on
      // the same synthetic state after the last reader was removed.
      const restart=process.env.GRAPH_ROLLBACK_ENTRY
        ? (await import(process.env.GRAPH_ROLLBACK_ENTRY)).default : entry;
      service=undefined;
      restart.register({...api} as any);
      expect(service).toBeDefined();
      await service.start();
      await vi.advanceTimersByTimeAsync(65000);
      await service.stop();
      expect(requests).toBe(atRevocation);
      expect(graphCalls).toBe(before);
      expect(!existsSync(file)||count()===0).toBe(true);
      checkMarkers();
      if(process.env.GRAPH_ROLLBACK_ENTRY){
        root.agents={"fixture-reader":grant};
        service=undefined;
        restart.register({...api} as any);
        expect(service).toBeDefined();
        await service.start();
        await vi.advanceTimersByTimeAsync(1000);
        await until(()=>graphCalls>before && count()===1);
        await service.stop();
        expect(inspectFixture(file,key).feeds).toEqual(original.feeds);
        checkMarkers();
      }
      return;
    }
    if(mode==="offline-malformed"){
      const before=requests;
      config.sessionAccounts=[route,route];
      await vi.advanceTimersByTimeAsync(65000);
      expect(requests).toBe(before);
      expect(count()).toBe(1);
    }
    await service.stop();
    if(mode.startsWith("offline-")){
      const file=join(directory,files[0]!);
      const saved=inspectFixture(file,key);
      expect(JSON.stringify(saved.feeds)).toContain("keep.xlsx");
      const before=requests;
      if(mode==="offline-malformed"){
        Object.assign(config.accounts,{other:policy});
        for(const routes of [
          {}, [null], [{...route,accountId:"missing"}], [{...route,agentId:7}], [{...route,sessionKey:7}], [{...route,accountId:7}],
          [{...route,agentId:" "}], [{...route,sessionKey:" "}], [{...route,accountId:" "}],
          [route,route], [route,{...route,accountId:"other"}],
        ]) {
          config.sessionAccounts=[];
          service=undefined;
          entry.register({...api} as any);
          Object.assign(config,{sessionAccounts:routes});
          await service.start();
          await vi.advanceTimersByTimeAsync(65000);
          await service.stop();
          expect(requests,JSON.stringify(routes)).toBe(before);
          expect(count(),JSON.stringify(routes)).toBe(1);
          expect(inspectFixture(file,key)).toEqual(saved);
        }
        checkMarkers();
        return;
      }
      if(mode==="offline-route") config.sessionAccounts=[];
      else root.agents={};
      service=undefined;
      entry.register({...api} as any);
      if(mode==="offline-invalid") Object.assign(policy.rules,{default:"allow"});
      await service.start();
      await vi.advanceTimersByTimeAsync(65000);
      await service.stop();
      expect(requests).toBe(before);
      if(mode==="offline-invalid") expect(inspectFixture(file,key)).toEqual(saved);
      else expect(count()).toBe(0);
      checkMarkers();
      return;
    }
    if(mode==="metadata"){
      const saved=inspectFixture(join(directory,files[0]!),key);
      expect(Object.keys(saved).sort()).toEqual(["authority","feeds","format","roots"]);
      expect(saved.feeds).toEqual([[JSON.stringify(["synthetic-drive","synthetic-root"]),"synthetic",
        [["allowed",{id:"allowed",name:"keep.xlsx",parent:"synthetic-root",folder:false,version:"v1"}]]]]);
    }
    if(mode==="drive-restart")expect(proofs).toBeGreaterThanOrEqual(2);
    if(mode==="restart" || mode==="drive-restart"){
      second=true;graphCalls=0;
      service=undefined;
      entry.register({...api} as any);
      expect(service).toBeDefined();
      await service.start();
      await vi.advanceTimersByTimeAsync(1000);
      await until(()=>graphCalls>0);
      await service.stop();
      expect(count()).toBe(0);
    }
  }finally{release();unblock();await service.stop();}
},10000);

async function registeredWorker(subtree:boolean,graph:(url:URL)=>Response|Promise<Response>){
  const outer=realpathSync(mkdtempSync(join(process.platform==="linux"?"/tmp":tmpdir(),"connection-worker-")));dirs.push(outer);
  const state=join(outer,"private");mkdirSync(state,{mode:0o700});
  vi.stubEnv("OPENCLAW_STATE_DIR",state);
  const key=Buffer.alloc(32,17).toString("base64url");
  const policy=graphPolicyFixture(),root=policy.services.onedrive.allowed_roots[0]!;
  if(!subtree){root.path="/";delete root.agents_instructions;}
  await createVaultCredential(accountStateDir(state,"work"),{clientId:"synthetic-client",tenant:"common",
    refreshToken:"synthetic-refresh",scopes:["Files.Read","offline_access"]},key);
  let service:any,tool:any;
  entry.register({pluginConfig:{enabled:true,credentialVaultKey:key,accounts:{work:policy}},
    runtime:{state:{resolveStateDir:()=>state}},registerService(s:any){if(s.id==="microsoft-graph-onedrive-catalog")service=s;},
    registerGatewayMethod(){},registerTool(factory:any){
      const ctx={agentId:"fixture-reader",sessionKey:"synthetic",sessionId:"synthetic-session"};
      const candidate=(typeof factory==="function"?factory:factory.create)(ctx);
      if(candidate.name==="onedrive_search")tool=candidate;
    },on(){},logger:{info(){},warn(){},error(){}}} as any);
  vi.stubGlobal("fetch",async(input:string)=>{
    const url=new URL(input),path=url.pathname;
    if(url.hostname==="login.microsoftonline.com") return Response.json({access_token:"synthetic-service-access",scope:"Files.Read",expires_in:3600,
      client_info:Buffer.from(JSON.stringify({uid:"11111111-1111-4111-8111-111111111111",utid:"22222222-2222-4222-8222-222222222222"})).toString("base64url")});
    if(path.endsWith("/me/drive"))return Response.json({id:root.drive_id});
    return graph(url);
  });
  const search=async(params:object)=>(await tool.execute("search",params)).details;
  return {service,root,state,key,search};
}

it.each(["success","wrong-drive","probe-403","page-403"])("449: registered trusted subtree: %s",async mode=>{
  const base="https://graph.microsoft.com/v1.0/drives/synthetic-drive/items/";
  const anchor=base+"synthetic-root",children=anchor+"/children",next=children+"?page=2";
  const probe=anchor+"?$select=id,parentReference,folder,remoteItem,file";
  const nested=base+"nested/children";
  const calls:string[]=[];
  const {service,state,key}=await registeredWorker(true,url=>{
    const route=url.searchParams.has("$select") && url.pathname.endsWith("/children")
      ? url.origin+url.pathname : url.href;
    calls.push(route);
    if(route===probe){
      if(mode==="probe-403")return Response.json({},{status:403});
      return Response.json({id:"synthetic-root",folder:{},parentReference:{driveId:mode==="wrong-drive"?"other":"synthetic-drive"}});
    }
    if(route===children)return Response.json({value:[{id:"nested",name:"Nested",folder:{},eTag:"v1",
      parentReference:{driveId:"synthetic-drive",id:"synthetic-root"}}],"@odata.nextLink":next});
    if(route===next && mode==="page-403")return Response.json({},{status:403});
    return Response.json({value:[]});
  });
  const expected=mode==="success"?[probe,children,next,nested]:mode==="page-403"?[probe,children,next]:[probe];
  const pause=setTimeout;
  vi.useFakeTimers({toFake:["Date","setTimeout","clearTimeout"]});
  try {
    await service.start();
    // Observe the next cycle too: a denied page must discard the queued nested folder.
    // Real storage I/O during discovery must not consume the refresh clock budget.
    for(let i=0;i<180 && calls.length<expected.length;i++){
      await vi.advanceTimersByTimeAsync(100);
      await new Promise(resolve=>pause(resolve,10));
    }
    expect(calls).toEqual(expected);
    for(let i=0;i<180 && calls.length===expected.length;i++){
      await vi.advanceTimersByTimeAsync(1000);
      await new Promise(resolve=>pause(resolve,10));
    }
    expect(calls).toEqual([...expected,probe]);
    const dir=join(state,"microsoft-graph-connections");
    const files=readdirSync(dir).filter(name=>name.endsWith(".sqlite"));
    expect(files).toHaveLength(1);
    const file=join(dir,files[0]!);
    if(mode==="wrong-drive"){
      const db=new DatabaseSync(file,{readOnly:true});
      try {expect(db.prepare("SELECT 1 FROM connection_v1 WHERE payload IS NOT NULL").get()).toBeUndefined();}
      finally {db.close();}
    } else expect(inspectFixture(file,key).feeds).toEqual([]);
  } finally {await service.stop();}
});

it.each([403,404,200])("530: registered worker keeps B paging after linked A probe %i",async status=>{
  const attempts:number[]=[],pages:number[]=[];
  let probe=0;
  const {service,root}=await registeredWorker(false,url=>{
    const path=url.pathname;
    if(path.endsWith("/A/delta")){
      attempts.push(Date.now());
      if(attempts.length===1)return Response.json({},{status:403});
    }
    if(path.endsWith("/items/A")){
      probe=Date.now();
      return Response.json({id:"A",folder:{},parentReference:{driveId:"A"}},{status});
    }
    if(path.endsWith("/B/delta")){
      pages.push(Date.now());
      if(!url.searchParams.has("page"))return Response.json({value:[],"@odata.nextLink":url.origin+path+"?page=2"});
    }
    const value=path.includes("/synthetic-root/")?links:[];
    return Response.json({value,...(path.endsWith("/delta")&&{"@odata.deltaLink":url.origin+path+"?token=done"})});
  });
  const links=["A","B"].map(id=>({id:"link"+id,name:id,eTag:"v1",folder:{},
    parentReference:{driveId:root.drive_id,id:root.item_id},remoteItem:{id,folder:{},parentReference:{driveId:id}}}));
  const pause=setTimeout;
  vi.useFakeTimers({toFake:["Date","setTimeout","clearTimeout"]});
  try {
    service.start();
    // Give the synthetic vault I/O time to settle between worker ticks.
    for(let i=0;i<180 && pages.length<2;i++){
      await vi.advanceTimersByTimeAsync(100);
      await new Promise(resolve=>pause(resolve,10));
      if(probe && Date.now()-probe===5000 && pages.length<2)await vi.advanceTimersByTimeAsync(55000);
    }
    expect(probe).toBeGreaterThan(0);
    expect(pages).toHaveLength(2);
    expect(attempts[0]).toBeLessThan(pages[0]!);
    expect(pages[0]).toBeLessThan(probe);
    expect(attempts).toHaveLength(1);
    expect(pages[1]!-probe).toBeLessThan(5000);
  } finally {await service.stop();}
});

it("450: registered worker backfills unchanged shortcuts after a live grant expansion",async()=>{
  const cursors:(string|null)[]=[];
  const link={id:"alias",name:"Shared",folder:{},eTag:"v1",
    parentReference:{driveId:"synthetic-drive",id:"synthetic-root"},
    remoteItem:{id:"linked",folder:{},parentReference:{driveId:"B"}}};
  const child={id:"unchanged",name:"Archive.pdf",file:{},eTag:"v1",
    parentReference:{driveId:"B",id:"linked"}};
  let waiting=false,release!:()=>void;
  const gate=new Promise<void>(resolve=>{release=resolve;});
  const {service,root,state,key,search}=await registeredWorker(false,async url=>{
    const path=url.pathname;
    const cursor=url.searchParams.get("token");
    const page=(value:unknown[],token:string)=>Response.json({value,
      "@odata.deltaLink":url.origin+path+"?token="+token});
    if(path.endsWith("/synthetic-root"))return Response.json({id:"synthetic-root",folder:{},parentReference:{driveId:"synthetic-drive"}});
    if(path.endsWith("/alias"))return Response.json(link);
    if(path.endsWith("/linked"))return Response.json(link.remoteItem);
    if(path.endsWith("/synthetic-root/delta")){
      cursors.push(cursor);
      // The provider never changes: incremental requests have no events.
      return page(cursor?[]:[link],root.shortcut_bindings?"filtered":"complete");
    }
    if(path.endsWith("/synthetic-root/children"))return Response.json({value:[link]});
    if(path.endsWith("/linked/delta")){
      waiting=true;
      await gate;
      return page(cursor?[]:[child],"linked-end");
    }
    return Response.json({error:{code:"itemNotFound"}},{status:404});
  });
  root.agents_instructions="trusted";
  root.shortcut_bindings=[];
  const pause=setTimeout;
  vi.useFakeTimers({toFake:["Date","setTimeout","clearTimeout"]});
  const advance=async(done:()=>boolean)=>{
    for(let i=0;i<200 && !done();i++){
      await vi.advanceTimersByTimeAsync(1000);
      await new Promise(resolve=>pause(resolve,10));
    }
    expect(done()).toBe(true);
  };
  const coverage=async()=>{
    const result=await search({accountId:"work",rootLabel:root.label,mode:"filename_exact",
      query:"Absent.pdf",findAll:false,search_strategy:"fast"});
    expect(result.error).toBeUndefined();
    return result.coverage;
  };
  try {
    await service.start();
    await advance(()=>cursors.length===2);
    const dir=join(state,"microsoft-graph-connections");
    const db=join(dir,readdirSync(dir).find(name=>name.endsWith(".sqlite"))!);
    const feeds=()=>inspectFixture(db,key).feeds;
    expect(feeds()).toEqual([]);
    expect(waiting).toBe(false);
    delete root.shortcut_bindings;
    await advance(()=>waiting);
    expect(cursors).toEqual([null,null,null]);
    expect(JSON.stringify(feeds())).not.toMatch(/filtered|Archive.pdf/);
    const partial=await coverage();
    expect(partial.catalog_status).toBe("partial");
    expect(partial.catalog_no_match).not.toBe(true);
    expect(partial.catalog_as_of).toBeUndefined();
    release();
    await advance(()=>feeds().length===2);
    expect(JSON.stringify(feeds())).toContain("Archive.pdf");
    expect(await coverage()).toMatchObject({catalog_status:"synced",catalog_no_match:true});
  } finally {release();await service.stop();}
},10000);
