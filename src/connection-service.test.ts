import {it,expect,vi,afterEach} from "vitest";
import {mkdirSync,mkdtempSync,realpathSync,rmSync,existsSync,readdirSync} from "node:fs";
import {tmpdir} from "node:os";
import {join} from "node:path";
import {createVaultCredential} from "./credential-vault.js";
import {accountStateDir} from "./accounts.js";
import {graphPolicyFixture} from "./fixtures/graph-access-policy.js";
import {DatabaseSync} from "node:sqlite";
import entry from "./index.js";
const dirs:string[]=[];
afterEach(()=>{vi.useRealTimers();vi.unstubAllGlobals();vi.unstubAllEnvs();for(const d of dirs.splice(0))rmSync(d,{recursive:true,force:true});});
it.each(["start","route-oauth","route-fetch","first-route","revoke-oauth","stop-oauth","revoke-fetch","stop-fetch","restart","drive-restart","drive-revoke-oauth","drive-revoke-proof"])("registered connection service: %s",async(mode)=>{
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
  const api={pluginConfig:config,runtime:{state:{resolveStateDir:()=>state}},
    registerService(s:any){service=s;},registerGatewayMethod(){},registerTool(){},on(){},
    logger:{info(){},warn(){},error(){}}};
  let entered=false,release!:()=>void;
  const gate=new Promise<void>(resolve=>{release=resolve;});
  let proofs=0;
  let graphCalls=0,second=false;
  let unblock!:()=>void;
  const pending=new Promise<void>(resolve=>{unblock=resolve;});
  vi.stubGlobal("fetch",async(input:string)=>{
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
    graphCalls++;
    if(mode.endsWith("-fetch"))await pending;
    if(second)return Response.json({},{status:503});
    return Response.json({value:[],"@odata.deltaLink":url.href+"&token=synthetic"});
  });
  entry.register(api as any);
  expect(service).toBeDefined();
  const sleep=setTimeout;
  vi.useFakeTimers({toFake:["setTimeout","clearTimeout"]});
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
    await service.stop();
    if(mode==="drive-restart")expect(proofs).toBeGreaterThanOrEqual(2);
    if(mode==="restart" || mode==="drive-restart"){
      second=true;graphCalls=0;
      entry.register({...api} as any);
      await service.start();
      await vi.advanceTimersByTimeAsync(1000);
      await until(()=>graphCalls>0);
      await service.stop();
      expect(count()).toBe(0);
    }
  }finally{release();unblock();await service.stop();}
},10000);
