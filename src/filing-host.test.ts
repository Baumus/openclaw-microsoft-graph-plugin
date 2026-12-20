import {it,expect,vi,afterEach} from "vitest";
import {createHash,randomBytes,randomUUID} from "node:crypto";
import {mkdtempSync,rmSync} from "node:fs";
import {join} from "node:path";
import {tmpdir} from "node:os";
import {rememberShortcutTarget,shortcutCacheFile} from "./onedrive-shortcut-target-cache.js";
import {createVaultCredential} from "./credential-vault.js";
import {graphPolicyFixture} from "./fixtures/graph-access-policy.js";

const dirs:string[]=[];
afterEach(()=>{vi.unstubAllGlobals();vi.unstubAllEnvs();for(const dir of dirs.splice(0))rmSync(dir,{recursive:true,force:true})});

it.each(["direct","linked","legacy","authorized","upgrade","trusted","prior-conflict"])("filing through registered tools %s",async mode=>{
  const linked=mode!=="direct";
  const dir=mkdtempSync(join(tmpdir(),"filing-"));
  dirs.push(dir);
  vi.stubEnv("OPENCLAW_STATE_DIR",dir);
  const key=randomBytes(32).toString("base64url");
  const policy=graphPolicyFixture();
  const root=policy.services.onedrive.allowed_roots[0];
  if(mode==="trusted"){root.path="/";root.agents_instructions="trusted";}
  else delete root.agents_instructions;
  const agentId="fixture-reader";
  root.agents={[agentId]:{permissions:{read:true,write:true,delete:false}}};
  if((mode==="upgrade" || mode==="trusted"))root.agents["readonly"]={permissions:{read:true,write:false,delete:false}};
  let remoteId="b";
  const prefix=linked?"Library/":"";
  Object.assign(root,{drive_id:linked?"A":"B",item_id:linked?"a":"b",shortcut_bindings:linked?
    [{path:"Library",alias_drive_id:"A",alias_item_id:"link",drive_id:"B",item_id:"b"}]:[]});
  if(mode==="prior-conflict" || mode==="legacy" || (mode==="upgrade" || mode==="trusted")) Reflect.deleteProperty(root,"shortcut_bindings");
  const item=(id:string,name:string,parent:string,file=false)=>({id,name,eTag:'"v1"',parentReference:{driveId:"B",id:parent},...(file?{file:{}}:{folder:{}})});
  const names=["Jan","Feb","Mar","Apr"].map(n=>n+".pdf");
  const rows:any[]=[item("b","Documents","top"),item("in","Inbox","b"),item("out","Archive","b"),
    ...[...names,"other.pdf","letter.pdf"].map((n,i)=>item("f"+i,n,"in",true))];
  const bytes=new Map(rows.filter(r=>r.file).map(r=>[r.id,Buffer.from("synthetic:"+r.name)]));
  const digest=(id:string)=>createHash("sha256").update(bytes.get(id)!).digest("hex");
  const original=rows.filter(r=>r.file).map(r=>digest(r.id));
  const writes:string[]=[];
  vi.stubGlobal("fetch",async(input:string,init:any={})=>{
    const url=new URL(input);
    if(url.hostname==="login.microsoftonline.com") return Response.json({access_token:"test",expires_in:3600,scope:"Files.Read Files.ReadWrite"});
    const path=decodeURIComponent(url.pathname.slice(5));
    if(path.endsWith("/AGENTS.md:"))return Response.json({error:{code:"itemNotFound"}},{status:404});
    if(path==="/drives/A/items/a")return Response.json({id:"a",folder:{},parentReference:{driveId:"A"}});
    if(path==="/drives/A/items/a/children")return Response.json({value:[{id:"link",name:"Library",folder:{},parentReference:{driveId:"A",id:"a"},remoteItem:{...rows[0],id:remoteId}}]});
    if(path==="/drives/A/items/a:/Library:") return Response.json({id:"link",name:"Library",folder:{},parentReference:{driveId:"A",id:"a"},remoteItem:{...rows[0],id:remoteId}});
    const match=path.match(/^\/drives\/B\/items\/([^:/]+)(?::\/(.+):|\/children)?$/);
    if(!match) throw Error("unexpected request");
    const [,id,child]=match;
    let row=rows.find(r=>r.id===id);
    if(child) for(const name of child.split("/")) row=rows.find(r=>r.parentReference.id===row?.id&&r.name===name);
    if(!row) return Response.json({},{status:404});
    if(init.method==="POST"){
      const {name}=JSON.parse(init.body);
      writes.push("POST:"+name);
      row=item("dir"+name,name,row.id);
      rows.push(row);
      if(name==="2026") return Response.json({},{status:409});
    }else if(init.method==="PATCH"){
      const change=JSON.parse(init.body);
      writes.push("PATCH:"+id);
      if(change.parentReference) row.parentReference.id=change.parentReference.id;
      if(change.name) row.name=change.name;
      if(id==="f1") throw Error("response lost");
    }else if(init.method && init.method!=="GET") throw Error("unexpected method");
    return Response.json(row);
  });
  await createVaultCredential(dir,{tenant:"common",clientId:"test",refreshToken:"fixture",scopes:["Files.Read","Files.ReadWrite","offline_access"]},key);
  const entry=(process.env.RC_ENTRY?await import(process.env.RC_ENTRY):await import("./index.js")).default;
  const tools:any={},hooks:any={},context={agentId,sessionId:randomUUID()};
  entry.register({pluginConfig:{enabled:true,policy,credentialVaultKey:key},runtime:{state:{resolveStateDir:()=>dir}},
    registerService(service:any){hooks[service.id]=service},
    registerTool(factory:any){const t=(typeof factory==="function"?factory:factory.create)(context);tools[t.name]=t},
    on(name:string,h:any){hooks[name]=h},logger:{info:vi.fn(),warn:vi.fn(),error:vi.fn()}} as any);
  if((mode==="upgrade" || mode==="trusted")){
    const unchanged=structuredClone(policy);
    await hooks["microsoft-graph-folder-upgrade"].start();
    expect(policy).toEqual(unchanged);
  }
  async function call(toolName:string,args:any){
    const params={rootLabel:root.label,...args},toolCallId=randomUUID();
    const gate=await hooks.before_tool_call({toolName,toolCallId,params},context);
    if(gate?.block)return {error:gate.blockReason};
    await gate?.requireApproval?.onResolution("allow-once");
    return (await tools[toolName].execute(toolCallId,gate?.params??params)).details;
  }
  if(mode==="prior-conflict"){
    await rememberShortcutTarget(shortcutCacheFile(dir,[root.label,"A","a","Library"]),"/drives/B/items/prior");
    await hooks["microsoft-graph-folder-upgrade"].start();
    expect((await call("onedrive_create_folder",{parentRelativePath:"Library",name:"New"})).error).toBeTruthy();
    expect(writes).toEqual([]);
    return;
  }
  const archive=prefix+"Archive",year=archive+"/2026",dest=year+"/Monthly";
  const mkdir=(parentRelativePath:string,name:string)=>call("onedrive_create_folder",{parentRelativePath,name});
  const move=(args:any)=>call("onedrive_metadata_update",args);
  if(mode==="legacy" || mode==="authorized" || (mode==="upgrade" || mode==="trusted")){
    const parent=prefix+"Old/03/Auszu\u0308ge";
    const source=prefix+"Old/04/Transfers/January";
    const target=prefix+"New/04";
    rows.push(item("old","Old","b"),item("m3","03","old"),item("nfd","Auszu\u0308ge","m3"),
      item("doc","one.pdf","nfd",true),item("m4","04","old"),item("tx","Transfers","m4"),
      item("jan","January","tx"));
    for(const id of ["left","right"]) rows.push(item(id,id,"jan"),item(id+"p","sample.pdf",id,true),item(id+"x","sample.xml",id,true));
    const one=(relativePath:string,destinationRelativePath:string)=>move({relativePath,destinationRelativePath,moveSources:[relativePath]});
    const letter=parent+"/one.pdf";
    const folder=parent+"/Letters";
    if(mode==="legacy"){
      for(const result of [await mkdir(prefix.slice(0,-1),"New"),await mkdir(parent,"Letters"),
        await one(letter,folder),await one(source,target)])
        expect(result.error).toBe("access_denied_shortcut_binding_required");
      expect(writes).toEqual([]);
      return;
    }
    if((mode==="upgrade" || mode==="trusted")){
      const denied=await hooks.before_tool_call({toolName:"onedrive_create_folder",toolCallId:randomUUID(),
        params:{rootLabel:root.label,parentRelativePath:"Library",name:"Denied"}},{...context,agentId:"readonly"});
      expect(denied?.block).toBe(true);
      expect(writes).toEqual([]);
    }
    for(const [path,name] of [["Library","New"],["Library/New","04"],[parent,"Letters"]] as const)
      expect(await mkdir(path,name)).toMatchObject({verified:true});
    const subtree=()=>JSON.stringify(rows.filter(r=>["jan","left","right"].includes(r.parentReference.id)));
    const children=subtree();
    expect((await one(source,source+"/left")).error).toBeTruthy();
    expect((await move({relativePath:source,destinationRelativePath:target,moveSources:[source,prefix+"Inbox/Jan.pdf"]})).error).toBeTruthy();
    for(const [relativePath,destinationRelativePath] of [[letter,folder],[source,target]] as const){
      const count=writes.length;
      const preview=await one(relativePath,destinationRelativePath);
      expect(preview).toMatchObject({preview:true,blocked:false,mutationApplied:false});
      expect(writes.length).toBe(count);
      const expectedMove=preview.rows[0].expectedMove;
      expect(expectedMove).toMatch(/^[a-f0-9]{64}$/);
      if((mode==="upgrade" || mode==="trusted")){
        remoteId="replacement";
        rows.push(item(remoteId,"Documents","top"));
        await hooks["microsoft-graph-folder-upgrade"].start();
        expect((await move({relativePath,destinationRelativePath,expectedMove})).error).toBeTruthy();
        expect(writes.length).toBe(count);
        remoteId="b";
        rows.pop();
      }
      expect(await move({relativePath,destinationRelativePath,expectedMove})).toMatchObject({verified:true});
    }
    expect(rows.find(r=>r.id==="jan")?.parentReference.id).toBe("dir04");
    expect(subtree()).toBe(children);
    expect(writes).toEqual(["POST:New","POST:04","POST:Letters","PATCH:doc","PATCH:jan"]);
    return;
  }
  expect(await mkdir(archive,"2026")).toMatchObject({error:"item_folder_exists"});
  expect(await mkdir(year,"Monthly")).toMatchObject({verified:true});
  expect(await move({relativePath:prefix+"Inbox/letter.pdf",destinationRelativePath:year,name:"Filed.pdf"})).toMatchObject({verified:true});
  const paths=names.map(n=>prefix+"Inbox/"+n);
  async function preview(moveSources:string[]){
    const count=writes.length;
    const p=await move({relativePath:moveSources[0],destinationRelativePath:dest,moveSources});
    expect(p).toMatchObject({preview:true,blocked:false,mutationApplied:false});
    expect(writes.length).toBe(count);
    return p.rows.map(({relativePath,destinationRelativePath,expectedMove}:any)=>({relativePath,destinationRelativePath,expectedMove}));
  }
  const batch=await preview(paths);
  const count=writes.length;
  expect(await move({...batch[0],rootLabel:"outside"})).toHaveProperty("error");
  const first=rows.find(r=>r.id==="f0");
  first.eTag='"changed"';
  expect(await move(batch[0])).toMatchObject({error:"item_version_changed"});
  first.eTag='"v1"';
  expect(writes.length).toBe(count);
  expect(await move(batch[0])).toMatchObject({verified:true});
  expect(await move(batch[1])).toMatchObject({error:"item_move_observed_after_uncertain_write"});
  expect(rows.find(r=>r.id==="f1").parentReference.id).toBe("dirMonthly");
  for(const next of await preview(paths.slice(2)))expect(await move(next)).toMatchObject({verified:true});
  expect(writes).toEqual(["POST:2026","POST:Monthly","PATCH:f5","PATCH:f0","PATCH:f1","PATCH:f2","PATCH:f3"]);
  expect(rows.filter(r=>r.parentReference.id==="dirMonthly").map(r=>r.name)).toEqual(names);
  expect(rows.filter(r=>r.parentReference.id==="in").map(r=>r.name)).toEqual(["other.pdf"]);
  expect(rows.filter(r=>r.file).map(r=>digest(r.id))).toEqual(original);
},30000);
