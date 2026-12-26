import { expect, it } from "vitest";
import { documentReadiness } from "./documents.js";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";

const cfg = {enabled:true,policy:graphPolicyFixture(),documentRuntime:{
  agents:["main"],image:"a".repeat(64),trustedDedicatedHost:true as const}};
const ctx = {agentId:"main",requesterSenderId:"fixture-requester",sessionId:"fixture-session",
  sessionKey:"agent:main:test",runId:"fixture-run",assertInvocationCurrent:()=>{}};
it.each([
  [cfg,ctx,true,"eligible"],
  [cfg,{...ctx,requesterSenderId:undefined},false,"document_requester_missing"],
  [cfg,{...ctx,assertInvocationCurrent:()=>{throw Error("fixture-stale")}},false,"document_context_denied"],
  [{...cfg,documentRuntime:undefined},ctx,false,"document_runtime_unavailable"],
  [cfg,{...ctx,agentId:"other"},false,"document_context_denied"],
] as const)("checks document admission offline %#",(config,context,eligible,reason)=>{
  const report=documentReadiness(config,context);
  expect(report).toMatchObject({configured:!!config.documentRuntime,eligible,reason,runtimeHealth:"unknown",nextAction:expect.any(String)});
  expect(JSON.stringify(report)).not.toContain("fixture-");
});

import entry from "./index.js";
import { vi } from "vitest";
import { randomBytes } from "node:crypto";
it("discovers named-only accounts offline without exposing retired accounts or identities",async()=>{
  const factories:any[]=[];
  const {policy,...runtime}=cfg;
  entry.register({
    pluginConfig:{...runtime,credentialVaultKey:randomBytes(32).toString("base64url"),
      accounts:{work:policy,retired:policy},retiredAccountIds:{retired:true}},
    runtime:{state:{resolveStateDir:()=>"/synthetic-state"}},
    registerTool:(factory:any)=>factories.push(typeof factory==="function"?factory:factory.create),
    on:vi.fn(),logger:{info:vi.fn(),warn:vi.fn(),error:vi.fn()}
  } as any);
  const tool=factories.map(f=>f(ctx)).find(t=>t?.name==="microsoft_graph_capabilities");
  const report={accountId:"work",documentReadiness:{configured:true,eligible:true,runtimeHealth:"unknown"}};
  const all=(await tool.execute("overview",{})).details;
  expect(all).toMatchObject({ok:true,accounts:[report]});
  expect(JSON.stringify(all)).not.toMatch(/fixture-requester|fixture-run|retired/);
  expect((await tool.execute("one",{accountId:"work"})).details).toMatchObject(report);
});

it("reports workflow policy separately from runtime and live evidence",async()=>{
  const factories:any[]=[];
  const policy=graphPolicyFixture();
  entry.register({pluginConfig:{...cfg,policy,credentialVaultKey:randomBytes(32).toString("base64url")},
    runtime:{state:{resolveStateDir:()=>"/synthetic-state"}},
    registerTool:(f:any)=>factories.push(typeof f==="function"?f:f.create),
    on:vi.fn(),logger:{info:vi.fn(),warn:vi.fn(),error:vi.fn()}
  } as any);
  const discover=async(agentId:string)=>{
    const tool=factories.map(f=>f({...ctx,agentId})).find(t=>t?.name==="microsoft_graph_capabilities");
    return (await tool.execute("overview",{})).details.workflows;
  };
  expect(await discover("main")).toMatchObject({
    mime:{policy:"allowed",runtimeHealth:"unknown",liveVerification:"unknown"},
    filing:{policy:"denied"},documents:{eligible:false},search:{policy:"denied"}
  });
  expect(await discover("fixture-reader")).toMatchObject({
    mime:{policy:"denied"},literal:{policy:"allowed"},search:{policy:"allowed"},
    documents:{policy:"allowed",eligible:false}
  });
});

it("keeps ambiguous selectors fail-closed and refreshes the workflow map after revocation",async()=>{
  const policy=graphPolicyFixture();
  policy.services.onedrive.allowed_roots[0]!.agents.main!.permissions!.read=true;
  const inspect=async(enabled:boolean,stale=false)=>{
    const factories:any[]=[];
    const {policy:_,...runtime}=cfg;
    entry.register({pluginConfig:{...runtime,credentialVaultKey:randomBytes(32).toString("base64url"),
      accounts:{work:policy,other:policy},retiredAccountIds:enabled?{}:{work:true}},
      runtime:{state:{resolveStateDir:()=>"/synthetic-state"}},
      registerTool:(f:any)=>factories.push(typeof f==="function"?f:f.create),
      on:vi.fn(),logger:{info:vi.fn(),warn:vi.fn(),error:vi.fn()}
    } as any);
    const tools=factories.map(f=>f(stale?{...ctx,assertInvocationCurrent(){throw Error("stale")}}:ctx));
    const invoke=async(name:string,args:any)=>(await tools.find(t=>t?.name===name).execute("inspect",args)).details;
    if(enabled&&!stale)expect(await invoke("onedrive_search",{mode:"auto",rootLabel:"synthetic_documents",query:"report",accountId:"work"})).toMatchObject({ok:false,error:"access_denied"});
    if(!enabled) {
      const denied=await invoke("microsoft_graph_capabilities",{accountId:"work"});
      expect(denied).toMatchObject({ok:false,error:"access_denied"});
      expect(denied).not.toHaveProperty("workflows");
      expect(denied).not.toHaveProperty("roots");
    }
    return (await invoke("microsoft_graph_capabilities",{})).accounts;
  };
  const accounts=await inspect(true);
  expect(accounts).toHaveLength(2);
  expect(accounts[0]).toMatchSnapshot("authorized connection");
  const map=accounts[0].workflows;
  expect(Object.keys(map)).toEqual(["search","literal","mime","filing","documents"]);
  expect(Object.keys(map.search)).toEqual(["tool","implemented","policy","runtimeHealth","liveVerification","requires"]);
  expect(map.documents).toMatchObject({eligible:true,runtimeHealth:"unknown"});
  expect(map.filing.policy).toBe("allowed");
  expect((await inspect(true,true))[0].workflows.documents.eligible).toBe(false);
  delete policy.services.mail!.agents.main;
  delete policy.services.onedrive.allowed_roots[0]!.agents.main;
  const revoked=(await inspect(true))[0];
  expect(revoked.roots).toEqual([]);
  expect(revoked.workflows.mime.policy).toBe("denied");
  expect(revoked.workflows.filing.policy).toBe("denied");
  expect(revoked.workflows.documents.eligible).toBe(false);
  expect(revoked).toMatchSnapshot("after grant removal");
  expect((await inspect(false)).map((a:any)=>a.accountId)).toEqual(["other"]);
});
