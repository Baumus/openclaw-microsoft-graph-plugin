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
