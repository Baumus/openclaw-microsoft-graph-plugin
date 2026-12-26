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
