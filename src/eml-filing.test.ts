import { expect, it, vi } from "vitest";
import { claimExport, rememberExport } from "./eml-filing.js";

const ctx={agentId:"fixture",sessionKey:"key",sessionId:"session"};
const proof={sourceSha256:"a".repeat(64),sourceByteSize:42};
const uri="media://inbound/fixture.eml";
it("binds the single-use export to exact bytes, session and account",()=>{
  rememberExport(ctx,"account",{...proof,artifact:{uri}});
  for(const claim of [
    ()=>claimExport(ctx,"other",uri,proof),
    ()=>claimExport({...ctx,sessionId:"other"},"account",uri,proof),
    ()=>claimExport(ctx,"account",uri,{...proof,sourceByteSize:41}),
    ()=>claimExport(ctx,"account",uri,{...proof,sourceSha256:"b".repeat(64)}),
  ]) expect(claim).toThrow("access_denied");
  expect(claimExport(ctx,"account",uri,proof)).toBeGreaterThan(Date.now());
  expect(()=>claimExport(ctx,"account",uri,proof)).toThrow("access_denied");
});
it("expires even an otherwise valid receipt",()=>{
  vi.useFakeTimers();
  try {
    rememberExport(ctx,undefined,{...proof,artifact:{uri}});
    vi.advanceTimersByTime(600000);
    expect(()=>claimExport(ctx,undefined,uri,proof)).toThrow("access_denied");
  } finally { vi.useRealTimers(); }
});
