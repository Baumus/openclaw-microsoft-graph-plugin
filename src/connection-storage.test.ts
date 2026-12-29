import {it,expect} from "vitest";
import {mkdtempSync,realpathSync,readdirSync,renameSync,symlinkSync,rmSync} from "node:fs";
import {join} from "node:path";
import {tmpdir} from "node:os";
import {openConnectionStorage} from "./connection-storage.js";
const key=Buffer.alloc(32,3).toString("base64url");
it("fences key changes, replacement and close",()=>{
  const state=realpathSync(mkdtempSync(join(tmpdir(),"connection-")));
  try {
    const s=openConnectionStorage(state,"work",key);
    try {
      expect(s.current(key)).toBe(true);
      expect(s.current(Buffer.alloc(32,4).toString("base64url"))).toBe(false);
      const dir=join(state,"microsoft-graph-connections");
      const file=join(dir,readdirSync(dir)[0]!);
      renameSync(file,file+".old");
      symlinkSync(file+".old",file);
      expect(s.current(key)).toBe(false);
      expect(()=>openConnectionStorage(state,"work",key)).toThrow();
    } finally {s.close();}
    expect(s.key.equals(Buffer.alloc(32))).toBe(true);
    expect(s.current(key)).toBe(false);
  } finally {rmSync(state,{recursive:true});}
});
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";
import {createVaultCredential} from "./credential-vault.js";
import {tokenForAuthorizedOperation} from "./credential.js";
import {isolatedGeneration} from "./connection-host.js";
it("opens only with the token and signal from an authenticated exchange",async()=>{
  const state=realpathSync(mkdtempSync(join(tmpdir(),"connection-")));
  try {
    await createVaultCredential(state,{clientId:"synthetic-client",refreshToken:"synthetic-refresh",
      tenant:"synthetic-tenant",scopes:["Files.Read","offline_access"]},key);
    const signal=new AbortController().signal;
    const client_info=Buffer.from(JSON.stringify({uid:"11111111-1111-1111-1111-111111111111",
      utid:"22222222-2222-2222-2222-222222222222"})).toString("base64url");
    const token=await tokenForAuthorizedOperation({stateDir:state,config:{credentialVaultKey:key},
      policy:graphPolicyFixture(),allowedScopes:["Files.Read"],signal,
      fetchFn:async()=>Response.json({access_token:"synthetic-access",scope:"Files.Read",expires_in:3600,client_info})});
    const open=(s:AbortSignal,t:string)=>isolatedGeneration(state,"work",undefined,key,{signal:s,token:t});
    expect(open(signal,"wrong")).toBeUndefined();
    expect(open(new AbortController().signal,token)).toBeUndefined();
    const lease=open(signal,token)!;
    try {
      expect(isolatedGeneration(state,"work",lease,key)).toBe(lease);
      expect(isolatedGeneration(state,"other",lease,key)).toBeUndefined();
    } finally {lease.close?.();}
    expect(isolatedGeneration(state,"work",lease,key)).toBeUndefined();
  } finally {rmSync(state,{recursive:true});}
});
