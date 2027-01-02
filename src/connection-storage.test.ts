import {it,expect} from "vitest";
import {mkdtempSync,realpathSync,readdirSync,renameSync,symlinkSync,rmSync} from "node:fs";
import {join} from "node:path";
import {tmpdir} from "node:os";
import {openConnectionStorage,retireConnectionStorage} from "./connection-storage.js";
const key=Buffer.alloc(32,3).toString("base64url");
it("fences key changes, replacement and close",()=>{
  const state=realpathSync(mkdtempSync(join(tmpdir(),"connection-")));
  try {
    const s=openConnectionStorage(state,"work",key,"a".repeat(64));
    try {
      expect(s.current(key)).toBe(true);
      expect(s.current(Buffer.alloc(32,4).toString("base64url"))).toBe(false);
      const dir=join(state,"microsoft-graph-connections");
      const file=join(dir,readdirSync(dir)[0]!);
      renameSync(file,file+".old");
      symlinkSync(file+".old",file);
      expect(s.current(key)).toBe(false);
      expect(()=>openConnectionStorage(state,"work",key,"a".repeat(64))).toThrow();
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

import {generationStore} from "./connection-store.js";
it("452: offline retirement rechecks withdrawal, clears blocks and fences only that account",()=>{
  const state=realpathSync(mkdtempSync(join(tmpdir(),"connection-retire-")));
  const principal="a".repeat(64);
  const open=(account:string)=>{
    const storage=openConnectionStorage(state,account,key,principal);
    const store=generationStore(storage.db,storage.key,{account,tenant:principal,principal,epoch:"v1"},()=>storage.current(key));
    return {storage,store};
  };
  retireConnectionStorage(state,"missing",()=>true);
  expect(readdirSync(state)).toEqual([]);
  const work=open("work"),other=open("other");
  try {
    for(const {store} of [work,other])
      expect(store.publish(0,Buffer.from("manifest"),[Buffer.from("synthetic block")])).toBe(true);
    expect(()=>retireConnectionStorage(state,"work",()=>false)).toThrow();
    expect(work.store.read().data?.toString()).toBe("manifest");
    expect([...work.store.blocks(1,1)][0]?.toString()).toBe("synthetic block");
    // Fail after the payload and block deletes, then retry the same retirement.
    work.storage.db.exec("CREATE TRIGGER reject_epoch BEFORE UPDATE ON connection_identity BEGIN SELECT RAISE(ABORT,'synthetic'); END");
    expect(()=>retireConnectionStorage(state,"work",()=>true)).toThrow();
    expect(work.store.read().data?.toString()).toBe("manifest");
    expect([...work.store.blocks(1,1)][0]?.toString()).toBe("synthetic block");
    work.storage.db.exec("DROP TRIGGER reject_epoch");
    retireConnectionStorage(state,"work",()=>true);
    expect(work.storage.db.prepare("SELECT 1 FROM connection_blocks").get()).toBeUndefined();
    expect(()=>work.store.publish(1,Buffer.from("stale"))).toThrow("obsolete_partition");
    const fresh=open("work");
    try {expect(fresh.store.read()).toEqual({revision:2,data:undefined});}
    finally {fresh.store.close();fresh.storage.close();}
    expect(other.store.read().data?.toString()).toBe("manifest");
    expect([...other.store.blocks(1,1)][0]?.toString()).toBe("synthetic block");
  } finally {
    for(const {store,storage} of [work,other]) {store.close();storage.close();}
    rmSync(state,{recursive:true});
  }
});

it("retires restart identity payloads and fences old writers across identity round trips",()=>{
  const state=realpathSync(mkdtempSync(join(tmpdir(),"connection-")));
  const binding=(principal:string)=>({account:"work",tenant:principal,principal,epoch:"oauth-client-info-v1"});
  const a="a".repeat(64),b="b".repeat(64);
  try {
    const first=openConnectionStorage(state,"work",key,a);
    const old=generationStore(first.db,first.key,binding(a),()=>first.current(key));
    expect(old.publish(0,Buffer.from("synthetic private metadata"))).toBe(true);
    old.close();first.close();
    const restarted=openConnectionStorage(state,"work",key,a);
    const stale=generationStore(restarted.db,restarted.key,binding(a),()=>restarted.current(key));
    expect(stale.read().data?.toString()).toBe("synthetic private metadata");
    const replacement=openConnectionStorage(state,"work",key,b);
    try {
      // No provider fetch or successful new publication is necessary for retirement.
      expect(replacement.db.prepare("SELECT count(*) AS n FROM connection_v1 WHERE payload IS NOT NULL").get()?.n).toBe(0);
      expect(restarted.current(key)).toBe(false);
      expect(()=>stale.publish(1,Buffer.from("obsolete"))).toThrow("obsolete_partition");
      const roundTrip=openConnectionStorage(state,"work",key,a);
      try {
        expect(restarted.current(key)).toBe(false);
        const fresh=generationStore(roundTrip.db,roundTrip.key,binding(a),()=>roundTrip.current(key));
        try {expect(fresh.read().data).toBeUndefined();expect(fresh.read().revision).toBeGreaterThan(1);}
        finally {fresh.close();}
      } finally {roundTrip.close();}
    } finally {stale.close();restarted.close();replacement.close();}
  } finally {rmSync(state,{recursive:true});}
});
it("rejects a first insert when identity switches immediately before the write lock",()=>{
  const state=realpathSync(mkdtempSync(join(tmpdir(),"connection-race-")));
  const a="a".repeat(64),b="b".repeat(64);
  const first=openConnectionStorage(state,"work",key,a);
  let replacement:ReturnType<typeof openConnectionStorage>|undefined;
  const store=generationStore(first.db,first.key,{account:"work",tenant:a,principal:a,epoch:"v1"},()=>first.current(key));
  try {
    const prepare=first.db.prepare.bind(first.db);
    const exec=first.db.exec.bind(first.db);
    const switchIdentity=()=>{replacement??=openConnectionStorage(state,"work",key,b);};
    first.db.exec=(sql:string)=>{if(sql.startsWith("BEGIN IMMEDIATE"))switchIdentity();return exec(sql);};
    first.db.prepare=(sql:string)=>{if(sql.startsWith("INSERT INTO connection_v1"))switchIdentity();return prepare(sql);};
    expect(()=>store.publish(0,Buffer.from("stale"))).toThrow("obsolete_partition");
    expect(replacement!.db.prepare("SELECT count(*) AS n FROM connection_v1 WHERE payload IS NOT NULL").get()?.n).toBe(0);
  } finally {store.close();first.close();replacement?.close();rmSync(state,{recursive:true});}
});

import {resolveDriveProof,catalogPrincipal,catalogProofFailure} from "./credential.js";

const orgUid = "11111111-1111-1111-1111-111111111111";
const orgTenant = "22222222-2222-2222-2222-222222222222";
const zero = "00000000-0000-0000-0000-000000000000";
async function proof(uid: unknown, scope = "Files.Read", utid: unknown = orgTenant, raw?: string) {
  const state = realpathSync(mkdtempSync(join(tmpdir(), "proof-")));
  try {
    await createVaultCredential(state, {clientId:"synthetic-client", refreshToken:"synthetic-refresh",
      tenant:"synthetic-tenant", scopes:["Files.Read","offline_access"]}, key);
    const controller = new AbortController();
    const client_info = raw ?? Buffer.from(JSON.stringify({uid, utid})).toString("base64url");
    const token = await tokenForAuthorizedOperation({stateDir:state, config:{credentialVaultKey:key},
      policy:graphPolicyFixture(), allowedScopes:["Files.Read"], signal:controller.signal,
      fetchFn:async()=>Response.json({access_token:"synthetic-access", scope, expires_in:3600, client_info})});
    const result = catalogPrincipal(controller.signal, token);
    controller.abort();
    expect(catalogPrincipal(controller.signal, token)).toBeUndefined();
    return result;
  } finally { rmSync(state,{recursive:true}); }
}
it("keeps opaque home IDs distinct without inferring the account type", async()=>{
  const a = await proof("AbC123456789abcd", "Files.Read", zero);
  expect(a).toBeDefined();
  expect(a).not.toBe(await proof("abc123456789abcd", "Files.Read", zero));
  expect(a).not.toBe(await proof("AbC123456789abcd"));
});
it("recognizes only equivalent Graph grants", async()=>{
  const a = await proof(orgUid);
  expect(a).toBeDefined();
  expect(await proof(orgUid,"https://graph.microsoft.com/Files.Read")).toBe(a);
  for (const scope of ["Files.Read.All","https://graph.microsoft.com.example/Files.Read","https://graph.microsoft.com//Files.Read",""])
    expect(await proof(orgUid, scope)).toBeUndefined();
});
it("rejects malformed or empty identity components", async()=>{
  for (const uid of [null, [], zero, "", "a b", "a\u0000", "x".repeat(513)])
    expect(await proof(uid)).toBeUndefined();
});

import {createHash} from "node:crypto";
it("preserves the original GUID partition and accepts canonical padding", async()=>{
  const legacy = createHash("sha256").update(JSON.stringify(["ms-client-v1","synthetic-client",
    "synthetic-tenant",orgUid,orgTenant,["files.read"]])).digest("hex");
  expect(await proof(orgUid)).toBe(legacy);
  const bytes = Buffer.from(JSON.stringify({uid:orgUid,utid:orgTenant}));
  const padded = bytes.toString("base64").replaceAll("+","-").replaceAll("/","_");
  expect(padded.endsWith("=")).toBe(true);
  expect(await proof(orgUid,"Files.Read",orgTenant,padded)).toBe(legacy);
  for (const raw of ["null","[]","{","{}",'{"uid":"x","utid":42}'].map(x=>Buffer.from(x).toString("base64url"))
      .concat([padded+"=",padded+"!",Buffer.from([0xff]).toString("base64url")]))
    expect(await proof(orgUid,"Files.Read",orgTenant,raw)).toBeUndefined();
  for (const tenant of [null, [], "", "a b", "a\u0000", "x".repeat(513)])
    expect(await proof(orgUid,"Files.Read",tenant)).toBeUndefined();
});
it("binds a cached opaque identity to each operation and fences the previous lease", async()=>{
  const state = realpathSync(mkdtempSync(join(tmpdir(),"lease-proof-")));
  const credentials = [0,1].map(()=>realpathSync(mkdtempSync(join(tmpdir(),"vault-proof-"))));
  const leases: NonNullable<ReturnType<typeof isolatedGeneration>>[] = [];
  try {
    for (const [i,stateDir] of credentials.entries()) {
      await createVaultCredential(stateDir,{clientId:"synthetic-client",refreshToken:"synthetic-refresh",
        tenant:"synthetic-tenant",scopes:["Files.Read","offline_access"]},key);
      const client_info = Buffer.from(JSON.stringify({uid:"opaque"+i,utid:zero})).toString("base64url");
      let exchanges = 0;
      const base = {stateDir, config:{credentialVaultKey:key},policy:graphPolicyFixture(),allowedScopes:["Files.Read"],
        fetchFn:async()=>{exchanges++; return Response.json({access_token:"access"+i,client_info,
          expires_in:3600,scope:"https://graph.microsoft.com/Files.Read"});}};
      const first = new AbortController().signal;
      const token = await tokenForAuthorizedOperation({...base,signal:first});
      const signal = new AbortController().signal;
      expect(catalogPrincipal(signal,token)).toBeUndefined();
      expect(await tokenForAuthorizedOperation({...base,signal})).toBe(token);
      expect(exchanges).toBe(1);
      expect(catalogPrincipal(signal,"wrong")).toBeUndefined();
      expect(catalogPrincipal(signal,token)).toBe(catalogPrincipal(first,token));
      const lease = isolatedGeneration(state,"work",undefined,key,{signal,token})!;
      expect(lease).toBeDefined();
      leases.push(lease);
      expect(lease.valid!(key)).toBe(true);
    }
    expect(leases[0]!.valid!(key)).toBe(false);
  } finally {
    for (const lease of leases) lease.close?.();
    for (const path of [state,...credentials]) rmSync(path,{recursive:true});
  }
});

it("retains only fixed proof failure categories across durable cache hits", async()=>{
  const valid = Buffer.from(JSON.stringify({uid:orgUid,utid:orgTenant})).toString("base64url");
  for (const [client_info,scope,reason] of [
    [undefined,"Files.Read","missing_info"],[undefined,"Mail.Read","grants"],["private!","Files.Read","encoding"],
    ["W10","Files.Read","shape"],["e30","Files.Read","components"],
    [valid,undefined,"missing_scope"],[valid,"private-grant","grants"]
  ] as const) {
    const stateDir = realpathSync(mkdtempSync(join(tmpdir(),"proof-reason-")));
    try {
      await createVaultCredential(stateDir,{clientId:"synthetic-client",refreshToken:"synthetic-refresh",
        tenant:"synthetic-tenant",scopes:["Files.Read","offline_access"]},key);
      let calls=0;
      for(let i=0;i<2;i++) {
        const c = new AbortController();
        const token=await tokenForAuthorizedOperation({stateDir,config:{credentialVaultKey:key},
          policy:graphPolicyFixture(),allowedScopes:["Files.Read"],signal:c.signal,
          fetchFn:async()=>{calls++;return Response.json({access_token:"synthetic-access",scope,expires_in:3600,client_info});}});
        expect(catalogPrincipal(c.signal,token)).toBeUndefined();
        expect(catalogProofFailure(c.signal)).toBe(reason);
        let reads=0;
        const read = async()=>{reads++;return {id:"drive",owner:{user:{id:"owner"}}};};
        await resolveDriveProof(c.signal,"wrong",read);
        expect(reads).toBe(0);
        if (reason==="missing_info") {
          await resolveDriveProof(c.signal,token,async()=>{throw new Error("private-provider-detail");});
          expect(catalogProofFailure(c.signal)).toBe("drive_request");
          await resolveDriveProof(c.signal,token,async()=>({}));
          expect(catalogProofFailure(c.signal)).toBe("drive_id");
        }
        await resolveDriveProof(c.signal,token,async()=>({id:"drive"}));
        expect(catalogProofFailure(c.signal)).toBe(reason==="missing_info"?"drive_owner":reason);
        expect(catalogPrincipal(c.signal,token)).toBeUndefined();
        await resolveDriveProof(c.signal,token,read);
        expect(reads).toBe(reason==="missing_info"?1:0);
        if(reason==="missing_info") expect(catalogPrincipal(c.signal,token)).toMatch(/^[a-f0-9]{64}$/);
        else expect(catalogPrincipal(c.signal,token)).toBeUndefined();
        c.abort();
        expect(catalogProofFailure(c.signal)).toBeUndefined();
      }
      expect(calls).toBe(1);
    } finally { rmSync(stateDir,{recursive:true}); }
  }
});

it("binds ownerless default drives across token rotation but isolates account changes", async()=>{
  async function proof(id:string,driveType:string,access_token:string) {
    const stateDir=realpathSync(mkdtempSync(join(tmpdir(),"default-drive-")));
    try {
      await createVaultCredential(stateDir,{clientId:"synthetic-client",refreshToken:"synthetic-refresh",
        tenant:"synthetic-tenant",scopes:["Files.Read","offline_access"]},key);
      const {signal}=new AbortController();
      const token=await tokenForAuthorizedOperation({stateDir,config:{credentialVaultKey:key},
        policy:graphPolicyFixture(),allowedScopes:["Files.Read"],signal,
        fetchFn:async()=>Response.json({access_token,scope:"Files.Read",expires_in:3600})});
      await resolveDriveProof(signal,token,async()=>({id,driveType}));
      return catalogPrincipal(signal,token);
    } finally { rmSync(stateDir,{recursive:true}); }
  }
  const first=await proof("one","business","token-a");
  expect(first).toBeTruthy();
  expect(await proof("one","business","token-b")).toBe(first);
  expect(await proof("two","business","token-b")).not.toBe(first);
  const personal=await proof("one","personal","token-b");
  expect(personal).not.toBe(first);
  expect(personal).toMatch(/^[a-f0-9]{64}$/);
  expect(await proof("one","documentLibrary","token-b")).toBeUndefined();
  expect(await proof("","personal","token-b")).toBeUndefined();
});

it.each(["abort","replace"])("discards a late default drive proof after %s",async action=>{
  const stateDir=realpathSync(mkdtempSync(join(tmpdir(),"late-drive-")));
  try {
    await createVaultCredential(stateDir,{clientId:"synthetic-client",refreshToken:"synthetic-refresh",
      tenant:"synthetic-tenant",scopes:["Files.Read","offline_access"]},key);
    const c=new AbortController();
    const acquire=()=>tokenForAuthorizedOperation({stateDir,config:{credentialVaultKey:key},
      policy:graphPolicyFixture(),allowedScopes:["Files.Read"],signal:c.signal,
      fetchFn:async()=>Response.json({access_token:"same-token",scope:"Files.Read",expires_in:3600})});
    const token=await acquire();
    let finish!:()=>void;
    const pending=resolveDriveProof(c.signal,token,()=>new Promise(resolve=>{
      finish=()=>resolve({id:"old",driveType:"business"});
    }));
    if(action==="abort") c.abort();
    else expect(await acquire()).toBe(token);
    finish();
    await pending;
    expect(catalogPrincipal(c.signal,token)).toBeUndefined();
    if(action==="replace"){
      await resolveDriveProof(c.signal,token,async()=>({id:"new",driveType:"business"}));
      expect(catalogPrincipal(c.signal,token)).toMatch(/^[a-f0-9]{64}$/);
    }
  } finally {rmSync(stateDir,{recursive:true});}
});
