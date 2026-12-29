import {it,expect} from "vitest";
import {mkdtempSync,realpathSync,readdirSync,renameSync,symlinkSync,rmSync} from "node:fs";
import {join} from "node:path";
import {tmpdir} from "node:os";
import {openConnectionStorage} from "./connection-storage.js";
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
