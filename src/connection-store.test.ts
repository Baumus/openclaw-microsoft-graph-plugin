import {DatabaseSync} from "node:sqlite";
import {randomBytes} from "node:crypto";
import {it,expect,vi} from "vitest";
import {generationStore} from "./connection-store.js";

it("reopens a sealed generation and rejects stale writers, identity drift and corrupted payloads",()=>{
  const db=new DatabaseSync(":memory:");
  try {
    const key=randomBytes(32);
    const id={account:"work",tenant:"tenant",principal:"person",epoch:"epoch"};
    let valid=true;
    const open=(binding=id)=>generationStore(db,key,binding,()=>valid);
    const first=open();
    const data=Buffer.from("synthetic-secret-checkpoint");
    expect(first.publish(0,data)).toBe(true);
    const second=open();
    expect(second.read()).toEqual({revision:1,data});
    expect(second.publish(0,data)).toBe(false);
    expect(second.publish(1,data)).toBe(true);
    expect(first.publish(1,data)).toBe(false);
    for(const field of Object.keys(id)) expect(open({...id,[field]:"changed"}).read().revision).toBe(0);
    const blob=db.prepare("SELECT payload FROM connection_v1").get()!.payload as Uint8Array;
    expect(Buffer.from(blob).includes(data)).toBe(false);
    valid=false;
    expect(()=>first.read()).toThrow("obsolete_partition");
    expect(()=>first.publish(2,data)).toThrow("obsolete_partition");
    valid=true;
    db.exec("UPDATE connection_v1 SET rev=3");
    expect(()=>second.read()).toThrow();
  } finally {db.close();}
});

import {mkdtempSync,readFileSync,rmSync} from "node:fs";
import {tmpdir} from "node:os";
import {join} from "node:path";
it("recovers a committed checkpoint after closing the database",()=>{
  const directory=mkdtempSync(join(tmpdir(),"synthetic-446-"));
  const file=join(directory,"private.sqlite");
  const key=randomBytes(32);
  const binding={account:"demo",tenant:"test",principal:"subject",epoch:"one"};
  const data=Buffer.from("synthetic-private-delta-link");
  try {
    const db=new DatabaseSync(file);
    try {
      expect(generationStore(db,key,binding,()=>true).publish(0,data)).toBe(true);
    } finally {db.close();}
    expect(readFileSync(file).includes(data)).toBe(false);
    const reopened=new DatabaseSync(file);
    try {
      expect(generationStore(reopened,key,binding,()=>true).read()).toEqual({revision:1,data});
    } finally {reopened.close();}
  } finally {rmSync(directory,{recursive:true,force:true});}
});

import {connectionQueue,FeedFailure} from "./connection-queue.js";
it("revalidates roots before discovery after restart; persists loss without resuming obsolete links",async()=>{
  const db=new DatabaseSync(":memory:");
  try {
    const store=generationStore(db,randomBytes(32),{account:"a",tenant:"t",principal:"p",epoch:"1"},()=>true);
    const root={drive:"a",item:"root"};
    const signal=new AbortController().signal;
    const seen:string[]=[];
    const queue=(fail=false)=>connectionQueue([root],()=>true,async(t,c)=>{
      seen.push(t.drive+":"+(c??"new"));
      if(fail) throw new FeedFailure(403,null);
      return {changes:c?[]:[{id:"edge",name:"alias",parent:"root",folder:true,target:{drive:"b",item:"other"}}],checkpoint:"saved"};
    },store);
    await queue()(signal);
    const restart=queue(true);
    await expect(restart(signal)).rejects.toThrow("feed_unavailable");
    await restart(signal);
    await queue()(signal);
    expect(seen).toEqual(["a:new","a:saved","a:new"]);
    const stale=queue();
    const latest=queue();
    await latest(signal);
    await expect(stale(signal)).rejects.toThrow("stale_generation");
    await expect(stale(signal)).rejects.toThrow("stale_generation");
    await latest(signal);
    expect(seen.slice(3)).toEqual(["a:saved","a:saved","b:new"]);
  } finally {db.close();}
});

it("resumes a linked checkpoint only after its parent is reconfirmed",async()=>{
  const db=new DatabaseSync(":memory:");
  try {
    const store=generationStore(db,randomBytes(32),{account:"a",tenant:"t",principal:"p",epoch:"2"},()=>true);
    const signal=new AbortController().signal;
    const seen:string[]=[];
    const queue=()=>connectionQueue([{drive:"a",item:"root"}],()=>true,async(t,c)=>{
      seen.push(t.drive+":"+(c??"new"));
      return {changes:t.drive==="a"&&!c?[{id:"edge",name:"alias",parent:"root",folder:true,target:{drive:"b",item:"other"}}]:[],checkpoint:t.drive+"-end"};
    },store);
    const original=queue();
    await original(signal); await original(signal);
    const restart=queue();
    await restart(signal); await restart(signal);
    expect(seen).toEqual(["a:new","b:new","a:a-end","b:b-end"]);
  } finally {db.close();}
});

it("452: evicts inactive payloads at 24 hours without resetting revisions or crossing accounts",()=>{
  vi.useFakeTimers();
  const db=new DatabaseSync(":memory:");
  try {
    const key=randomBytes(32);
    const open=(account:string)=>generationStore(db,key,{account,tenant:"t",principal:"p",epoch:"1"},()=>true);
    const data=Buffer.from("synthetic");
    const a=open("a");
    expect(a.publish(0,data)).toBe(true);
    vi.advanceTimersByTime(86400000-1);
    expect(open("a").read().data).toEqual(data);
    expect(open("b").publish(0,data)).toBe(true);
    vi.advanceTimersByTime(1);
    expect(open("a").read().data).toBeUndefined();
    expect(a.publish(1,data)).toBe(false);
    expect(open("b").read().data).toEqual(data);
  } finally {db.close();vi.useRealTimers();}
});

it("452: failed expiry refuses restore and retries after storage recovery",()=>{
  vi.useFakeTimers();
  const db=new DatabaseSync(":memory:");
  try {
    const store=generationStore(db,randomBytes(32),{account:"a",tenant:"t",principal:"p",epoch:"1"},()=>true);
    expect(store.publish(0,Buffer.from("synthetic"))).toBe(true);
    vi.advanceTimersByTime(86400000);
    db.exec("PRAGMA query_only=ON");
    expect(()=>store.read()).toThrow();
    db.exec("PRAGMA query_only=OFF");
    expect(store.read()).toEqual({revision:2,data:undefined});
    expect(store.publish(2,Buffer.from("rebuilt"))).toBe(true);
  } finally {db.close();vi.useRealTimers();}
});
it("452: retirement fences a writer and removes only its own sealed payload",()=>{
  const db=new DatabaseSync(":memory:");
  try {
    const key=randomBytes(32);
    const open=(account:string)=>generationStore(db,key,{account,tenant:"t",principal:"p",epoch:"1"},()=>true);
    const first=open("a"),stale=open("a"),other=open("b");
    const data=Buffer.from("synthetic");
    expect(first.publish(0,data)).toBe(true);
    expect(other.publish(0,data)).toBe(true);
    first.retire();
    expect(()=>first.read()).toThrow("obsolete_partition");
    expect(stale.publish(1,data)).toBe(false);
    expect(open("a").read()).toEqual({revision:2,data:undefined});
    expect(other.read().data).toEqual(data);
  } finally {db.close();}
});
it("452: shutdown fences the instance but preserves the sealed checkpoint",()=>{
  const db=new DatabaseSync(":memory:");
  try {
    const key=randomBytes(32);
    const open=()=>generationStore(db,key,{account:"a",tenant:"t",principal:"p",epoch:"1"},()=>true);
    const first=open(), data=Buffer.from("synthetic");
    expect(first.publish(0,data)).toBe(true);
    first.close();
    expect(()=>first.read()).toThrow("obsolete_partition");
    expect(()=>first.publish(1,data)).toThrow("obsolete_partition");
    expect(open().read()).toEqual({revision:1,data});
  } finally {db.close();}
});

it("452: retiring an empty partition fences its pending first publication",()=>{
  const db=new DatabaseSync(":memory:");
  try {
    const key=randomBytes(32);
    const open=()=>generationStore(db,key,{account:"a",tenant:"t",principal:"p",epoch:"1"},()=>true);
    const owner=open(), pending=open();
    const base=pending.read().revision;
    expect(base).toBe(0);
    owner.retire();
    owner.retire();
    expect(pending.publish(base,Buffer.from("late"))).toBe(false);
    expect(open().read()).toEqual({revision:1,data:undefined});
  } finally {db.close();}
});
