import {createHash,createHmac} from "node:crypto";
import {closeSync,lstatSync,mkdirSync,openSync,realpathSync} from "node:fs";
import {isAbsolute,join} from "node:path";
import {retireAccountGenerations} from "./connection-store.js";
import {decodeVaultKey} from "./credential-vault.js";

// Host-private storage, not a boundary against privileged operator shells.
// One file per connection, independent of legacy root catalogs.
function check(path:string,directory=false) {
  const stat=lstatSync(path,{throwIfNoEntry:false,bigint:true});
  if(!stat) return;
  if(stat.uid!==BigInt(process.getuid!()) ||
     (directory?!stat.isDirectory():!stat.isFile() || stat.nlink!==1n) ||
     (stat.mode & 0o7777n)!==(directory?0o700n:0o600n)) throw Error("unsafe_connection_store");
  return String(stat.dev)+":"+String(stat.ino);
}
function derive(value:unknown,account:string) {
  const raw=decodeVaultKey(value);
  try {
    return createHmac("sha256",raw).update(JSON.stringify(["msgraph-connection-storage-v1",account])).digest();
  } finally {raw.fill(0);}
}
export function openConnectionStorage(state:string,account:string,value:unknown,principal:string) {
  if(!/^[0-9a-f]{64}$/.test(principal)) throw Error("invalid_connection_identity");
  return connectionFile(state,account,{principal,value})!;
}

// No lease, credentials or identity proof for cleanup. Never create a file.
export function retireConnectionStorage(state:string,account:string,withdrawn:()=>boolean,fileId?:string) {
  connectionFile(state,account,{withdrawn,fileId});
}

function connectionPaths(state:string,account:string) {
  const dir=join(state,"microsoft-graph-connections");
  const path=join(dir,createHash("sha256").update(account).digest("hex")+".sqlite");
  const identity=()=>{
    if(realpathSync(state)!==state || !check(state,true) || !check(dir,true) ||
       check(path+"-wal") || check(path+"-shm")) throw Error("unsafe_connection_store");
    check(path+"-journal");
    return check(path);
  };
  return {dir,path,identity};
}

// Observe existing catalog authority only. Direct reads never create, retire or
// claim a catalog partition (including when catalog maintenance is disabled).
export function connectionSnapshot(state:string,account:string) {
  const {dir,path,identity}=connectionPaths(state,account);
  if(!check(dir,true)) return;
  const file=identity();
  if(!file) return;
  const {DatabaseSync}=process.getBuiltinModule("node:sqlite") as typeof import("node:sqlite");
  const db=new DatabaseSync(path,{readOnly:true,timeout:500,defensive:true});
  try {
    db.exec("PRAGMA trusted_schema=OFF; PRAGMA temp_store=MEMORY");
    const row=db.prepare("SELECT principal,epoch FROM connection_identity WHERE singleton=1").get();
    if(identity()!==file || typeof row?.principal!=="string" || !/^[0-9a-f]{64}$/.test(row.principal) ||
       !Number.isSafeInteger(row.epoch)) throw Error("unknown_authority");
    return JSON.stringify([file,row.principal,row.epoch]);
  } finally {db.close();}
}

function connectionFile(state:string,account:string,mode:{principal:string;value:unknown}|{withdrawn:()=>boolean;fileId?:string|undefined}) {
  if(!account.trim() || !isAbsolute(state) || realpathSync(state)!==state || !check(state,true))
    throw Error("unsafe_connection_store");
  let derived:Buffer|undefined;
  const {dir,path,identity}=connectionPaths(state,account);
  let db:import("node:sqlite").DatabaseSync|undefined;
  try {
    if("principal" in mode) derived=derive(mode.value,account);
    if(!check(dir,true)) {
      if("withdrawn" in mode) return;
      mkdirSync(dir,{mode:0o700});
    }
    if(!identity()) {
      if("withdrawn" in mode) return;
      closeSync(openSync(path,"wx",0o600));
    }
    const id=identity();
    if(!id) throw Error("unsafe_connection_store");
    const {DatabaseSync}=process.getBuiltinModule("node:sqlite") as typeof import("node:sqlite");
    const handle=db=new DatabaseSync(path,{timeout:500,defensive:true});
    handle.exec("PRAGMA trusted_schema=OFF; PRAGMA temp_store=MEMORY; PRAGMA synchronous=FULL; PRAGMA secure_delete=ON");
    if(handle.prepare("PRAGMA journal_mode").get()?.journal_mode!=="delete" || identity()!==id)
      throw Error("unsafe_connection_store");
    // Persist the active identity across restarts. Preserve revision tombstones:
    // an old writer must not regain a zero-revision publication opportunity.
    if("withdrawn" in mode) {
      handle.exec("BEGIN IMMEDIATE");
      if((mode.fileId !== undefined && mode.fileId !== id) || identity()!==id || !mode.withdrawn()) throw Error("unknown_authority");
      retireAccountGenerations(handle);
      handle.exec("UPDATE connection_identity SET epoch=epoch+1 WHERE singleton=1");
      handle.exec("COMMIT");
      handle.close();
      return;
    }
    const {principal}=mode;
    const key=derived!;
    handle.exec("BEGIN IMMEDIATE");
    let epoch:number;
    try {
      handle.exec("CREATE TABLE IF NOT EXISTS connection_identity (singleton INTEGER PRIMARY KEY CHECK(singleton=1), principal TEXT NOT NULL, epoch INTEGER NOT NULL) STRICT");
      const previous=handle.prepare("SELECT principal,epoch FROM connection_identity WHERE singleton=1").get();
      epoch=Number(previous?.epoch ?? 0);
      if(previous?.principal!==principal) {
        epoch++;
        if(!Number.isSafeInteger(epoch)) throw Error("invalid_connection_epoch");
        const tables=handle.prepare("SELECT name FROM sqlite_master WHERE type='table'").all().map(row=>row.name);
        retireAccountGenerations(handle);
        if(tables.includes("connection_retry")) handle.exec("DELETE FROM connection_retry");
        handle.prepare("INSERT INTO connection_identity VALUES (1,?,?) ON CONFLICT(singleton) DO UPDATE SET principal=excluded.principal,epoch=excluded.epoch").run(principal,epoch);
      }
      handle.exec("COMMIT");
    } catch(error) {handle.exec("ROLLBACK");throw error;}
    let closed=false;
    const sameFile = () => {
      try { return !closed && identity() === id; } catch { return false; }
    };
    return {db:handle,key,fileId:id,sameFile,current:(candidate:unknown)=>{
      try {
        if(!sameFile()) return false;
        const active=handle.prepare("SELECT principal,epoch FROM connection_identity WHERE singleton=1").get();
        if(active?.principal!==principal || Number(active?.epoch)!==epoch) return false;
        const test=derive(candidate,account);
        try {return test.equals(key);} finally {test.fill(0);}
      } catch {return false;}
    },close:()=>{
      if(closed) return;
      closed=true;
      key.fill(0);
      handle.close();
    }};
  } catch {
    derived?.fill(0);
    db?.close();
    throw Error("connection_store_unavailable");
  }
}
