import {createHash,createHmac} from "node:crypto";
import {closeSync,lstatSync,mkdirSync,openSync,realpathSync} from "node:fs";
import {isAbsolute,join} from "node:path";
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
export function openConnectionStorage(state:string,account:string,value:unknown) {
  if(!account.trim() || !isAbsolute(state) || realpathSync(state)!==state || !check(state,true))
    throw Error("unsafe_connection_store");
  const key=derive(value,account);
  const dir=join(state,"microsoft-graph-connections");
  const path=join(dir,createHash("sha256").update(account).digest("hex")+".sqlite");
  const identity=()=>{
    if(realpathSync(state)!==state || !check(state,true) || !check(dir,true) ||
       check(path+"-wal") || check(path+"-shm")) throw Error("unsafe_connection_store");
    check(path+"-journal");
    return check(path);
  };
  let db:import("node:sqlite").DatabaseSync|undefined;
  try {
    if(!check(dir,true)) mkdirSync(dir,{mode:0o700});
    if(!identity()) closeSync(openSync(path,"wx",0o600));
    const id=identity();
    if(!id) throw Error("unsafe_connection_store");
    const {DatabaseSync}=process.getBuiltinModule("node:sqlite") as typeof import("node:sqlite");
    const handle=db=new DatabaseSync(path,{timeout:500,defensive:true});
    handle.exec("PRAGMA trusted_schema=OFF; PRAGMA temp_store=MEMORY; PRAGMA synchronous=FULL; PRAGMA secure_delete=ON");
    if(handle.prepare("PRAGMA journal_mode").get()?.journal_mode!=="delete" || identity()!==id)
      throw Error("unsafe_connection_store");
    let closed=false;
    return {db:handle,key,current:(candidate:unknown)=>{
      try {
        if(closed || identity()!==id) return false;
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
    key.fill(0);
    db?.close();
    throw Error("connection_store_unavailable");
  }
}
