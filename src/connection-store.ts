import { createCipheriv, createDecipheriv, createHmac, randomBytes } from "node:crypto";
import type { DatabaseSync } from "node:sqlite";

// Only a trusted host may supply the isolated handle, dedicated key and immutable identity.
// No filesystem fallback; no agent or tool access.
type Binding = {account:string; tenant:string; principal:string; epoch:string};
export const generationBytes = 32 * 1024 * 1024;
const limit = generationBytes;

// The host holds the account file's write lock and advances its identity
// epoch in the same transaction. Keep revision fences and drop linked blocks.
export function retireAccountGenerations(db:DatabaseSync) {
  if(db.prepare("SELECT 1 FROM sqlite_master WHERE type='table' AND name='connection_v1'").get())
    db.exec("UPDATE connection_v1 SET payload=NULL,rev=rev+1 WHERE payload IS NOT NULL");
}

export function generationStore(db:DatabaseSync, key:Buffer, binding:Binding, current:()=>boolean) {
  const tuple = [binding.account,binding.tenant,binding.principal,binding.epoch];
  if(key.length!==32 || tuple.some(x=>typeof x!=="string" || !x.trim() || x.length>512))
    throw Error("invalid_binding");
  const derive = (purpose:string)=>createHmac("sha256",key)
    .update(JSON.stringify(["connection-v1",purpose,...tuple])).digest();
  const partition=derive("partition");
  const secret=derive("payload");
  let disposed=false;
  const fence=()=>{if(disposed || !current()) throw Error("obsolete_partition");};
  fence();
  db.exec("CREATE TABLE IF NOT EXISTS connection_v1 (id BLOB PRIMARY KEY, rev INTEGER NOT NULL, written INTEGER NOT NULL, payload BLOB) STRICT");
  // A retired first writer has no catalog row. Record only its opaque
  // revision fence, shared across handles, without creating catalog data.
  db.exec("CREATE TABLE IF NOT EXISTS connection_empty_fence (id BLOB PRIMARY KEY) STRICT");
  db.exec(`CREATE TRIGGER IF NOT EXISTS connection_clear_empty_fence
    AFTER INSERT ON connection_v1 BEGIN
      DELETE FROM connection_empty_fence WHERE id=NEW.id;
    END`);
  // Host scheduling metadata only: no route, query or provider response.
  db.exec("CREATE TABLE IF NOT EXISTS connection_retry (id BLOB PRIMARY KEY, deadline INTEGER NOT NULL) STRICT");
  const aad=(rev:number,written:number)=>Buffer.concat([partition,Buffer.from(JSON.stringify([rev,written]))]);
  // Retain a revision tombstone so expiry cannot revive a previous writer.
  const expire=()=>{
    fence();
    const now=Date.now();
    db.prepare("UPDATE connection_v1 SET payload=NULL,rev=rev+1 WHERE id=? AND payload IS NOT NULL AND (written<=? OR written>?)").run(partition,now-86400000,now);
    fence();
  };
  db.exec(`CREATE TABLE IF NOT EXISTS connection_blocks (
    id BLOB NOT NULL, slot INTEGER NOT NULL, body BLOB NOT NULL,
    PRIMARY KEY(id,slot)) STRICT, WITHOUT ROWID;
    CREATE TRIGGER IF NOT EXISTS connection_drop_blocks AFTER UPDATE OF payload ON connection_v1
    BEGIN DELETE FROM connection_blocks WHERE id=OLD.id; END;`);
  const blockSecret=derive("block-v1");
  const blockLimit=512*1024;
  const maxBlocks=4096;
  const blockAAD=(rev:number,slot:number)=>Buffer.concat([partition,Buffer.from(JSON.stringify([rev,slot]))]);
  const close=()=>{disposed=true;secret.fill(0);blockSecret.fill(0);};
  return {
    close,
    retryAt() {
      fence();
      const until=Number(db.prepare("SELECT deadline FROM connection_retry WHERE id=?").get(partition)?.deadline ?? 0);
      if(!Number.isSafeInteger(until) || until<0) throw Error("invalid_deadline");
      if(until && until<=Date.now())
        db.prepare("DELETE FROM connection_retry WHERE id=? AND deadline=?").run(partition,until);
      return until;
    },
    defer(until:number) {
      fence();
      if(!Number.isSafeInteger(until) || until<0) throw Error("invalid_deadline");
      db.prepare(`INSERT INTO connection_retry VALUES (?,?)
        ON CONFLICT(id) DO UPDATE SET deadline=max(deadline,excluded.deadline)`).run(partition,until);
    },
    // Bound at creation. Never accept a caller-supplied partition on revocation.
    retire() {
      close();
      db.exec("SAVEPOINT retire_connection");
      try {
        db.prepare("UPDATE connection_v1 SET payload=NULL,rev=rev+1 WHERE id=? AND payload IS NOT NULL").run(partition);
        db.prepare("INSERT OR IGNORE INTO connection_empty_fence SELECT ? WHERE NOT EXISTS (SELECT 1 FROM connection_v1 WHERE id=?)").run(partition,partition);
        db.exec("RELEASE retire_connection");
      } catch(error) {
        db.exec("ROLLBACK TO retire_connection; RELEASE retire_connection");
        throw error;
      }
    },
    read(includeWritten=false) {
      expire();
      const row=db.prepare("SELECT rev, written, substr(payload,1,?) AS payload FROM connection_v1 WHERE id=? UNION ALL SELECT 1,0,NULL FROM connection_empty_fence WHERE id=? AND NOT EXISTS (SELECT 1 FROM connection_v1 WHERE id=?)").get(limit+29,partition,partition,partition);
      if(!row) return {revision:0, data:undefined};
      const rev=Number(row.rev);
      if(row.payload===null) return {revision:rev,data:undefined};
      const blob=Buffer.from(row.payload as Uint8Array);
      if(!Number.isSafeInteger(rev)||rev<1||blob.length<28||blob.length>limit+28) throw Error("invalid_generation");
      const cipher=createDecipheriv("aes-256-gcm",secret,blob.subarray(0,12));
      cipher.setAAD(aad(rev,Number(row.written)));
      cipher.setAuthTag(blob.subarray(12,28));
      const data=Buffer.concat([cipher.update(blob.subarray(28)),cipher.final()]);
      fence();
      return {revision:rev,data,...(includeWritten?{written:Number(row.written)}:{})};
    },
    // Count must come from the authenticated manifest, never from SQLite rows.
    *blocks(rev:number,count:number) {
      expire();
      if(!Number.isSafeInteger(count)||count<1||count>maxBlocks) throw Error("block_limit");
      const fetch=db.prepare(`SELECT substr(b.body,1,?) AS body FROM connection_blocks b
        JOIN connection_v1 g ON g.id=b.id WHERE b.id=? AND b.slot=? AND g.rev=?
        AND g.payload IS NOT NULL AND g.written>? AND g.written<=?`);
      for(let slot=0;slot<count;slot++){
        fence();
        const now=Date.now();
        const row=fetch.get(blockLimit+29,partition,slot,rev,now-86400000,now);
        if(!row) throw Error("missing_block");
        const blob=row.body as Uint8Array;
        if(blob.length<29||blob.length>blockLimit+28) throw Error("invalid_block");
        const decoder=createDecipheriv("aes-256-gcm",blockSecret,blob.subarray(0,12));
        decoder.setAAD(blockAAD(rev,slot));
        decoder.setAuthTag(blob.subarray(12,28));
        const plain=Buffer.concat([decoder.update(blob.subarray(28)),decoder.final()]);
        fence();
        yield plain;
      }
      fence();
    },
    publish(base:number,data:Buffer,blocks?:Iterable<Buffer>) {
      fence();
      if(!Number.isSafeInteger(base+1)||base<0||data.length>limit) throw Error("invalid_generation");
      expire();
      const written=Date.now();
      const nonce=randomBytes(12);
      const cipher=createCipheriv("aes-256-gcm",secret,nonce);
      cipher.setAAD(aad(base+1,written));
      const body=Buffer.concat([cipher.update(data),cipher.final()]);
      const payload=Buffer.concat([nonce,cipher.getAuthTag(),body]);
      fence();
      // Serialize the final host identity/epoch check with publication, even
      // for a first writer without an existing revision tombstone.
      db.exec("BEGIN IMMEDIATE");
      try {
        fence();
        // A missing catalog row starts at zero unless retirement fenced it.
        // Compare the revision and publish in the same SQLite statement.
        const published=db.prepare(`INSERT INTO connection_v1
          SELECT ?,?,?,? WHERE ? = COALESCE(
            (SELECT rev FROM connection_v1 WHERE id=?),
            (SELECT 1 FROM connection_empty_fence WHERE id=?), 0)
          ON CONFLICT(id) DO UPDATE SET rev=excluded.rev,
            written=excluded.written,payload=excluded.payload`)
          .run(partition,base+1,written,payload,base,partition,partition).changes===1;
        if(published && blocks){
          const insert=db.prepare("INSERT INTO connection_blocks VALUES(?,?,?)");
          let slot=0,bytes=0;
          for(const page of blocks){
            fence();
            bytes+=page.length;
            if(!page.length || page.length>blockLimit || slot>=maxBlocks || bytes>512*1024*1024)
              throw Error("block_limit");
            const iv=randomBytes(12);
            const encoder=createCipheriv("aes-256-gcm",blockSecret,iv);
            encoder.setAAD(blockAAD(base+1,slot));
            const encrypted=Buffer.concat([encoder.update(page),encoder.final()]);
            insert.run(partition,slot++,Buffer.concat([iv,encoder.getAuthTag(),encrypted]));
          }
          fence();
        }
        db.exec("COMMIT");
        return published;
      } catch(error) {
        db.exec("ROLLBACK");
        throw error;
      }
    }
  };
}
