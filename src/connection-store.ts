import { createCipheriv, createDecipheriv, createHmac, randomBytes } from "node:crypto";
import type { DatabaseSync } from "node:sqlite";

// Only a trusted host may supply the isolated handle, dedicated key and immutable identity.
// No filesystem fallback; no agent or tool access.
type Binding = {account:string; tenant:string; principal:string; epoch:string};
const limit = 32 * 1024 * 1024;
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
  const close=()=>{disposed=true;secret.fill(0);};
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
    read() {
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
      return {revision:rev,data};
    },
    publish(base:number,data:Buffer) {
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
        db.exec("COMMIT");
        return published;
      } catch(error) {
        db.exec("ROLLBACK");
        throw error;
      }
    }
  };
}
