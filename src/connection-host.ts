import {openConnectionStorage} from "./connection-storage.js";
import {catalogPrincipal} from "./credential.js";

export type ConnectionLease = Readonly<{
  account:string; tenant:string; principal:string; epoch:string;
  db:import("node:sqlite").DatabaseSync;
  key:Buffer;
  close?:()=>void;
  fileId?:string;
  sameFile?:()=>boolean;
  valid?:(value:unknown)=>boolean;
}>;

// The OAuth proof already binds the verified tenant, user, client and scopes.
// No identity or filesystem handle is accepted from a tool or agent.
export function isolatedGeneration(state:string,account:string,existing?:ConnectionLease,
  value?:unknown,auth?:{signal:AbortSignal;token:string}):ConnectionLease|undefined {
  if(existing) return existing.account===account && existing.valid?.(value) ? existing : undefined;
  if(!auth || auth.signal.aborted) return;
  const principal=catalogPrincipal(auth.signal,auth.token);
  if(!principal || !/^[0-9a-f]{64}$/.test(principal)) return;
  const storage=openConnectionStorage(state,account,value,principal);
  return Object.freeze({account,tenant:principal,principal,epoch:"oauth-client-info-v1",
    db:storage.db,key:storage.key,fileId:storage.fileId,sameFile:storage.sameFile,valid:storage.current,close:storage.close});
}
