import {createHash,createCipheriv,createDecipheriv,hkdfSync,randomBytes} from "node:crypto";
import {readFileSync,writeFileSync,lstatSync} from "node:fs";
import {join} from "node:path";
import {decodeVaultKey,vaultCredentialDirectory} from "./credential-vault.js";
import {validatePolicy,type AllowedRoot,type ShortcutBinding} from "./policy.js";
import type {AccountConfig} from "./accounts.js";

export function eligible(root:AllowedRoot){
  return root.include_descendants && root.shortcut_bindings===undefined &&
    root.permissions.read && (root.permissions.write || root.permissions.delete);
}
function store(dir:string,secret:unknown,root:AllowedRoot, revision=""){
  const scope=createHash("sha256").update(JSON.stringify([dir,root.label,root.drive_id,root.item_id])).digest("hex");
  const file=join(vaultCredentialDirectory(dir),"links-"+scope+revision);
  const key=hkdfSync("sha256",decodeVaultKey(secret),scope,"graph-links-v1"+revision,32);
  return {file,key};
}
export function recordLinks(dir:string,secret:unknown,root:AllowedRoot,pins:ShortcutBinding[], revision="", inventoryVersion=1){
  if(!eligible(root))throw Error("access_denied");
  const {file,key}=store(dir,secret,root,revision);
  const nonce=randomBytes(12);
  const cipher=createCipheriv("aes-256-gcm",key,nonce);
  const body=Buffer.concat([cipher.update(JSON.stringify(inventoryVersion === 2 ? {version:2,pins} : pins)),cipher.final()]);
  try {
    // Reserve the identity once. A crash or lost payload must not allow re-learning.
    writeFileSync(file+".registered","v1",{flag:"wx",mode:0o600,flush:true});
    writeFileSync(file,Buffer.concat([nonce,cipher.getAuthTag(),body]),{flag:"wx",mode:0o600,flush:true});
  }catch(error){
    if((error as NodeJS.ErrnoException).code!=="EEXIST")throw error;
  }
}
// Only a successfully authenticated empty legacy inventory can be supplemented.
// Bind its write-once successor to these exact bytes, not just to the root.
function successor(bytes: Buffer) {
  return ".direct-" + createHash("sha256").update(bytes).digest("hex");
}
export function effectiveLinks<T extends AccountConfig & {credentialVaultKey?:unknown}>(config:T,dir:string|undefined,label:unknown, legacyEmpty?: (revision:string,before:number)=>void, revision=""):T{
  if(!dir || !config.policy || !config.credentialVaultKey)return config;
  const policy=validatePolicy(config.policy);
  const root=policy.services.onedrive.allowed_roots.find(r=>r.label===label);
  if(!root || !eligible(root))return config;
  const {file,key}=store(dir,config.credentialVaultKey,root,revision);
  let bytes:Buffer;
  try {
    const marker=lstatSync(file+".registered");
    if(!marker.isFile() || marker.size!==2)throw Error("access_denied");
  } catch(error){
    if((error as NodeJS.ErrnoException).code!=="ENOENT")throw error;
    try { lstatSync(file); } catch(missing){
      if((missing as NodeJS.ErrnoException).code==="ENOENT")return config;
      throw missing;
    }
    throw Error("access_denied");
  }
  const stat=lstatSync(file);
  if(!stat.isFile() || stat.size<28 || stat.size>1024*1024)throw Error("access_denied");
  bytes=readFileSync(file);
  const decipher=createDecipheriv("aes-256-gcm",key,bytes.subarray(0,12));
  decipher.setAuthTag(bytes.subarray(12,28));
  const payload=JSON.parse(Buffer.concat([decipher.update(bytes.subarray(28)),decipher.final()]).toString());
  const pins = payload?.version === 2 ? payload.pins : payload;
  if (!Array.isArray(pins)) throw Error("access_denied");
  if (!revision && Array.isArray(payload) && pins.length === 0) {
    const next = successor(bytes);
    const restored = effectiveLinks(config,dir,label,undefined,next);
    if (restored !== config) return restored;
    legacyEmpty?.(next, Math.min(stat.birthtimeMs,stat.mtimeMs,lstatSync(file+".registered").mtimeMs));
  }
  const copy=structuredClone(policy);
  copy.services.onedrive.allowed_roots.find(r=>r.label===label)!.shortcut_bindings=pins;
  return {...config,policy:validatePolicy(copy)};
}
