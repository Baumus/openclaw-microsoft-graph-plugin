import { expect, it } from "vitest";
import { previewOneDriveShortcutTree } from "./onedrive-shortcuts.js";
import type { AllowedRoot } from "./policy.js";

const permissions = {read:true,write:true,delete:false};
const root: AllowedRoot = {label:"example",path:"/",drive_id:"A",item_id:"a",
  include_descendants:true,permissions,agents:{writer:{permissions}}};
const target = {id:"b",name:"Shared",folder:{},parentReference:{driveId:"B",id:"top"}};
const alias = {id:"link",name:"Library",folder:{},parentReference:{driveId:"A",id:"a"},remoteItem:target};

function provider(change=false): typeof fetch {
  return (async (input: string, init?: RequestInit) => {
    expect(init?.method ?? "GET").toBe("GET");
    switch(decodeURIComponent(new URL(input).pathname.slice(5))) {
      case "/drives/A/items/a": return Response.json({id:"a",folder:{},parentReference:{driveId:"A"}});
      case "/drives/A/items/a/children": return Response.json({value:[alias]});
      case "/drives/A/items/a:/Library:": return Response.json(change ? {...alias,remoteItem:{...target,id:"changed"}} : alias);
      case "/drives/B/items/b": return Response.json(target);
      default: throw Error("unexpected library crawl");
    }
  }) as typeof fetch;
}
it("checks a listed link against both endpoints without enumerating the library",async()=>{
  expect(await previewOneDriveShortcutTree(root,"test",undefined,provider(),"direct")).toEqual([
    {path:"Library",alias_drive_id:"A",alias_item_id:"link",drive_id:"B",item_id:"b"}
  ]);
  expect(root.shortcut_bindings).toBeUndefined();
});
it("rejects inconsistent upgrade evidence",async()=>{
  await expect(previewOneDriveShortcutTree(root,"test",undefined,provider(true),"direct")).rejects.toThrow("invalid_continuation");
});

import { randomBytes } from "node:crypto";
import { mkdtempSync, rmSync, readdirSync, writeFileSync, mkdirSync } from "node:fs";
import {tmpdir} from "node:os";
import {join} from "node:path";
import {graphPolicyFixture} from "./fixtures/graph-access-policy.js";
import {vaultCredentialDirectory} from "./credential-vault.js";
import {eligible,recordLinks,effectiveLinks} from "./shortcut-upgrade.js";

it("keeps the first complete registration across competing starts, isolates accounts and honors opt-out",async()=>{
  const dir=mkdtempSync(join(tmpdir(),"link-test-"));
  try {
    const directory=vaultCredentialDirectory(dir);
    mkdirSync(directory,{recursive:true,mode:0o700});
    const config={policy:graphPolicyFixture(),credentialVaultKey:randomBytes(32).toString("base64url")};
    config.policy.services.onedrive.allowed_roots=[structuredClone(root)];
    const pins=await previewOneDriveShortcutTree(root,"test",undefined,provider(),"direct");
    const save=(id:string)=>recordLinks(dir,config.credentialVaultKey,root,pins.map(p=>({...p,item_id:id})));
    await Promise.all(["b","changed"].map(id=>Promise.resolve().then(()=>save(id))));
    expect(effectiveLinks(config,dir,root.label).policy.services.onedrive.allowed_roots[0].shortcut_bindings).toEqual(pins);
    expect(effectiveLinks(config,join(dir,"other"),root.label)).toBe(config);
    const disabled=structuredClone(config);
    disabled.policy.services.onedrive.allowed_roots[0].shortcut_bindings=[];
    expect(effectiveLinks(disabled,dir,root.label)).toBe(disabled);
    writeFileSync(join(directory,readdirSync(directory)[0]!),"damaged");
    expect(()=>effectiveLinks(config,dir,root.label)).toThrow();
  }finally{rmSync(dir,{recursive:true,force:true});}
});

it("discovers for read and delete without requiring write, preserving explicit exclusions", () => {
  const grant = { ...root, permissions: {read:true,write:false,delete:true} };
  expect(eligible(grant)).toBe(true);
  expect(eligible({...grant, shortcut_bindings:[]})).toBe(false);
  expect(eligible({...grant, permissions:{read:true,write:false,delete:false}})).toBe(false);
});

it.each([
  {version:2, cutoff:undefined, accepted:true},
  {version:1, cutoff:undefined, accepted:false},
  {version:2, cutoff:123, accepted:false},
])("checks empty direct completion from #322: %o", ({version, cutoff, accepted}) => {
  const dir = mkdtempSync(join(tmpdir(), "empty-completion-"));
  try {
    mkdirSync(vaultCredentialDirectory(dir), {recursive:true, mode:0o700});
    const config = {policy:graphPolicyFixture(), credentialVaultKey:randomBytes(32).toString("base64url")};
    config.policy.services.onedrive.allowed_roots = [structuredClone(root)];
    recordLinks(dir, config.credentialVaultKey, root, []);
    let suffix = "";
    effectiveLinks(config, dir, root.label, revision => { suffix = revision; });
    expect(suffix).toMatch(/^\.direct-/);
    recordLinks(dir, config.credentialVaultKey, root, [], suffix, version, cutoff);
    if (!accepted) {
      expect(() => effectiveLinks(config, dir, root.label)).toThrow("access_denied");
      return;
    }
    const restored = effectiveLinks(config, dir, root.label, () => { throw Error("unexpected retry"); });
    expect(restored.policy.services.onedrive.allowed_roots[0]?.shortcut_bindings).toEqual([]);
  } finally { rmSync(dir, {recursive:true, force:true}); }
});
