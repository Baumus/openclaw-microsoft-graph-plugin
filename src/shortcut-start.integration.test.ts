import { it, expect, vi } from "vitest";
import { mkdirSync, mkdtempSync, rmSync } from "node:fs";
import { randomBytes } from "node:crypto";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";
import { vaultCredentialDirectory } from "./credential-vault.js";
import { accountStateDir } from "./accounts.js";
import { recordLinks } from "./shortcut-upgrade.js";
import entry from "./index.js";

vi.mock("./credential.js", async actual => ({
  ...await actual<typeof import("./credential.js")>(), tokenForAuthorizedOperation: async () => "synthetic",
}));

it.each(["existing","mixed-first","mixed-last","retry","drift","new","renamed","unknown","provider"])("named account startup to first create: %s hidden alias", async scenario => {
  const dir = mkdtempSync(join(tmpdir(), "startup-"));
  try {
    const policy = graphPolicyFixture();
    const root = policy.services.onedrive.allowed_roots[0]!;
    root.path = "/";
    delete root.agents_instructions;
    root.agents.main!.permissions.read = true;
    const accountId = "example";
    const state = accountStateDir(dir, accountId);
    mkdirSync(vaultCredentialDirectory(state), { recursive: true, mode: 0o700 });
    const credentialVaultKey = randomBytes(32).toString("base64url");
    recordLinks(state, credentialVaultKey, root, []);
    const context = {agentId:"main",sessionId:"test"};
    const pluginConfig = { enabled:true, accounts:{example:policy}, credentialVaultKey };
    let start!: () => Promise<void>, before!: Function;
    const factories: Function[] = [];
    const warn = vi.fn();
    entry.register({pluginConfig, runtime:{state:{resolveStateDir:()=>dir}},
      registerTool:(f:any)=>factories.push(typeof f==="function"?f:f.create),
      registerService:(s:any)=>{if(s.id==="microsoft-graph-folder-upgrade") start=()=>s.start();},
      on:(name:string,handler:Function)=>{if(name==="before_tool_call")before=handler;},
      logger:{warn,info:vi.fn(),error:vi.fn()},
    } as any);
    const parent = {id:root.item_id,driveId:root.drive_id};
    const target = {id:"target",name:"Site",folder:{},parentReference:{driveId:"other",id:"top"}};
    const retry = scenario==="retry" || scenario==="drift";
    const mixed = scenario.startsWith("mixed-") || retry;
    const alias = {id:"alias",name:"Shared",createdDateTime:scenario==="new"?"2099-01-01T00:00:00Z":"2020-01-01T00:00:00Z",
      lastModifiedDateTime:scenario==="unknown"?undefined:(mixed || scenario==="existing")?"2020-01-01T00:00:00Z":"2099-01-01T00:00:00Z",parentReference:parent,remoteItem:target};
    const unknown:typeof alias = {...alias, id:"unknown", name:"Unknown", lastModifiedDateTime:undefined};
    const links = scenario==="mixed-first" ? [unknown,alias] : mixed ? [alias,unknown] : [alias];
    const base = "/drives/"+root.drive_id+"/items/"+root.item_id;
    const writes:string[]=[];
    vi.stubGlobal("fetch",async (url:string,init:RequestInit)=>{
      const path=decodeURIComponent(new URL(url).pathname.slice(5));
      if(init.method==="POST"){writes.push(path);return Response.json({id:"created",name:"New",folder:{},parentReference:{driveId:"other",id:"target"}});}
      if(path===base) return Response.json({id:root.item_id,folder:{},parentReference:{driveId:root.drive_id}});
      if(path===base+"/children" && scenario==="provider") throw Error("private provider details");
      if(path===base+"/children") return Response.json({value:new Headers(init.headers).get("prefer")==="Include-Feature=AddToOneDrive"?links:[]});
      if(path===base+":/Unknown:") return Response.json(unknown);
      if(path===base+":/Shared:") return Response.json(alias);
      if(path==="/drives/other/items/target")return Response.json(target);
      return new Response(null,{status:404});
    });
    await start();
    if(scenario==="existing") { await start(); expect(warn).not.toHaveBeenCalled(); }
    const toolName="onedrive_create_folder",toolCallId="first";
    const params={accountId,rootLabel:root.label,parentRelativePath:"Shared",name:"New"};
    if (retry) {
      const first=await before({toolName,toolCallId:"early",params:{...params,parentRelativePath:"Unknown"}},context);
      expect(first?.blockReason).toBe("access_denied_shortcut_binding_required");
      unknown.lastModifiedDateTime=alias.lastModifiedDateTime;
      if (scenario==="drift") alias.id="replacement";
      await Promise.all([start(),start()]);
      const later=await before({toolName,toolCallId:"later",params:{...params,parentRelativePath:"Unknown"}},context);
      if (scenario==="drift") {
        expect(warn).toHaveBeenCalledWith("Microsoft Graph folder identity check unavailable: shortcut_target_changed");
        expect(later?.blockReason).toBe("access_denied_shortcut_binding_required");
        expect(writes).toEqual([]);
        return;
      }
      expect(later?.blockReason).toBeUndefined();
      expect(later?.requireApproval).toBeDefined();
      await later.requireApproval.onResolution("allow-once");
      const create=factories.map(f=>f(context)).find(t=>t?.name===toolName);
      expect((await create.execute("later",later.params??{...params,parentRelativePath:"Unknown"})).details).toMatchObject({ok:true});
      expect(writes).toEqual(["/drives/other/items/target/children"]);
      return;
    }
    const gate=await before({toolName,toolCallId,params},context);
    if (mixed) {
      await start();
      expect(warn.mock.calls).toEqual([["Microsoft Graph folder identity check partial: shortcut_upgrade_unverified"]]);
      const denied = await before({toolName,toolCallId:"skipped",params:{...params,parentRelativePath:"Unknown"}},context);
      expect(denied?.blockReason).toBe("access_denied_shortcut_binding_required");
    } else if (scenario!=="existing") {
      expect(warn.mock.calls).toEqual([["Microsoft Graph folder identity check unavailable: " +
        (scenario === "provider" ? "other" : "shortcut_upgrade_unverified")]]);
      expect(gate?.blockReason).toBe("access_denied_shortcut_binding_required");
      expect(writes).toEqual([]);
      return;
    }
    expect(gate?.blockReason).toBeUndefined();
    await gate?.requireApproval?.onResolution("allow-once");
    const tool=factories.map(f=>f(context)).find(t=>t?.name===toolName);
    expect((await tool.execute(toolCallId,gate?.params??params)).details).toMatchObject({ok:true});
    expect(writes).toEqual(["/drives/other/items/target/children"]);
  } finally {vi.unstubAllGlobals();rmSync(dir,{recursive:true,force:true});}
});
