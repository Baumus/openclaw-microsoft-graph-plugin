import assert from "node:assert/strict";
import { channel } from "node:diagnostics_channel";
import { setTimeout as sleep } from "node:timers/promises";

// #528 literal manifest, independent of provider rows. As in #447 compare
// physical identity AND logical path, never infer drive from returned path.
const cases = [
  ["R1", "Atlas", "", true, "A", "local", "Atlas.txt"],
  ["R2", "Atlas.txt", "", false, "A", "local", "Atlas.txt"],
  ["R3", "Atlas.txt", "", true, "A", "local", "Atlas.txt"],
  ["R4", "Birch", "Shared", true, "B", "north", "Shared/Birch.txt"],
  ["R5", "Birch.txt", "Shared", false, "B", "north", "Shared/Birch.txt"],
  ["R6", "Birch.txt", "", false, "B", "north", "Shared/Birch.txt"],
  ["R7", "Cedar", "Mirror", true, "C", "south", "Mirror/Cedar.txt"],
  ["R8", "Cedar.txt", "Mirror", false, "C", "south", "Mirror/Cedar.txt"],
  ["R9", "Cedar.txt", "", false, "C", "south", "Mirror/Cedar.txt"],
  ["E1", "ATLAS.txt", "", true, "A", "local", "Atlas.txt"],
  ["E2", "BIRCH.txt", "Shared", false, "B", "north", "Shared/Birch.txt"],
  ["E3", "CEDAR.txt", "Mirror", false, "C", "south", "Mirror/Cedar.txt"],
  ["N1", "Absent528.pdf", "", true],
  ["N2", "Absent528.pdf", "Shared", false],
  ["N3", "Absent528.pdf", "Mirror", false],
  ["N4", "Absent528.pdf", "", false],
];

export async function qualify({ phase, mode, policy, context, stateDir, credentialVaultKey, entryUrl }) {
  const pending = mode === "pending";
  const root = policy.services.onedrive.allowed_roots[0];
  Object.assign(root, {path:"/", agents_instructions:"trusted"});
  delete root.shortcut_bindings;
  const stamp = {eTag:"v1", lastModifiedDateTime:"2026-03-01T00:00:00Z"};
  const folder = driveId => ({...stamp, id:driveId.toLowerCase(), folder:{}, name:"Library",
    parentReference:{driveId,id:"parent"}});
  const edge = (name, drive) => ({...stamp, name, id:name, folder:{}, remoteItem:folder(drive),
    parentReference:{driveId:"A",id:"a"}});
  const file = (driveId,id,name) => ({...stamp, id, name, file:{},
    parentReference:{driveId,id:driveId.toLowerCase()}});
  const feeds = {
    A:[file("A","local","Atlas.txt"), edge("Shared","B"), ...pending ? [] : [edge("Mirror","C")]],
    B:[file("B","north","Birch.txt")], C:[file("C","south","Cedar.txt")],
  };
  const trace = [], rows = [];
  let oauth = 0, unexpected = 0, launches = 0, fault = "";
  channel("child_process").subscribe(() => launches++);
  const error = status => Response.json({error:{code:status === 404 ? "itemNotFound" : "accessDenied"}}, {status});
  globalThis.fetch = async (input, init = {}) => {
    const url = new URL(input.url ?? input);
    if (url.href === "https://login.microsoftonline.com/common/oauth2/v2.0/token" &&
        init.method === "POST" && new URLSearchParams(init.body).get("refresh_token") === "fixture-only") {
      oauth++;
      return Response.json({access_token:"fixture-access", expires_in:3600, scope:"Files.Read",
        client_info:Buffer.from(JSON.stringify({uid:"11111111-1111-4111-8111-111111111111",
          utid:"22222222-2222-4222-8222-222222222222"})).toString("base64url")});
    }
    const path = decodeURIComponent(url.pathname).replace(/^\/v1.0\/drives\//,"");
    const fields = url.searchParams.get("$select");
    trace.push(path + (path === "B/items/b" ? "?" + fields : ""));
    if (url.origin === "https://graph.microsoft.com" && (init.method ?? "GET") === "GET" &&
        new Headers(init.headers).get("authorization") === "Bearer fixture-access") {
      for (const [drive, items] of Object.entries(feeds)) {
        const base = drive + "/items/" + drive.toLowerCase();
        if (path === base + ":/AGENTS.md:") return error(404);
        if (pending && drive === "B" && (path === base || path === base + "/delta"))
          return error(fault === "blocked" && fields === "id" ? 403 : 404);
        if (path === base) return Response.json(folder(drive));
        if (path === base + "/delta") return Response.json({value:items,
          "@odata.deltaLink":url.origin + url.pathname + "?token=done"});
        if (path === base + "/children") return Response.json({value:items});
        for (const item of items) if (path === base + ":/" + item.name + ":" || path === drive + "/items/" + item.id) {
          if (fault === "file" && item.file) return error(403);
          return Response.json(item);
        }
      }
    }
    unexpected++;
    throw Error("unexpected request");
  };
  const {default:entry} = await import(entryUrl);
  const noop = () => {};
  let service, search;
  entry.register({
    runtime:{state:{resolveStateDir:()=>stateDir}},
    pluginConfig:{enabled:true,credentialVaultKey,accounts:{work:policy}},
    registerGatewayMethod:noop,on:noop,logger:{info:noop,warn:noop,error:noop},
    registerService(s){ if (s.id === "microsoft-graph-onedrive-catalog") service = s; },
    registerTool(factory){
      const create = typeof factory === "function" ? factory : factory.create;
      if (create(context).name === "onedrive_search") search = create;
    },
  });
  const tool = search(context);
  const params = {accountId:"work",rootLabel:root.label,findAll:false,search_strategy:"fast"};
  async function check(label, [id,query,relativePath,directOnly,drive,item,path], caller = tool) {
    const before = trace.length, tokens = oauth;
    const mode = id.startsWith("R") ? "filename_ranked" : "filename_exact";
    const result = (await caller.execute(label,{...params,query,mode,relativePath,directOnly})).details;
    const calls = trace.slice(before);
    console.error(phase, label, calls.length, "Graph requests");
    assert(calls.length <= 8 && oauth === tokens);
    assert(!calls.some(p=>/\/(children|delta)$|\/search\(/.test(p)));
    assert.equal(result.continuation,undefined);
    if (label === "isolated" || label === "revoked") {
      assert.equal(result.error, "access_denied");
      assert(!result.ok && !result.items);
      assert.equal(calls.length + oauth-tokens,0);
    } else {
      assert.equal(result.ok,true);
      assert.equal(result.scan_complete,false);
      assert.equal(result.truncated,false);
      assert.equal(result.coverage.inventory_complete,false);
      if (pending || fault || item) assert.notEqual(result.coverage.catalog_no_match,true);
      if (pending) {
        assert.equal(result.coverage.status,"partial");
        assert.deepEqual(calls,[...rows.length ? [] : ["A/items/a:/AGENTS.md:"],"A/items/a","A/items/a:/Shared:","B/items/b?id",
          ...fault ? [] : ["A/items/a:/Atlas.txt:"]]);
      }
      if (fault || !item) {
        assert.deepEqual(result.items,[]);
        if (!fault) {
          assert.equal(result.coverage.catalog_no_match,true);
          assert.equal(result.coverage.catalog_status,"synced");
          assert(Number.isFinite(Date.parse(result.coverage.catalog_as_of)));
        }
        if (fault === "file") assert(calls.includes("A/items/a:/Atlas.txt:"));
      } else {
        assert.deepEqual(result.items.map(hit=>[({local:"A",north:"B",south:"C"})[hit.id],hit.id,hit.relative_path,
          hit.verification]),[[drive,item,path,"live_metadata"]]);
        const filename = path.split("/").at(-1);
        assert(calls.includes(drive + "/items/" + drive.toLowerCase() + ":/" + filename + ":"));
        if (drive !== "A") {
          const base = drive + "/items/" + drive.toLowerCase();
          assert.deepEqual(calls.slice(-3).map(p=>p.split("?")[0]), [
            "A/items/a:/" + path.split("/")[0] + ":", base, base + ":/" + filename + ":",
          ]);
        }
      }
    }
    rows.push({label, graph:calls.length, oauth:oauth-tokens, outcome:result.error ??
      (result.items.length ? "verified" : fault ? "withheld" : "dated_miss"),
      source:result.items?.[0]?.source, calls});
  }
  try {
    await service.start();
    const last = pending ? "B/items/b/delta" : "C/items/c/delta";
    for (let i=0;i<500 && !trace.includes(last);i++) await sleep(25);

    assert.equal(oauth,1);
    assert.deepEqual(trace.filter(p=>p.endsWith("/delta")),pending
      ? ["A/items/a/delta",last] : ["A/items/a/delta","B/items/b/delta",last]);
    assert(trace.length <= 8 && trace.every(p=>p.endsWith("/delta") ||
      p === "A/items/a" || p === "A/items/a/children"));
    const sync = trace.slice(), tokens = oauth;
    if (pending) {
      // Two real worker turns: Delta 404 alone is not proof of absence.
      const probe = "B/items/b?id,parentReference,folder,remoteItem,file";
      for (const stage of ["pending","validated"]) {
        if (stage === "validated") {
          const start = trace.length;
          for (let i=0;i<240 && trace.length === start;i++) await sleep(25);
          assert.deepEqual(trace.slice(start),[probe]);
        }
        for (const row of [cases[0],cases[9]]) {
          fault = "blocked";
          await check(stage+"-"+row[0]+"-403",row);
          fault = "";
          await check(stage+"-"+row[0]+"-gone",row);
        }
      }
    } else {
      for (const row of cases) await check(row[0],row);
      fault = "file";
      await check("denied",cases[0]);
      fault = "";
      await check("isolated",cases[0],search({...context,agentId:"main"}));
      const grant = root.agents[context.agentId].permissions;
      grant.read = false;
      await check("revoked",cases[0]);
      grant.read = true;
      await check("recovery",cases[0]);
    }
    assert.equal(unexpected + launches,0);
    assert.equal(oauth,tokens);
    assert.equal(trace.length,sync.length + Number(pending) + rows.reduce((n,r)=>n+r.graph,0));
    return {phase,sync,tokens,probes:Number(pending),rows};
  } finally { await service.stop(); }
}
