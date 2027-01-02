import assert from "node:assert/strict";
import { channel } from "node:diagnostics_channel";

// In this isolated child, service.start synchronously arms catalog-worker's
// single scheduler. Hold only that callback (fresh closure on every arm).
// Real deadlines, transport timers and the installed tick itself stay intact.
function holdScheduler() {
  const {setTimeout,clearTimeout} = globalThis;
  let source, held, completion, watchdog, cancelled;
  globalThis.clearTimeout = timer => {
    if (held && timer === held.timer) held = undefined;
    if (watchdog && timer === watchdog) cancelled = true;
    return clearTimeout(timer);
  };
  globalThis.setTimeout = (fn, delay, ...args) => {
    const body = Function.prototype.toString.call(fn);
    source ??= body;
    if (body !== source) return setTimeout(fn,delay,...args);
    assert(!held && delay >= 1000 && delay <= 15000);
    const ready = Promise.withResolvers();
    const timer = setTimeout(ready.resolve,delay);
    held = {timer,run:async () => {
      timer.ref();
      await ready.promise;
      fn(...args);
    }};
    // The tick arms a reconciliation timer immediately. Its finally block
    // cancels that watchdog and schedules the next turn after clearing active.
    if (completion && !watchdog) watchdog = timer;
    else if (completion) {
      assert(cancelled);
      completion.resolve();
    }
    return timer;
  };
  return {
    async advance() {
      assert(held && !completion);
      const turn = held;
      held = undefined;
      completion = Promise.withResolvers();
      const limit = setTimeout(()=>completion.reject(Error("worker turn timeout")),30000);
      try {
        await turn.run();
        await completion.promise;
        assert(held && held.timer !== watchdog);
      } finally {
        clearTimeout(limit);
        completion = watchdog = cancelled = undefined;
      }
    },
    restore() { Object.assign(globalThis,{setTimeout,clearTimeout}); },
  };
}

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
  const paging = mode === "paging";
  const routes = paging || mode === "denied";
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
  const grant = root.agents[context.agentId].permissions;
  let pages = 0;
  if (routes) {
    feeds.A = [edge("Shared","B"),edge("Mirror",paging ? "C" : "B")];
    feeds.B = [{...file("B","north","Birch.txt"),size:5,file:{mimeType:"text/plain"}},
      file("B","next","Birch Report.txt")];
    feeds.C = [{...edge("AlsoShared","B"),parentReference:{driveId:"C",id:"c"}}];
  }
  const trace = [], rows = [], failures = [];
  const target = "B/items/b?id,name,size,file,folder,webUrl,createdDateTime,lastModifiedDateTime,parentReference,remoteItem,eTag";
  let targetStatus;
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
      if (routes) {
        if (path === "A/items/a:/Mirror:" || (fault === "resume" && path === "A/items/a:/Shared:"))
          return error(403);
        if (fault === "mid" && path === "B/items/b:/Birch.txt:") grant.read = false;
        if (path === "B/items/north/content") return new Response("hello");
        if (paging && path === "C/items/c/delta") {
          if (pages && url.searchParams.get("page") !== String(pages+1)) {
            unexpected++;
            throw Error("missing Delta continuation");
          }
          pages++;
          return Response.json({value:pages === 1 ? feeds.C : [],
            "@odata.nextLink":url.origin + url.pathname + "?page=" + (pages+1)});
        }
      }
      for (const [drive, items] of Object.entries(feeds)) {
        const base = drive + "/items/" + drive.toLowerCase();
        if (path === base + ":/AGENTS.md:") return error(404);
        if (pending && drive === "B" && (path === base || path === base + "/delta"))
          return error(404);
        if (targetStatus && path === "B/items/b") {
          const response = error(targetStatus);
          failures.push(response.status);
          return response;
        }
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
  let service, search, download;
  entry.register({
    runtime:{state:{resolveStateDir:()=>stateDir}},
    pluginConfig:{enabled:true,credentialVaultKey,accounts:{work:policy}},
    registerGatewayMethod:noop,on:noop,logger:{info:noop,warn:noop,error:noop},
    registerService(s){ if (s.id === "microsoft-graph-onedrive-catalog") service = s; },
    registerTool(factory){
      const create = typeof factory === "function" ? factory : factory.create;
      const registered = create(context);
      if (registered.name === "onedrive_download") download = registered;
      if (registered.name === "onedrive_search") search = create;
    },
  });
  const tool = search(context);
  const params = {accountId:"work",rootLabel:root.label,findAll:false,search_strategy:"fast"};
  async function check(label, [id,query,relativePath,directOnly,drive,item,path], caller = tool, {withheld = false, status} = {}) {
    const offset = failures.length;
    const before = trace.length, tokens = oauth;
    const mode = id.startsWith("R") ? "filename_ranked" : "filename_exact";
    const response = await caller.execute(label,{...params,query,mode,relativePath,directOnly});
    const result = response.details;
    const observed = failures.slice(offset);
    assert.deepEqual(observed,status ? [status] : []);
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
      if (pending || withheld || item) assert.notEqual(result.coverage.catalog_no_match,true);
      if (pending || status) {
        assert.equal(result.coverage.status,"partial");
        assert.notEqual(result.coverage.catalog_exhausted,true);
        assert.equal(result.phase,"partial");
        assert.equal(result.code,"partial_results");
        assert.equal(result.match_satisfied,!withheld);
        assert(!/Birch|north|Mirror|Cedar|south|B\/items/i.test(JSON.stringify(response)));
      }
      if (pending) {
        assert(!/Shared/i.test(JSON.stringify(response)));
        assert.deepEqual(calls,[...rows.length ? [] : ["A/items/a:/AGENTS.md:"],"A/items/a","A/items/a:/Atlas.txt:"]);
        assert.equal(result.items[0].name,"Atlas.txt");
        assert.deepEqual(result.items[0].alias_paths,["Atlas.txt"]);
      }
      if (status) assert.deepEqual(calls,["A/items/a:/Shared:",target]);
      if (withheld || !item) {
        assert.deepEqual(result.items,[]);
        if (!withheld) {
          assert.equal(result.coverage.catalog_no_match,true);
          assert.equal(result.coverage.catalog_status,"synced");
          assert(Number.isFinite(Date.parse(result.coverage.catalog_as_of)));
        }
        if (label === "denied") assert(calls.includes("A/items/a:/Atlas.txt:"));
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
      (result.items.length ? "verified" : withheld ? "withheld" : "dated_miss"),
      source:result.items?.[0]?.source, calls, targetErrors:status ? observed : undefined});
  }
  async function checkRoutes() {
    const shared = "A/items/a:/Shared:", mirror = "A/items/a:/Mirror:";
    const content = "B/items/north/content", metadata = "B/items/b:/Birch.txt:";
    const exact = {...params,mode:"filename_exact",query:"Birch.txt"};
    const ranked = {...params,mode:"filename_ranked",query:"Birch.txt"};
    const roots = ["A/items/a","A/items/a"];
    const candidate = [...roots,...paging ? [] : [mirror],shared,target,metadata];
    const pair = [...roots,...paging ? [] : [mirror,mirror]];
    const fetchFile = [shared,target.replace(/,eTag$/,""),metadata,content];
    const expected = {
      filename_ranked:["A/items/a:/AGENTS.md:",...candidate],
      filename_exact:candidate,
      "filename_ranked-download":fetchFile,
      "filename_exact-download":fetchFile,
      direct:paging ? [] : [mirror],
      blocked:[mirror],
      partial:roots,
      mid:candidate,
      first:[...pair,shared,target,metadata,shared,target,"B/items/b:/Birch Report.txt:"],
      resume:[...pair,shared,shared],
    };
    async function call(label, input, target = tool) {
      const start = trace.length, tokens = oauth;
      const response = await target.execute(label,input);
      const calls = trace.slice(start), result = response.details;
      const raw = JSON.stringify(response);
      console.error(phase,label,calls.length,"Graph requests");
      assert.equal(oauth,tokens,label);
      assert.deepEqual(calls,expected[label],label);
      assert(!calls.some(p=>/\/(children|delta)$|\/search\(/.test(p)));
      assert(!/Mirror|AlsoShared/.test(raw));
      assert.notEqual(result.coverage?.catalog_no_match,true);
      assert.notEqual(result.coverage?.inventory_complete,true);
      assert.notEqual(result.scan_complete,true);
      assert.notEqual(result.coverage?.status,"complete");
      if (["direct","blocked","mid","resume","partial"].includes(label))
        assert(!/Birch|north|Shared/.test(raw));
      if (label !== "first") assert.equal(result.continuation,undefined);
      rows.push({label,graph:calls.length,oauth:oauth-tokens,calls,
        outcome:result.error ?? (target === download ? "download" : result.items?.length ? "verified" : "withheld")});
      return {result,calls};
    }
    for (const query of [ranked,exact]) {
      const {result,calls} = await call(query.mode,query);
      assert.equal(result.ok,true);
      assert.equal(result.truncated,false);
      assert.deepEqual(result.items.map(h=>[h.id,h.relative_path,h.alias_paths,h.verification]),
        [["north","Shared/Birch.txt",["Shared/Birch.txt"],"live_metadata"]]);
      assert.deepEqual(calls.slice(-3).map(p=>p.split("?")[0]),[shared,"B/items/b",metadata]);
      if (!paging) assert(calls.includes(mirror));
      const [hit] = result.items;
      const fetched = await call(query.mode+"-download",{
        accountId:hit.accountId,rootLabel:hit.root_label,relativePath:hit.relative_path},download);
      assert(fetched.result.ok && fetched.result.bytes === 5 && fetched.result.item.id === "north");
      assert.deepEqual(fetched.calls.slice(-4).map(p=>p.split("?")[0]),[shared,"B/items/b",metadata,content]);
    }
    const direct = await call("direct",{...exact,relativePath:"Mirror"});
    assert.deepEqual(direct.result.items,[]);
    assert.equal(direct.result.coverage.status,"partial");
    // An unpublished nested feed cannot supply a direct candidate.
    assert.deepEqual(direct.calls,paging ? [] : [mirror]);
    const blocked = await call("blocked",{accountId:"work",rootLabel:root.label,relativePath:"Mirror/Birch.txt"},download);
    assert.equal(blocked.result.ok,false);
    assert.equal(blocked.result.error,"provider_access_denied");
    assert.deepEqual(blocked.calls,[mirror]);
    if (paging) {
      const miss = await call("partial",{...exact,query:"Absent.txt"});
      assert.deepEqual(miss.result.items,[]);
      assert.equal(miss.result.coverage.status,"partial");
    }
    fault = "mid";
    const mid = await call("mid",exact);
    assert(!grant.read && mid.calls.includes(metadata));
    assert.equal(mid.result.error,"access_denied");
    assert.equal(mid.result.items,undefined);
    grant.read = true;
    fault = "";
    const page = {...ranked,query:"Birch",limit:1};
    const first = await call("first",page);
    assert(first.result.truncated && first.result.continuation);
    assert.deepEqual(first.result.items.map(h=>h.relative_path),["Shared/Birch.txt"]);
    fault = "resume";
    const resumed = await call("resume",{...page,continuation:first.result.continuation});
    assert(resumed.calls.includes(shared) && resumed.result.error && !resumed.result.items);
    assert.equal(resumed.result.error,"invalid_continuation");
  }
  const scheduler = holdScheduler();
  try {
    await service.start();
    const singleLink = pending || mode === "denied";
    const last = singleLink ? "B/items/b/delta" : "C/items/c/delta";
    for (let i=0;i<10 && (paging ? pages < 2 : !trace.includes(last));i++)
      await scheduler.advance();
    if (paging) assert.equal(pages,2);

    assert.equal(oauth,1);
    assert.deepEqual(trace.filter(p=>p.endsWith("/delta")),singleLink
      ? ["A/items/a/delta",last] : ["A/items/a/delta","B/items/b/delta",last,...paging ? [last] : []]);
    assert(trace.length <= (paging ? 9 : 8) && trace.every(p=>p.endsWith("/delta") ||
      p === "A/items/a" || p === "A/items/a/children"));
    const sync = trace.slice(), tokens = oauth;
    if (routes) await checkRoutes();
    else if (pending) {
      // Two real worker turns: Delta 404 alone is not proof of absence.
      const probe = "B/items/b?id,parentReference,folder,remoteItem,file";
      for (const stage of ["pending","validated"]) {
        if (stage === "validated") {
          const start = trace.length;
          await scheduler.advance();
          assert.deepEqual(trace.slice(start),[probe]);
        }
        for (const row of [cases[0],cases[9]]) {
          await check(stage+"-"+row[0],row);
        }
      }
    } else {
      for (const row of cases) await check(row[0],row);
      fault = "file";
      await check("denied",cases[0],tool,{withheld:true});
      fault = "";
      await check("isolated",cases[0],search({...context,agentId:"main"}));
      grant.read = false;
      await check("revoked",cases[0]);
      grant.read = true;
      await check("recovery",cases[0]);
      // Confirmed Birch has only one route. Fail its target, not an unrelated feed.
      for (const status of [403,404]) {
        targetStatus = status;
        for (const row of [cases[3],cases[10]])
          await check("linked-"+row[0]+"-"+status,row,tool,{withheld:true,status});
        targetStatus = undefined;
      }
    }
    assert.equal(unexpected + launches,0);
    assert.equal(oauth,tokens);
    assert.equal(trace.length,sync.length + Number(pending) + rows.reduce((n,r)=>n+r.graph,0));
    return {phase,sync,tokens,probes:Number(pending),rows};
  } finally { scheduler.restore(); await service.stop(); }
}
