import { checkFilingExamples, checkSyncGuide, inventory } from "./fixtures/capability-examples.js";
import { checkInventory, matrix } from "./capability-matrix.js";
import { Value } from "typebox/value";
import {safeBase} from "./onedrive-search-setup.js";
import { it, vi, expect } from "vitest";
import { createHash, randomBytes } from "node:crypto";
import { appendFileSync, mkdirSync, mkdtempSync, rmSync, readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { tmpdir } from "node:os";
import { createVaultCredential } from "./credential-vault.js";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";

const expected = JSON.parse(readFileSync("scripts/workflow-m1.json","utf8"));
type Exchange = { args: Record<string, unknown>; reply: any };
function decide(history: Exchange[], locations: string[]) {
  const {args, reply} = history.at(-1)!;
  const questions: string[] = [];
  const emit = (state: string, action: string, wording: string) => {
    if (action === "ask_selector") questions.push(wording);
    return [state, action, wording, questions.length];
  };
  if (reply.mutationApplied === true) throw Error("unexpected mutation");
  if (reply.ok === false && reply.error === "access_denied") {
    // Denial alone never reveals whether a location exists.
    if (typeof args.location === "string" && locations.filter(x => x === args.location).length > 1)
      return emit("unresolved", "ask_selector", "Which location?");
    return emit("denied", "stop", "Access denied");
  }
  if (reply.ok === false && reply.error?.startsWith("onedrive_agents_instructions_required:") &&
      reply.retry?.patch?.agentsInstructionAck)
    return emit("challenge", "review_chain", "Read rules before accepting");
  if (reply.ok !== true || reply.mutationApplied !== false) throw Error("unverified result");
  if (reply.action === "export_message" && reply.artifact?.name === "message.eml" &&
      reply.artifact?.sizeBytes === reply.sourceByteSize && reply.sourceByteSize > 0 && reply.sourceSha256)
    return emit("verified", "stop", "Private Graph MIME verified");
  if (reply.operation === "list" && args.agentsInstructionAck && reply.phase === "complete")
    return emit("listed", "stop", "Protected folder listed after explicit acceptance");
  if (reply.operation === "search" && reply.phase === "partial" && reply.scan_complete === false &&
      reply.next_action === "narrow" && reply.coverage?.inventory_complete === false) {
    if (!reply.items.length) return emit("incomplete", "resume", "No match yet; coverage incomplete");
    return emit("candidate", "verify_metadata", "Candidate only");
  }
  if (reply.operation === "read" && reply.mode === "metadata" && reply.phase === "complete" &&
      reply.item?.relative_path === args.relativePath && reply.item?.root_label === args.rootLabel) {
    const previous = history.at(-2)?.reply;
    if (!previous) return emit("verified", "stop", "Metadata verified");
    if (previous.result_source === "literal_fallback" && previous.coverage?.catalog_reason === "queued" &&
        previous.items[0].id === reply.item.id)
      return emit("verified", "stop", "Verified literal hit; ranking pending");
  }
  throw Error("inconsistent workflow");
}

it("does not infer ambiguity from denial or success from an incomplete miss", () => {
  const denied = [{args:{location:"Library"}, reply:{ok:false,error:"access_denied"}}];
  expect(decide(denied, ["Library"])).toEqual(expected.denied);
  expect(decide(denied, ["Library","Library"])).toEqual(expected.ambiguous);
  const miss = {ok:true, operation:"search", phase:"partial", scan_complete:false, items:[],
    next_action:"narrow", coverage:{inventory_complete:false}, mutationApplied:false};
  for (const change of [{phase:"complete"}, {next_action:"stop"}, {mutationApplied:true}])
    expect(() => decide([{args:{},reply:{...miss,...change}}], [])).toThrow();
});

it.skipIf(!process.env.GRAPH_WORKFLOW_ENTRY)("checks installed M1 outcomes", async () => {
  const outer = mkdtempSync(join(process.platform === "linux" ? "/tmp" : tmpdir(),"workflow-"));
  const state = join(outer,"private"); mkdirSync(state,{mode:0o700});
  try {
    vi.stubEnv("OPENCLAW_STATE_DIR",state);
    expect(safeBase(state)).toBe(true);
    const key = randomBytes(32).toString("base64url");
    await createVaultCredential(state,{tenant:"common",clientId:"test",refreshToken:"fixture-only-token",scopes:["Files.Read","Mail.Read","offline_access"]},key);
    const policy = graphPolicyFixture();
    policy.services.mail.agents["fixture-reader"] = {operations:["read"],resources:["me"]};
    const mime = Buffer.from("Subject: Grüße\r\nContent-Type: multipart/mixed; boundary=X\r\n\r\n--X\r\nContent-Disposition: attachment; filename=test.bin\r\nContent-Transfer-Encoding: base64\r\n\r\nAAEC\r\n--X--\r\n");
    const root = policy.services.onedrive.allowed_roots[0];

    root.label = "library";
    root.path = "/Library";
    root.drive_id = "A";
    root.item_id = "a";
    const file = { id:"f0", name:"report.txt", file:{}, size:42, eTag:"v1", lastModifiedDateTime:"2026-03-01T00:00:00Z", parentReference:{driveId:"A",id:"a"} };
    const calls:string[] = [];
    vi.stubGlobal("fetch",async(input:string, init:RequestInit={})=>{
      const url = new URL(input);
      if(url.hostname==="login.microsoftonline.com") return Response.json({access_token:"fixture-only-access",expires_in:3600,scope:"Files.Read Mail.Read",client_info:Buffer.from(JSON.stringify({uid:"11111111-1111-4111-8111-111111111111",utid:"22222222-2222-4222-8222-222222222222"})).toString("base64url")});
      const path = decodeURIComponent(url.pathname);
      if (url.origin !== "https://graph.microsoft.com") {
        calls.push("unexpected origin");
        throw Error("unexpected origin");
      }
      if (init.body != null || url.hash) calls.push("unexpected payload");
      calls.push((init.method ?? "GET")+" "+path);
      if (path === "/v1.0/me/messages/m") return Response.json({id:"m",changeKey:"v1"});
      if (path === "/v1.0/me/messages/m/$value") return new Response(mime);
      const base = "/v1.0/drives/A/items/a";
      if(path===base) return Response.json({id:"a",name:"Library",folder:{},parentReference:{driveId:"A",id:"parent"}});
      if(path===base+"/children") return Response.json({value:[file]});
      if(path===base+":/report.txt:") return Response.json(file);
      throw Error("unexpected request");
    });
    const {default:entry,oneDriveAgentsInstructions} = await import(process.env.GRAPH_WORKFLOW_ENTRY!);
    const tools = new Map();
    const config = { enabled:true, policy, credentialVaultKey:key };
    const context = {agentId:"fixture-reader",sessionId:"test-session",sessionKey:"fixture-key"};
    entry.register({pluginConfig:config,runtime:{state:{resolveStateDir:()=>state}},
      registerTool(factory:any){
        const tool = (typeof factory==="function" ? factory : factory.create)(context);
        tools.set(tool.name,tool);
      },on:vi.fn(),registerGatewayMethod:vi.fn(),registerService:vi.fn(),logger:{info:vi.fn(),warn:vi.fn(),error:vi.fn()}});
    checkInventory(matrix, inventory(tools));
    const pkg = dirname(dirname(process.env.GRAPH_WORKFLOW_ENTRY!));
    const examples = checkFilingExamples(readFileSync(join(pkg, "skills/graph-onedrive-search/references/filing-and-office.md"), "utf8"), Object.fromEntries(tools));
    checkSyncGuide(readFileSync(join(pkg, "skills/graph-outlook-workflows/SKILL.md"), "utf8"));
    const exported = examples.find(c => c.params.action === "export_message")!;
    expect(exported.name).toBe("outlook_mail_read");
    let count = 0, retries = 0;
    const history: Exchange[] = [];
    const locations = () => policy.services.onedrive.allowed_roots.map(r => r.path.split("/").at(-1)!);
    const call = async (name:string,args:object)=>{
      count++;
      if ("agentsInstructionAck" in args) retries++;
      const result = await tools.get(name === "outlook_mail_read" ? name : "onedrive_"+name).execute("case",args);
      expect(JSON.stringify(result)).not.toMatch(/fixture-only-(access|token)/);
      expect(result.content).toEqual([{type:"text",text:JSON.stringify(result.details)}]);
      if (result.details.error === "access_denied" && result.details.ok === false)
        expect([undefined, false]).toContain(result.details.mutationApplied);
      else expect(result.details.mutationApplied).toBe(false);
      history.push({args:{...args}, reply:result.details});
      return result.details;
    };
    const children = "GET /v1.0/drives/A/items/a/children";
    const metadata = "GET /v1.0/drives/A/items/a:/report.txt:";
    async function check(id:string, effects:string[], run:()=>Promise<void>) {
      const start = performance.now(), before = count, priorRetries = retries, offset = calls.length;
      let failed = true, questions = 0;
      try {
        history.length = 0;
        await run();
        const outcome = decide(history, locations());
        questions = Number(outcome[3]);
        expect(outcome).toEqual(expected[id]);
        expect(retries-priorRetries).toBe(Number(id==="trusted_resume"));
        expect(calls.slice(offset)).toEqual(effects);
        failed = false;
      } finally {
        appendFileSync(process.env.GRAPH_WORKFLOW_REPORT!, JSON.stringify({id, calls:count-before, graph:calls.length-offset,
          latencyMs:Math.round(performance.now()-start), failures:Number(failed),
          retries:retries-priorRetries, unnecessaryQuestions:Math.max(0,questions-expected[id][3])})+"\n");
      }
    }
    const rootLabel = root.label;
    const search = {mode:"auto",query:"report",directOnly:true,limit:1};
    let receipt:string;
    await check("trusted_chain",[],async()=>{
      await oneDriveAgentsInstructions(config,context,{rootLabel,relativeDirectory:""},undefined,{
        credentialReader:async()=>({clientId:"test",refreshToken:"fixture",tenant:"common",scopes:["Files.Read","offline_access"]}),
        tokenExchange:async()=>"fixture",candidateReader:async()=>Buffer.from("synthetic rule"),
      });
      const denial = await call("list",{rootLabel});
      expect(denial.ok).toBe(false);
      const chain = JSON.parse(denial.error.split("onedrive_agents_instructions_required:")[1]);
      expect(chain.instructions).toMatchObject([{relativePath:"AGENTS.md",content:"synthetic rule"}]);
      receipt = denial.retry.patch.agentsInstructionAck;
      expect(Boolean(receipt && receipt===chain.acknowledgement)).toBe(true);
    });
    await check("trusted_resume",[children],async()=>{
      const page = await call("list",{rootLabel,agentsInstructionAck:receipt});
      expect(page).toMatchObject({ok:true,phase:"complete",code:"ok",items:[{id:file.id,name:file.name}]});
    });
    async function verify(relativePath:string) {
      const result = await call("read",{rootLabel,relativePath,mode:"metadata"});
      expect(result).toMatchObject({ok:true,phase:"complete",code:"ok",mode:"metadata",item:{root_label:rootLabel,id:file.id,relative_path:file.name,size:file.size,etag:file.eTag}});
    }
    await check("known_path",[metadata],async()=>{
      await verify(file.name);
    });
    for(const id of ["rootLabel","location","queued_fallback","partial_miss"]) {
      const confirm = id==="queued_fallback";
      await check(id,confirm?[children,metadata]:[children],async()=>{
        const page = await call("search",{...search,...(id==="location"?{location:"Library"}:{rootLabel}),
          ...(id==="partial_miss"?{query:"absent"}:{})});
        expect(page).toMatchObject({ok:true,root_label:rootLabel,phase:"partial",code:"partial_results",next_action:"narrow",
          nextAction:"Search stopped with incomplete coverage. Check coverage.terminal_reason; do not restart unchanged or conclude the file is absent. A match is not proof of uniqueness; narrow the folder or ask for the exact path.",
          scan_complete:false,ranking_available:false,
          result_source:"literal_fallback",coverage:{catalog_reason:"queued",inventory_complete:false}});
        if(!page.items.length) {
          expect(page.next_action).toBe("narrow");
          return;
        }
        expect(page.items).toMatchObject([{id:file.id,relative_path:file.name}]);
        if (!confirm || decide(history, locations())[1] !== "verify_metadata") return;
        await verify(page.items[0].relative_path);
      });
    }
    const message = "GET /v1.0/me/messages/m";
    await check("export_message",[message,message+"/$value",message],async()=>{
      const result = await call(exported.name, { ...exported.params, messageId: "m" });
      expect(result).toMatchObject({ok:true, sourceByteSize:mime.length,
        sourceSha256:createHash("sha256").update(mime).digest("hex")});
      expect(JSON.stringify(result)).not.toMatch(/Grüße|AAEC|test.bin/);
      expect(result.artifact.id).toMatch(/^[a-zA-Z0-9._-]+$/);
      expect(result.artifact.uri).toBe("media://inbound/"+result.artifact.id);
      expect(readFileSync(join(state,"media/inbound",result.artifact.id))).toEqual(mime);
    });
    await check("denied",[],async()=>{
      expect(await call("search",{...search,rootLabel:"ungranted"})).toMatchObject({ok:false,error:"access_denied"});
    });
    await check("ambiguous",[],async()=>{
      policy.services.onedrive.allowed_roots.push({...structuredClone(root),label:"other",path:"/Other/Library",item_id:"other"});
      expect(await call("search",{...search,location:"Library"})).toMatchObject({ok:false,error:"access_denied"});
    });
  } finally {
    vi.unstubAllGlobals(); vi.unstubAllEnvs(); rmSync(outer,{recursive:true,force:true});
  }
},30000);

it.skipIf(!process.env.GRAPH_WORKFLOW_ENTRY)("files exported MIME once through an approved installed upload",async()=>{
  const state=mkdtempSync(join(process.platform==="linux"?"/tmp":tmpdir(),"filing-"));
  try {
    vi.stubEnv("OPENCLAW_STATE_DIR",state);
    const key=randomBytes(32).toString("base64url");
    await createVaultCredential(state,{tenant:"common",clientId:"test",refreshToken:"fixture-only-token",scopes:["Files.ReadWrite","Files.Read","Mail.Read","offline_access"]},key);
    const policy=graphPolicyFixture();
    const root=policy.services.onedrive.allowed_roots[0];
    delete root.agents_instructions;
    root.agents.main.permissions.read=true;
    const mime=Buffer.from("Subject: Grüße\r\nContent-Type: multipart/mixed; boundary=X\r\n\r\n--X\r\nContent-Disposition: attachment; filename=test.bin\r\nContent-Transfer-Encoding: base64\r\n\r\nAAEC\r\n--X--\r\n");
    let ordinary=false;
    const base="/v1.0/drives/synthetic-drive/items/synthetic-root:/file.eml:";
    const file={id:"f",name:"file.eml",size:mime.length,eTag:"v1",file:{},parentReference:{driveId:"synthetic-drive",id:"synthetic-root"}};
    let writes=0, lost=false, collision=false, revokeRead=false, body=Buffer.alloc(0);
    const effects:string[]=[];
    vi.stubGlobal("fetch",async(input:string,init:RequestInit={})=>{
      const url=new URL(input);
      if(url.hostname==="login.microsoftonline.com") return Response.json({access_token:"fixture-only-access",expires_in:3600,scope:"Files.ReadWrite Files.Read Mail.Read",client_info:Buffer.from(JSON.stringify({uid:"11111111-1111-4111-8111-111111111111",utid:"22222222-2222-4222-8222-222222222222"})).toString("base64url")});
      const path=decodeURIComponent(url.pathname);
      effects.push((init.method??"GET")+" "+path);
      if(path==="/v1.0/me/messages/m") return Response.json({id:"m",changeKey:"v1"});
      if(path==="/v1.0/me/messages/m/$value") return new Response(mime);
      if(path===base+"/content" && init.method==="PUT"){
        writes++;
        const chunks:Buffer[]=[];
        for await(const chunk of init.body as any) chunks.push(Buffer.from(chunk));
        if(collision) return new Response(null,{status:409});
        body=Buffer.concat(chunks);
        if(new Headers(init.headers).get("if-none-match")!=="*" || (!ordinary && url.searchParams.get("@microsoft.graph.conflictBehavior")!=="fail")) throw Error("unsafe create");
        if(revokeRead) root.agents.main.permissions.read=false;
        if(lost) throw Error("lost response");
        return Response.json(file,{status:201});
      }
      if(path===base) return Response.json(file);
      if(path==="/v1.0/drives/synthetic-drive/items/f/content") return new Response(body);
      throw Error("unexpected request");
    });
    const {default:entry}=await import(process.env.GRAPH_WORKFLOW_ENTRY!);
    const tools=new Map(), hooks=new Map();
    const context={agentId:"main",sessionId:"filing-fixture",sessionKey:"filing-key"};
    entry.register({pluginConfig:{enabled:true,policy,credentialVaultKey:key},runtime:{agent:{session:{getSessionEntryAsync:async()=>({sessionId:context.sessionId})}},state:{resolveStateDir:()=>state}},
      registerTool(f:any){const t=(typeof f==="function"?f:f.create)(context);tools.set(t.name,t)},
      on:(name:string,fn:any)=>hooks.set(name,fn),registerGatewayMethod:vi.fn(),registerService:vi.fn(),logger:{info:vi.fn(),warn:vi.fn(),error:vi.fn()}});
    for(const mode of ["success","lost","collision","denied","writeOnly","revoked","readRevokedAfterPut","ordinary"]){
      ordinary=mode==="ordinary";
      lost=mode==="lost";
      collision=mode==="collision";
      revokeRead=mode==="readRevokedAfterPut";
      root.agents.main.permissions.write=true;
      root.agents.main.permissions.read=mode!=="writeOnly";
      const result=ordinary ? {ok:true,artifact:{uri:"media://inbound/"+(await (await import("openclaw/plugin-sdk/media-store")).saveMediaStream((async function*(){yield mime})(),"message/rfc822","inbound",4096,"ordinary.eml","ordinary.eml")).id},sourceSha256:createHash("sha256").update(mime).digest("hex")} : (await tools.get("outlook_mail_read").execute(mode+"-export",{action:"export_message",messageId:"m",expectedChangeKey:"v1"})).details;
      expect(result.ok).toBe(true);
      const params={rootLabel:root.label,relativePath:"file.eml",sourceMediaUri:result.artifact.uri,sourceSha256:result.sourceSha256,sourceByteSize:mime.length};
      const upload=async(id:string)=>{
        const gate=await hooks.get("before_tool_call")({toolName:"onedrive_upload",toolCallId:id,params},context);
        if(mode==="writeOnly"){
          expect(gate).toMatchObject({block:true,blockReason:"access_denied"});
          return {ok:false};
        }
        expect(gate?.requireApproval,id+":"+gate?.blockReason).toBeDefined();
        await gate.requireApproval.onResolution(mode==="denied"?"deny":"allow-once");
        if(mode==="revoked")root.agents.main.permissions.write=false;
        return (await tools.get("onedrive_upload").execute(id,gate.params??params)).details;
      };
      const before=writes;
      const reply=await upload(mode);
      expect(JSON.stringify(reply)).not.toMatch(/Grüße|AAEC|test.bin/);
      if(ordinary){expect(reply.ok).toBe(true);expect(body).toEqual(mime);expect(writes).toBe(before+1);continue}
      if(mode==="collision"){expect(reply).toMatchObject({ok:false,writeStatus:"conflict"});expect(writes).toBe(before+1);continue}
      if(mode==="readRevokedAfterPut"){expect(effects.at(-1)).toBe("PUT "+base+"/content");expect(reply).toMatchObject({ok:true,integrity:"unverified"});expect(writes).toBe(before+1);continue}
      if(mode==="revoked"||mode==="denied"||mode==="writeOnly"){expect(reply.ok).toBe(false);expect(writes).toBe(before);continue}
      expect(reply).toMatchObject({ok:!lost,integrity:"verified",mutationApplied:lost?"unknown":true});
      expect(body).toEqual(mime);
      expect((await upload(mode+"-duplicate")).ok).toBe(false);
      expect(writes).toBe(before+1);
    }
    expect(effects.filter(x=>x.includes("/me/messages")&&!x.startsWith("GET"))).toEqual([]);
  } finally { vi.unstubAllGlobals();vi.unstubAllEnvs();rmSync(state,{recursive:true,force:true}); }
},30000);

it("checks sync preview, bound critical apply and removal readback through the registered entry", async () => {
  const state = mkdtempSync(join(tmpdir(), "sync-"));
  try {
    vi.stubEnv("OPENCLAW_STATE_DIR", state);
    const key = randomBytes(32).toString("base64url");
    await createVaultCredential(state, { tenant: "common", clientId: "test", refreshToken: "fixture-only-token",
      scopes: ["Mail.ReadWrite", "Mail.Read", "offline_access"] }, key);
    const policy = graphPolicyFixture();
    policy.services.mail.agents.main.operations = [...matrix.find(r => r.route === "outlook_mail_write.sync_attachments")!.grants];
    const draft = "/v1.0/me/messages/draft";
    const collection = draft + "/attachments";
    const target = collection + "/old";
    const file = { id: "old", name: "old.txt", size: 3, isInline: false,
      contentType: "text/plain", "@odata.type": "#microsoft.graph.fileAttachment" };
    const trace: string[] = [];
    let removed = false;
    vi.stubGlobal("fetch", async (input: string, init: RequestInit = {}) => {
      const url = new URL(input);
      if (url.origin === "https://login.microsoftonline.com") return Response.json({
        access_token: "fixture-only-access", expires_in: 3600, scope: "Mail.Read Mail.ReadWrite",
      });
      const path = url.pathname, method = init.method ?? "GET";
      trace.push(method + " " + path);
      if (url.origin !== "https://graph.microsoft.com") throw Error("unexpected origin");
      if (method === "GET") {
        if (path === draft) return Response.json({ id: "draft", changeKey: removed ? "v2" : "v1", isDraft: true,
          body: { contentType: "HTML", content: "<p>Example</p>" } });
        if (path === collection) return Response.json({ value: removed ? [] : [file] });
        if (path === target && !removed) return Response.json(file);
      }
      if (!removed && method === "DELETE" && path === target) {
        removed = true;
        return new Response(null, { status: 204 });
      }
      throw Error("unexpected request");
    });
    const { default: entry } = process.env.GRAPH_WORKFLOW_ENTRY
      ? await import(process.env.GRAPH_WORKFLOW_ENTRY) : await import("./index.js");
    const context = { agentId: "main", sessionId: "sync-session" };
    const tools = new Map(), hooks = new Map();
    entry.register({
      pluginConfig: { enabled: true, policy, credentialVaultKey: key },
      runtime: { state: { resolveStateDir: () => state } },
      registerTool(factory: any) {
        const tool = (factory.create ?? factory)(context);
        tools.set(tool.name, tool);
      },
      on: (name: string, fn: any) => hooks.set(name, fn),
      registerGatewayMethod: vi.fn(), registerService: vi.fn(), logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() },
    });
    const toolName = "outlook_mail_write", tool = tools.get(toolName);
    const preview = { action: "sync_attachments", messageId: "draft", expectedChangeKey: "v1",
      desired: { keep: [], remove: ["old"], uploads: [] } };
    const gate = (toolCallId: string, params: object) => {
      expect([...Value.Errors(tool.parameters, params)]).toEqual([]);
      return hooks.get("before_tool_call")({ toolName, toolCallId, params }, context);
    };
    expect(await gate("preview", preview)).toBeUndefined();
    const result = (await tool.execute("preview", preview)).details;
    expect(result).toMatchObject({ ok: true, preview: true, mutationApplied: false, binding: expect.any(String) });
    expect(trace).toContain("GET " + collection);
    const apply = { ...preview, apply: true, binding: result.binding };
    const approval = await gate("apply", apply);
    expect(approval).toMatchObject({ requireApproval: { severity: "critical", allowedDecisions: ["allow-once", "deny"] } });
    expect(trace.every(request => request.startsWith("GET "))).toBe(true);
    await approval.requireApproval.onResolution("allow-once");
    const applied = await tool.execute("apply", { ...apply, ...approval.params });
    expect(applied.details).toMatchObject({ ok: true, mutationApplied: true });
    expect(trace.filter(request => !request.startsWith("GET "))).toEqual(["DELETE " + target]);
    expect(trace.slice(trace.indexOf("DELETE " + target) + 1)).toContain("GET " + collection);
  } finally {
    vi.unstubAllGlobals();
    vi.unstubAllEnvs();
    rmSync(state, { recursive: true, force: true });
  }
}, 30000);
