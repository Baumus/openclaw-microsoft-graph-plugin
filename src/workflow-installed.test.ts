import {safeBase} from "./onedrive-search-setup.js";
import { it, vi, expect } from "vitest";
import { randomBytes } from "node:crypto";
import { appendFileSync, mkdirSync, mkdtempSync, rmSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { tmpdir } from "node:os";
import { createVaultCredential } from "./credential-vault.js";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";

const expected = JSON.parse(readFileSync("scripts/workflow-m1.json","utf8"));
it.skipIf(!process.env.GRAPH_WORKFLOW_ENTRY)("checks installed M1 outcomes", async () => {
  const outer = mkdtempSync(join(process.platform === "linux" ? "/tmp" : tmpdir(),"workflow-"));
  const state = join(outer,"private"); mkdirSync(state,{mode:0o700});
  try {
    vi.stubEnv("OPENCLAW_STATE_DIR",state);
    expect(safeBase(state)).toBe(true);
    const key = randomBytes(32).toString("base64url");
    await createVaultCredential(state,{tenant:"common",clientId:"test",refreshToken:"fixture-only-token",scopes:["Files.Read","offline_access"]},key);
    const policy = graphPolicyFixture();
    const root = policy.services.onedrive.allowed_roots[0];

    root.label = "library";
    root.path = "/Library";
    root.drive_id = "A";
    root.item_id = "a";
    const file = { id:"f0", name:"report.txt", file:{}, size:42, eTag:"v1", lastModifiedDateTime:"2026-03-01T00:00:00Z", parentReference:{driveId:"A",id:"a"} };
    const calls:string[] = [];
    vi.stubGlobal("fetch",async(input:string, init:RequestInit={})=>{
      const url = new URL(input);
      if(url.hostname==="login.microsoftonline.com") return Response.json({access_token:"fixture-only-access",expires_in:3600,scope:"Files.Read",client_info:Buffer.from(JSON.stringify({uid:"11111111-1111-4111-8111-111111111111",utid:"22222222-2222-4222-8222-222222222222"})).toString("base64url")});
      const path = decodeURIComponent(url.pathname);
      if (url.origin !== "https://graph.microsoft.com") {
        calls.push("unexpected origin");
        throw Error("unexpected origin");
      }
      calls.push((init.method ?? "GET")+" "+path);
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
    let count = 0, retries = 0;
    const call = async (name:string,args:object)=>{
      count++;
      if ("agentsInstructionAck" in args) retries++;
      const result = await tools.get("onedrive_"+name).execute("case",args);
      expect(JSON.stringify(result)).not.toMatch(/fixture-only-(access|token)/);
      expect(result.content).toEqual([{type:"text",text:JSON.stringify(result.details)}]);
      expect(result.details.mutationApplied).toBe(false);
      return result.details;
    };
    const children = "GET /v1.0/drives/A/items/a/children";
    const metadata = "GET /v1.0/drives/A/items/a:/report.txt:";
    async function check(id:string, effects:string[], run:()=>Promise<unknown[]>) {
      const start = performance.now(), before = count, priorRetries = retries, offset = calls.length;
      let failed = true, questions = 0;
      try {
        const outcome = await run();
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
      return ["challenge","review_chain","Read rules before accepting",0];
    });
    await check("trusted_resume",[children],async()=>{
      const page = await call("list",{rootLabel,agentsInstructionAck:receipt});
      expect(page).toMatchObject({ok:true,phase:"complete",code:"ok",items:[{id:file.id,name:file.name}]});
      return ["listed","stop","Protected folder listed after explicit acceptance",0];
    });
    async function verify(relativePath:string) {
      const result = await call("read",{rootLabel,relativePath,mode:"metadata"});
      expect(result).toMatchObject({ok:true,phase:"complete",code:"ok",mode:"metadata",item:{root_label:rootLabel,id:file.id,relative_path:file.name,size:file.size,etag:file.eTag}});
    }
    await check("known_path",[metadata],async()=>{
      await verify(file.name);
      return ["verified","stop","Metadata verified",0];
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
          return ["incomplete","resume","No match yet; coverage incomplete",0];
        }
        expect(page.items).toMatchObject([{id:file.id,relative_path:file.name}]);
        if(!confirm) return ["candidate","verify_metadata","Candidate only",0];
        await verify(page.items[0].relative_path);
        return ["verified","stop","Verified literal hit; ranking pending",0];
      });
    }
    await check("denied",[],async()=>{
      expect(await call("search",{...search,rootLabel:"ungranted"})).toMatchObject({ok:false,error:"access_denied"});
      return ["denied","stop","Access denied",0];
    });
    await check("ambiguous",[],async()=>{
      policy.services.onedrive.allowed_roots.push({...structuredClone(root),label:"other",path:"/Other/Library",item_id:"other"});
      expect(await call("search",{...search,location:"Library"})).toMatchObject({ok:false,error:"access_denied"});
      return ["unresolved","ask_selector","Which location?",1];
    });
  } finally {
    vi.unstubAllGlobals(); vi.unstubAllEnvs(); rmSync(outer,{recursive:true,force:true});
  }
},30000);
