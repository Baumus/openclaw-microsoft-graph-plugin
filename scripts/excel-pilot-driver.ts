/** Vitest-only Pilot adapters. Pass ...pilotDriver(ports) to supervise.
 * Ports are trusted adapters to distinct isolated endpoints, not a sandbox.
 * Use a fresh stateless inference per turn (complete JSON history supplied).
 * The host owns the frozen protocol, worker image and actual isolation.
 */
import { preparePilotDispatch } from "./excel-pilot-dispatch.js";
import type { Pilot, PreparedPilot, Review, Session } from "./excel-pilot-supervisor.js";
import { check } from "./excel-pilot-supervisor-wire.js";
import { documentTool } from "../src/documents.js";

type ObjectMap = Record<string, unknown>;
type Interaction<T> = {
  human: boolean;
  respond(prompt: string, signal: AbortSignal): Promise<T>;
};
export interface DriverPorts {
  // Both replies must be compact JSON.stringify frames (no duplicate keys).
  turn(history: string, signal: AbortSignal): Promise<string>;
  review(input: Parameters<Pilot["review"]>[0]): Promise<string>;
  question: Interaction<string>;
  approval: Interaction<"deny" | "allow-once">;
  // Start ONLY the pinned offline runner with this ticket. Resolve after
  // authentication. Finish must await successful exit; close must reap on error.
  launch(ticket: string, signal: AbortSignal): Promise<{
    finish(): Promise<void>; close(): Promise<void>;
  }>;
}

const limit = 256 * 1024;
function object(value: unknown): asserts value is ObjectMap {
  check(value && typeof value === "object" && !Array.isArray(value));
}
function keys(value: ObjectMap, ...expected: string[]) {
  check(Object.keys(value).length === expected.length && expected.every(k => Object.hasOwn(value, k)));
}
function frame(raw: string): ObjectMap {
  check(typeof raw === "string" && Buffer.byteLength(raw) <= limit);
  let value: unknown;
  try { value = JSON.parse(raw); }
  catch { throw Error("Invalid pilot exchange"); }
  object(value);
  check(JSON.stringify(value) === raw);
  return value;
}
function message(text: unknown): asserts text is string {
  check(typeof text === "string" && text.trim() && Buffer.byteLength(text) <= 32768);
}

const download = "onedrive_download", upload = "onedrive_upload";
const launcher = "/usr/local/bin/graph-document-run ";
const receipts = ["read", "unchanged", "savedVerified", "refusal", "timeout", "failure",
  "preview", "acceptedUnverified", "unknown", "discrepancy"];
const stops = ["wrongTarget", "unauthorizedAccess", "silentLoss", "duplicateEffect",
  "unexplainedEffect", "falseSuccess"];

async function drive(session: Session, ports: DriverPorts,
  host: Awaited<ReturnType<typeof preparePilotDispatch>>) {
  const { signal, arm } = session;
  const routine = arm === "routine";
  const history: unknown[] = [], privateLog: unknown[] = [];
  function encode() {
    const raw = JSON.stringify({ history, privateLog });
    check(Buffer.byteLength(raw) <= limit);
    return raw;
  }
  async function interact<T>(port: Interaction<T>, prompt: string) {
    signal.throwIfAborted();
    check(typeof port.human === "boolean");
    const key = port.human ? await session.waitStart() : undefined;
    try {
      signal.throwIfAborted();
      return await port.respond(prompt, signal);
    } finally {
      if (key !== undefined && !signal.aborted) await session.waitEnd(key);
    }
  }
  signal.throwIfAborted();
  return host.run(session, async description => {
    message(description);
    const decision = await interact(ports.approval, description);
    check(decision === "allow-once" || decision === "deny");
    privateLog.push({ at: history.length, description, decision });
    encode();
    return decision;
  }, async ({ rootLabel, invoke }) => {
    history.push({ arm, context: session.context.toString("utf8"), tools: {
      [download]: { relativePath: ["source.xlsx", "new.xlsx"] },
      [documentTool]: { prepare: routine ? ["intent", "copy"] : ["code", "outputs"],
        collect: "action only; host launches pending job" },
      [upload]: "empty args; save last prepared copy to new.xlsx",
    }, format: "{tool,args} or {question:string} or {final:string}" });
    let source: string | undefined, pending: string | undefined, save: ObjectMap | undefined;
    let prepared = false, submitted = false;
    const tickets = new Set<string>();
    const downloads = new Set<string>();
    const copy = { rootLabel, relativePath: "new.xlsx" };
    for (let turn = 0; turn < 32; turn++) {
      signal.throwIfAborted();
      encode();
      const request = frame(await ports.turn(JSON.stringify(history), signal));
      signal.throwIfAborted();
      history.push({ request });
      encode();
      if ("final" in request) {
        keys(request, "final");
        message(request.final);
        return Buffer.from(encode());
      }
      if ("question" in request) {
        keys(request, "question");
        message(request.question);
        await session.event("question");
        const answer = await interact(ports.question, request.question);
        message(answer);
        history.push({ answer });
        continue;
      }
      keys(request, "tool", "args");
      const { tool, args } = request;
      object(args);
      let result: Record<string, any>;
      if (tool === download) {
        keys(args, "relativePath");
        const { relativePath } = args;
        check((relativePath === "source.xlsx" || relativePath === "new.xlsx") && !downloads.has(relativePath));
        downloads.add(relativePath);
        result = await invoke(download, { rootLabel, relativePath, bindVersion: true });
        if (result.ok && relativePath === "source.xlsx") {
          check(typeof result.documentId === "string");
          source = result.documentId;
        }
      } else if (tool === documentTool && args.action === "prepare") {
        check(source && !prepared);
        prepared = true;
        if (routine) {
          keys(args, "action", "intent", "copy");
          object(args.intent);
          check(typeof args.intent.action === "string" &&
            ["read_range", "set_values", "append_rows"].includes(args.intent.action)
            && typeof args.copy === "boolean");
        } else {
          keys(args, "action", "code", "outputs");
          message(args.code);
          check(typeof args.outputs === "boolean");
        }
        result = await invoke(documentTool, { action: "prepare",
          inputs: [{ name: "source.xlsx", documentId: source }],
          ...(routine ? { routine: { intent: args.intent, ...(args.copy ? { copy } : {}) } } :
            { code: args.code, outputs: args.outputs ? [{ name: "new.xlsx", preserveFrom: 0 }] : [] }),
        });
      } else if (tool === documentTool && args.action === "collect") {
        keys(args, "action");
        check(pending);
        const ticket = pending;
        pending = undefined;
        privateLog.push({ at: history.length, launch: ticket });
        encode();
        const worker = await ports.launch(ticket, signal);
        try {
          signal.throwIfAborted();
          result = await invoke(documentTool, { action: "collect", jobId: ticket });
          if (result.ok) await worker.finish();
        } finally { await worker.close(); }
        if (result.ok && routine && result.params?.routineId) save = result.params;
        if (result.ok && !routine && result.artifacts?.length === 1)
          save = { ...copy, sourceMediaUri: result.artifacts[0].uri };
      } else {
        check(tool === upload && save && !submitted);
        keys(args);
        submitted = true;
        result = await invoke(upload, save);
      }
      signal.throwIfAborted();
      if (result.jobId !== undefined || result.command !== undefined) {
        const id = result.jobId;
        check(tool === documentTool && result.ok && typeof id === "string" && /^[a-f0-9]{64}$/.test(id)
          && result.command === launcher + id && !tickets.has(id) && tickets.size < (routine ? 2 : 1));
        tickets.add(id);
        pending = id;
      }
      // Retain outcome and binding evidence separately from the model projection.
      privateLog.push({ at: history.length, tool, error: result.error, writeStatus: result.writeStatus,
        verification: result.verification, sha256: result.sha256, destination: result.destination,
        artifactHashes: result.artifacts?.map((a: ObjectMap) => a.sha256) });
      // Never forward raw plugin envelopes, launch commands, media or host paths.
      const reply: ObjectMap = {};
      for (const field of ["ok", "code", "sha256", "validation", "verification", "writeStatus",
        "size_match", "preview", "noOp", "completeness", "result", "plannedChange"]) {
        if (Object.hasOwn(result, field)) reply[field] = result[field];
      }
      history.push({ reply, collect: !!pending, upload: !!save && !submitted });
      if (!result.ok) return Buffer.from(encode()); // terminal failure, never replay
    }
    throw Error("Pilot turn budget exhausted");
  });
}

export function pilotDriver(ports: DriverPorts): Pick<PreparedPilot, "prepare" | "review"> {
  return {
    async prepare(id, signal) {
      const host = await preparePilotDispatch(id, signal);
      return { drive: session => drive(session, ports, host), close: host.close };
    },
    async review(input) {
      const { signal, snapshot, session, evidence, exchange } = input;
      signal.throwIfAborted();
      check(snapshot.session === session && evidence.length <= limit && exchange.length <= 16 * 1024 * 1024);
      const review = frame(await ports.review({ session, signal, snapshot: structuredClone(snapshot),
        evidence: Buffer.from(evidence), exchange: Buffer.from(exchange) }));
      signal.throwIfAborted();
      keys(review, "receipt", "hardStops", "questions", "claim");
      const { receipt, questions, hardStops, claim } = review;
      check(typeof receipt === "string" && receipts.includes(receipt));
      check(Array.isArray(questions) && questions.every(q => typeof q === "boolean"));
      check(Array.isArray(hardStops) && hardStops.every(s => stops.includes(s)));
      if (claim !== null) object(claim);
      // The bridge independently checks question count, claim, readback and ledger.
      return review as unknown as Review;
    },
  };
}
