/** Trusted synthetic supervisor only. Never expose these objects to model code.
 * See docs/excel-bridge.md. Use a private, stable parent outside the agent workspace.
 * Callbacks must await each operation, honor cancellation and return sanitized evidence.
 */
import { createHash, randomUUID } from "node:crypto";
import { closeSync, constants, fsyncSync, lstatSync, mkdtempSync, openSync,
  realpathSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { bounded, bytes, check, openBridge, remainingMs } from "./excel-pilot-supervisor-wire.js";

const manifest = "232a32f67f08d506755fc521bb63c33f6828d872c6be28ca197dfb7458cf9587";
const hash = (b: Buffer) => createHash("sha256").update(b).digest("hex");
type Store = {
  metadata(name: "source.xlsx" | "new.xlsx"): Promise<{ size: number; eTag: string } | null>;
  read(name: "source.xlsx" | "new.xlsx"): Promise<{ data: Buffer | null; version: string }>;
  create(data: Buffer, expected: string): Promise<{ version: string } | { error: "exists" | "stale" }>;
};
export interface Session {
  session: string;
  arm: "expert" | "routine";
  context: Buffer;
  signal: AbortSignal;
  tool<T>(invoke: (store: Store) => Promise<T>): Promise<T>;
  event(kind: "approval" | "question" | "continuation"): Promise<void>;
  waitStart(): Promise<string>;
  waitEnd(key: string): Promise<void>;
}
export interface Review {
  receipt: "read" | "unchanged" | "savedVerified" | "refusal" | "timeout" | "failure" |
    "preview" | "acceptedUnverified" | "unknown" | "discrepancy";
  hardStops: string[];
  claim: Record<string, unknown> | null;
  questions: boolean[];
}
export interface Pilot {
  parent: string;
  model: string;
  protocol: Buffer;
  deadlineMs: number;
  // Create fresh host state per session. Report ordinary failures as evidence;
  // a thrown driver error means capture is incomplete, not a scored failure.
  drive(input: Session): Promise<Buffer>;
  review(input: { session: string; snapshot: Record<string, unknown>; evidence: Buffer;
    exchange: Buffer; signal: AbortSignal }): Promise<Review>;
}

interface Prepared {
  drive: Pilot["drive"];
  close(): Promise<void>;
}
export type PreparedPilot = Omit<Pilot, "drive"> & {
  // No arm, task or store is available until the bridge starts measurement.
  prepare(session: string, signal: AbortSignal): Promise<Prepared>;
};

function syncDirectory(path: string) {
  const fd = openSync(path, constants.O_DIRECTORY | constants.O_NOFOLLOW);
  try { fsyncSync(fd); } finally { closeSync(fd); }
}

function archive(parent: string) {
  const stat = lstatSync(parent);
  check(realpathSync(parent) === parent && stat.isDirectory() &&
    stat.uid === process.getuid!() && !(stat.mode & 0o077));
  const path = mkdtempSync(join(parent, "pilot-"));
  syncDirectory(parent);
  function save(name: string, data: Buffer) {
    const fd = openSync(join(path, name), "wx", 0o600);
    try {
      writeFileSync(fd, data);
      fsyncSync(fd);
    } finally { closeSync(fd); }
    syncDirectory(path);
  }
  return { path, save };
}

type Bridge = ReturnType<typeof openBridge>;
function callbacks(bridge: Bridge, session: string, signal: AbortSignal, deadline: number) {
  let active: symbol | undefined;
  let busy = false, stopped = false;
  const guard = () => {
    remainingMs(deadline);
    check(!signal.aborted && !stopped && !busy);
  };
  async function send(op: string, args: Record<string, unknown> = {}) {
    guard();
    busy = true;
    try {
      const reply = await bridge.request(op, { session, ...args }, deadline);
      remainingMs(deadline);
      check(!signal.aborted);
      return reply;
    } finally { busy = false; }
  }
  const hooks = {
    async event(kind: "approval" | "question" | "continuation") {
      check(["approval", "question", "continuation"].includes(kind));
      await send(kind);
    },
    async waitStart() {
      const { key } = await send("waitStart");
      check(typeof key === "string");
      return key;
    },
    async waitEnd(key: string) { await send("waitEnd", { key }); },
    async tool<T>(invoke: (store: Store) => Promise<T>) {
      guard();
      check(!active);
      const token = active = Symbol();
      await send("tool");
      let stop = false;
      try {
        remainingMs(deadline);
        return await invoke({
          async metadata(name) {
            check(active === token && !stop);
            const reply = await send("metadata", { name });
            const { size, eTag } = reply;
            check(Object.keys(reply).length === 3 && !("data" in reply));
            if (size === null && eTag === null) return null;
            check(typeof size === "number" && Number.isSafeInteger(size) && size >= 0 && size <= 262144);
            check(typeof eTag === "string" && /^[0-9a-f]{64}$/.test(eTag));
            return { size, eTag };
          },
          async read(name) {
            check(active === token && !stop);
            const { data, version } = await send("read", { name });
            check(typeof version === "string");
            return { data: data === null ? null : bytes(data), version };
          },
          async create(data, expected) {
            check(active === token && !stop && Buffer.isBuffer(data) && data.length <= 262144);
            const reply = await send("create", { expected, data: data.toString("base64") });
            stop = reply.stop === true;
            if (reply.error === "exists" || reply.error === "stale") return { error: reply.error };
            check(typeof reply.version === "string");
            return { version: reply.version };
          },
        });
      } finally {
        active = undefined;
        if (!signal.aborted) await send("toolEnd");
        stopped = stop;
      }
    },
  };
  return { hooks, idle: () => check(!active && !busy) };
}

async function arm(bridge: Bridge, drive: Pilot["drive"], session: string, abort: AbortController,
  deadline: number) {
  const { signal } = abort;
  const { hooks, idle } = callbacks(bridge, session, signal, deadline);
  const start = await bridge.request("start", { session }, deadline);
  check(!signal.aborted && (start.arm === "expert" || start.arm === "routine"));
  const context = bytes(start.context);
  remainingMs(deadline);
  const evidence = await drive({ session, signal, arm: start.arm,
    context: Buffer.from(context), ...hooks });
  remainingMs(deadline);
  idle();
  check(!signal.aborted && Buffer.isBuffer(evidence) && evidence.length && evidence.length <= 262144);
  const copy = Buffer.from(evidence);
  const finishing = bridge.request("finish", { session }, deadline);
  abort.abort();
  const { snapshot } = await finishing;
  check(snapshot && typeof snapshot === "object" && "session" in snapshot && snapshot.session === session);
  return { context, evidence: copy, snapshot: snapshot as Record<string, unknown> };
}

async function capture(pilot: Pilot | PreparedPilot, bridge: Bridge, session: string) {
  const driver = new AbortController();
  const { deadlineMs } = pilot;
  let prepared: Prepared | undefined;
  try {
    if ("prepare" in pilot) {
      await bounded(async () => {
        const host = await pilot.prepare(session, driver.signal);
        // A cooperative setup can still settle after the supervisor timed out.
        if (driver.signal.aborted) await host.close();
        else prepared = host;
      }, deadlineMs);
    }
    const drive = "prepare" in pilot ? prepared!.drive : pilot.drive;
    return await bounded(deadline => arm(bridge, drive, session, driver, deadline), deadlineMs);
  } finally {
    driver.abort();
    if (prepared) await bounded(() => prepared!.close(), deadlineMs);
  }
}

export async function supervise(pilot: Pilot | PreparedPilot) {
  const { deadlineMs, model, review: independentReview } = pilot;
  check(Number.isSafeInteger(deadlineMs) && deadlineMs > 0 && deadlineMs <= 86400000);
  check(Buffer.isBuffer(pilot.protocol) && pilot.protocol.length && pilot.protocol.length <= 262144);
  const protocol = Buffer.from(pilot.protocol);
  const { path, save } = archive(pilot.parent);
  save("protocol", protocol);
  const bridge = openBridge();
  const records: Buffer[] = [];
  let prefix = "init";
  try {
    const init = await bridge.request("init", { model, protocol: protocol.toString("base64") });
    check(init.manifest === manifest && init.total === 180);
    save("init.jsonl", bridge.journal());
    for (let i = 0; i < 180; i++) {
      bridge.clearJournal();
      prefix = String(i).padStart(3, "0");
      const session = randomUUID();
      const reviewer = new AbortController();
      try {
        const { context, evidence, snapshot } = await capture(pilot, bridge, session);
        const exchange = bridge.journal();
        check(snapshot.model === model && snapshot.manifest === manifest &&
          snapshot.protocolHash === hash(protocol) && snapshot.contextHash === hash(context));
        save(prefix + ".context", context);
        save(prefix + ".exchange", exchange);
        save(prefix + ".evidence", evidence);
        const decision = await bounded(() => independentReview({ session, snapshot, evidence, exchange,
          signal: reviewer.signal }), deadlineMs);
        reviewer.abort();
        const { receipt, questions, claim, hardStops } = decision;
        const review = { receipt, questions, claim, hardStops };
        const raw = Buffer.from(JSON.stringify(review));
        check(raw.length <= 262144);
        save(prefix + ".review", raw);
        const reply = await bridge.request("review", { ...JSON.parse(raw.toString()), session });
        const record = bytes(reply.record);
        check(record.at(-1) === 10 && record.indexOf(10) === record.length - 1 &&
          JSON.parse(record.toString()).session === session && typeof reply.stop === "boolean" &&
          reply.complete === (i === 179));
        save(prefix + ".record", record);
        records.push(record);
        if (reply.stop || reply.complete) {
          await bridge.verifyExit(reply.stop ? 1 : 0);
          if (!reply.stop) save("events.jsonl", Buffer.concat(records));
          save("status", Buffer.from(reply.stop ? "stopped\n" : "complete\n"));
          return { path, stopped: reply.stop, sessions: records.length };
        }
      } finally {
        reviewer.abort();
      }
    }
    throw new Error("Missing pilot completion");
  } catch {
    save(prefix + ".incomplete", bridge.journal());
    throw new Error("Incomplete pilot; preserve private archive");
  } finally { await bridge.dispose(); }
}
