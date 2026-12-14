import { performance } from "node:perf_hooks";
import { spawn } from "node:child_process";
import { fileURLToPath } from "node:url";

const frame = 512 * 1024;
const script = fileURLToPath(new URL("./excel-pilot-bridge.py", import.meta.url));

export function check(value: unknown): asserts value {
  if (!value) throw new Error("Invalid pilot exchange");
}

export function bytes(value: unknown) {
  check(typeof value === "string");
  const data = Buffer.from(value, "base64");
  check(data.length && data.toString("base64") === value);
  return data;
}

export function remainingMs(deadline: number) {
  const remaining = deadline - performance.now();
  if (remaining <= 0) throw new Error("Pilot deadline");
  return remaining;
}

export async function bounded<T>(task: (deadline: number) => Promise<T>, ms: number,
  outer = Infinity): Promise<T> {
  const deadline = Math.min(outer, performance.now() + ms);
  let timer: NodeJS.Timeout | undefined;
  try {
    const delay = Math.ceil(remainingMs(deadline));
    const timeout = new Promise<never>((_, reject) => {
      timer = setTimeout(() => reject(new Error("Pilot deadline")), delay);
    });
    remainingMs(deadline);
    const result = await Promise.race([task(deadline), timeout]);
    // A synchronous callback can settle before overdue timers run.
    remainingMs(deadline);
    return result;
  } finally {
    clearTimeout(timer);
  }
}

// One outstanding request. No shell, inherited environment, stderr forwarding or line reader
// with an unbounded internal buffer. Python enforces the same per-session limits.
export function openBridge() {
  const child = spawn("/usr/bin/python3", ["-I", "-S", "-B", script], {
    env: { PATH: "/usr/bin:/bin" }, stdio: ["pipe", "pipe", "ignore"],
  });
  const closed = new Promise<number | null>(resolve => child.once("close", resolve));
  let seq = 0, remaining = 0, budget = 0;
  let failed = false;
  let pending: { resolve: (line: Buffer) => void; reject: (error: Error) => void } | undefined;
  let chunks: Buffer[] = [];
  let size = 0;
  const fail = () => {
    failed = true;
    pending?.reject(new Error("Pilot bridge interrupted"));
    pending = undefined;
    child.kill("SIGKILL");
  };
  child.on("error", fail);
  child.stdin.on("error", fail);
  child.stdout.on("error", fail);
  child.stdout.on("end", () => { if (pending) fail(); });
  child.stdout.on("data", (chunk: Buffer) => {
    const lf = chunk.indexOf(10);
    size += chunk.length;
    if (!pending || size > frame || (lf !== -1 && lf !== chunk.length - 1)) return fail();
    chunks.push(chunk);
    if (lf !== -1) {
      pending.resolve(Buffer.concat(chunks));
      pending = undefined;
      chunks = [];
      size = 0;
    }
  });

  let journal: Buffer[] = [];
  return {
    // Setup can fail before the next start request resets the wire budget.
    clearJournal() { check(!pending); journal = []; },
    journal: () => Buffer.concat(journal),
    async request(op: string, args: Record<string, unknown> = {}, deadline = Infinity) {
      try {
        check(!failed && !pending && !child.stdout.readableEnded);
        if (op === "start" || op === "init") {
          journal = [];
          remaining = 1024;
          budget = 16 * 1024 * 1024;
        }
        const raw = Buffer.from(JSON.stringify({ ...args, op, seq }) + "\n");
        check(remaining-- > 0 && raw.length <= frame && (budget -= raw.length) >= 0);
        const line = await bounded(() => new Promise<Buffer>((resolve, reject) => {
          journal.push(raw);
          pending = { resolve, reject };
          child.stdin.write(raw);
        }), 5000, deadline);
        check((budget -= line.length) >= 0);
        journal.push(line);
        const reply: Record<string, unknown> = JSON.parse(new TextDecoder("utf8", { fatal: true }).decode(line));
        check(reply.seq === seq++);
        return reply;
      } catch {
        fail();
        throw new Error("Pilot exchange failed");
      }
    },
    async verifyExit(code: number) {
      child.stdin.end();
      check(await bounded(() => closed, 5000) === code && !failed);
    },
    async dispose() {
      if (child.exitCode === null && !child.signalCode) fail();
      await bounded(() => closed, 5000);
    },
  };
}
