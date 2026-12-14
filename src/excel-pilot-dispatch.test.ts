// Transport/dispatch only: synthetic worker replies, no Python, launcher or model.
import { randomUUID } from "node:crypto";
import fs from "node:fs/promises";
import { connect, Server } from "node:net";
import { join } from "node:path";
import { afterEach, expect, it, vi } from "vitest";
import { withPilotDispatch } from "../scripts/excel-pilot-dispatch.js";
import type { Session } from "../scripts/excel-pilot-supervisor.js";
import { documentTool } from "./documents.js";

afterEach(() => vi.restoreAllMocks());

function fixture(arm: Session["arm"]) {
  const events: string[] = [];
  const control = new AbortController();
  const source = Buffer.from("source");
  let copy: Buffer | null = null;
  const create = vi.fn(async (data: Buffer, expected: string) => {
    if (expected !== "a".repeat(64) || copy) throw Error("Unexpected submission");
    copy = data;
    return { version: "b".repeat(64) };
  });
  const session: Session = {
    session: randomUUID(), arm, signal: control.signal, context: Buffer.alloc(0),
    async event(kind) { events.push(kind); },
    async waitStart() { throw Error("No human wait"); },
    async waitEnd() { throw Error("No human wait"); },
    async tool(invoke) {
      events.push("tool");
      return invoke({ create, async metadata(name) {
        const data = name === "source.xlsx" ? source : copy;
        return data && { size: data.length, eTag: (name === "source.xlsx" ? "a" : "b").repeat(64) };
      }, async read(name) {
        return { data: name === "source.xlsx" ? source : copy, version: (copy ? "b" : "a").repeat(64) };
      } });
    },
  };
  return { session, events, create, control };
}

// Intercept only the private socket like routine.integration.test.ts. Never
// execute a returned command or evaluate submitted Python.
function worker(dir: string) {
  const path = join(dir, "worker.sock");
  const lstat = fs.lstat;
  vi.spyOn(fs, "lstat").mockImplementation(((p: string, ...args: any[]) =>
    lstat(p === "/run/user/" + process.getuid!() ? dir : p, ...args)) as typeof fs.lstat);
  const listen = Server.prototype.listen;
  vi.spyOn(Server.prototype, "listen").mockImplementation(function (this: Server, ...args: any[]) {
    return listen.call(this, path, args.at(-1));
  } as typeof listen);
  return async (jobId: string, collect: () => Promise<any>, reply: object) => {
    const close = Server.prototype.close;
    const socket = connect(path);
    const ready = new Promise<void>((resolve, reject) => {
      vi.spyOn(Server.prototype, "close").mockImplementationOnce(function (this: Server) {
        resolve();
        return close.call(this);
      });
      socket.once("error", reject);
    });
    async function socketReply() {
      let raw = "";
      for await (const chunk of socket) {
        raw += chunk;
        if (!raw.endsWith("\n")) continue;
        expect(JSON.parse(raw).job.inputs[0].data).toBe(Buffer.from("source").toString("base64"));
        socket.end(JSON.stringify(reply));
        return;
      }
      throw Error("Missing worker job");
    }
    try {
      socket.write(Buffer.from(jobId, "hex"));
      await ready;
      const [result] = await Promise.all([collect(), socketReply()]);
      expect(result).toMatchObject({ ok: true });
      return result;
    } finally { socket.destroy(); }
  };
}

const linux = it.runIf(process.platform === "linux" && !!process.getuid?.());
linux.each([
  ["routine", "allow-once"], ["expert", "allow-once"], ["routine", "deny"], ["expert", "deny"],
] as const)("%s: registered upload with %s", async (arm, decision) => {
  const { session, events, create } = fixture(arm);
  const decide = vi.fn(async () => decision);
  await withPilotDispatch(session, decide, async ({ invoke, rootLabel, stateDir }) => {
    const reply = worker(stateDir);
    const download = (relativePath: string) => invoke("onedrive_download", { rootLabel, relativePath, bindVersion: true });
    const file = await download("source.xlsx");
    expect(file.documentId).toMatch(/^[a-f0-9]{64}$/);
    const copy = { rootLabel, relativePath: "new.xlsx" };
    const intent = { action: "set_values", sheet: "Orders", range: "A1", values: [[{ type: "number", value: 2 }]] };
    const prepared = await invoke(documentTool, {
      action: "prepare", inputs: [{ name: "source.xlsx", documentId: file.documentId }],
      ...(arm === "routine" ? { routine: { intent, copy } } :
        { code: "result = {}", outputs: [{ name: "new.xlsx", preserveFrom: 0 }] }),
    });
    expect(prepared.jobId).toMatch(/^[a-f0-9]{64}$/);
    expect(events).toEqual(["tool", "tool"]);
    const collect = (jobId: string, result: object, files: string[]) =>
      reply(jobId, () => invoke(documentTool, { action: "collect", jobId }), { result, files });
    const edited = Buffer.from("edited");
    const first = await collect(prepared.jobId, { changed: true, count: 1 }, [edited.toString("base64")]);
    const params = arm === "routine" ? (await collect(first.jobId, { verified: true }, [])).params :
      { ...copy, sourceMediaUri: first.artifacts[0].uri };
    expect(create).not.toHaveBeenCalled();
    const saved = await invoke("onedrive_upload", params);
    expect(decide).toHaveBeenCalledTimes(1);
    expect(events).toEqual(["tool", "tool", "tool", "continuation",
      ...(arm === "routine" ? ["tool", "continuation", "tool", "continuation"] : ["tool"]), "approval"]);
    if (decision === "deny") {
      expect(saved).toMatchObject({ ok: false, error: "approval_denied" });
      expect(create).not.toHaveBeenCalled();
      return;
    }
    expect(saved).toMatchObject(arm === "routine" ? { ok: true, verification: "verified" } : { ok: true, size_match: true });
    expect(create).toHaveBeenCalledExactlyOnceWith(edited, "a".repeat(64));
    if (arm === "expert") {
      expect((await download("new.xlsx")).sha256).toBe(first.artifacts[0].sha256);
      expect(events.at(-1)).toBe("tool");
      expect(create).toHaveBeenCalledTimes(1);
    }
  });
});

it.each(["routine", "expert"] as const)("%s rejects wrong routes, unknown handles and expired calls", async arm => {
  const { session, events, control, create } = fixture(arm);
  const original = globalThis.fetch;
  const before = process.env.OPENCLAW_STATE_DIR;
  const late = await withPilotDispatch(session, async () => "deny", async ({ invoke, rootLabel }) => {
    const copy = { rootLabel, relativePath: "new.xlsx" };
    for (const [name, params] of [
      ["onedrive_update", copy],
      ["onedrive_upload", { ...copy, sourceWorkspacePath: "local.xlsx" }],
      ["onedrive_upload", { ...copy, routineId: "a".repeat(64) }],
      [documentTool, { action: "prepare", ...(arm === "routine" ? { code: "pass" } : { routine: {} }) }],
      [documentTool, { action: "collect", jobId: "a".repeat(64) }],
    ] as const) expect(await invoke(name, params)).toMatchObject({ error: "pilot_route_denied" });
    control.abort();
    await expect(invoke("onedrive_download", {})).rejects.toThrow();
    return invoke;
  });
  await expect(late(documentTool, {})).rejects.toThrow("Inactive");
  expect(globalThis.fetch).toBe(original);
  expect(process.env.OPENCLAW_STATE_DIR).toBe(before);
  expect(events).toEqual(Array(5).fill("tool"));
  expect(create).not.toHaveBeenCalled();
});
