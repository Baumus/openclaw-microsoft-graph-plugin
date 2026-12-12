import { DatabaseSync } from "node:sqlite";
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { activateOutlookAssignment } from "./mail-assignment-activation.js";
import { createOutlookAdmissionRegistry } from "./mail-assignment-admission.js";
import { expect, it, vi } from "vitest";
import { createOutlookAssignmentMcpService, createPersistentOutlookAssignmentMcpService } from "./mail-assignment-mcp-service.js";

it("keeps an unconfigured service inert", async () => {
  const listen = vi.fn();
  const service = createOutlookAssignmentMcpService(async () => undefined, listen);
  await service.start();
  await service.stop();
  expect(listen).not.toHaveBeenCalled();
});

it("closes admission and drains the listener before disposing shared state", async () => {
  let release!: () => void;
  const drain = new Promise<void>(resolve => { release = resolve; });
  let signal: AbortSignal | undefined;
  const stop = vi.fn(() => drain);
  const dispose = vi.fn();
  const service = createOutlookAssignmentMcpService(async () => ({
    port: 0, tls: { cert: "", key: "", ca: "" }, pins: () => [], due: { takeDue: () => [] },
    dependencies: {} as never, dispose,
  }), async (_port, _tls, _call, _pins, lifetime) => {
    signal = lifetime;
    return { port: 1234, stop };
  });
  await service.start();
  const stopping = service.stop();
  expect(signal?.aborted).toBe(true);
  await Promise.resolve();
  expect(stop).toHaveBeenCalledTimes(1);
  expect(dispose).not.toHaveBeenCalled();
  release();
  await stopping;
  expect(dispose).toHaveBeenCalledTimes(1);
});

it("reopens both baselines, then processes only the unrevoked binding and deduplicates replay", async () => {
  const dir = mkdtempSync(join(tmpdir(), "outlook-mcp-reopen-"));
  const file = join(dir, "assignments.sqlite");
  const target = { agentId: "owner", sessionKey: "chat", sessionId: "incarnation" };
  type ServiceParams = Parameters<typeof createPersistentOutlookAssignmentMcpService>;
  let call: Parameters<NonNullable<ServiceParams[1]>>[2] | undefined;
  let now = 60_000;
  const clock = vi.spyOn(Date, "now").mockImplementation(() => now);
  const reads: string[] = [];
  const fetch = vi.spyOn(globalThis, "fetch").mockImplementation(async (input, init) => {
    const url = new URL(String(input));
    const folder = url.pathname.includes("/mailFolders/") ? url.pathname.split("/")[4]! : "allowed";
    reads.push(folder);
    expect(new Headers(init?.headers).get("authorization")).toBe("Bearer fixture-" + folder);
    if (!url.pathname.endsWith("/delta")) {
      expect(url.pathname).toBe("/v1.0/me/mailFolders/allowed/messages/new-fixture");
      return Response.json({ id: "new-fixture", parentFolderId: folder, subject: "Example", body: { contentType: "text", content: "The library reopened. No action is needed." } });
    }
    const cursor = url.searchParams.get("$deltatoken");
    if (now === 120_000) expect(cursor).toBe("baseline-" + folder);
    return Response.json({ value: [{ id: cursor ? "new-fixture" : "old-fixture" }], "@odata.deltaLink":
      url.origin + url.pathname + "?$deltatoken=" + (cursor ? "incremental-" : "baseline-") + folder });
  });
  const complete = vi.fn(async () => ({ text: '{"classification":"informational","nextStep":"No action required","evidence":"No action is needed","deadline":null,"suggestedReply":null}' }));
  const sendText = vi.fn(async () => ({ channel: "telegram", messageId: "sent", target: { kind: "chat", id: "123" } }));
  const observe = vi.fn((): undefined | "unlinked" => undefined);
  const loadPolicy = vi.fn(async ({ connectionKey }: { connectionKey: string }) => ({
    assertCurrent() {}, tokenForExactBinding: async () => "fixture-" + connectionKey,
  }));
  const service = createPersistentOutlookAssignmentMcpService(async () => {
    const db = new DatabaseSync(file);
    return {
      db, port: 0, tls: { cert: "", key: "", ca: "" }, pins: () => [], dispose: () => db.close(),
      loadPolicy, complete,
      delivery: { inspectCron: async () => 'matching', observe, load: async () => ({ sendText }) },
      sessionWork: { async run(_id, work) {
        return { status: "completed", value: await work({ target, signal: new AbortController().signal, assertCurrent() {} }) };
      } },
    };
  }, async (_port, _tls, handler) => {
    call = handler;
    return { port: 1234, async stop() {} };
  });
  const count = async () => JSON.parse((await call!("tick", {}, {
    signal: new AbortController().signal, assertCurrent() {},
  })).content[0]!.text);
  try {
    {
      using db = new DatabaseSync(file);
      for (const id of ["revoked", "allowed"]) {
        const draft = { connectionKey: id, folderId: id, folderPath: "Inbox", agentId: "analysis",
          sender: "", subjectContains: "", assignment: "Find action", expectedOutput: "Next step", recipient: target.sessionId, delivery: "prompt" as const };
        expect(await activateOutlookAssignment(db, [
          { async admit() { return { recoverable: true, target }; } },
          { id: "host-" + id, recipient: { channel: "telegram", accountId: id, senderId: "123", chatId: "123" }, assignmentId: id, folderId: id, connectionKey: id, analysisAgentId: draft.agentId, target },
          "activate", () => {},
        ], { dueMs: now, intervalMs: 60_000 }, draft)).toBe(true);
      }
    }
    await service.start();
    expect(await count()).toEqual({ ran: 2, skipped: 0, failed: 0 });
    expect(complete).not.toHaveBeenCalled();
    expect(reads.slice().sort()).toEqual(["allowed", "revoked"]);
    await service.stop();
    {
      using db = new DatabaseSync(file);
      expect(createOutlookAdmissionRegistry(db).revoke("revoked", "host-revoked")).toBe(true);
    }
    now += 60_000;
    loadPolicy.mockClear();
    reads.length = 0;
    await service.start();
    expect(await count()).toEqual({ ran: 1, skipped: 1, failed: 0 });
    expect(reads).toEqual(["allowed", "allowed"]);
    expect(loadPolicy).toHaveBeenCalledExactlyOnceWith(expect.objectContaining({ assignmentId: "allowed" }));
    expect(complete).toHaveBeenCalledOnce();
    now += 60_000;
    expect(await count()).toEqual({ ran: 1, skipped: 1, failed: 0 });
    expect(complete).toHaveBeenCalledOnce();
    expect(sendText).toHaveBeenCalledExactlyOnceWith(expect.stringContaining("Informational"), expect.any(AbortSignal));
    expect(sendText.mock.calls[0]).toEqual([expect.stringContaining("Outlook allowed · immutable ID new-fixture"), expect.any(AbortSignal)]);
    expect(observe).toHaveBeenLastCalledWith({ channel: "telegram", accountId: "allowed", senderId: "123", chatId: "123" });
    using check = new DatabaseSync(file);
    expect(check.prepare("SELECT count(*) AS n FROM assignment_result").get()?.n).toBe(0);
    expect(check.prepare("SELECT delivered FROM assignment_delivery").get()?.delivered).toBe(1);
    observe.mockReturnValueOnce("unlinked");
    now += 60_000;
    reads.length = 0;
    expect(await count()).toEqual({ ran: 0, skipped: 1, failed: 1 });
    expect(createOutlookAdmissionRegistry(check).borrow("allowed")).toBeUndefined();
    await service.stop();
    now += 60_000;
    await service.start();
    expect(await count()).toEqual({ ran: 0, skipped: 1, failed: 0 });
    expect(reads).toEqual([]);
    expect(sendText).toHaveBeenCalledOnce();
  } finally {
    await service.stop();
    clock.mockRestore();
    fetch.mockRestore();
    rmSync(dir, { recursive: true, force: true });
  }
});
