import { afterEach, describe, expect, it, vi } from "vitest";
import entry, { callerCapabilities } from "./index.js";
import { requiredPolicyTools } from "./control-ui-tool-exposure.js";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";

const { token } = vi.hoisted(() => ({ token: vi.fn(async () => "synthetic-token") }));
vi.mock("./credential.js", () => ({ tokenForAuthorizedOperation: token }));

const folderId = "AQMkADNkNAAAgEMAAAA";
const otherFolder = "AAMkSyntheticOtherFolderDeltaTests00000000=";
const path = `/v1.0/me/mailFolders/${encodeURIComponent(folderId)}/messages/delta`;
const graph = "https://graph.microsoft.com";
const params = { action: "delta_messages", folderId };

function setup() {
  token.mockClear();
  const policy = graphPolicyFixture();
  const grant = { operations: ["delta_messages"], resources: [`folder:${folderId}`, `folder:${otherFolder}`] };
  policy.services.mail.agents.delta = grant;
  policy.services.mail.agents.peer = grant;
  const config = { enabled: true, policy, accounts: { second: policy } };
  const factories: Array<(ctx: any) => any> = [];
  entry.register({ pluginConfig: config, registerTool: (factory: any) => factories.push(typeof factory === "function" ? factory : factory.create), on: vi.fn(), logger: { info: vi.fn(), warn: vi.fn(), error: vi.fn() } } as any);
  const call = async (input: Record<string, unknown> = params, agentId = "delta") =>
    (await factories[11]({ agentId }).execute("delta-call", input)).details;
  return { call, config };
}

afterEach(() => vi.restoreAllMocks());

describe("manual folder message delta", () => {
  it("uses one exact metadata-only GET per page and separates continuation from checkpoint", async () => {
    const { call, config } = setup();
    expect(requiredPolicyTools(config.policy).delta).toEqual(["outlook_mail_read", "microsoft_graph_capabilities"]);
    expect(callerCapabilities(config, "delta").services?.mail).toMatchObject({ actions: ["delta_messages"], deltaFolderIds: [folderId, otherFolder] });
    const fetch = vi.spyOn(globalThis, "fetch")
      .mockResolvedValueOnce(Response.json({ value: [{ id: "immutable-1", isRead: false, body: "secret", subject: "secret" }], "@odata.nextLink": `${graph}/v1.0/me/mailfolders('${folderId}')/messages/delta?$skiptoken=provider-only` }))
      .mockResolvedValueOnce(Response.json({ value: [{ id: "immutable-2", "@removed": { reason: "deleted" }, body: "secret" }], "@odata.deltaLink": `${graph}${path}?$deltatoken=provider-only` }))
      .mockResolvedValueOnce(Response.json({ value: [], "@odata.deltaLink": `${graph}${path}?$deltatoken=provider-only-2` }));
    const first = await call();
    expect(first).toMatchObject({ ok: true, items: [{ id: "immutable-1", kind: "present", isRead: false }], continuation: expect.stringMatching(/^mgc1_/), truncated: true });
    expect(first).not.toHaveProperty("checkpoint");
    const last = await call({ ...params, continuation: first.continuation });
    expect(last).toMatchObject({ ok: true, items: [{ id: "immutable-2", kind: "removed" }], checkpoint: expect.stringMatching(/^mgc1_/), truncated: false });
    expect(last).not.toHaveProperty("continuation");
    expect(JSON.stringify([first, last])).not.toMatch(/provider-only|graph\.microsoft\.com|secret|deliveryStatus/);

    for (const [input, agent] of [
      [{ ...params, continuation: last.checkpoint }, "delta"],
      [{ ...params, checkpoint: first.continuation }, "delta"],
      [{ ...params, checkpoint: last.checkpoint, continuation: first.continuation }, "delta"],
      [{ ...params, checkpoint: last.checkpoint, folderId: otherFolder }, "delta"],
      [{ ...params, checkpoint: last.checkpoint, accountId: "second" }, "delta"],
      [{ ...params, checkpoint: last.checkpoint }, "peer"],
      [{ ...params, checkpoint: `${graph}${path}?$deltatoken=raw` }, "delta"],
    ] as const) expect(await call(input, agent)).toMatchObject({ ok: false, error: "invalid_continuation" });
    expect(token).toHaveBeenCalledTimes(2);
    expect(await call({ ...params, checkpoint: last.checkpoint })).toMatchObject({ ok: true, items: [], checkpoint: expect.any(String) });
    expect(fetch).toHaveBeenCalledTimes(3);
    for (const [input, init] of fetch.mock.calls) {
      expect(new URL(String(input)).pathname).toBe(path);
      expect(init).toMatchObject({ method: "GET", redirect: "error" });
      expect(new Headers(init?.headers).get("Prefer")).toContain('IdType="ImmutableId"');
    }
    expect(new URL(String(fetch.mock.calls[0][0])).searchParams.get("$select")).toBe("id,receivedDateTime,lastModifiedDateTime,isRead");
  });

  it("supports the created filter without mixing filtered and unfiltered state", async () => {
    const { call } = setup();
    const filtered = { ...params, changeType: "created" };
    const fetch = vi.spyOn(globalThis, "fetch")
      .mockResolvedValueOnce(Response.json({ value: [], "@odata.nextLink": `${graph}${path}?$skiptoken=first&changeType=created` }))
      .mockResolvedValueOnce(Response.json({ value: [], "@odata.deltaLink": `${graph}${path}?$deltatoken=second` }))
      .mockResolvedValueOnce(Response.json({ value: [], "@odata.deltaLink": `${graph}${path}?$deltatoken=third&changeType=updated` }));
    const first = await call(filtered);
    expect(new URL(String(fetch.mock.calls[0][0])).searchParams.get("changeType")).toBe("created");
    expect(await call({ ...params, continuation: first.continuation })).toMatchObject({ error: "invalid_continuation" });
    const last = await call({ ...filtered, continuation: first.continuation });
    expect(last).toMatchObject({ ok: true, checkpoint: expect.any(String) });
    expect(await call({ ...params, checkpoint: last.checkpoint })).toMatchObject({ error: "invalid_continuation" });
    expect(await call({ ...filtered, checkpoint: last.checkpoint })).toMatchObject({ error: "invalid_provider_response" });
    expect(fetch).toHaveBeenCalledTimes(3);
  });

  it("includes Delta in normal mailbox read access and rechecks read access on resume", async () => {
    const { call, config } = setup();
    config.policy.services.mail.agents.delta = { operations: ["read"], resources: ["me"] };
    expect(callerCapabilities(config, "delta").services?.mail).toMatchObject({
      actions: ["read", "delta_messages"], resources: ["me"], deltaScope: "mailbox",
    });
    const fetch = vi.spyOn(globalThis, "fetch").mockResolvedValueOnce(Response.json({
      value: [], "@odata.deltaLink": `${graph}${path}?$deltatoken=previous`,
    }));
    const result = await call();
    expect(result).toMatchObject({ ok: true, checkpoint: expect.any(String) });
    expect(fetch).toHaveBeenCalledWith(expect.stringContaining(path), expect.objectContaining({ method: "GET" }));
    config.policy.services.mail.agents.delta = { operations: ["draft"], resources: ["me"] };
    expect(await call({ ...params, checkpoint: result.checkpoint })).toMatchObject({ error: "access_denied" });
    expect(token).toHaveBeenCalledTimes(1);
    expect(fetch).toHaveBeenCalledTimes(1);
  });

  it("preserves explicit pins even with mailbox read and denies unsupported grants or targets", async () => {
    const { call, config } = setup();
    config.policy.services.mail.agents.delta = { operations: ["read", "delta_messages"], resources: ["me", `folder:${folderId}`] };
    config.policy.services.mail.agents.peer = { operations: ["read"], resources: [`folder:${folderId}`] };
    const fetch = vi.spyOn(globalThis, "fetch");
    expect(await call(params, "peer")).toMatchObject({ ok: false, error: "access_denied" });
    expect(await call(params, "ungranted")).toMatchObject({ ok: false, error: "access_denied" });
    expect(await call({ ...params, folderId: otherFolder })).toMatchObject({ ok: false, error: "access_denied" });
    expect(await call({ ...params, folderId: "AAMkUnlistedFolderForDeltaTests0000000000=" })).toMatchObject({ ok: false, error: "access_denied" });
    for (const id of ["inbox", "recoverableitemsdeletions", "../inbox", undefined]) {
      expect(await call({ ...params, folderId: id })).toMatchObject({ ok: false, error: "invalid_mail_folder_target" });
    }
    expect(await call({ ...params, includeBody: true })).toMatchObject({ ok: false, error: "invalid_read_parameter" });
    expect(await call({ action: "list_folders" }, "peer")).toMatchObject({ ok: false, error: "access_denied" });
    expect(fetch).not.toHaveBeenCalled();
    expect(token).not.toHaveBeenCalled();
  });

  it.each([
    `https://outside.invalid${path}?$deltatoken=secret`,
    `${graph}${path.replace(encodeURIComponent(folderId), otherFolder)}?$deltatoken=secret`,
    `${graph}${path}?$skiptoken=secret`,
    `${graph}${path}?$deltatoken=secret&$expand=attachments`,
  ])("rejects out-of-contract provider links without forwarding them", async link => {
    const { call } = setup();
    const fetch = vi.spyOn(globalThis, "fetch").mockResolvedValueOnce(Response.json({ value: [], "@odata.deltaLink": link }));
    const result = await call();
    expect(result).toMatchObject({ ok: false, error: "invalid_provider_response" });
    expect(JSON.stringify(result)).not.toContain("secret");
    expect(fetch).toHaveBeenCalledTimes(1);
  });

  it("rechecks the folder grant before resuming", async () => {
    const { call, config } = setup();
    const fetch = vi.spyOn(globalThis, "fetch").mockResolvedValueOnce(Response.json({
      value: [], "@odata.deltaLink": `${graph}${path}?$deltatoken=previous`,
    }));
    const { checkpoint } = await call();
    config.policy.services.mail.agents.delta = { operations: ["delta_messages"], resources: [`folder:${otherFolder}`] };
    expect(await call({ ...params, checkpoint })).toMatchObject({ ok: false, error: "access_denied" });
    expect(token).toHaveBeenCalledTimes(1);
    expect(fetch).toHaveBeenCalledTimes(1);
  });

  it("reports expired provider state without automatically rebaselining", async () => {
    const { call } = setup();
    const fetch = vi.spyOn(globalThis, "fetch")
      .mockResolvedValueOnce(Response.json({ value: [], "@odata.deltaLink": `${graph}${path}?$deltatoken=stale` }))
      .mockResolvedValueOnce(new Response(null, { status: 410 }));
    const { checkpoint } = await call();
    expect(await call({ ...params, checkpoint })).toMatchObject({ ok: false, error: "invalid_delta_state" });
    expect(fetch).toHaveBeenCalledTimes(2);
  });
});
