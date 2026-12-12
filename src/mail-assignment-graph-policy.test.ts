import { expect, it, vi } from "vitest";
import { graphPolicyFixture } from "./fixtures/graph-access-policy.js";
import { authorizeOutlookAssignmentGraph, bindOutlookAssignmentGraph, createOutlookAssignmentGraphPolicyLoader, resolveOutlookAssignmentSource, outlookAssignmentAccountId } from "./mail-assignment-graph-policy.js";
import { mailDeltaResource, validatePolicy } from "./policy.js";

it("requires both message read and Delta for the exact named account and folder", () => {
  const policy = validatePolicy(graphPolicyFixture());
  const binding = { accountId: "work", agentId: "main", folderId: "AQMkADNkNAAAgEMAAAA" };
  policy.services.mail.agents.main = { operations: ["read", "delta_messages"], resources: ["me", mailDeltaResource("AQMkADNkNAAAgEMAAAA")] };
  const config = { enabled: true, accounts: { work: policy } };
  expect(authorizeOutlookAssignmentGraph(config, binding).policy).toBeDefined();
  expect(() => authorizeOutlookAssignmentGraph(config, { ...binding, folderId: "AQMkADNkNAAAgENAAAA" })).toThrow("access_denied");
  expect(() => authorizeOutlookAssignmentGraph(config, { ...binding, accountId: "other" })).toThrow("access_denied");
  policy.services.mail.agents.main.operations = ["delta_messages"];
  expect(() => authorizeOutlookAssignmentGraph(config, binding)).toThrow("access_denied");
});

it("refuses a credential result if the named account was retired while acquiring it", async () => {
  const policy = validatePolicy(graphPolicyFixture());
  const folderId = "AQMkADNkNAAAgEMAAAA";
  policy.services.mail.agents.main = { operations: ["read", "delta_messages"], resources: ["me", mailDeltaResource(folderId)] };
  let retired = false;
  const bound = bindOutlookAssignmentGraph(
    () => ({ enabled: true, accounts: { work: policy }, retiredAccountIds: retired ? { work: true as const } : undefined }),
    { accountId: "work", agentId: "main", folderId },
    async ({ policy: current }) => {
      expect(current.services.mail.agents.main.operations).toContain("read");
      retired = true;
      return "synthetic";
    },
  );
  await expect(bound.tokenForExactBinding(new AbortController().signal)).rejects.toThrow("access_denied");
  expect(bound.assertCurrent).toThrow("access_denied");
});

it("accepts only reviewed canonical connection keys and never falls back from an invalid named key", () => {
  expect(outlookAssignmentAccountId("named:work")).toBe("work");
  expect(outlookAssignmentAccountId("default")).toBeUndefined();
  for (const key of ["", "work", "named:", "named:../work"]) {
    expect(() => outlookAssignmentAccountId(key)).toThrow("access_denied");
  }
});

it("passes only Mail.Read, the exact named vault, and the original abort signal", async () => {
  const policy = validatePolicy(graphPolicyFixture());
  const folderId = "AQMkADNkNAAAgEMAAAA";
  policy.services.mail.agents.main = { operations: ["read", "delta_messages"], resources: ["me", mailDeltaResource(folderId)] };
  const acquire = vi.fn(async () => "synthetic");
  const load = createOutlookAssignmentGraphPolicyLoader(
    () => ({ enabled: true, accounts: { work: policy } }), () => "/fixture/state", acquire,
  );
  const bound = await load({ connectionKey: "named:work", folderId, analysisAgentId: "main" });
  expect(acquire).not.toHaveBeenCalled();
  const controller = new AbortController();
  expect(await bound.tokenForExactBinding(controller.signal)).toBe("synthetic");
  expect(acquire).toHaveBeenCalledExactlyOnceWith(expect.objectContaining({
    stateDir: "/fixture/state/plugin-data/microsoft-graph/accounts/work",
    allowedScopes: ["Mail.Read"], signal: controller.signal,
  }));
  controller.abort();
  await expect(bound.tokenForExactBinding(controller.signal)).rejects.toThrow();
  expect(acquire).toHaveBeenCalledTimes(1);
});

it("verifies the exact folder and refuses a provider mismatch", async () => {
  const binding = { connectionKey: "named:work", folderId: "AQMkADNkNAAAgEMAAAA", analysisAgentId: "main" };
  const load = vi.fn(async () => ({ assertCurrent() {}, tokenForExactBinding: async () => "synthetic" }));
  const request = vi.fn().mockResolvedValueOnce({ id: "root" }).mockResolvedValueOnce({ id: "foreign", displayName: "Inbox" })
    .mockResolvedValueOnce({ id: "root" })
    .mockResolvedValueOnce({ id: binding.folderId, displayName: "Provider label", parentFolderId: "parent" })
    .mockResolvedValueOnce({ id: "parent", displayName: "Inbox", parentFolderId: "root" });
  const signal = new AbortController().signal;
  await expect(resolveOutlookAssignmentSource(load, binding, () => {}, signal, request)).rejects.toThrow("assignment_folder_unverified");
  expect(await resolveOutlookAssignmentSource(load, binding, () => {}, signal, request)).toMatchObject({
    connectionKey: binding.connectionKey, folderId: binding.folderId, folderLabel: "Inbox/Provider label", mailboxKey: expect.stringMatching(/^[a-f0-9]{64}$/),
  });
  expect(request).toHaveBeenLastCalledWith("synthetic", "/me/mailFolders/parent?$select=id,displayName,parentFolderId",
    expect.objectContaining({ signal }));
});

it("rejects a cycle in the parent path and a changed mailbox behind the same alias", async () => {
  const binding = { connectionKey: "named:work", folderId: "AQMkADNkNAAAgEMAAAA", analysisAgentId: "main" };
  const load = createOutlookAssignmentGraphPolicyLoader(
    () => ({ enabled: true, accounts: { work: validatePolicy(graphPolicyFixture()) } }), () => "/fixture", async () => "synthetic",
  );
  const signal = new AbortController().signal;
  const request = vi.fn().mockResolvedValueOnce({ id: "root" }).mockResolvedValueOnce({
    id: binding.folderId, parentFolderId: binding.folderId, displayName: "cycle",
  });
  await expect(resolveOutlookAssignmentSource(load, binding, () => {}, signal, request)).rejects.toThrow("assignment_folder_unverified");
  const fetch = vi.spyOn(globalThis, "fetch").mockResolvedValue(Response.json({ id: "different" }));
  try {
    const policy = await load({ ...binding, mailboxKey: "wrong" });
    await expect(policy.tokenForExactBinding(signal)).rejects.toThrow("access_denied");
  } finally { fetch.mockRestore(); }
});

it("uses the same immutable folder for authorization, fetch and review", async () => {
  const folderId = "AQMkADNkNAAAgEMAAAA";
  const binding = { connectionKey: "named:work", folderId, analysisAgentId: "main" };
  const load = vi.fn(async () => ({
    assertCurrent() {},
    async tokenForExactBinding() {
      binding.folderId = "AQMkADNkNAAAgENAAAA";
      binding.connectionKey = "default";
      return "synthetic";
    },
  }));
  const request = vi.fn().mockResolvedValueOnce({ id: "root" }).mockResolvedValueOnce({ id: folderId, displayName: "Inbox", parentFolderId: "root" });
  expect(await resolveOutlookAssignmentSource(load, binding, () => {}, new AbortController().signal, request))
    .toMatchObject({ connectionKey: "named:work", folderId });
  expect(request.mock.calls).toHaveLength(2);
  expect(request).toHaveBeenCalledWith("synthetic", `/me/mailFolders/${folderId}?$select=id,displayName,parentFolderId`, expect.anything());
});
