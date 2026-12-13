import { expect, it, vi } from "vitest";
import { createOutlookAssignmentMcpHandler } from "./mail-assignment-mcp.js";

it("exposes only the empty tick and refuses missing or withdrawn authority", async () => {
  const listDue = vi.fn(async () => []);
  type Deps = Parameters<typeof createOutlookAssignmentMcpHandler>[0];
  const call = createOutlookAssignmentMcpHandler({
    listDue, resolveCurrent: async () => undefined, complete: vi.fn(),
    ledger: {} as Deps["ledger"],
    sessionWork: { async run() { return { status: "unavailable", reason: "fixture" }; } },
  });
  const controller = new AbortController();
  const authority = { signal: controller.signal, assertCurrent() {} };
  expect(await call("tick", {})).toMatchObject({ isError: true });
  expect(await call("read", {}, authority)).toMatchObject({ isError: true });
  expect(await call("tick", { account: "injected" }, authority)).toMatchObject({ isError: true });
  expect(listDue).not.toHaveBeenCalled();
  expect(await call("tick", {}, authority)).toEqual({
    content: [{ type: "text", text: '{"ran":0,"skipped":0,"failed":0}' }],
  });
  listDue.mockImplementationOnce(async () => { controller.abort(); return []; });
  expect(await call("tick", {}, authority)).toMatchObject({ isError: true });
});
