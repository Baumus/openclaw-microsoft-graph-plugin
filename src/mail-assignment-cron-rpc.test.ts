import { expect, it, vi } from "vitest";
import { createOutlookCronStageHandler } from "./mail-assignment-cron-rpc.js";

const params = { agentId: "main", intervalMs: 300_000 };
const personal = { personProfileId: "fixture", scopes: ["operator.admin"], assertCurrent() {}, async revalidate() {} };

it("refuses shared credentials, absent SDK authority and unexpected selectors", async () => {
  const stage = vi.fn();
  const respond = vi.fn();
  for (const authority of [undefined, { ...personal, personProfileId: undefined }, { ...personal, scopes: ["operator.write"] }]) {
    await createOutlookCronStageHandler({ stage }, async () => authority)({ params, respond });
  }
  await createOutlookCronStageHandler({ stage }, async () => personal)({ params: { ...params, folderId: "foreign" }, respond });
  expect(stage).not.toHaveBeenCalled();
  expect(respond.mock.calls.map(call => call[0])).toEqual([false, false, false, false]);
});

it("returns a staging receipt only under still-current authority", async () => {
  const stage = vi.fn(async () => "staged_disabled" as const);
  const respond = vi.fn();
  await createOutlookCronStageHandler({ stage }, async () => personal)({ params, respond });
  expect(respond).toHaveBeenLastCalledWith(true, { status: "staged_disabled" });
  const revalidate = vi.fn().mockResolvedValueOnce(undefined).mockRejectedValueOnce(Error("revoked"));
  await createOutlookCronStageHandler({ stage }, async () => ({ ...personal, revalidate }))({ params, respond });
  expect(respond.mock.lastCall?.[0]).toBe(false);
});
