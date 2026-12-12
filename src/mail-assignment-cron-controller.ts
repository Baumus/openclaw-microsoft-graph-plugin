import {
  MAIL_ASSIGNMENT_CRON_KEY, inspectMailAssignmentCoreCron, provisionDisabledMailAssignmentCoreJob,
} from "./mail-assignment-cron-payload.js";
import type { createMailAssignmentCronStore } from "./mail-assignment-cron-store.js";

type Handle = Parameters<typeof provisionDisabledMailAssignmentCoreJob>[0];
type Store = ReturnType<typeof createMailAssignmentCronStore>;

/** One reconciliation, with an explicit one-shot staging grant. Restart
 * inspection supplies no such grant and never creates or re-enables a job. */
export async function reconcileOutlookCronBinding(
  getCron: () => Handle | undefined,
  store: Store,
  signal: AbortSignal,
  stage?: { activate?: boolean; replaceMissingId?: string; agentId: string; intervalMs: number; assertCurrent(): void; revalidate?(): Promise<void> },
) {
  try {
    signal.throwIfAborted();
    const saved = store.read(MAIL_ASSIGNMENT_CRON_KEY);
    if (stage?.replaceMissingId !== undefined && (!stage.activate || saved.kind !== "verified" ||
        saved.binding.id !== stage.replaceMissingId || saved.binding.agentId !== stage.agentId ||
        saved.binding.intervalMs !== stage.intervalMs)) return "unverified";
    if (saved.kind === "verified" && !stage?.replaceMissingId) {
      if (stage && (stage.agentId !== saved.binding.agentId || stage.intervalMs !== saved.binding.intervalMs)) {
        return "configuration_mismatch";
      }
      return inspectMailAssignmentCoreCron(getCron, saved.binding, signal);
    }
    if (saved.kind === "pending") return "unverified";
    if (!stage) return "not_configured";
    const cron = getCron();
    if (!cron) return "unverified";
    const intent = { declarationKey: MAIL_ASSIGNMENT_CRON_KEY, agentId: stage.agentId, intervalMs: stage.intervalMs };
    const assertCurrent = () => {
      signal.throwIfAborted();
      stage.assertCurrent();
      if (getCron() !== cron) throw new Error("scheduler_replaced");
    };
    const result = await provisionDisabledMailAssignmentCoreJob(cron, intent, {
      assertCurrent, revalidate: stage.revalidate,
      async reserveOnce() {
        assertCurrent();
        return stage.replaceMissingId ? store.reserveReplacement(intent, stage.replaceMissingId) : store.reserveOnce(intent);
      },
    }, stage.activate, stage.replaceMissingId);
    assertCurrent();
    if (result.kind !== "verified" || !store.saveVerified(result.binding)) return "unverified";
    return stage.activate ? inspectMailAssignmentCoreCron(getCron, result.binding, signal) : "staged_disabled";
  } catch {
    return "unverified";
  }
}
