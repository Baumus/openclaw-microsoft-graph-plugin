export const MAIL_ASSIGNMENT_CRON_KEY = "microsoft-graph.outlook-assignment-tick";

// Fixed server/tool names: never interpolate assignment or caller-controlled data.
const toolsAllow = ["msgraphassignments__tick"] as const;
const script = `const response = await MCP.msgraphassignments.tick({});
if (response == null || response.isError === true || response.details?.status === "error") throw new Error("assignment_tick_failed");
return {};`;

export function buildMailAssignmentCronPayload() {
  return {
    sessionTarget: "isolated",
    payload: { kind: "script", script, toolsAllow: [...toolsAllow], toolBudget: 1 },
    delivery: { mode: "none" },
    failureAlert: false,
  } as const;
}

type ObservedCoreJob = {
  id: string;
  declarationKey?: string;
  agentId?: string;
  enabled?: boolean;
  sessionTarget?: string;
  schedule?: { kind?: string; everyMs?: number };
  payload?: { kind?: string; script?: string; toolsAllow?: readonly string[]; toolBudget?: number };
  delivery?: { mode?: string; completionDestination?: unknown; failureDestination?: unknown };
  failureAlert?: unknown;
};

/** A declaration key alone is not ownership. The ID comes from a saved, verified
 * provisioning receipt. Missing, ambiguous or incomplete observations never authorize a write. */
export function verifyMailAssignmentCoreJob(
  jobs: readonly ObservedCoreJob[],
  binding: { id: string; declarationKey: string; agentId: string; intervalMs: number },
  expectedEnabled = true,
): "matching" | "disabled" | "drift" | "unverified" {
  const relevant = jobs.filter(j => j.id === binding.id || j.declarationKey === binding.declarationKey);
  const job = relevant[0];
  if (relevant.length !== 1 || !job || job.id !== binding.id ||
      job.declarationKey !== binding.declarationKey || job.agentId !== binding.agentId) return "unverified";
  if (expectedEnabled && job.enabled === false) return "disabled";
  if (job.enabled !== expectedEnabled) return "unverified";
  const expected = buildMailAssignmentCronPayload();
  return job.sessionTarget === expected.sessionTarget &&
    job.schedule?.kind === "every" && job.schedule.everyMs === binding.intervalMs &&
    job.payload?.kind === expected.payload.kind && job.payload.script === expected.payload.script &&
    job.payload.toolBudget === expected.payload.toolBudget &&
    job.payload.toolsAllow?.length === 1 && job.payload.toolsAllow[0] === expected.payload.toolsAllow[0] &&
    job.delivery?.mode === expected.delivery.mode && !job.delivery.completionDestination &&
    !job.delivery.failureDestination && job.failureAlert === false ? "matching" : "drift";
}

type CoreJobBinding = Parameters<typeof verifyMailAssignmentCoreJob>[1];
type CoreCronReadHandle = {
  isEnabled?: () => Promise<boolean>;
  list(options: { includeDisabled: true }): Promise<readonly ObservedCoreJob[]>;
};

/** Obtain a fresh service handle per observation. Never infer absence or
 * permission to repair from an unavailable scheduler or a missing job. */
export async function inspectMailAssignmentCoreCron(
  getCron: () => CoreCronReadHandle | undefined,
  binding: CoreJobBinding,
  signal: AbortSignal,
): Promise<ReturnType<typeof verifyMailAssignmentCoreJob> | "scheduler_disabled"> {
  try {
    signal.throwIfAborted();
    const cron = getCron();
    if (!cron?.isEnabled) return "unverified";
    const enabled = await cron.isEnabled();
    signal.throwIfAborted();
    if (getCron() !== cron) return "unverified";
    if (!enabled) return "scheduler_disabled";
    const jobs = await cron.list({ includeDisabled: true });
    signal.throwIfAborted();
    if (getCron() !== cron) return "unverified";
    return verifyMailAssignmentCoreJob(jobs, binding);
  } catch {
    return "unverified";
  }
}

type CoreJobCreate = ReturnType<typeof buildMailAssignmentCronPayload> & {
  declarationKey: string;
  agentId: string;
  name: string;
  description: string;
  enabled: boolean;
  schedule: { kind: "every"; everyMs: number; expr: "" };
  wakeMode: "now";
};

/** Stage disabled by default; enable only with live activation authority. A durable, one-shot reservation must be consumed
 * before calling Core; a lost receipt never becomes permission to retry. */
export async function provisionDisabledMailAssignmentCoreJob(
  cron: CoreCronReadHandle & { add(job: CoreJobCreate): Promise<unknown> },
  desired: Omit<CoreJobBinding, "id">,
  authority: { assertCurrent(): void; reserveOnce(): Promise<boolean>; revalidate?(): Promise<void> },
  enabled = false, previousId?: string,
): Promise<{ kind: "verified"; binding: CoreJobBinding } | { kind: "unverified" }> {
  try {
    authority.assertCurrent();
    if (desired.declarationKey !== MAIL_ASSIGNMENT_CRON_KEY || !desired.agentId ||
        !Number.isSafeInteger(desired.intervalMs) || desired.intervalMs <= 0) return { kind: "unverified" };
    authority.assertCurrent();
    const before = await cron.list({ includeDisabled: true });
    authority.assertCurrent();
    if (before.some(job => job.declarationKey === desired.declarationKey || job.id === previousId)) return { kind: "unverified" };
    if (authority.revalidate) {
      await authority.revalidate();
      authority.assertCurrent();
    }
    if (enabled && !await cron.isEnabled?.()) return { kind: "unverified" };
    authority.assertCurrent();
    if (!await authority.reserveOnce()) return { kind: "unverified" };
    authority.assertCurrent();
    const receipt = await cron.add({
      ...buildMailAssignmentCronPayload(), declarationKey: desired.declarationKey, agentId: desired.agentId,
      name: "Outlook assignment trigger", description: "Silent Outlook assignment tick",
      enabled, schedule: { kind: "every", everyMs: desired.intervalMs, expr: "" }, wakeMode: "now",
    });
    authority.assertCurrent();
    const id = (receipt as { id?: unknown } | null)?.id;
    if (typeof id !== "string" || !id || before.some(job => job.id === id)) return { kind: "unverified" };
    const jobs = await cron.list({ includeDisabled: true });
    authority.assertCurrent();
    const binding = { ...desired, id };
    return verifyMailAssignmentCoreJob(jobs, binding, enabled) === "matching"
      ? { kind: "verified", binding } : { kind: "unverified" };
  } catch {
    return { kind: "unverified" };
  }
}
