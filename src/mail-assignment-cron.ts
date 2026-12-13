type JobSpec = Readonly<{
  declarationKey: string;
  intervalMs: number;
  payloadFingerprint: string;
}>;
type Observation =
  | { kind: "unverified" }
  | { kind: "absent"; intentionalRemovalExcluded: boolean }
  | { kind: "owned"; id: string; spec: JobSpec; enabled: boolean };

type Input = {
  intent: "active" | "paused" | "revoked";
  desired: JobSpec;
  observed: Observation;
  repairAuthorized: boolean;
};

/** A declaration key enables idempotency, not authorization or proof of ownership.
 * Only pass absent after authoritative absence, not an empty scoped listing.
 * Mutation adapters must recheck authority and exact state, then verify readback.
 */
export function planMailAssignmentCron({ intent, desired, observed, repairAuthorized }: Input) {
  if (intent !== "active") return { kind: "inactive" } as const;
  if (observed.kind === "unverified") return { kind: "interrupted", reason: "ownership_unverified" } as const;
  if (observed.kind === "absent") {
    if (!observed.intentionalRemovalExcluded) return { kind: "interrupted", reason: "removal_unresolved" } as const;
    return repairAuthorized ? { kind: "provision" } as const : { kind: "interrupted", reason: "repair_not_authorized" } as const;
  }
  if (observed.spec.declarationKey !== desired.declarationKey) {
    return { kind: "interrupted", reason: "ownership_unverified" } as const;
  }
  if (!observed.enabled) return { kind: "interrupted", reason: "disabled" } as const;
  if (observed.spec.intervalMs === desired.intervalMs && observed.spec.payloadFingerprint === desired.payloadFingerprint) {
    return { kind: "reuse", id: observed.id } as const;
  }
  return repairAuthorized ? { kind: "repair", id: observed.id } as const
    : { kind: "interrupted", reason: "repair_not_authorized" } as const;
}

type ActivePlan = { kind: "provision" } | { kind: "repair"; id: string };
type CronPort = {
  inspect(): Promise<Observation>;
  // Host adapter must compare ownership and the observed revision atomically
  // with the mutation, and must not broaden its current authority.
  apply(action: ActivePlan, expected: Observation, desired: JobSpec): Promise<void>;
};

export async function reconcileMailAssignmentCron(
  desired: JobSpec, current: () => Pick<Input, "intent" | "repairAuthorized">, port: CronPort,
) {
  if (current().intent !== "active") return { kind: "inactive" } as const;
  const inspect = async (): Promise<Observation> => {
    try {
      return await port.inspect();
    } catch {
      // A stopped service or replaced scheduler cannot establish absence.
      return { kind: "unverified" };
    }
  };
  const observed = await inspect();
  const plan = planMailAssignmentCron({ ...current(), desired, observed });
  if (plan.kind !== "provision" && plan.kind !== "repair") return plan;
  try {
    await port.apply(plan, observed, desired);
  } catch {
    // A lost response is not proof the mutation failed. Never retry here.
  }
  const readback = await inspect();
  const verified = planMailAssignmentCron({ ...current(), desired, observed: readback });
  if (verified.kind === "inactive") return verified;
  if (verified.kind === "reuse" && (plan.kind === "provision" || plan.id === verified.id)) return verified;
  return { kind: "interrupted", reason: "readback_unverified" } as const;
}
