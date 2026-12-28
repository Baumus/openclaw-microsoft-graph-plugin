import { createHash } from "node:crypto";
import { normalizedCriteria } from "./continuation.js";

const digest = (value: unknown) => createHash("sha256").update(normalizedCriteria(value)).digest("hex");
type Attempt = { payload: string; expires: number; pending: boolean; id?: string };
const attempts = new Map<string, Attempt>();

// Store no invitation content. Reserve synchronously immediately before POST.
export function calendarAttempt(scope: unknown[], payload: Record<string, unknown>, reserve = true, now = Date.now()) {
  const fingerprint = digest(payload);
  const key = digest([scope, payload.transactionId ?? fingerprint]);
  for (const [k, item] of attempts) if (!item.pending && item.expires <= now) attempts.delete(k);
  const previous = attempts.get(key);
  if (previous) {
    if (previous.payload !== fingerprint) return { state: "mismatch" } as const;
    return { state: "existing", attempt: previous, key } as const;
  }
  if (!reserve) return { state: "absent" } as const;
  if (attempts.size >= 4096) return { state: "capacity" } as const;
  const attempt: Attempt = { payload: fingerprint, expires: now + 86400000, pending: true };
  attempts.set(key, attempt);
  return { state: "new", attempt, key } as const;
}
