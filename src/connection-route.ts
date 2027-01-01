// Candidate source only; never authorizes disclosure or proves absence.
export function connectionRoute(q: {
  eligible: boolean; strategy: string | undefined; hinted: boolean;
  ordinaryScopedExact: boolean; fallbackAvailable: boolean;
  defaultOpen: boolean; maintenanceLock: boolean;
}) {
  if (!q.eligible) return "none";
  if (q.strategy === undefined && q.ordinaryScopedExact && q.hinted) return "hint";
  if (q.strategy !== "fast") return "none";
  if (q.hinted) return "hint";
  if (!q.fallbackAvailable) return "none";
  if (q.maintenanceLock) return "maintenance";
  return q.defaultOpen ? "default" : "none";
}
