type TickAuthority = { signal: AbortSignal; assertCurrent: () => void };
type TickDependencies = {
  // Resolve only the authenticated automation's due assignments, in fair due order.
  listDue: (limit: number, authority: TickAuthority) => Promise<readonly string[]>;
  // Recheck the exact assignment and its current grant immediately before each effect.
  runIfAuthorized: (id: string, authority: TickAuthority) => Promise<"ran" | "skipped">;
};

const maxPerTick = 8;

/** Internal MCP handler core. Transport must supply a verified automation identity,
 * not construct authority from request parameters or mere reachability.
 */
export async function tickMailAssignments(input: unknown, authority: TickAuthority, deps: TickDependencies) {
  if (!input || Object.getPrototypeOf(input) !== Object.prototype || Reflect.ownKeys(input).length) {
    throw new Error("invalid_assignment_tick_input");
  }
  function guard() {
    authority.signal.throwIfAborted();
    authority.assertCurrent();
  }
  guard();
  const ids = await deps.listDue(maxPerTick, authority);
  guard();
  if (ids.length > maxPerTick) throw new Error("assignment_tick_limit");
  const totals = { ran: 0, skipped: 0, failed: 0 };
  for (const id of new Set(ids)) {
    guard();
    const outcome = await deps.runIfAuthorized(id, authority).catch(() => "failed" as const);
    guard();
    totals[outcome]++;
  }
  return totals;
}
