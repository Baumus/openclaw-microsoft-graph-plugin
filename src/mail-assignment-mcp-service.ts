import { startOutlookMcpListener } from "./mail-assignment-mcp-listener.js";
import { createScheduledOutlookAssignmentMcpHandler } from "./mail-assignment-mcp.js";

type Scheduled = Parameters<typeof createScheduledOutlookAssignmentMcpHandler>;
type Listener = Parameters<typeof startOutlookMcpListener>;
type Runtime = {
  port: number;
  tls: Listener[1];
  pins: Listener[3];
  due: Scheduled[0];
  dependencies: Scheduled[1];
  dispose(): void | Promise<void>;
};

/** The runtime provider opens only previously authorized, private state. A
 * missing runtime keeps the service inert; it never creates grants or jobs. */
export function createOutlookAssignmentMcpService(
  load: (signal: AbortSignal) => Promise<Runtime | undefined>,
  listen = startOutlookMcpListener,
) {
  let active: { lifetime: AbortController; settled: Promise<void> } | undefined;
  const stop = async () => {
    const current = active;
    if (!current) return;
    current.lifetime.abort();
    try { await current.settled; }
    finally { if (active === current) active = undefined; }
  };
  return {
    id: "microsoft-graph-outlook-assignment-mcp",
    async start() {
      if (active) throw Error("outlook_assignment_mcp_already_started");
      const lifetime = new AbortController();
      let ready!: () => void;
      let failed!: (error: unknown) => void;
      const startup = new Promise<void>((resolve, reject) => { ready = resolve; failed = reject; });
      const settled = Promise.resolve().then(async () => {
        let runtime: Runtime | undefined;
        let listener: Awaited<ReturnType<typeof listen>> | undefined;
        try {
          runtime = await load(lifetime.signal);
          if (!runtime) { ready(); return; }
          lifetime.signal.throwIfAborted();
          listener = await listen(runtime.port, runtime.tls,
            createScheduledOutlookAssignmentMcpHandler(runtime.due, runtime.dependencies),
            runtime.pins, lifetime.signal);
          ready();
          if (!lifetime.signal.aborted) {
            await new Promise<void>(resolve => lifetime.signal.addEventListener("abort", () => resolve(), { once: true }));
          }
        } catch (error) {
          failed(error);
        } finally {
          try { await listener?.stop(); }
          finally { await runtime?.dispose(); }
        }
      });
      // Stop owns cleanup errors. Observe now to avoid an unhandled rejection.
      void settled.catch(() => {});
      active = { lifetime, settled };
      try { await startup; }
      catch (error) { await stop(); throw error; }
    },
    stop,
  };
}

type ResolvePolicy = Parameters<typeof import("./mail-assignment-dispatch.js").createActivatedOutlookAssignmentResolver>[2];

/** Compose the persistent stores once per listener generation. The host owns
 * credential/policy resolution and the lifetime of the opened private DB. */
export function createPersistentOutlookAssignmentMcpService(
  load: (signal: AbortSignal) => Promise<(Pick<Runtime, "port" | "tls" | "pins" | "dispose"> & {
    db: import("node:sqlite").DatabaseSync;
    sessionWork?: Scheduled[1]["sessionWork"];
    standingPolicy?: import("./mail-assignment-standing.js").StandingPolicy;
    complete: Scheduled[1]["complete"];
    delivery?: Scheduled[1]["delivery"];
    loadPolicy: ResolvePolicy;
  }) | undefined>,
  listen = startOutlookMcpListener,
) {
  return createOutlookAssignmentMcpService(async signal => {
    const config = await load(signal);
    if (!config) return undefined;
    try {
      const [{ createOutlookAdmissionRegistry }, { createActivatedOutlookDraftStore, retireOutlookAssignment },
        { createMailAssignmentDueStore }, { createMailAssignmentLedger }, { createActivatedOutlookAssignmentResolver }] =
        await Promise.all([
          import("./mail-assignment-admission.js"), import("./mail-assignment-activation.js"),
          import("./mail-assignment-due.js"), import("./mail-assignment-ledger.js"), import("./mail-assignment-dispatch.js"),
        ]);
      signal.throwIfAborted();
      const ledger = createMailAssignmentLedger(config.db);
      const registry = createOutlookAdmissionRegistry(config.db);
      const drafts = createActivatedOutlookDraftStore(config.db);
      const due = createMailAssignmentDueStore(config.db);
      const cleanup = setInterval(() => {
        try { ledger.sweep(); } catch { /* Retry on next sweep or startup; no data in logs. */ }
      }, 60_000);
      cleanup.unref();
      signal.addEventListener("abort", () => clearInterval(cleanup), { once: true });
      return {
        port: config.port, tls: config.tls, pins: config.pins, dispose() { clearInterval(cleanup); return config.dispose(); },
        due,
        dependencies: {
          ledger, delivery: config.delivery,
          retireRecipient(id, admissionId) {
            retireOutlookAssignment(config.db, id, admissionId, () => signal.throwIfAborted());
          },
          service: config.standingPolicy ? { standingPolicy: config.standingPolicy, signal } : undefined,
          sessionWork: config.sessionWork, complete: config.complete,
          resolveCurrent: createActivatedOutlookAssignmentResolver(
            registry, drafts, config.loadPolicy,
          ),
        },
      };
    } catch (error) {
      await config.dispose();
      throw error;
    }
  }, listen);
}

type RuntimeSource = Parameters<typeof createPersistentOutlookAssignmentMcpService>[0];
type GraphLoader = typeof import("./mail-assignment-graph-policy.js").createOutlookAssignmentGraphPolicyLoader;

/** Production composition: callers supply transport and native host work,
 * not their own Graph credential or scope resolver. */
export function createGraphBackedOutlookAssignmentMcpService(
  load: (signal: AbortSignal) => Promise<(Omit<NonNullable<Awaited<ReturnType<RuntimeSource>>>, "loadPolicy" | "sessionWork"> &
    { standingPolicy: import("./mail-assignment-standing.js").StandingPolicy }) | undefined>,
  getConfig: Parameters<GraphLoader>[0],
  stateDir: Parameters<GraphLoader>[1],
) {
  return createPersistentOutlookAssignmentMcpService(async signal => {
    const { createOutlookAssignmentGraphPolicyLoader } = await import("./mail-assignment-graph-policy.js");
    signal.throwIfAborted();
    const runtime = await load(signal);
    if (!runtime) return undefined;
    if (typeof runtime.standingPolicy !== "function") {
      await runtime.dispose();
      throw Error("assignment_service_denied");
    }
    return { ...runtime, sessionWork: undefined, loadPolicy: createOutlookAssignmentGraphPolicyLoader(getConfig, stateDir) };
  });
}
