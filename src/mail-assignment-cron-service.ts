import { constants } from "node:fs";
import { lstat, mkdir, open } from "node:fs/promises";
import { dirname, join } from "node:path";
import { MAIL_ASSIGNMENT_CRON_KEY, inspectMailAssignmentCoreCron } from "./mail-assignment-cron-payload.js";
import { createMailAssignmentCronStore, readMailAssignmentCronBinding } from "./mail-assignment-cron-store.js";

import { reconcileOutlookCronBinding } from "./mail-assignment-cron-controller.js";

type GetCron = Parameters<typeof reconcileOutlookCronBinding>[0];
type Stage = NonNullable<Parameters<typeof reconcileOutlookCronBinding>[3]>;

export function createOutlookCronInspectionService(stateDir: () => string, report: (status: string) => void) {
  let lifetime: AbortController | undefined;
  let getCron: GetCron | undefined;
  const storePath = () => join(stateDir(), "plugin-data", "microsoft-graph", "assignments", "cron.sqlite");
  async function inspect(owner: AbortController, cron: GetCron | undefined) {
    try {
      const path = storePath();
      const stat = await lstat(path).catch((error: NodeJS.ErrnoException) => {
        if (error.code === "ENOENT") return undefined;
        throw error;
      });
      owner.signal.throwIfAborted();
      if (!stat) return "not_configured" as const;
      if (!stat.isFile() || stat.nlink !== 1 || (stat.mode & 0o077)) throw Error("unsafe_assignment_cron_store");
      const { DatabaseSync } = await import("node:sqlite");
      owner.signal.throwIfAborted();
      const db = new DatabaseSync(path, { readOnly: true });
      let saved;
      try { saved = readMailAssignmentCronBinding(db, MAIL_ASSIGNMENT_CRON_KEY); }
      finally { db.close(); }
      return saved.kind === "verified" && cron
        ? await inspectMailAssignmentCoreCron(cron, saved.binding, owner.signal)
        : "unverified" as const;
    } catch {
      return "unverified" as const;
    }
  }
  return {
    id: "microsoft-graph-outlook-cron-inspection",
    async start(ctx: { getCron?: GetCron }) {
      lifetime?.abort();
      const owner = lifetime = new AbortController();
      getCron = ctx.getCron ? () => ctx.getCron?.() : undefined;
      const status = await inspect(owner, getCron);
      if (!owner.signal.aborted && status !== "not_configured") report(status);
    },
    /** Read current health without granting or repairing anything. */
    async inspect() {
      const owner = lifetime;
      if (!owner || owner.signal.aborted) return "unverified" as const;
      const status = await inspect(owner, getCron);
      return owner.signal.aborted ? "unverified" as const : status;
    },
    /** Call only from an authenticated, explicitly approved staging operation. */
    async stage(grant: Stage) {
      const owner = lifetime;
      const cron = getCron;
      if (!owner || !cron) return "unverified";
      const assertCurrent = () => {
        owner.signal.throwIfAborted();
        grant.assertCurrent();
      };
      try {
        assertCurrent();
        if (!cron()) return "unverified";
        const path = storePath();
        const parent = dirname(path);
        await mkdir(parent, { recursive: true, mode: 0o700 });
        const stat = await lstat(parent);
        if (!stat.isDirectory() || (stat.mode & 0o077)) return "unverified";
        assertCurrent();
        const file = await open(path, constants.O_CREAT | constants.O_RDWR | constants.O_NOFOLLOW, 0o600);
        try {
          const info = await file.stat();
          if (!info.isFile() || info.nlink !== 1 || (info.mode & 0o077)) return "unverified";
          const { DatabaseSync } = await import("node:sqlite");
          assertCurrent();
          const db = new DatabaseSync(path);
          try {
            return await reconcileOutlookCronBinding(cron, createMailAssignmentCronStore(db), owner.signal, {
              ...grant, assertCurrent,
            });
          } finally { db.close(); }
        } finally { await file.close(); }
      } catch {
        return "unverified";
      }
    },
    stop() { lifetime?.abort(); getCron = undefined; },
  };
}
