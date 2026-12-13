import type { DatabaseSync } from "node:sqlite";
import { randomBytes } from "node:crypto";
import { createOutlookAdmissionRegistry } from "./mail-assignment-admission.js";
import { pauseOutlookAssignment, retireOutlookAssignment } from "./mail-assignment-activation.js";
import { readNativeAuthority } from "./mail-assignment-cron-rpc.js";
import { createMailAssignmentLedger } from "./mail-assignment-ledger.js";
import { previewMailAssignment, type MailAssignmentDraft } from "./mail-assignment-draft.js";

type Runtime = { db: DatabaseSync; inspectCron(): Promise<string>; assertCurrent(): void };
type Proposal = Omit<MailAssignmentDraft, "folderPath" | "recipient">;
type Request = { params: unknown; respond(ok: boolean, payload?: unknown, error?: { code: string; message: string }): void };

// Personal Control UI authority is not a private transport or a live tool invocation.
// Transfer only a short-lived proposal. Never accept a destination from this RPC.
export function createAssignmentUi(get: () => Runtime | undefined, authority = readNativeAuthority, now = Date.now) {
  type Revision = { agentId: string; assignmentId: string; epoch: number } &
    Partial<Omit<Proposal, "agentId" | "connectionKey" | "folderId">>;
  const drafts = new Map<string, { owner: string; expires: number; proposal: Proposal | Revision }>();
  function prune() {
    for (const [key, draft] of drafts) if (draft.expires <= now()) drafts.delete(key);
  }
  return {
    take(id: string, owner: string | undefined, agent: string) {
      prune();
      const entry = drafts.get(id);
      if (!entry || !owner || entry.owner !== owner || entry.proposal.agentId !== agent) throw Error("assignment_draft_unavailable");
      drafts.delete(id);
      return entry.proposal;
    },
    async handle({ params, respond }: Request) {
      try {
        const session = await authority();
        const owner = session?.personProfileId;
        if (!session || !owner || !session.scopes.includes("operator.admin")) throw Error();
        await session.revalidate();
        const runtime = get();
        if (!runtime || !params || Object.getPrototypeOf(params) !== Object.prototype) throw Error();
        const assert = () => { session.assertCurrent(); runtime.assertCurrent(); };
        assert();
        const p = params as Record<string, unknown>;
        const handoff = (proposal: Proposal | Revision) => {
          prune();
          if (drafts.size >= 128) throw Error();
          const draftId = randomBytes(16).toString("hex");
          drafts.set(draftId, { owner, proposal: structuredClone(proposal), expires: now() + 300_000 });
          const timer = setTimeout(() => drafts.delete(draftId), 300_000);
          timer.unref();
          respond(true, { draftId });
        };
        if (p.action === "prepare") {
          const d = p.draft as Proposal;
          const fields = ["agentId", "connectionKey", "folderId", "sender", "subjectContains", "assignment", "expectedOutput", "delivery"] as const;
          if (!d || Object.keys(d).length !== fields.length || fields.some(k => typeof d[k] !== "string") ||
              !/^[a-z0-9][a-z0-9_-]{0,63}$/.test(d.agentId) || !/^(?:default|named:[a-z][a-z0-9-]{0,62})$/.test(d.connectionKey) ||
              d.sender.length > 120 || d.subjectContains.length > 80 || d.assignment.length > 400 || d.expectedOutput.length > 200 ||
              !previewMailAssignment({ ...d, recipient: "pending", folderPath: d.folderId },
                [{ key: d.connectionKey, label: d.connectionKey }], [d.agentId]).ok) throw Error();
          handoff(d);
          return;
        }
        const { db } = runtime;
        const registry = createOutlookAdmissionRegistry(db);
        if (p.action === "list") {
          const cron = await runtime.inspectCron();
          await session.revalidate();
          assert();
          const ledger = createMailAssignmentLedger(db);
          const assignments = [];
          for (const row of db.prepare("SELECT assignment_id FROM assignment_admission WHERE revoked=0").all()) {
            const assignmentId = String(row.assignment_id);
            const saved = registry.borrow(assignmentId, true);
            if (saved?.binding.recipient?.profileId !== owner) continue;
            const health = ledger.health(assignmentId);
            const status = saved.paused ? "paused" : !health || cron !== "matching" || health.checkInterrupted ||
              (!health.baselineEstablished && health.possibleGap) ? "interrupted" : health.baselineEstablished ? "tracking" : "initializing";
            assignments.push({ assignmentId, agent: saved.binding.analysisAgentId, connection: saved.binding.connectionKey,
              epoch: saved.epoch, status, health });
          }
          assert();
          respond(true, { assignments });
          return;
        }
        const id = p.assignmentId;
        if (typeof id !== "string" || !/^[a-f0-9]{32}$/.test(id)) throw Error();
        const saved = registry.borrow(id, true);
        if (saved?.binding.recipient?.profileId !== owner || saved.epoch !== p.epoch) throw Error();
        if (p.action === "revise" && saved.paused) {
          const proposal: Revision = { agentId: saved.binding.analysisAgentId, assignmentId: id, epoch: saved.epoch };
          if (p.changes !== undefined) {
            const changes = p.changes as Record<string, unknown>;
            if (!changes || Object.keys(changes).some(key => !["assignment", "expectedOutput", "sender", "subjectContains", "delivery"].includes(key))) throw Error();
            for (const [key, limit] of [["assignment", 400], ["expectedOutput", 200], ["sender", 120], ["subjectContains", 80]] as const) {
              const value = changes[key];
              if (value === undefined) continue;
              if (typeof value !== "string" || value.length > limit) throw Error();
              proposal[key] = value;
            }
            if (changes.delivery !== undefined) {
              if (changes.delivery !== "prompt" && changes.delivery !== "digest") throw Error();
              proposal.delivery = changes.delivery;
            }
          }
          handoff(proposal);
          return;
        }
        if (p.action === "pause" && !saved.paused) {
          if (!pauseOutlookAssignment(db, id, saved.binding.id, assert)) throw Error();
        } else if (p.action === "disable" && saved.paused && p.confirm === id) {
          if (!retireOutlookAssignment(db, id, saved.binding.id, assert)) throw Error();
        } else throw Error();
        respond(true, { ok: true });
      } catch {
        respond(false, undefined, { code: "INVALID_REQUEST", message: "Personal assignment control unavailable. Refresh or use the original private chat." });
      }
    },
  };
}
