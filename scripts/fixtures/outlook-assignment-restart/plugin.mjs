// Synthetic external service fixture. No live tools, account config, channel or model.
import assert from "node:assert/strict";
import { X509Certificate } from "node:crypto";
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DatabaseSync } from "node:sqlite";
import { activateOutlookAssignment, retireOutlookAssignment } from "../../../src/mail-assignment-activation.ts";
import { originalPrivateRecipient } from "../../../src/mail-assignment-delivery.ts";
import { createOutlookAdmissionRegistry } from "../../../src/mail-assignment-admission.ts";
import { createOutlookCronInspectionService } from "../../../src/mail-assignment-cron-service.ts";
import { MAIL_ASSIGNMENT_CRON_KEY, verifyMailAssignmentCoreJob } from "../../../src/mail-assignment-cron-payload.ts";
import { createPersistentOutlookAssignmentMcpService } from "../../../src/mail-assignment-mcp-service.ts";
import { startOutlookMcpListener } from "../../../src/mail-assignment-mcp-listener.ts";

const home = process.env.HOME;
assert.match(home, /^\/tmp\/assignment-proof-[a-zA-Z0-9]{6}$/);
assert.equal(process.env.OPENCLAW_CONFIG_PATH, join(home, "openclaw.json"));
const state = join(home, "state");
const phase = Number(process.env.PROOF_PHASE);
const file = name => readFileSync(join(home, name));
const record = effect => appendFileSync(join(home, "effects"), JSON.stringify({ phase, ...effect }) + "\n");
function route(folder) {
  assert.ok(["one", "two"].includes(folder));
  const id = folder === "one" ? "101" : "202";
  const target = { agentId: "main", sessionKey: "agent:main:fixture:" + folder, sessionId: "synthetic-" + folder };
  const recipient = originalPrivateRecipient({
    senderIsOwner: true, requesterSenderId: id, nativeChannelId: id, messageChannel: "telegram",
    deliveryContext: { channel: "telegram", accountId: "fixture", to: id },
  });
  return { target, recipient };
}

async function complete({ agentId, message, signal }) {
  signal.throwIfAborted();
  const { assignment, mail } = JSON.parse(message);
  const [, folder, number] = /^Synthetic notice (one|two)([12])$/.exec(mail.subject);
  const id = folder + number;
  record({ complete: id });
  assert.equal(agentId, "main");
  assert.equal(assignment.instructions, "Review " + folder);
  assert.equal(mail.bodyText, "For review only. Please check batch " + id + " this week.");
  return { text: JSON.stringify({ classification: "action_required", nextStep: "Inspect " + id,
    evidence: "check batch " + id, deadline: null, suggestedReply: null, uncertainty: null }) };
}

function recordingDelivery(cron) {
  const observed = new Set();
  return {
    inspectCron: () => cron.inspect(),
    observe(recipient) {
      // No new route evidence on restart, not a fresh confirmation or revocation.
      observed.add(recipient.chatId);
      return undefined;
    },
    async load(recipient) {
      const folder = recipient.chatId === "101" ? "one" : "two";
      assert.deepEqual(recipient, route(folder).recipient);
      assert.ok(observed.has(recipient.chatId));
      return {
        async sendText(text, signal) {
          signal.throwIfAborted();
          const id = folder + (phase === 4 ? "2" : "1");
          record({ send: id, chat: recipient.chatId });
          assert.equal(text, [
            "Outlook assignment " + folder,
            "Outlook default · immutable ID " + id,
            "Action outstanding at analysis", "Inspect " + id, "No verified deadline",
            "Evidence:\u200b check batch " + id,
          ].join("\n"));
          return { channel: "telegram", messageId: "fake-" + id, target: { kind: "chat", id: recipient.chatId } };
        },
      };
    },
  };
}
const intervalMs = 300_000;

export default {
  id: "assignment-proof",
  name: "Assignment proof",
  register(api) {
    const cron = createOutlookCronInspectionService(() => state, status => assert.equal(status, "matching"));
    const mcp = createPersistentOutlookAssignmentMcpService(async signal => {
      const db = new DatabaseSync(join(state, "assignments.sqlite"));
      const assertCurrent = () => signal.throwIfAborted();
      return {
        db, port: Number(process.env.PROOF_MCP_PORT),
        tls: { cert: file("server.crt"), key: file("server.key"), ca: file("ca.crt") },
        pins: () => [new X509Certificate(file("client.crt")).fingerprint256],
        sessionWork: {
          async run(id, work) {
            const [, folder] = /^host-(one|two)$/.exec(id);
            const { target } = route(folder);
            record({ borrow: folder });
            return { status: "completed", value: await work({ signal, target, assertCurrent }) };
          },
        },
        async loadPolicy(binding) {
          const folder = binding.assignmentId;
          const { target, recipient } = route(folder);
          assert.equal(binding.id, "host-" + folder);
          assert.equal(binding.folderId, folder);
          assert.equal(binding.connectionKey, "default");
          assert.deepEqual(binding.target, target);
          assert.deepEqual(binding.recipient, recipient);
          return { assertCurrent, tokenForExactBinding: async () => "synthetic-" + folder };
        },
        complete, delivery: recordingDelivery(cron),
        dispose() { db.close(); },
      };
    }, (port, tls, call, pins, signal) =>
      startOutlookMcpListener(port, tls, async (name, args, authority) => {
        const response = await call(name, args, authority);
        appendFileSync(join(home, "ticks"), JSON.stringify({ phase, name, args, response }) + "\n");
        return response;
      }, pins, signal));

    api.registerService({
      id: "assignment-proof",
      async start(ctx) {
        try {
          assert.equal(process.env.OPENCLAW_STATE_DIR, state);
          assert.ok([1, 2, 3, 4, 5].includes(phase));
          await cron.start(ctx);
          const list = async () => (await ctx.getCron().list({ includeDisabled: true }))
            .filter(j => j.declarationKey === MAIL_ASSIGNMENT_CRON_KEY);
          const before = (await list()).length;
          assert.equal(before, phase === 1 ? 0 : 1);
          const stages = [];
          const db = new DatabaseSync(join(state, "assignments.sqlite"));
          try {
            if (phase === 1) {
              for (const folderId of ["one", "two"]) {
                const { target, recipient } = route(folderId);
                const host = { async admit() { return { recoverable: true, target }; } };
                const binding = { id: "host-" + folderId, assignmentId: folderId, target, recipient,
                  folderId, connectionKey: "default", analysisAgentId: "main" };
                const draft = { connectionKey: "default", folderId, folderPath: folderId,
                  agentId: "main", sender: "", subjectContains: "", assignment: "Review " + folderId,
                  expectedOutput: "fixture", recipient: target.sessionId, delivery: "prompt" };
                // Accelerate only the assignment due clock, not the actual Core schedule.
                assert.equal(await activateOutlookAssignment(db, [host, binding, "outlook_assignment_activate", () => {}],
                  { dueMs: 0, intervalMs: 1 }, draft, async () => {
                    const status = await cron.stage({ activate: true, agentId: "main", intervalMs, assertCurrent() {} });
                    assert.equal(status, "matching");
                    const jobs = await list();
                    assert.equal(jobs.length, 1);
                    stages.push(jobs[0].id);
                  }), true);
              }
            }
            const registry = createOutlookAdmissionRegistry(db);
            assert.equal(Boolean(registry.borrow("one")), phase < 4);
            assert.ok(registry.borrow("two"));
          } finally { db.close(); }
          assert.equal(await cron.inspect(), "matching");
          const jobs = await list();
          assert.equal(jobs.length, 1);
          const id = jobs[0].id;
          assert.equal(verifyMailAssignmentCoreJob(jobs, {
            id, declarationKey: MAIL_ASSIGNMENT_CRON_KEY, agentId: "main", intervalMs,
          }), "matching");
          if (phase === 5) {
            // Operator actions only in the disposable Gateway. Authorize the
            // plugin controller for the exact saved ID, never by job name.
            const core = ctx.getCron();
            const other = await core.add({
              name: "Unrelated fixture", enabled: false, agentId: "main",
              sessionTarget: "isolated", wakeMode: "now",
              schedule: { kind: "every", everyMs: intervalMs, expr: "" },
              payload: { kind: "script", script: "return {};" }, delivery: { mode: "none" },
            });
            const unrelated = async () => (await core.list({ includeDisabled: true })).find(j => j.id === other.id);
            const untouched = structuredClone(await unrelated());
            assert.ok(untouched && other.id !== id);
            const repair = () => cron.stage({ activate: true, replaceMissingId: id,
              agentId: "main", intervalMs, assertCurrent() { assert.equal(phase, 5); } });
            await core.update(id, { enabled: false });
            assert.equal(await cron.inspect(), "disabled");
            assert.equal(await repair(), "unverified");
            assert.equal((await list())[0].enabled, false);
            await core.update(id, { enabled: true, schedule: { kind: "every", everyMs: 600_000, expr: "" } });
            assert.equal(await cron.inspect(), "drift");
            assert.equal(await repair(), "unverified");
            assert.equal((await list())[0].schedule.everyMs, 600_000);
            await core.remove(id);
            assert.equal(await cron.inspect(), "unverified");
            assert.deepEqual(await list(), []);
            assert.equal(await repair(), "matching");
            assert.equal(await repair(), "unverified");
            assert.equal(await cron.inspect(), "matching");
            const replaced = await list();
            assert.equal(replaced.length, 1);
            assert.notEqual(replaced[0].id, id);
            assert.deepEqual(await unrelated(), untouched);
            writeFileSync(join(home, "ready-5"), JSON.stringify({ id, replacement: replaced[0].id, otherId: other.id }));
            return;
          }
          await mcp.start();
          writeFileSync(join(home, "ready-" + phase), JSON.stringify({ before, stages, id }));
        } catch (error) {
          writeFileSync(join(home, "failed-" + phase), String(error.stack));
          throw error;
        }
      },
      async stop() {
        cron.stop();
        await mcp.stop();
        // Revoke after the replay-only tick, before the next cold start.
        if (phase === 3) {
          const db = new DatabaseSync(join(state, "assignments.sqlite"));
          try {
            assert.equal(retireOutlookAssignment(db, "one", "host-one", () => {}), true);
            writeFileSync(join(home, "retired"), "one");
          } finally { db.close(); }
        }
      },
    });
  },
};
