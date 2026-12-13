// Synthetic external service fixture. No live tools, account config, channel or model.
import assert from "node:assert/strict";
import { X509Certificate } from "node:crypto";
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DatabaseSync } from "node:sqlite";
import { retireOutlookAssignment } from "../../../src/mail-assignment-activation.ts";
import { createAssignmentTools } from "../../../src/mail-assignment-tools.ts";
import { assignmentServicePolicy } from "../../../src/mail-assignment-standing.ts";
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
  const context = {
    senderIsOwner: true, requesterSenderId: id, nativeChannelId: id, messageChannel: "telegram",
    deliveryContext: { channel: "telegram", accountId: "fixture", to: id },
  };
  return { target, context, recipient: originalPrivateRecipient(context) };
}

// Policy input only: never enable a channel or model in the Gateway profile.
const model = "fixture/test";
const ownerSetup = process.env.PROOF_OWNER_SETUP === "true";
const folders = ["one", "two"];
const senders = folders.map(folder => route(folder).recipient.senderId);
const serviceConfig = ownerSetup ? { outlookAssignmentOwnerSetup: true } : {
  outlookAssignmentServiceGrants: folders.map(folderId => ({
    telegramAccountId: "fixture", telegramSenderId: route(folderId).recipient.senderId,
    agentId: "main", model, connectionKey: "default", folderId,
  })),
};
const cfg = {
  commands: { ownerAllowFrom: senders.map(id => "telegram:" + id) },
  agents: { entries: { main: { model } } },
  channels: { telegram: { accounts: { fixture: {
    dmPolicy: "allowlist", allowFrom: senders,
  } } } },
  plugins: { entries: { "microsoft-graph": {
    enabled: true, subagent: { allowModelOverride: true, allowedModels: [model] },
    config: { enabled: true, ...serviceConfig },
  } } },
};

// Only interactive tools see this synthetic live invocation; ticks have no session host.
async function approve(db, cron, standingPolicy, folderId, listJobs) {
  const { target, context } = route(folderId);
  const call = { ...target, callId: "approve-" + folderId };
  const signal = new AbortController().signal;
  const assertCurrent = () => signal.throwIfAborted();
  const host = {
    async withCurrent(input, run) {
      assert.equal(input.agentId, target.agentId);
      assert.equal(input.sessionKey, target.sessionKey);
      assert.ok(input.toolName === "outlook_assignment_activate" || (!ownerSetup && input.toolName === "outlook_assignment_sample"));
      return run({ target, signal, assertCurrent });
    },
  };
  const tools = createAssignmentTools({
    db, cron, standingPolicy, host, assertCurrent, complete, delivery: recordingDelivery(cron),
    async policy(binding) {
      assert.equal(binding.folderId, folderId);
      return { assertCurrent, tokenForExactBinding: async () => "synthetic-" + folderId };
    },
  });
  const { reviewId } = await tools.review({ connectionKey: "default", folderId, delivery: "prompt",
    assignment: "Review " + folderId, expectedOutput: "fixture" }, call, context, assertCurrent, signal);
  if (!ownerSetup && folderId === "one") {
    // Separate one-off preview, not a scheduled read or an approval to activate.
    const name = "outlook_assignment_sample";
    const sample = { reviewId, messageId: "one0" };
    const preview = { ...call, callId: "preview" };
    const approval = tools.before(sample, preview, name).requireApproval;
    assert.ok(approval.description.includes(model));
    approval.onResolution("allow-once");
    assert.equal((await tools.test(name, sample, preview, context, assertCurrent, signal)).kind, "preview");
  }
  const writes = () => db.prepare("SELECT total_changes() AS writes").get().writes;
  const activate = invocation => tools.activate({ reviewId }, invocation, context, assertCurrent, signal);
  if (ownerSetup && folderId === "one") {
    const denied = { ...call, callId: "deny-" + folderId };
    tools.before({ reviewId }, denied).requireApproval.onResolution("deny");
    await assert.rejects(activate(denied), /assignment_activation_approval_required/);
    // This fresh connection covers review and denial, before any assignment exists.
    assert.equal(writes(), 0);
    assert.deepEqual(await listJobs(), []);
  }
  const { requireApproval } = tools.before({ reviewId }, call);
  assert.ok(requireApproval.description.includes(model));
  assert.deepEqual(requireApproval.allowedDecisions, ["allow-once", "deny"]);
  requireApproval.onResolution("allow-once");
  const { assignmentId } = await activate(call);
  const afterActivation = writes();
  await assert.rejects(activate(call), /assignment_review_unavailable/);
  assert.throws(() => tools.before({ reviewId }, call), /assignment_review_unavailable/);
  assert.equal(writes(), afterActivation);
  const { binding } = createOutlookAdmissionRegistry(db).borrow(assignmentId);
  assert.equal(binding.standing.duration, "until-revoked");
  assert.equal(binding.standing.model, model);
  return { assignmentId, id: binding.id, digest: binding.standing.digest };
}

async function complete({ agentId, message, signal, model: pinned }) {
  assert.equal(pinned, model);
  signal.throwIfAborted();
  const { assignment, mail } = JSON.parse(message);
  const [, folder, number] = /^Synthetic notice (one|two)([012])$/.exec(mail.subject);
  const id = folder + number;
  record(number === "0" ? { preview: id, model: pinned } : { complete: id, model: pinned });
  assert.equal(agentId, "main");
  assert.equal(assignment.instructions, "Review " + folder);
  assert.equal(mail.bodyText, "For review only. Please check batch " + id + " this week.");
  return { text: JSON.stringify({ classification: "action_required", nextStep: "Inspect " + id,
    evidence: "check batch " + id, deadline: null, suggestedReply: null, uncertainty: null }) };
}

function recordingDelivery(cron, assignments) {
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
            "Outlook assignment " + assignments[folder].assignmentId,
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
    const resolvePolicy = scope => assignmentServicePolicy(cfg, scope,
      r => api.runtime.channel.routing.resolveAgentRoute({ cfg, channel: "telegram", accountId: r.accountId,
        peer: { kind: "direct", id: r.senderId } }).agentId,
      agentId => {
        const ref = api.runtime.modelConfig.resolveDefaultModelForAgent({ cfg, agentId });
        return ref.provider + "/" + ref.model;
      });
    const standingPolicy = scope => {
      const policy = resolvePolicy(scope);
      if (ownerSetup) {
        assert.ok(!Object.hasOwn(cfg.plugins.entries["microsoft-graph"].config, "outlookAssignmentServiceGrants"));
        assert.equal(policy.ownerSetup, true);
      }
      return policy;
    };
    let assignments;
    const mcp = createPersistentOutlookAssignmentMcpService(async signal => {
      const db = new DatabaseSync(join(state, "assignments.sqlite"));
      const assertCurrent = () => signal.throwIfAborted();
      return {
        db, port: Number(process.env.PROOF_MCP_PORT),
        tls: { cert: file("server.crt"), key: file("server.key"), ca: file("ca.crt") },
        pins: () => [new X509Certificate(file("client.crt")).fingerprint256],
        standingPolicy,
        async loadPolicy(binding) {
          const folder = binding.folderId;
          const { target, recipient } = route(folder);
          assert.equal(binding.assignmentId, assignments[folder].assignmentId);
          assert.equal(binding.id, assignments[folder].id);
          assert.equal(binding.standing.digest, assignments[folder].digest);
          record({ resolve: folder });
          assert.equal(binding.connectionKey, "default");
          assert.deepEqual(binding.target, target);
          assert.deepEqual(binding.recipient, recipient);
          return { assertCurrent, tokenForExactBinding: async () => "synthetic-" + folder };
        },
        complete, delivery: recordingDelivery(cron, assignments),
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
              assignments = {};
              for (const folderId of folders) {
                assignments[folderId] = await approve(db, cron, standingPolicy, folderId, list);
                assert.equal((await list()).length, 1);
                // Re-stage the shared trigger to check idempotence even if activation reused it.
                assert.equal(await cron.stage({ activate: true, agentId: "main", intervalMs, assertCurrent() {} }), "matching");
                const jobs = await list();
                assert.equal(jobs.length, 1);
                stages.push(jobs[0].id);
              }
              writeFileSync(join(home, "approved"), JSON.stringify(assignments), { flag: "wx" });
            } else {
              assignments = JSON.parse(file("approved"));
            }
            const registry = createOutlookAdmissionRegistry(db);
            assert.equal(Boolean(registry.borrow(assignments.one.assignmentId)), phase < 4);
            assert.ok(registry.borrow(assignments.two.assignmentId));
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
          writeFileSync(join(home, "ready-" + phase), JSON.stringify({ ownerSetup, before, stages, id }));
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
            assert.equal(retireOutlookAssignment(db, assignments.one.assignmentId, assignments.one.id, () => {}), true);
            writeFileSync(join(home, "retired"), "one");
          } finally { db.close(); }
        }
      },
    });
  },
};
