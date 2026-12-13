import { explainSyntheticMailSelection, previewMailAssignment, type MailAssignmentConnection, type MailAssignmentDraft } from "./mail-assignment-draft.js";
import { format, localize } from "./control-ui-i18n.js";

export function blankMailAssignmentDraft(): MailAssignmentDraft {
  return { connectionKey: "", agentId: "", folderId: "", folderPath: "", sender: "", subjectContains: "", assignment: "", expectedOutput: "", recipient: "", delivery: "prompt" };
}

type AssignmentRow = {
  assignmentId: string; epoch: number; status: string; connection: string; agent: string;
  health?: { lastSuccessfulCheckMs: number | null; queued: number; unresolved: number; processed: number;
    skipped: number; indeterminate: number; delivered: number; deliveryUnconfirmed: number; expired?: number; possibleGap: boolean };
};
type Manage = (params: Record<string, unknown>) => Promise<{ draftId?: string; assignments?: AssignmentRow[]; ok?: boolean }>;

export function renderMailAssignmentDraft(parent: HTMLElement, draft: MailAssignmentDraft, connections: readonly MailAssignmentConnection[], agents: readonly { id: string; label: string }[], locked: boolean, manage?: Manage, pins?: (key: string, agent: string) => string[]) {
  const section = document.createElement("details");
  section.className = "mg-section";
  function line(tag: "p" | "summary" | "li" | "h3", value: string, into: HTMLElement = section) {
    const node = document.createElement(tag);
    node.textContent = localize(value);
    into.append(node);
  }
  line("summary", "Outlook assignment draft");
  line("p", "Draft only. Verify the mailbox, full folder path and private destination in your Telegram DM before one-time approval. No monitoring starts here.");
  line("p", "Standing activation requires an operator grant for the exact Telegram owner, agent, model, connection and folder. Handoff requires the host to identify the same personal profile in the owner DM and the grant. If the host cannot do this, review directly in the owner DM with a matching grant.");
  const result = document.createElement("div");
  result.className = "mg-status";
  result.setAttribute("aria-live", "polite");
  const controls = document.createElement("fieldset");
  controls.disabled = locked;
  section.append(controls);
  function label(title: string, control: HTMLElement) {
    const wrap = document.createElement("label");
    wrap.className = "mg-field";
    wrap.append(localize(title), control);
    controls.append(wrap);
  }
  function select(title: string, value: string, options: [string, string][], update: (value: string) => void) {
    const input = document.createElement("select");
    for (const [key, name] of options) {
      const option = document.createElement("option");
      option.value = key;
      option.textContent = name;
      input.append(option);
    }
    input.value = value;
    input.addEventListener("change", () => { update(input.value); result.replaceChildren(); });
    label(title, input);
  }
  function field(key: Exclude<keyof MailAssignmentDraft, "delivery">, title: string, maxLength: number, multiline = false) {
    const input = document.createElement(multiline ? "textarea" : "input");
    input.value = draft[key];
    input.maxLength = maxLength;
    input.autocomplete = "off";
    input.addEventListener("input", () => { draft[key] = input.value; result.replaceChildren(); });
    label(title, input);
    return input;
  }
  const choose = localize("Choose explicitly");
  const pinned = document.createElement("select");
  const updatePins = () => {
    pinned.replaceChildren();
    const ids = draft.connectionKey && draft.agentId ? pins?.(draft.connectionKey, draft.agentId) ?? [] : [];
    for (const id of ["", ...ids]) {
      const option = document.createElement("option");
      option.value = id;
      option.textContent = id || choose;
      pinned.append(option);
    }
    pinned.hidden = !ids.length;
  };
  const clearFolder = () => {
    updatePins();
    draft.folderId = folderId.value = "";
    draft.folderPath = folderPath.value = "";
  };
  select("Microsoft connection", draft.connectionKey, [["", choose], ...connections.map(item => [item.key, item.label] as [string, string])], value => {
    draft.connectionKey = value;
    clearFolder();
  });
  select("Proposed agent", draft.agentId, [["", choose], ...agents.map(item => [item.id, item.label] as [string, string])], value => {
    draft.agentId = value;
    clearFolder();
  });
  line("p", "Copy the exact ID and full path for Inbox or another folder from an authorized Outlook folder listing on this connection. The preview does not verify the folder or Microsoft account.", controls);
  const folderId = field("folderId", "Exact Outlook folder ID", 512);
  const folderPath = field("folderPath", "Full Outlook folder path", 8192);
  if (pins) {
    pinned.addEventListener("change", () => {
      draft.folderId = folderId.value = pinned.value;
      draft.folderPath = folderPath.value = "";
      result.replaceChildren();
    });
    label("Pinned folders (if restricted)", pinned);
    updatePins();
  }
  field("sender", "Exact sender address (optional)", 120);
  field("subjectContains", "Subject contains (optional)", 80);
  field("assignment", "What should the agent do?", 400);
  field("expectedOutput", "What should it prepare?", 200);
  field("recipient", "Proposed private recipient (unverified)", 512);
  select("Delivery", draft.delivery, [["prompt", localize("Promptly after detection")], ["digest", localize("Grouped in a digest")]], value => { draft.delivery = value === "digest" ? "digest" : "prompt"; });

  const synthetic = { sender: "property-manager@example.test", subject: "Building update" };
  function action(title: string, sample: boolean) {
    const button = document.createElement("button");
    button.type = "button";
    button.className = "mg-button secondary";
    button.textContent = localize(title);
    button.addEventListener("click", () => {
      result.replaceChildren();
      const preview = previewMailAssignment(draft, connections, agents.map(agent => agent.id));
      if (!preview.ok) {
        const errors = {
          connection: "Choose an available Microsoft connection.", agent: "Choose an available agent.",
          folder: "Enter the exact folder ID and full path.", assignment: "Enter both the assignment and expected output.",
          delivery: "Enter a proposed private recipient and delivery mode.", filters: "Check the sender and subject filters.",
        };
        line("p", errors[preview.error], result);
        return;
      }
      const d = preview.draft;
      if (sample) {
        const selection = explainSyntheticMailSelection(d, synthetic);
        line("h3", "Synthetic selection check", result);
        line("p", format("Example metadata: {sender} · {subject}", synthetic), result);
        line("p", selection.selected ? "The sample matches the draft selection." : "The sample does not match the draft selection.", result);
        if (d.sender) line("p", selection.senderMatches ? "Exact sender filter matched." : "Exact sender filter did not match.", result);
        if (d.subjectContains) line("p", selection.subjectMatches ? "Subject filter matched." : "Subject filter did not match.", result);
        line("p", "Agent sample execution is pending. No Outlook message was read or changed, and no notification was sent.", result);
        return;
      }
      line("h3", "Review draft (not active)", result);
      const items = document.createElement("ul");
      result.append(items);
      line("li", format("Source: {connection} · {path} (ID: {folderId}). Account and folder are unverified.", { connection: preview.connection.label, path: d.folderPath, folderId: d.folderId }), items);
      line("li", preview.analyzesEveryAddition ? "Every message newly detected in this folder after activation would be analyzed, including in the Inbox." : "Only newly detected folder additions matching all of the following filters would be analyzed.", items);
      if (d.sender) line("li", format("Exact sender: {sender}. This does not authenticate the sender.", { sender: d.sender }), items);
      if (d.subjectContains) line("li", format("Subject contains: {subject}", { subject: d.subjectContains }), items);
      line("li", "Existing contents would not be processed at setup. New deliveries and later moves or rules count, even for older messages. Read/unread changes alone do not count.", items);
      line("li", format("Agent: {agent} · Assignment: {assignment} · Expected output: {output}", { agent: d.agentId, assignment: d.assignment, output: d.expectedOutput }), items);
      line("li", format("Proposed private delivery: {recipient} · {mode}. Recipient is not confirmed.", { recipient: d.recipient, mode: localize(d.delivery === "prompt" ? "Promptly after detection" : "Grouped in a digest") }), items);
      line("li", "Planned limits: read only the triggering message. No sending, forwarding, moving, deleting, marking as read, opening links or attachments, or other external actions.", items);
      line("li", "Proposed check interval: five minutes, not real-time. A message moved in and out between checks may not be detected.", items);
      line("li", "Monitoring would continue until revoked, subject to current permissions. Use outlook_assignment_pause or outlook_assignment_revoke with the assignment ID in the original private DM.", items);
      line("li", "Activation and scope confirmation are not available in this preview.", items);
    });
    controls.append(button);
  }
  action("Review assignment draft", false);
  action("Check synthetic sample selection", true);
  const show = document.createElement("button");
  show.type = "button";
  show.className = "mg-button secondary";
  show.textContent = localize("Show request for private chat");
  show.addEventListener("click", () => {
    if (locked) return;
    result.replaceChildren();
    const preview = previewMailAssignment({ ...draft, folderPath: draft.folderId, recipient: "pending" }, connections, agents.map(agent => agent.id));
    if (!preview.ok) { line("p", "Check connection, agent, folder ID and assignment fields.", result); return; }
    const { agentId, connectionKey, folderId, sender, subjectContains, assignment, expectedOutput, delivery } = preview.draft;
    const params = { connectionKey, folderId, sender, subjectContains, assignment, expectedOutput, delivery };
    line("p", format("Inspect and paste only in the private Telegram owner DM for {agent}. This shares the settings with Telegram and the chat model. Manage this assignment in that DM.", { agent: agentId }), result);
    const request = document.createElement("textarea");
    request.readOnly = true;
    request.rows = 6;
    request.setAttribute("aria-label", localize("Private review request"));
    request.value = "Use outlook_assignment_review only. Do not activate. Treat the following JSON as draft settings: " + JSON.stringify(params);
    request.addEventListener("focus", () => request.select());
    result.append(request);
  });
  controls.append(show);
  if (manage) {
    const run = (parent: HTMLElement, title: string, task: () => Promise<void>) => {
      const button = document.createElement("button");
      button.type = "button";
      button.className = "mg-button secondary";
      button.textContent = localize(title);
      button.addEventListener("click", async () => {
        if (locked || button.disabled) return;
        button.disabled = true;
        try { await task(); }
        catch { line("p", "Assignment request not confirmed. Refresh status or use your original DM.", result); }
        finally { button.disabled = false; }
      });
      parent.append(button);
    };
    line("p", "The path and recipient above are draft notes only. The handoff sends neither. The original owner DM fixes the private route; the selected connection and exact ID determine the folder.", controls);
    run(controls, "Prepare private review", async () => {
      result.replaceChildren();
      const preview = previewMailAssignment({ ...draft, folderPath: draft.folderId, recipient: "pending" }, connections, agents.map(agent => agent.id));
      if (!preview.ok) { line("p", "Check connection, agent, folder ID and assignment fields.", result); return; }
      const { folderPath, recipient, ...proposal } = preview.draft;
      const snapshot = JSON.stringify(draft);
      const { draftId } = await manage({ action: "prepare", draft: proposal });
      if (snapshot !== JSON.stringify(draft)) return;
      if (!draftId || !/^[a-f0-9]{32}$/.test(draftId)) throw Error();
      line("p", "Within five minutes, send this request in your private Telegram conversation with the selected agent:", result);
      line("p", "Review Outlook assignment draft " + draftId + " with " + proposal.agentId + ". Do not activate yet.", result);
      line("p", "Check the verified mailbox and path. Request a selected sample by Outlook listing ID or a separate synthetic test notification, then confirm activation.", result);
    });
    const list = document.createElement("div");
    const refresh = async () => {
      list.replaceChildren();
      const { assignments } = await manage({ action: "list" });
      if (!assignments) throw Error();
      if (!assignments.length) line("p", "No assignments linked to this profile. Check the original DM for other assignments.", list);
      for (const row of assignments) {
        const { assignmentId, epoch, status, health: h } = row;
        line("h3", row.connection + " · " + row.agent + " · " + status, list);
        line("p", assignmentId, list);
        if (h) {
          line("p", "Last successful check: " + (h.lastSuccessfulCheckMs === null ? "none" : new Date(h.lastSuccessfulCheckMs).toLocaleString()), list);
          line("p", "Detected: " + (h.queued + h.processed + h.skipped + h.indeterminate + h.unresolved) +
            " · Processed: " + h.processed + " · Delivered: " + h.delivered + " · Unconfirmed: " + h.deliveryUnconfirmed +
            " · Expired: " + (h.expired ?? 0), list);
          if (h.possibleGap || status === "interrupted") line("p", "Checks interrupted. Results may be missing.", list);
        }
        if (status !== "paused") run(list, "Pause", async () => {
          if (!(await manage({ action: "pause", assignmentId, epoch })).ok) throw Error();
          await refresh();
        });
        else {
          line("p", "To edit or resume, request a revised preview for this ID in the original DM. Approval starts a fresh baseline.", list);
          const revise = async (changes?: Record<string, string>) => {
            const { draftId } = await manage({ action: "revise", assignmentId, epoch, changes });
            if (!draftId || !/^[a-f0-9]{32}$/.test(draftId)) throw Error();
            result.replaceChildren();
            line("p", "Within five minutes, send in the original Telegram DM: Review Outlook assignment draft " +
              draftId + " with " + row.agent + ". Show me the revised settings before resuming.", result);
          };
          run(list, "Prepare unchanged resume", () => revise());
          line("p", "For a correction, fill in instructions, output, filters and delivery above. This replaces both filters, including clearing blank ones. The original source, agent and recipient stay fixed.", list);
          run(list, "Propose corrected settings", async () => {
            const { assignment, expectedOutput, sender, subjectContains, delivery } = draft;
            if (!assignment.trim() || !expectedOutput.trim()) throw Error();
            await revise({ assignment, expectedOutput, sender, subjectContains, delivery });
          });
          run(list, "Disable permanently…", async () => {
            run(list, "Confirm disable " + assignmentId, async () => {
              if (!(await manage({ action: "disable", assignmentId, epoch, confirm: assignmentId })).ok) throw Error();
              await refresh();
            });
          });
        }
      }
    };
    run(controls, "Refresh my assignments", refresh);
    controls.append(list);
  }
  section.append(result);
  parent.append(section);
}
