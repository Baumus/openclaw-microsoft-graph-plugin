import type { Service } from "./policy.js";

export type Row = {
  resource: string;
  operation: string;
  source: string;
  service: Service | "host";
  grants: string[];
  composite: boolean;
  route?: string;
  exclusion?: string;
  issue?: number;
};

// Independent of registration, policy enums and discovery. First five slots are
// always create, read, list, update, delete; domain actions follow by name.
export const lifecycle = ["create", "read", "list", "update", "delete"];
export const matrix: Row[] = [];
function family(resource: string, service: Row["service"], source: string,
  slots: [string, string, string, string, string], domain: Record<string, string> = {}) {
  const prefix = service === "todo" ? "microsoft_todo" : "outlook_" + service;
  const operations = { ...Object.fromEntries(lifecycle.map((op, i) => [op, slots[i]])), ...domain };
  for (const [operation, spec] of Object.entries(operations)) {
    const row: Row = { resource, service, operation, source, grants: [], composite: spec.startsWith("+") };
    const value = spec.replace(/^\+/, "");
    if (value.startsWith("-")) row.exclusion = value.slice(1);
    else if (value.startsWith("#")) row.issue = Number(value.slice(1));
    else {
      const [action, ...grants] = value.split(" ");
      row.grants = grants;
      row.route = action.startsWith("r.") ? prefix + "_read." + action.slice(2)
        : action.startsWith("w.") ? prefix + "_write." + action.slice(2) : action;
    }
    matrix.push(row);
  }
}

const resource = (slug: string) => "https://learn.microsoft.com/graph/api/resources/" + slug + "?view=graph-rest-1.0";
const immutable = "-No v1.0 attachment PATCH; use separate create and delete operations";
const collection = "-No standalone lookup exposed; bounded list supplies metadata";
family("driveItem", "onedrive", resource("driveitem"), [
  "onedrive_upload read write", "onedrive_read read", "onedrive_list read", "onedrive_update read write", "onedrive_delete read delete",
], {
  folder: "onedrive_create_folder read write", metadata: "onedrive_metadata_update read write",
  search: "+onedrive_search read", download: "onedrive_download read", instructions: "+onedrive_agents_instructions read",
  copy: "-No asynchronous cross-root jobs", share: "-Sharing would change access outside the granted root",
  delta: "-Only internal scoped catalog maintenance, no caller feed",
});
family("calendar", "calendar", resource("calendar"), [
  "-No calendar administration", collection, "r.list_calendars read", "-No calendar administration", "-No calendar administration",
], { schedule: "r.get_schedule read", slots: "+r.find_slots read" });
family("event", "calendar", resource("event"), [
  "w.create create", "r.get_event read", "r.list_events read", "w.update update", "w.delete delete",
], { search: "+r.search_events read", respond: "w.respond respond", multiwrite: "+w.multiwrite create update",
  cancel: "-No separate cancellation message operation", forward: "-No meeting forwarding authority" });
family("eventAttachment", "calendar", resource("attachment"), [
  "w.attach attach", "r.download_attachment read", "r.list_attachments read", immutable,
  "-No event attachment removal grant; event deletion is not equivalent",
]);
family("mailFolder", "mail", resource("mailfolder"), [
  "-No mailbox folder administration", collection, "r.list_folders read", "-No mailbox folder administration",
  "-No mailbox folder administration",
], { move: "-Folder tree changes outside message grant", copy: "-Folder tree changes outside message grant" });
family("message", "mail", resource("message"), [
  "w.create_draft draft", "r.get_message read", "r.list_messages read", "w.update_properties update", "w.delete delete",
], {
  search: "r.search_messages read", delta: "r.delta_messages delta_messages", export: "+r.export_message read",
  editDraft: "w.update_draft draft", reply: "w.reply_draft draft", replyAll: "w.reply_all_draft draft",
  forward: "w.forward_draft draft", prepend: "+w.prepend_reply_draft draft", copy: "w.copy update",
  move: "w.move move", mark: "w.mark_read mark", send: "w.send_draft send",
  sendMail: "-Only existing draft sends; no direct send or immediate reply/forward",
});
family("mailAttachment", "mail", resource("attachment"), [
  "w.add_attachment update", "r.download_attachment read", "r.list_attachments read", immutable,
  "w.remove_attachment read remove_attachment",
], { attachMessage: "+w.add_message_attachment read update", replace_attachment: "+w.replace_attachment read update remove_attachment replace_attachment", sync_attachments: "+w.sync_attachments read update remove_attachment replace_attachment sync_attachments" });
family("contact", "contacts", resource("contact"), [
  "w.create create", "r.get_contact read", "r.list_contacts read", "w.update update", "w.delete delete",
], { search: "+r.search_contacts read", delta: "-Default personal collection only, no persistent change tracking" });
family("todoTaskList", "todo", resource("todotasklist"), [
  "w.create_list create", collection, "r.list_lists read", "w.update_list update", "w.delete_list delete",
], { search: "+r.search_lists read", delta: "-No persistent task list change tracking" });
family("todoTask", "todo", resource("todotask"), [
  "w.create_task create", "r.get_task read", "r.list_tasks read", "w.update_task update", "w.delete_task delete",
], { search: "+r.search_tasks read", aggregate: "+r.aggregate_open_tasks read", delta: "-No persistent task change tracking" });
family("checklistItem", "todo", resource("checklistitem"), [
  "w.add_checklist create", collection, "r.list_checklist read", "w.update_checklist update", "w.delete_checklist delete",
]);
family("linkedResource", "todo", resource("linkedresource"), [
  "w.add_linked_resource create", collection, "r.list_linked_resources read", "w.update_linked_resource update", "w.delete_linked_resource delete",
]);
family("taskAttachment", "todo", resource("attachmentbase"), [
  "w.add_attachment create", "r.get_attachment read", "r.list_attachments read", immutable, "w.delete_attachment delete",
]);
for (const operation of ["capabilities", "stage_sandbox_upload", "document_process.prepare", "document_process.collect"]) {
  matrix.push({ resource: "host", service: "host", operation, source: "src/index.ts", grants: [],
    composite: true, route: "microsoft_graph_" + operation });
}

export function checkInventory(rows: Row[], registered: string[]) {
  const routes = new Set(registered);
  const seen = new Set<string>();
  const problems: string[] = [];
  for (const row of rows) {
    const key = row.resource + "." + row.operation;
    if (seen.has(key)) problems.push(key + ": duplicate expectation");
    seen.add(key);
    if (row.route) {
      if (!routes.delete(row.route)) problems.push(key + ": missing or duplicate registration " + row.route);
    } else if (!row.exclusion?.trim() && !(Number.isInteger(row.issue) && row.issue! > 0)) {
      problems.push(key + ": missing exclusion rationale or tracked issue");
    }
  }
  for (const resource of new Set(rows.map(r => r.resource))) {
    if (resource !== "host") for (const op of lifecycle) {
      if (!seen.has(resource + "." + op)) problems.push(resource + "." + op + ": missing lifecycle row");
    }
  }
  for (const route of routes) problems.push(route + ": registered without expectation");
  if (problems.length) throw Error(problems.join("\n"));
}
