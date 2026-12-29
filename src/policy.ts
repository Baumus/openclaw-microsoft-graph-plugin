import { Type } from "typebox";
import { Compile } from "typebox/compile";

export type Service = "onedrive" | "calendar" | "mail" | "contacts" | "todo";
export type OneDriveOperation = "read" | "write" | "delete";
export type ShortcutBinding = {
  path: string; alias_drive_id: string; alias_item_id: string; drive_id: string; item_id: string;
};
export type AllowedRoot = {
  label: string; path: string; drive_id: string; item_id: string; include_descendants: boolean;
  shortcut_bindings?: ShortcutBinding[];
  agents_instructions?: "trusted";
  permissions: Record<OneDriveOperation, boolean>;
  agents: Record<string, { permissions: Partial<Record<OneDriveOperation, boolean>> }>;
};
const LABEL = /^[a-z0-9][a-z0-9_-]{0,159}$/;
const OPERATIONS: Record<Service, Set<string>> = {
  onedrive: new Set(["read", "write", "delete"]),
  calendar: new Set(["read", "create", "update", "respond", "attach", "delete"]),
  mail: new Set(["read", "delta_messages", "remove_attachment", "replace_attachment", "sync_attachments", "draft", "update", "move", "mark", "send", "delete"]),
  contacts: new Set(["read", "create", "update", "delete"]),
  todo: new Set(["read", "create", "update", "delete"]),
};

type AgentGrant = { operations: string[]; resources?: string[] };
type GraphPolicyServices = {
  onedrive: { allowed_roots: AllowedRoot[] };
  calendar: { agents: Record<string, AgentGrant> };
  mail: { agents: Record<string, AgentGrant> };
  contacts?: { agents: Record<string, AgentGrant> };
  todo: { agents: Record<string, AgentGrant> };
};
type GraphPolicyBase = {
  connectionCatalog?: boolean;
  rules: { default: "deny"; warningApprovalsByService?: Partial<Record<Service, boolean>>; criticalApprovalsByService?: Partial<Record<Service, boolean>> };
  services: GraphPolicyServices;
};
export type GraphPolicy = GraphPolicyBase & { version: 2 };

// Preserve the published record-key schema across TypeBox default pattern changes.
const AgentId = Type.String({ minLength: 1, pattern: "^.*$" });
const Resource = Type.String({ minLength: 1 });
const agentGrant = (operations: readonly string[]) => Type.Object({
  operations: Type.Array(Type.String({ enum: [...operations] }), { minItems: 1 }),
  resources: Type.Optional(Type.Array(Resource, { minItems: 1 })),
}, { additionalProperties: false });
const agents = (operations: readonly string[]) => Type.Record(AgentId, agentGrant(operations));

const ShortcutId = Type.String({ pattern: "^[A-Za-z0-9._~!$&'()*+,;=:@%-]{1,512}$" });
const ShortcutBindings = Type.Array(Type.Object({
  path: Type.String({ minLength: 1, maxLength: 1024 }),
  alias_drive_id: ShortcutId, alias_item_id: ShortcutId, drive_id: ShortcutId, item_id: ShortcutId,
}, { additionalProperties: false }), { maxItems: 64 });
const GraphPolicyServicesSchema = Type.Object({
  onedrive: Type.Object({
    allowed_roots: Type.Array(Type.Object({
      label: Type.String({ pattern: LABEL.source }),
      path: Type.String({ minLength: 1 }),
      drive_id: Type.String({ minLength: 1 }),
      item_id: Type.String({ minLength: 1 }),
      include_descendants: Type.Literal(true),
      shortcut_bindings: Type.Optional(ShortcutBindings),
      agents_instructions: Type.Optional(Type.Literal("trusted")),
      permissions: Type.Object({ read: Type.Boolean(), write: Type.Boolean(), delete: Type.Boolean() }, { additionalProperties: false }),
      agents: Type.Record(AgentId, Type.Object({
        permissions: Type.Object({
          read: Type.Optional(Type.Boolean()),
          write: Type.Optional(Type.Boolean()),
          delete: Type.Optional(Type.Boolean()),
        }, { additionalProperties: false }),
      }, { additionalProperties: false })),
    }, { additionalProperties: false })),
  }, { additionalProperties: false }),
  calendar: Type.Object({ agents: agents(["read", "create", "update", "respond", "attach", "delete"]) }, { additionalProperties: false }),
  mail: Type.Object({ agents: agents(["read", "delta_messages", "remove_attachment", "replace_attachment", "sync_attachments", "draft", "update", "move", "mark", "send", "delete"]) }, { additionalProperties: false }),
  contacts: Type.Optional(Type.Object({ agents: agents(["read", "create", "update", "delete"]) }, { additionalProperties: false })),
  todo: Type.Object({ agents: agents(["read", "create", "update", "delete"]) }, { additionalProperties: false }),
}, { additionalProperties: false });

const serviceApprovalSchema = Type.Optional(Type.Object({ onedrive: Type.Optional(Type.Boolean()), calendar: Type.Optional(Type.Boolean()), mail: Type.Optional(Type.Boolean()), contacts: Type.Optional(Type.Boolean()), todo: Type.Optional(Type.Boolean()) }, { additionalProperties: false }));

export const GraphPolicySchema = Type.Object({
  connectionCatalog: Type.Optional(Type.Boolean()),
  version: Type.Literal(2),
  rules: Type.Object({ default: Type.Literal("deny"), warningApprovalsByService: serviceApprovalSchema, criticalApprovalsByService: serviceApprovalSchema }, { additionalProperties: false }),
  services: GraphPolicyServicesSchema,
}, { additionalProperties: false });

const policyValidator = Compile(GraphPolicySchema);

function record(value: unknown): value is Record<string, unknown> {
  return !!value && typeof value === "object" && !Array.isArray(value);
}

export function validatePolicy(value: unknown): GraphPolicy {
  if (!policyValidator.Check(value)) throw new Error("invalid_policy");
  const services = value.services;
  const labels = new Set<string>();
  for (const root of services.onedrive.allowed_roots) {
    if (!record(root) || typeof root.label !== "string" || !LABEL.test(root.label) || labels.has(root.label) || typeof root.path !== "string" || !root.path.startsWith("/") || root.path.includes("\\") || root.path.split("/").includes("..") || typeof root.drive_id !== "string" || !root.drive_id || typeof root.item_id !== "string" || !root.item_id || root.include_descendants !== true || (root.agents_instructions !== undefined && root.agents_instructions !== "trusted") || !record(root.permissions) || !record(root.agents)) throw new Error("invalid_policy");
    const paths = new Set<string>();
    for (const binding of root.shortcut_bindings ?? []) {
      if (normalizeRelativePath(binding.path) !== binding.path || binding.path.split("/").length > 48 ||
          binding.path.split("/").some(part => part.length > 255) ||
          [binding.alias_drive_id, binding.alias_item_id, binding.drive_id, binding.item_id].some(value => value === "." || value === "..") ||
          paths.has(binding.path)) throw new Error("invalid_policy");
      paths.add(binding.path);
    }
    labels.add(root.label);
    for (const op of ["read", "write", "delete"] as const) if (typeof root.permissions[op] !== "boolean") throw new Error("invalid_policy");
    for (const grant of Object.values(root.agents)) {
      if (!record(grant) || !record(grant.permissions)) throw new Error("invalid_policy");
      for (const [op, allowed] of Object.entries(grant.permissions)) if (!OPERATIONS.onedrive.has(op) || typeof allowed !== "boolean") throw new Error("invalid_policy");
    }
  }
  for (const service of ["calendar", "mail", "contacts", "todo"] as const) {
    if (service === "contacts" && services.contacts === undefined) continue;
    if (!record(services[service]?.agents)) throw new Error("invalid_policy");
    for (const [agentId, grant] of Object.entries(services[service]!.agents)) {
      if (!agentId || !record(grant) || !Array.isArray(grant.operations) || grant.operations.some((op) => typeof op !== "string" || !OPERATIONS[service].has(op))) throw new Error("invalid_policy");
      if (grant.resources !== undefined && (!Array.isArray(grant.resources) || grant.resources.some((resource) => typeof resource !== "string" || !resource))) throw new Error("invalid_policy");
    }
  }
  return value as GraphPolicy;
}

// Outlook folder IDs are opaque encoded keys, not well-known folder aliases.
const MAIL_DELTA_FOLDER_ID = /^[A-Za-z0-9_+-]{16,510}={0,2}$/;
const MAIL_FOLDER_ALIASES = new Set(["archivemsgfolderroot", "clutter", "conflicts", "conversationhistory", "deleteditems", "drafts", "inbox", "junkemail", "localfailures", "msgfolderroot", "outbox", "recoverableitemsdeletions", "scheduled", "searchfolders", "sentitems", "serverfailures", "syncissues", "archive"]);
export function isMailDeltaFolderId(value: unknown): value is string {
  return typeof value === "string" && MAIL_DELTA_FOLDER_ID.test(value) && !MAIL_FOLDER_ALIASES.has(value.toLowerCase());
}
const MAIL_DELTA_PREFIX = "folder:";
export function mailDeltaResource(folderId: unknown): string {
  if (!isMailDeltaFolderId(folderId)) throw new Error("invalid_mail_folder_target");
  return MAIL_DELTA_PREFIX + folderId;
}

// Preserve explicitly configured Delta restrictions, including invalid/empty pins (deny).
export function mailDeltaScope(grant: { operations: string[]; resources?: string[] } | undefined): "mailbox" | string[] {
  if (!grant) return [];
  const resources = grant.resources ?? ["me"];
  if (grant.operations.includes("delta_messages")) {
    return resources.filter(resource => resource.startsWith(MAIL_DELTA_PREFIX) && isMailDeltaFolderId(resource.slice(MAIL_DELTA_PREFIX.length)));
  }
  return grant.operations.includes("read") && resources.includes("me") ? "mailbox" : [];
}

export function authorizeOperation(policy: GraphPolicy, agentId: string | undefined, service: Exclude<Service, "onedrive">, operation: string, resource = "me"): void {
  if (!agentId) throw new Error("trusted_agent_identity_required");
  const grant = policy.services[service]?.agents[agentId];
  if (service === "mail" && operation === "delta_messages") {
    const scope = mailDeltaScope(grant);
    if (!resource.startsWith(MAIL_DELTA_PREFIX) || !isMailDeltaFolderId(resource.slice(MAIL_DELTA_PREFIX.length))
      || (scope !== "mailbox" && !scope.includes(resource))) throw new Error("access_denied");
    return;
  }
  if (!grant?.operations.includes(operation)) throw new Error("access_denied");
  const resources = grant.resources ?? ["me"];
  if (!resources.includes(resource)) throw new Error("access_denied");
}

export function authorizeRoot(policy: GraphPolicy, agentId: string | undefined, rootLabel: string, operation: OneDriveOperation): AllowedRoot {
  if (!agentId) throw new Error("trusted_agent_identity_required");
  const root = policy.services.onedrive.allowed_roots.find((candidate) => candidate.label === rootLabel);
  if (!root || root.permissions[operation] !== true || root.agents[agentId]?.permissions?.[operation] !== true) throw new Error("access_denied");
  return root;
}

export function normalizeRelativePath(value = ""): string {
  if (typeof value !== "string" || value.includes("\\") || value.startsWith("/") || /[\u0000-\u001f\u007f]/.test(value)) throw new Error("invalid_relative_path");
  const parts: string[] = [];
  for (const raw of value.split("/")) {
    const part = raw.trim();
    if (!part || part === ".") continue;
    if (part === "..") throw new Error("invalid_relative_path");
    parts.push(part);
  }
  return parts.join("/");
}

export function joinRootPath(rootPath: string, relativePath = ""): string {
  const root = `/${rootPath.split("/").filter(Boolean).join("/")}`;
  const relative = normalizeRelativePath(relativePath);
  return relative ? `${root}/${relative}` : root;
}
