# Microsoft Graph access — focused Control UI

Select the connection before editing its policy. Guided Microsoft sign-in is a separate workflow.

Review these access controls for the selected account:

1. **OneDrive:** select a configured agent and grant read, write, or delete access for a displayed folder path. A grant always includes descendants. New paths are resolved by an admin-only Gateway method to immutable drive/item IDs before they enter policy; the browser never edits IDs. The add flow currently resolves paths in the signed-in account's own OneDrive (`/me/drive`). Removing a root affects all agents and requires an explicit confirmation.
2. **Services:** review Calendar, Mail, Contacts and To Do operations and resources per agent.
3. **Approval rules:** reads need no mutation prompt. Warning and critical prompts default on for each service. Review `rules.warningApprovalsByService` (fallback: `warningApprovalsRequired`) and `rules.criticalApprovalsByService` independently. An explicit critical opt-out permits authorized deletes, sends or responses without prompting.

Review and save the changes, then confirm the Gateway has applied them.

## Source and save contract

The page reads `config.get`, validates the complete policy through the admin-scoped `microsoft-graph.configuration.validate` RPC, computes a minimal patch, and submits `config.patch` with the current `baseHash` and exact `replacePaths` for intentionally replaced arrays. When tool opt-ins must be written separately across an include boundary, follow the [activation protocol](ARCHITECTURE.md#recoverable-ui-activation); a policy save alone is not tool activation. The page re-reads effective values and distinguishes persisted from applied state. New scopes require the necessary Microsoft consent before the affected operation can succeed; the guided sign-in and operator CLI are separate credential workflows.

OpenClaw 2026.9.6 documents write-through for changes wholly owned by one single-file object-key `$include`. Keeping warning choices inside the policy makes this page's save one ownership boundary; the current `plugins.entries["microsoft-graph"].config.policy` include is a single-file object-key include. Unsupported include layouts and concurrent edits fail closed. No separate plugin RPC writes configuration files.

The folder-resolution RPC is `operator.admin`, accepts only one bounded path under `/me/drive`, uses the existing vault credential with `Files.Read`, and returns only normalized path and immutable drive/item IDs. It does not return tokens, file content, or other provider data. The UI never stores secrets.

## Release acceptance evidence

- Deterministic tests, typecheck, build, package check, and plugin validation must pass for the release commit.
- Browser visual verification and runtime activation require separate evidence from source validation.
