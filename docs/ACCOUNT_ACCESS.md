# Named accounts and approval rules

In Control UI → **Accounts**, select the connection before signing in or
editing policy. Each named connection has its own delegated credential and
default-deny grants. A connection label is not a verified address. Do not
reuse it for another identity. Shared tool visibility does not grant access.

Discover permitted accounts with `microsoft_graph_capabilities`. Pass the
same `accountId` on every call, including pagination and writes. Without
an explicit private-session binding, omission selects the legacy connection.
There is no automatic sender mapping. Anyone steering a bound session can
use the agent’s grants on that account.

In **Approval rules**, review each service on the selected account:

- Reads require grants but no mutation prompt.
- Warning prompts (including drafts) default on. The service value in
  `rules.warningApprovalsByService` overrides `warningApprovalsRequired`.
  Previously trusted warning actions may run without another prompt.
- Critical prompts (send, delete, respond) default on. Enabled prompts allow
  only a one-time approval or denial. An explicit `false` for the service in
  `rules.criticalApprovalsByService` lets authorized critical actions proceed
  without asking. Restore `true` to require prompts again.

Neither choice changes Microsoft consent or agent operation/resource grants.
Check the [permission matrix](OAUTH_ACCESS_MATRIX.md) before granting writes.
