# Mutation routing decision record — 3.53.0 (e7c2093)

The runtime tree matches af87a3f. Run
`npm test -- src/mutation-routing.test.ts src/content-identity-confirmation.integration.test.ts src/onedrive-shortcuts.test.ts`.
Synthetic requests only. The table describes the baseline, not a permission grant.
All rows require the appropriate agent/account policy, provider rights, trusted
instructions and applicable approval. A direct library is its own authorized root.

| Layout | Read | Existing file update | mkdir | Move | Decision |
|---|---|---|---|---|---|
| Ordinary pinned folder | local | local | local parent | local | Keep within drive |
| Direct library | library | library | library parent | library | No shortcut needed |
| Bound Link | lib/docs | lib/a with version | lib/docs/children | lib/a to same drive | Verify both alias and target pins |
| No binding field, legacy / | follows Link | separately approved versioned target | home/base:/Link:/children | logical home path | Routing gap; require reviewed binding or direct root |
| Empty binding list | no unlisted mount | blocked at mount | blocked at mount | blocked at mount | Explicit opt-out, not legacy discovery |

In src/index.ts, resolveLegacyUpdateTarget independently resolves and rechecks
an existing file. In src/onedrive-shortcuts.ts, resolvePinnedMutation returns
undefined for folder/item with absent bindings. In src/graph.ts the fallback
then builds drivePath against the original root. A verified read or update thus
does not demonstrate that a folder POST reaches the same physical parent.
Do not infer write authority from a remoteItem. Never automatically add pins.

One injected POST at a logical parent demonstrates the route, not a provider
diagnosis. Both an occupied name and a clean parent with injected 409 map to
item_conflict. Read the exact child under the verified parent: inspect kind and
identity on a hit, otherwise report unresolved conflict. Never silently rename
or repeat. A 403 requires operator verification of existing grants; do not
broaden them. Real provider behavior remains unverified.
