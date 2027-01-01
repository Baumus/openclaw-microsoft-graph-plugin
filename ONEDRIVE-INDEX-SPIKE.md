# Experimental library index comparison (disabled by default)

> **Retired experiment, not setup instructions.** Introduced in 3.35.0 (#143, `30eaf57`), removed in `a67b200`. The flag below no longer enables a probe. Use [search operations](docs/SEARCH_OPERATIONS.md) and [offline qualification](docs/SEARCH_QUALIFICATION.md).

Disabled by default. In a separately authorized test Gateway, set
`OPENCLAW_ONEDRIVE_LIBRARY_INDEX_PROBE=<named-account-id>:<root-label>`
in the Gateway process environment for exactly one existing named account and root.
No tool input or policy grant changes. Unset the variable to disable.

The same tool uses the already granted Files.Read.All scope only for a single
bounded Microsoft Search request. Authorization, instructions, target resolution,
and candidate verification stay in the existing plugin boundary. An index miss
does not establish coverage. After a successful probe, the cursor continues on
the existing route, with duplicate suppression. 429 defers further provider
work to a continuation. A missing scope does not trigger consent.

For A/B, use the same staged host/account/root and tool parameters, once with the
flag unset and once with the flag set, using fresh plugin processes for cold
runs. Separate instruction acknowledgement timing. Record first-call wall time,
target match, request counts and phases, continuation and coverage. Repeat with
and without a known filename. Do not retain private query or result data in the
benchmark reports. Use NODE_DEBUG=openclaw-onedrive-shortcuts for phase timings.
