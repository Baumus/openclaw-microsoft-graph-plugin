# Set up a read-only Outlook connection

Check first: OpenClaw `>=2026.10.5`, Node.js `>=24.16.0 <25` or `>=26.1.0`,
permission to edit host configuration, and a Microsoft Entra public-client
app with **Allow public client flows** enabled. Confirm your tenant permits
delegated device-code sign-in and obtain administrator consent if required.
Do not use a client secret or application permissions.

1. Review the independent Baumus plugin and its declared capabilities. Install
   with `openclaw plugins install clawhub:@baumus/openclaw-microsoft-graph`.
2. Follow [Configuration reference](../README.md#configuration-reference) in the [README](../README.md) to create
   a vault-key SecretRef and configure the plugin. For a new connection use
   the [calendar-only policy](OUTLOOK_AGENDA.md), not a broad service grant.
   Keep the key separate from encrypted backups. Do not overwrite an existing
   policy or vault.
3. Enable the plugin. Open **Plugins → Microsoft 365 (M365): Outlook, OneDrive & Microsoft To Do** in
   an administrator Control UI session. Select the connection, review grants
   and tool access, save and wait for the Gateway to apply the policy.
4. Choose **Connect to Microsoft**, enter your approved client and tenant,
   then **Start sign-in**. Enter the one-time code only on Microsoft’s device
   page and review the delegated permissions. Stop if unexpected. Never share
   codes or tokens. Return to the UI to confirm completion.
5. Ask for [tomorrow’s agenda](OUTLOOK_AGENDA.md). Compare an ungranted
   agent: it should not see the events. Installation alone grants no access.
