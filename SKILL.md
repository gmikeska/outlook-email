---
name: outlook-email
description: "Send, read, search, and manage emails in a Microsoft 365 / Outlook.com mailbox via Microsoft Graph."
metadata: {"openclaw": {"requires": {"bins": ["node"], "env": ["OUTLOOK_CLIENT_ID"]}, "envVars": [{"name": "OUTLOOK_CLIENT_ID", "required": true, "description": "Azure App Registration client (application) ID"}, {"name": "OUTLOOK_TENANT", "required": false, "description": "Authority tenant; defaults to 'consumers' for personal MSAs"}, {"name": "OUTLOOK_USERNAME", "required": false, "description": "Preferred cached account username"}, {"name": "OUTLOOK_SECRETS_FILE", "required": false, "description": "Path to a JSON secrets file (plaintext chmod 600 or encrypted)"}, {"name": "OUTLOOK_CACHE_FILE", "required": false, "description": "Override token cache file path"}, {"name": "OUTLOOK_CACHE_PASSPHRASE", "required": false, "description": "Enables AES-256-GCM encryption for the token cache and secrets file"}], "emoji": "\ud83d\udce7"}}
user-invocable: true
license: MIT
---

# outlook-email

Use this skill to send, list, search, or read messages in the configured Outlook
/ Microsoft 365 mailbox via Microsoft Graph. Auth uses the delegated device-code
flow against the `/consumers` authority by default (works for personal Microsoft
Accounts such as `@outlook.com`).

## Quick start

1. One-time Azure App Registration + token acquisition: see
   `{baseDir}/references/azure-setup.md`.
2. `outlook-email setup` — interactive device-code login.
3. Use any of the subcommands below.

## Commands

- `outlook-email send --to <addr> --subject <text> --body <text> [--cc ...] [--bcc ...] [--attach <path>] [--html]`
- `outlook-email inbox [--limit 25] [--unread] [--folder inbox]`
- `outlook-email search --query "<kql>" [--limit 25]`
- `outlook-email read --id <messageId> [--mark-read] [--include-attachments]`
- `outlook-email reply --id <messageId> --body <text> [--all] [--html]`
- `outlook-email mark --id <messageId> [--unread]`
- `outlook-email doctor` — diagnose config / cache / Graph reachability
- `outlook-email setup [--reset]` — (re-)run device-code login

Append `--json` to any command for machine-readable output. Append `--verbose`
for full error stacks and MSAL diagnostics.

## Programmatic use

```js
import {
  sendMail, listInbox, searchMail, readMessage, markRead, getAuthenticatedClient,
} from '/usr/local/lib/node_modules/openclaw/skills/outlook-email/lib/index.mjs';

await sendMail({ to: 'x@y.com', subject: 'hi', body: 'body' });
const recent = await listInbox({ limit: 10, unreadOnly: true });
```

## Authentication notes

- `maggiebot.mikeska@outlook.com` is a **personal Microsoft Account**, so only
  delegated flows work; client-credentials / application permissions are not
  available against personal MSAs.
- The Azure App Registration must allow "Personal Microsoft accounts" and have
  "Allow public client flows" enabled.
- The client *secret* is **not used** for device-code auth (public-client flow).
  It will be wired in later if/when an Entra-tenant + app-permissions path is
  added.
- Tokens are cached at `${XDG_CONFIG_HOME:-~/.config}/openclaw-outlook-email/token-cache.bin`.
  Set `OUTLOOK_CACHE_PASSPHRASE` to encrypt the cache (AES-256-GCM).

## Limitations (v1)

- Attachments are sent inline; per-file cap is ~3 MB. Larger files require an
  upload session (not yet implemented).
- No calendar / contacts / Teams support.

## References

- `{baseDir}/references/azure-setup.md` — one-time App Registration walkthrough.
- `{baseDir}/references/examples.md` — CLI + programmatic cookbook.
- `{baseDir}/references/troubleshooting.md` — AADSTS errors, common pitfalls.
