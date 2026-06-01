// CLI help text + small parsing helpers shared between the binary and the
// scripts/ entrypoints. Each subcommand defines its own `parseArgs` spec; the
// binary picks the spec by subcommand name.

import { parseArgs } from 'node:util';

export const USAGE = `outlook-email <command> [options]

Commands:
  setup                Run device-code login (required once per machine)
  doctor               Print config diagnostics and probe /me
  send                 Send an email
  inbox                List recent messages
  search               Search messages by query
  read                 Read a single message by id
  reply                Reply (or replyAll) to a message
  mark                 Mark a message as read/unread
  help [command]       Show help for a command

Global flags:
  --json               Emit machine-readable JSON instead of formatted output
  --verbose            Verbose logging (includes MSAL diagnostics and stacks)
  -h, --help           Show help

Environment:
  OUTLOOK_CLIENT_ID         Azure App Registration client ID (required)
  OUTLOOK_TENANT            Authority tenant (default: consumers)
  OUTLOOK_AUTHORITY         Full authority URL (overrides tenant)
  OUTLOOK_USERNAME          Preferred cached account username
  OUTLOOK_SECRETS_FILE      Path to a JSON secrets file
  OUTLOOK_CACHE_FILE        Override token cache path
  OUTLOOK_CACHE_PASSPHRASE  Enables AES-256-GCM cache + secrets encryption
  OUTLOOK_VERBOSE           Truthy: enable MSAL/info logging

See references/azure-setup.md inside the skill folder for first-time setup.
`;

const COMMAND_HELP = {
  setup: `outlook-email setup [--reset] [--scope <scope> ...]

  Acquire (or refresh) tokens via the device-code flow. The first run prints a
  short user code and verification URL; visit the URL in any browser, paste the
  code, and sign in. Tokens are written to the on-disk cache.

  --reset              Clear cached accounts before authenticating
  --scope <scope>      Add an additional Graph scope (repeatable)
`,
  doctor: `outlook-email doctor

  Print resolved configuration, list cached accounts, and (if a token is
  available) probe /me to confirm the access token works end-to-end.
`,
  send: `outlook-email send --to <addr> --subject <text> --body <text> [options]

  Required:
    --to <addr>          Recipient (repeatable or comma-separated)
    --subject <text>
    --body <text>        Body text. Use --body-file to read from a file.

  Optional:
    --body-file <path>   Read body from a file (overrides --body)
    --cc <addr>          Cc recipient (repeatable / comma-separated)
    --bcc <addr>         Bcc recipient (repeatable / comma-separated)
    --html               Treat body as HTML (default: text)
    --attach <path>      Attach a file (repeatable; max ~3 MB each)
    --no-save-to-sent    Don't save the sent copy to Sent Items
`,
  inbox: `outlook-email inbox [options]

  --limit <n>          How many messages to fetch (default 25, max 1000)
  --unread             Only show unread messages
  --folder <name|id>   Mail folder (default: inbox)
`,
  search: `outlook-email search --query <text> [options]

  --query <text>       Graph $search KQL query (required)
  --limit <n>          How many results (default 25, max 250)
`,
  read: `outlook-email read --id <messageId> [options]

  --id <id>            Message id (required)
  --mark-read          Mark the message as read after fetching
  --include-attachments
                       Expand attachment metadata
`,
  reply: `outlook-email reply --id <messageId> --body <text> [options]

  --id <id>            Message id being replied to (required)
  --body <text>        Reply body (replaces quoted history)
  --body-file <path>   Read body from a file
  --comment <text>     Prepend a comment above the quoted history
  --all                Reply-all
  --html               Treat body as HTML
`,
  mark: `outlook-email mark --id <messageId> [--unread]

  --id <id>            Message id (required)
  --unread             Mark as unread (default: mark as read)
`,
};

export function helpFor(command) {
  if (!command) return USAGE;
  return COMMAND_HELP[command] || USAGE;
}

const COMMON_OPTIONS = {
  json: { type: 'boolean', default: false },
  verbose: { type: 'boolean', default: false },
  help: { type: 'boolean', short: 'h', default: false },
};

const COMMAND_OPTIONS = {
  setup: {
    reset: { type: 'boolean', default: false },
    scope: { type: 'string', multiple: true },
  },
  doctor: {},
  send: {
    to: { type: 'string', multiple: true },
    cc: { type: 'string', multiple: true },
    bcc: { type: 'string', multiple: true },
    subject: { type: 'string' },
    body: { type: 'string' },
    'body-file': { type: 'string' },
    html: { type: 'boolean', default: false },
    attach: { type: 'string', multiple: true },
    'no-save-to-sent': { type: 'boolean', default: false },
  },
  inbox: {
    limit: { type: 'string' },
    unread: { type: 'boolean', default: false },
    folder: { type: 'string' },
  },
  search: {
    query: { type: 'string' },
    limit: { type: 'string' },
  },
  read: {
    id: { type: 'string' },
    'mark-read': { type: 'boolean', default: false },
    'include-attachments': { type: 'boolean', default: false },
  },
  reply: {
    id: { type: 'string' },
    body: { type: 'string' },
    'body-file': { type: 'string' },
    comment: { type: 'string' },
    all: { type: 'boolean', default: false },
    html: { type: 'boolean', default: false },
  },
  mark: {
    id: { type: 'string' },
    unread: { type: 'boolean', default: false },
  },
};

/**
 * Parse the argv tail for a known command. Returns { values, positionals }
 * mirroring node:util parseArgs. Throws on unknown flags.
 */
export function parseCommandArgs(command, argv) {
  const options = { ...COMMON_OPTIONS, ...(COMMAND_OPTIONS[command] || {}) };
  return parseArgs({
    args: argv,
    options,
    allowPositionals: true,
    strict: true,
  });
}

/** Flatten repeatable + comma-separated string values into a single array. */
export function flattenList(input) {
  if (input === undefined || input === null) return [];
  const arr = Array.isArray(input) ? input : [input];
  const out = [];
  for (const item of arr) {
    if (typeof item !== 'string') continue;
    for (const piece of item.split(',')) {
      const trimmed = piece.trim();
      if (trimmed) out.push(trimmed);
    }
  }
  return out;
}

/** Parse a string as a positive integer with bounds. */
export function parsePositiveInt(value, { fallback, max = Infinity, label = 'value' } = {}) {
  if (value === undefined || value === null || value === '') {
    if (fallback !== undefined) return fallback;
    throw new Error(`${label} is required`);
  }
  const n = Number(value);
  if (!Number.isInteger(n) || n <= 0) {
    throw new Error(`${label} must be a positive integer (got ${JSON.stringify(value)})`);
  }
  if (n > max) {
    throw new Error(`${label} must be <= ${max} (got ${n})`);
  }
  return n;
}
