# Cookbook

All commands assume `outlook-email` is on `$PATH` (e.g. via the symlink in
`references/azure-setup.md`) and that `outlook-email setup` has completed at
least once on this machine.

## Send

Simple text email:

```bash
outlook-email send \
  --to alice@example.com \
  --subject "Hello" \
  --body "Quick note."
```

Multiple recipients (repeatable flag or comma-separated):

```bash
outlook-email send \
  --to alice@example.com --to bob@example.com \
  --cc "carol@example.com, dave@example.com" \
  --subject "Status update" \
  --body "All systems green."
```

HTML body from a file with attachments:

```bash
outlook-email send \
  --to alice@example.com \
  --subject "Q3 report" \
  --body-file ./report.html --html \
  --attach ./report.pdf \
  --attach ./charts.png
```

Each attachment must currently be ≤ 3 MB (see SKILL.md "Limitations").

## Inbox

```bash
outlook-email inbox                 # 25 most-recent
outlook-email inbox --limit 100     # last 100
outlook-email inbox --unread        # only unread
outlook-email inbox --folder drafts # any well-known folder or folder id
```

JSON output pipes cleanly into `jq`:

```bash
outlook-email inbox --unread --limit 50 --json |
  jq -r '.[] | "\(.receivedDateTime)\t\(.from.emailAddress.address)\t\(.subject)"'
```

## Search

Graph's `$search` accepts KQL-style queries:

```bash
outlook-email search --query 'invoice'
outlook-email search --query 'from:billing@example.com'
outlook-email search --query 'subject:"weekly report" hasattachment:true'
```

## Read / mark

```bash
# Grab a recent id, then read it
ID=$(outlook-email inbox --limit 1 --json | jq -r '.[0].id')
outlook-email read --id "$ID"

# Read and mark as read in one shot
outlook-email read --id "$ID" --mark-read

# Show attachment metadata
outlook-email read --id "$ID" --include-attachments

# Toggle read/unread without reading
outlook-email mark --id "$ID"          # mark as read
outlook-email mark --id "$ID" --unread # mark as unread
```

## Reply

```bash
outlook-email reply --id "$ID" --body "Thanks, looking now."
outlook-email reply --id "$ID" --all --body "Looping the whole team."
outlook-email reply --id "$ID" --comment "FYI" # keeps quoted history below
```

## Doctor

```bash
outlook-email doctor          # human report
outlook-email doctor --json   # machine report (CI-friendly)
```

Exit code is non-zero whenever any check fails, so it's safe in pre-flight
scripts.

## Programmatic use

The same Node.js process can import the public API directly:

```js
import {
  sendMail,
  listInbox,
  searchMail,
  readMessage,
  markRead,
  replyMail,
  getAuthenticatedClient,
  GraphError,
} from '/usr/local/lib/node_modules/openclaw/skills/outlook-email/lib/index.mjs';

try {
  const unread = await listInbox({ limit: 10, unreadOnly: true });
  for (const m of unread) {
    if (m.subject?.startsWith('[BOT]')) {
      await markRead({ id: m.id });
    }
  }

  await sendMail({
    to: ['ops@example.com'],
    cc: 'audit@example.com',
    subject: 'Nightly summary',
    body: '<h1>OK</h1>',
    html: true,
    attachments: ['./summary.csv'],
  });
} catch (err) {
  if (err instanceof GraphError) {
    console.error('graph failure', err.toJSON());
  } else {
    throw err;
  }
}
```

### Escape hatch: arbitrary Graph calls

```js
import { getAuthenticatedClient } from '.../lib/index.mjs';

const { accessToken } = await getAuthenticatedClient();
const res = await fetch('https://graph.microsoft.com/v1.0/me/mailFolders', {
  headers: { Authorization: `Bearer ${accessToken}` },
});
const folders = await res.json();
```

## Common shell recipes

Move the most recent unread to a CSV log:

```bash
outlook-email inbox --unread --limit 200 --json |
  jq -r '.[] | [.receivedDateTime, .from.emailAddress.address, .subject] | @csv' \
  >> ~/inbox.csv
```

Auto-respond to the latest message from a specific sender:

```bash
ID=$(outlook-email search --query 'from:alerts@example.com' --limit 1 --json | jq -r '.[0].id')
[ "$ID" != "null" ] && outlook-email reply --id "$ID" --body "ack"
```
