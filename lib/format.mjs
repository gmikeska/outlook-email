// Human-readable renderers for the CLI. ANSI colors gated on `process.stdout.isTTY`.
// Always render to a string and return it; the CLI is in charge of writing.

const SUPPORTS_COLOR =
  Boolean(process.stdout && process.stdout.isTTY) &&
  process.env.NO_COLOR === undefined &&
  process.env.TERM !== 'dumb';

const styles = {
  reset: '\x1b[0m',
  bold: '\x1b[1m',
  dim: '\x1b[2m',
  red: '\x1b[31m',
  green: '\x1b[32m',
  yellow: '\x1b[33m',
  blue: '\x1b[34m',
  magenta: '\x1b[35m',
  cyan: '\x1b[36m',
  gray: '\x1b[90m',
};

function paint(style, text) {
  if (!SUPPORTS_COLOR) return text;
  return `${styles[style] || ''}${text}${styles.reset}`;
}

export const color = {
  bold: (s) => paint('bold', s),
  dim: (s) => paint('dim', s),
  red: (s) => paint('red', s),
  green: (s) => paint('green', s),
  yellow: (s) => paint('yellow', s),
  blue: (s) => paint('blue', s),
  cyan: (s) => paint('cyan', s),
  gray: (s) => paint('gray', s),
};

function recipientLabel(r) {
  if (!r || !r.emailAddress) return '';
  const { name, address } = r.emailAddress;
  if (name && name !== address) return `${name} <${address}>`;
  return address || '';
}

function recipientList(rs) {
  if (!Array.isArray(rs) || rs.length === 0) return '';
  return rs.map(recipientLabel).filter(Boolean).join(', ');
}

function shortDate(iso) {
  if (!iso) return '';
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return iso;
  const now = new Date();
  const sameDay =
    d.getUTCFullYear() === now.getUTCFullYear() &&
    d.getUTCMonth() === now.getUTCMonth() &&
    d.getUTCDate() === now.getUTCDate();
  if (sameDay) {
    return d.toLocaleTimeString(undefined, { hour: '2-digit', minute: '2-digit' });
  }
  return d.toLocaleDateString(undefined, { month: 'short', day: '2-digit' });
}

function fullDate(iso) {
  if (!iso) return '';
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return iso;
  return d.toLocaleString();
}

function truncate(s, n) {
  if (!s) return '';
  s = String(s).replace(/\s+/g, ' ').trim();
  return s.length > n ? s.slice(0, n - 1) + '…' : s;
}

function pad(s, n) {
  s = String(s ?? '');
  if (s.length >= n) return s.slice(0, n);
  return s + ' '.repeat(n - s.length);
}

/** Render a list of message stubs (from listInbox / searchMail). */
export function formatMessageList(messages, { showFolder = false } = {}) {
  if (!messages || messages.length === 0) {
    return color.dim('(no messages)');
  }
  const lines = [];
  for (const m of messages) {
    const date = pad(shortDate(m.receivedDateTime), 7);
    const fromLabel = truncate(recipientLabel(m.from) || recipientLabel(m.sender) || '(unknown)', 28);
    const from = pad(fromLabel, 28);
    const unread = m.isRead ? '  ' : color.yellow('• ');
    const attach = m.hasAttachments ? color.cyan('@') : ' ';
    const subject = truncate(m.subject || '(no subject)', 80);
    const idTag = color.gray(`[${truncate(m.id, 18)}]`);
    lines.push(`${color.dim(date)}  ${unread}${attach} ${color.bold(from)}  ${subject}  ${idTag}`);
  }
  lines.push('');
  lines.push(color.dim(`${messages.length} message${messages.length === 1 ? '' : 's'}`));
  return lines.join('\n');
}

function htmlToText(html) {
  if (!html) return '';
  // Conservative HTML→text fallback for when Graph returns HTML body and we lack
  // a real parser. Preserves line breaks and strips tags/entities.
  return html
    .replace(/<style[\s\S]*?<\/style>/gi, '')
    .replace(/<script[\s\S]*?<\/script>/gi, '')
    .replace(/<br\s*\/?>(\n)?/gi, '\n')
    .replace(/<\/p>/gi, '\n\n')
    .replace(/<\/div>/gi, '\n')
    .replace(/<\/li>/gi, '\n')
    .replace(/<[^>]+>/g, '')
    .replace(/&nbsp;/g, ' ')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

/** Render a single message (from readMessage). */
export function formatMessageDetail(msg) {
  if (!msg) return color.dim('(no message)');
  const out = [];
  out.push(`${color.bold('Subject')}: ${msg.subject || '(no subject)'}`);
  out.push(`${color.bold('From   ')}: ${recipientLabel(msg.from) || recipientLabel(msg.sender) || '(unknown)'}`);
  const to = recipientList(msg.toRecipients);
  if (to) out.push(`${color.bold('To     ')}: ${to}`);
  const cc = recipientList(msg.ccRecipients);
  if (cc) out.push(`${color.bold('Cc     ')}: ${cc}`);
  const bcc = recipientList(msg.bccRecipients);
  if (bcc) out.push(`${color.bold('Bcc    ')}: ${bcc}`);
  out.push(`${color.bold('Date   ')}: ${fullDate(msg.receivedDateTime || msg.sentDateTime)}`);
  out.push(`${color.bold('Id     ')}: ${color.gray(msg.id || '')}`);
  if (msg.webLink) out.push(`${color.bold('Link   ')}: ${color.cyan(msg.webLink)}`);
  out.push('');
  let body = '';
  if (msg.body && msg.body.content) {
    body = msg.body.contentType === 'html' || msg.body.contentType === 'HTML'
      ? htmlToText(msg.body.content)
      : msg.body.content;
  } else if (msg.bodyPreview) {
    body = msg.bodyPreview;
  }
  out.push(body);
  if (Array.isArray(msg.attachments) && msg.attachments.length) {
    out.push('');
    out.push(color.bold('Attachments:'));
    for (const a of msg.attachments) {
      out.push(`  - ${a.name} (${a.contentType || 'unknown'}, ${a.size ?? '?'} bytes)`);
    }
  }
  return out.join('\n');
}

/** Render a GraphError or any thrown Error for human output. */
export function formatError(err, { verbose = false } = {}) {
  const lines = [];
  if (err && err.name === 'GraphError') {
    const tag = err.code ? `${err.status} ${err.code}` : String(err.status);
    lines.push(color.red(`Graph error (${tag}): ${err.message}`));
    if (err.requestId) lines.push(color.dim(`request-id: ${err.requestId}`));
  } else {
    lines.push(color.red(`Error: ${err && err.message ? err.message : String(err)}`));
  }
  if (verbose && err && err.stack) {
    lines.push(color.dim(err.stack));
  }
  return lines.join('\n');
}
