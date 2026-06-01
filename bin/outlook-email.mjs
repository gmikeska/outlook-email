#!/usr/bin/env node
// outlook-email CLI. Subcommand dispatcher built on node:util.parseArgs;
// all real work lives in lib/index.mjs and lib/auth.mjs.

import { readFile } from 'node:fs/promises';
import { realpathSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import path from 'node:path';

import {
  sendMail,
  listInbox,
  searchMail,
  readMessage,
  markRead,
  replyMail,
  getMe,
  GraphError,
} from '../lib/index.mjs';
import {
  getAccessToken,
  listAccounts,
  clearCache,
  cacheLocation,
  DEFAULT_SCOPES,
} from '../lib/auth.mjs';
import { loadConfig } from '../lib/config.mjs';
import {
  formatMessageList,
  formatMessageDetail,
  formatError,
  color,
} from '../lib/format.mjs';
import {
  USAGE,
  helpFor,
  parseCommandArgs,
  flattenList,
  parsePositiveInt,
} from '../lib/args.mjs';

const KNOWN_COMMANDS = new Set([
  'setup', 'doctor', 'send', 'inbox', 'search', 'read', 'reply', 'mark', 'help',
]);

function emitJson(value) {
  process.stdout.write(JSON.stringify(value, null, 2) + '\n');
}

function emitText(text) {
  if (text === undefined || text === null) return;
  process.stdout.write(text);
  if (!text.endsWith('\n')) process.stdout.write('\n');
}

function handleError(err, { json, verbose }) {
  if (json) {
    if (err && typeof err.toJSON === 'function') emitJson(err.toJSON());
    else emitJson({ error: { message: err && err.message ? err.message : String(err) } });
  } else {
    process.stderr.write(formatError(err, { verbose }) + '\n');
  }
  process.exit(err instanceof GraphError ? 2 : 1);
}

async function cmdHelp(rest) {
  const target = rest[0];
  process.stdout.write(helpFor(target));
}

async function cmdSetup(values) {
  const cfg = await loadConfig();
  if (values.reset) {
    await clearCache();
  }
  const scopes = [...DEFAULT_SCOPES];
  for (const extra of flattenList(values.scope)) {
    if (!scopes.includes(extra)) scopes.push(extra);
  }
  const lines = [];
  lines.push(color.bold('outlook-email setup'));
  lines.push(`  client id : ${cfg.clientId}`);
  lines.push(`  authority : ${cfg.authority}`);
  lines.push(`  cache     : ${cfg.cachePath}${cfg.cachePassphrase ? color.green(' (encrypted)') : color.yellow(' (plaintext)')}`);
  lines.push(`  scopes    : ${scopes.join(' ')}`);
  process.stderr.write(lines.join('\n') + '\n\n');

  let tokenInfo;
  try {
    tokenInfo = await getAccessToken({
      scopes,
      forceInteractive: values.reset,
      onDeviceCode: (info) => {
        process.stderr.write(color.cyan(info.message) + '\n\n');
      },
    });
  } catch (err) {
    throw err;
  }

  const me = await getMe();
  process.stderr.write(color.green('Signed in successfully.\n'));
  if (values.json) {
    emitJson({
      status: 'ok',
      mailbox: me.mail || me.userPrincipalName,
      account: tokenInfo.account ? {
        username: tokenInfo.account.username,
        homeAccountId: tokenInfo.account.homeAccountId,
        tenantId: tokenInfo.account.tenantId,
      } : null,
      expiresOn: tokenInfo.expiresOn,
      scopes: tokenInfo.scopes,
    });
  } else {
    emitText(`Mailbox  : ${me.mail || me.userPrincipalName}`);
    emitText(`Account  : ${tokenInfo.account?.username ?? '(unknown)'}`);
    emitText(`Expires  : ${tokenInfo.expiresOn ?? '(unknown)'}`);
  }
}

async function cmdDoctor(values) {
  const report = {
    status: 'ok',
    checks: {},
  };

  let earlyExit = false;
  try {
    const cfg = await loadConfig();
    report.checks.config = {
      ok: true,
      clientId: cfg.clientId,
      tenant: cfg.tenant,
      authority: cfg.authority,
      cachePath: cfg.cachePath,
      cacheEncrypted: Boolean(cfg.cachePassphrase),
      secretsFile: cfg.secretsFile,
    };
  } catch (err) {
    report.status = 'error';
    report.checks.config = { ok: false, error: err.message };
    earlyExit = true;
  }

  if (!earlyExit) {
    try {
      const accounts = await listAccounts();
      report.checks.accounts = {
        ok: true,
        count: accounts.length,
        usernames: accounts.map((a) => a.username),
      };
      if (accounts.length === 0) {
        report.status = 'error';
        report.checks.accounts.hint = "no cached accounts; run 'outlook-email setup'";
        earlyExit = true;
      }
    } catch (err) {
      report.status = 'error';
      report.checks.accounts = { ok: false, error: err.message };
      earlyExit = true;
    }
  }

  if (!earlyExit) {
    try {
      const token = await getAccessToken();
      const me = await getMe();
      report.checks.graph = {
        ok: true,
        mailbox: me.mail || me.userPrincipalName,
        displayName: me.displayName,
        tokenExpiresOn: token.expiresOn,
      };
    } catch (err) {
      report.status = 'error';
      report.checks.graph = {
        ok: false,
        error: err.message,
        code: err.code || null,
        status: err.status || null,
      };
    }
  }

  if (values.json) {
    emitJson(report);
  } else {
    emitDoctorHuman(report);
  }
  if (report.status !== 'ok') process.exit(1);
}

function emitDoctorHuman(report) {
  const lines = [];
  const okBadge = (ok) => (ok ? color.green('ok') : color.red('FAIL'));
  lines.push(color.bold(`outlook-email doctor — ${report.status === 'ok' ? color.green('all checks pass') : color.red('issues detected')}`));
  const c = report.checks;
  if (c.config) {
    lines.push('');
    lines.push(`[${okBadge(c.config.ok)}] config`);
    if (c.config.ok) {
      lines.push(`      client id     : ${c.config.clientId}`);
      lines.push(`      authority     : ${c.config.authority}`);
      lines.push(`      cache         : ${c.config.cachePath}${c.config.cacheEncrypted ? color.green(' (encrypted)') : color.yellow(' (plaintext)')}`);
      lines.push(`      secrets file  : ${c.config.secretsFile || color.dim('(none)')}`);
    } else {
      lines.push(`      ${color.red(c.config.error)}`);
    }
  }
  if (c.accounts) {
    lines.push('');
    lines.push(`[${okBadge(c.accounts.ok)}] cached accounts (${c.accounts.count ?? 0})`);
    if (c.accounts.usernames) {
      for (const u of c.accounts.usernames) lines.push(`      - ${u}`);
    }
    if (c.accounts.hint) lines.push(`      ${color.yellow(c.accounts.hint)}`);
    if (!c.accounts.ok) lines.push(`      ${color.red(c.accounts.error)}`);
  }
  if (c.graph) {
    lines.push('');
    lines.push(`[${okBadge(c.graph.ok)}] graph /me probe`);
    if (c.graph.ok) {
      lines.push(`      mailbox       : ${c.graph.mailbox}`);
      lines.push(`      display name  : ${c.graph.displayName}`);
      lines.push(`      token expires : ${c.graph.tokenExpiresOn}`);
    } else {
      lines.push(`      ${color.red(c.graph.error)}`);
    }
  }
  emitText(lines.join('\n'));
}

async function cmdSend(values) {
  const to = flattenList(values.to);
  if (to.length === 0) throw new Error('send: --to is required');
  if (!values.subject) throw new Error('send: --subject is required');

  let body = values.body;
  if (values['body-file']) {
    body = await readFile(values['body-file'], 'utf8');
  }
  if (typeof body !== 'string') throw new Error('send: --body or --body-file is required');

  const result = await sendMail({
    to,
    cc: flattenList(values.cc),
    bcc: flattenList(values.bcc),
    subject: values.subject,
    body,
    html: Boolean(values.html),
    attachments: flattenList(values.attach),
    saveToSentItems: !values['no-save-to-sent'],
  });
  if (values.json) {
    emitJson({
      status: result.status,
      to,
      cc: flattenList(values.cc),
      bcc: flattenList(values.bcc),
      subject: values.subject,
      attachments: flattenList(values.attach),
    });
  } else {
    emitText(color.green(`Sent to ${to.join(', ')} — subject: ${values.subject}`));
  }
}

async function cmdInbox(values) {
  const limit = parsePositiveInt(values.limit, { fallback: 25, max: 1000, label: '--limit' });
  const messages = await listInbox({
    limit,
    unreadOnly: Boolean(values.unread),
    folder: values.folder || 'inbox',
  });
  if (values.json) emitJson(messages);
  else emitText(formatMessageList(messages));
}

async function cmdSearch(values) {
  if (!values.query) throw new Error('search: --query is required');
  const limit = parsePositiveInt(values.limit, { fallback: 25, max: 250, label: '--limit' });
  const messages = await searchMail({ query: values.query, limit });
  if (values.json) emitJson(messages);
  else emitText(formatMessageList(messages));
}

async function cmdRead(values) {
  if (!values.id) throw new Error('read: --id is required');
  const msg = await readMessage({
    id: values.id,
    expandAttachments: Boolean(values['include-attachments']),
  });
  if (values['mark-read'] && msg.isRead === false) {
    await markRead({ id: values.id, isRead: true });
    msg.isRead = true;
  }
  if (values.json) emitJson(msg);
  else emitText(formatMessageDetail(msg));
}

async function cmdReply(values) {
  if (!values.id) throw new Error('reply: --id is required');
  let body = values.body;
  if (values['body-file']) body = await readFile(values['body-file'], 'utf8');
  const result = await replyMail({
    id: values.id,
    body,
    comment: values.comment,
    replyAll: Boolean(values.all),
    html: Boolean(values.html),
  });
  if (values.json) emitJson({ status: result.status, id: values.id, replyAll: Boolean(values.all) });
  else emitText(color.green(`Reply sent (id=${values.id})`));
}

async function cmdMark(values) {
  if (!values.id) throw new Error('mark: --id is required');
  const isRead = !values.unread;
  const result = await markRead({ id: values.id, isRead });
  if (values.json) emitJson(result);
  else emitText(color.green(`Marked ${values.id} as ${isRead ? 'read' : 'unread'}`));
}

async function main() {
  const argv = process.argv.slice(2);

  if (argv.length === 0 || argv[0] === '-h' || argv[0] === '--help') {
    process.stdout.write(USAGE);
    return;
  }

  const command = argv[0];
  const rest = argv.slice(1);

  if (command === 'help') {
    return cmdHelp(rest);
  }

  if (!KNOWN_COMMANDS.has(command)) {
    process.stderr.write(`unknown command: ${command}\n\n${USAGE}`);
    process.exit(64);
  }

  let parsed;
  try {
    parsed = parseCommandArgs(command, rest);
  } catch (err) {
    process.stderr.write(`${err.message}\n\n${helpFor(command)}`);
    process.exit(64);
  }
  const values = parsed.values;

  if (values.help) {
    process.stdout.write(helpFor(command));
    return;
  }
  if (values.verbose) process.env.OUTLOOK_VERBOSE = '1';

  const ctx = { json: Boolean(values.json), verbose: Boolean(values.verbose) };
  try {
    switch (command) {
      case 'setup':  await cmdSetup(values); break;
      case 'doctor': await cmdDoctor(values); break;
      case 'send':   await cmdSend(values); break;
      case 'inbox':  await cmdInbox(values); break;
      case 'search': await cmdSearch(values); break;
      case 'read':   await cmdRead(values); break;
      case 'reply':  await cmdReply(values); break;
      case 'mark':   await cmdMark(values); break;
      default:
        process.stderr.write(`unhandled command: ${command}\n`);
        process.exit(64);
    }
  } catch (err) {
    handleError(err, ctx);
  }
}

// Only run the CLI when executed directly (not when imported by a script).
// Resolve symlinks on both sides because the skill is typically installed via
// a symlink under ~/.openclaw/skills/ or /usr/local/lib/node_modules/openclaw/skills/.
const invokedDirectly = (() => {
  try {
    if (!process.argv[1]) return false;
    const argvReal = realpathSync(process.argv[1]);
    const selfReal = realpathSync(fileURLToPath(import.meta.url));
    return argvReal === selfReal;
  } catch {
    return false;
  }
})();

if (invokedDirectly) {
  main();
}

export { main };
