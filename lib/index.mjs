// Public programmatic API for the outlook-email skill.
//
//   import {
//     sendMail, listInbox, searchMail, readMessage, markRead, getAuthenticatedClient
//   } from '/usr/local/lib/node_modules/openclaw/skills/outlook-email/lib/index.mjs';
//
// All functions throw GraphError on Graph failures and a plain Error on bad input
// or auth/config problems. They never write to stdout/stderr.

import { readFile, stat } from 'node:fs/promises';
import path from 'node:path';
import { Buffer } from 'node:buffer';

import { getAccessToken, DEFAULT_SCOPES } from './auth.mjs';
import { graphRequest, graphList, GraphError } from './graph.mjs';

export { GraphError, DEFAULT_SCOPES };

const MAX_INLINE_ATTACHMENT_BYTES = 3 * 1024 * 1024; // 3 MiB

const MESSAGE_LIST_SELECT = [
  'id',
  'subject',
  'bodyPreview',
  'from',
  'sender',
  'toRecipients',
  'receivedDateTime',
  'isRead',
  'hasAttachments',
  'webLink',
  'importance',
  'conversationId',
].join(',');

const MESSAGE_DETAIL_SELECT = [
  'id',
  'subject',
  'body',
  'bodyPreview',
  'from',
  'sender',
  'toRecipients',
  'ccRecipients',
  'bccRecipients',
  'replyTo',
  'receivedDateTime',
  'sentDateTime',
  'isRead',
  'hasAttachments',
  'webLink',
  'importance',
  'internetMessageId',
  'conversationId',
].join(',');

function toRecipients(input) {
  if (input === undefined || input === null) return [];
  const arr = Array.isArray(input) ? input : [input];
  const out = [];
  for (const item of arr) {
    if (item === undefined || item === null) continue;
    if (typeof item === 'string') {
      for (const piece of item.split(',')) {
        const trimmed = piece.trim();
        if (trimmed) out.push({ emailAddress: { address: trimmed } });
      }
    } else if (typeof item === 'object' && item.address) {
      out.push({ emailAddress: { address: item.address, name: item.name } });
    } else if (typeof item === 'object' && item.emailAddress) {
      out.push(item);
    } else {
      throw new TypeError(`unsupported recipient value: ${JSON.stringify(item)}`);
    }
  }
  return out;
}

async function buildAttachment(spec) {
  if (typeof spec === 'string') {
    const filePath = spec;
    const st = await stat(filePath);
    if (!st.isFile()) throw new Error(`attachment is not a regular file: ${filePath}`);
    if (st.size > MAX_INLINE_ATTACHMENT_BYTES) {
      throw new Error(
        `attachment ${filePath} is ${st.size} bytes; the inline attachment limit ` +
        `is ${MAX_INLINE_ATTACHMENT_BYTES} bytes. Larger files require an upload ` +
        `session (not yet implemented in this skill).`,
      );
    }
    const data = await readFile(filePath);
    return {
      '@odata.type': '#microsoft.graph.fileAttachment',
      name: path.basename(filePath),
      contentBytes: data.toString('base64'),
    };
  }
  if (spec && typeof spec === 'object') {
    if (spec.contentBytes && spec.name) {
      return { '@odata.type': '#microsoft.graph.fileAttachment', ...spec };
    }
    if (spec.path) {
      return buildAttachment(spec.path);
    }
  }
  throw new TypeError(`unsupported attachment spec: ${JSON.stringify(spec)}`);
}

/**
 * Send an email through /me/sendMail.
 *
 * @param {object} args
 * @param {string|string[]} args.to
 * @param {string|string[]} [args.cc]
 * @param {string|string[]} [args.bcc]
 * @param {string} args.subject
 * @param {string} args.body - plain text by default; HTML when `html: true`
 * @param {boolean} [args.html=false]
 * @param {(string | {path?: string, name?: string, contentBytes?: string})[]} [args.attachments]
 * @param {boolean} [args.saveToSentItems=true]
 * @returns {Promise<{ status: 'accepted' }>}
 *   Graph's /sendMail returns 202 Accepted with no body, so no id/webLink is
 *   available from this call. Use `createDraftAndSend` (future) if you need them.
 */
export async function sendMail(args) {
  if (!args || typeof args !== 'object') throw new TypeError('sendMail requires an options object');
  const to = toRecipients(args.to);
  if (to.length === 0) throw new Error('sendMail: "to" must contain at least one recipient');
  if (typeof args.subject !== 'string') throw new TypeError('sendMail: "subject" must be a string');
  if (typeof args.body !== 'string') throw new TypeError('sendMail: "body" must be a string');

  const attachments = [];
  for (const spec of args.attachments || []) {
    attachments.push(await buildAttachment(spec));
  }

  const message = {
    subject: args.subject,
    body: {
      contentType: args.html ? 'HTML' : 'Text',
      content: args.body,
    },
    toRecipients: to,
    ccRecipients: toRecipients(args.cc),
    bccRecipients: toRecipients(args.bcc),
  };
  if (attachments.length) message.attachments = attachments;

  const { accessToken } = await getAccessToken();
  await graphRequest(accessToken, 'POST', '/me/sendMail', {
    body: {
      message,
      saveToSentItems: args.saveToSentItems !== false,
    },
  });
  return { status: 'accepted' };
}

/**
 * Reply to an existing message (or replyAll). Convenience wrapper around
 * /me/messages/{id}/reply.
 */
export async function replyMail({ id, body, html = false, replyAll = false, comment } = {}) {
  if (!id) throw new Error('replyMail: "id" is required');
  if (typeof body !== 'string' && typeof comment !== 'string') {
    throw new Error('replyMail: provide "body" (replaces) or "comment" (prepends)');
  }
  const endpoint = `/me/messages/${encodeURIComponent(id)}/${replyAll ? 'replyAll' : 'reply'}`;
  const payload = {};
  if (typeof comment === 'string') payload.comment = comment;
  if (typeof body === 'string') {
    payload.message = { body: { contentType: html ? 'HTML' : 'Text', content: body } };
  }
  const { accessToken } = await getAccessToken();
  await graphRequest(accessToken, 'POST', endpoint, { body: payload });
  return { status: 'accepted' };
}

/**
 * List recent messages in a folder (default: inbox).
 *
 * @param {object} [args]
 * @param {number} [args.limit=25]
 * @param {boolean} [args.unreadOnly=false]
 * @param {string} [args.folder='inbox'] - well-known folder name or folder ID
 * @returns {Promise<object[]>}
 */
export async function listInbox(args = {}) {
  const limit = Math.max(1, Math.min(args.limit ?? 25, 1000));
  const folder = args.folder || 'inbox';
  const query = {
    $top: Math.min(limit, 100),
    $select: MESSAGE_LIST_SELECT,
    $orderby: 'receivedDateTime desc',
  };
  if (args.unreadOnly) {
    query.$filter = 'isRead eq false';
  }
  const { accessToken } = await getAccessToken();
  return graphList(accessToken, `/me/mailFolders/${encodeURIComponent(folder)}/messages`, {
    query,
    limit,
  });
}

/**
 * Search messages with Graph's $search KQL-style query.
 *
 * @param {object} args
 * @param {string} args.query
 * @param {number} [args.limit=25]
 * @returns {Promise<object[]>}
 */
export async function searchMail(args) {
  if (!args || typeof args.query !== 'string' || !args.query.trim()) {
    throw new Error('searchMail: "query" must be a non-empty string');
  }
  const limit = Math.max(1, Math.min(args.limit ?? 25, 250));
  const { accessToken } = await getAccessToken();
  return graphList(accessToken, '/me/messages', {
    query: {
      $search: `"${args.query.replace(/"/g, '\\"')}"`,
      $top: Math.min(limit, 100),
      $select: MESSAGE_LIST_SELECT,
    },
    headers: { ConsistencyLevel: 'eventual' },
    limit,
  });
}

/**
 * Fetch a single message by id, optionally expanding attachments.
 */
export async function readMessage({ id, expandAttachments = false } = {}) {
  if (!id) throw new Error('readMessage: "id" is required');
  const query = { $select: MESSAGE_DETAIL_SELECT };
  if (expandAttachments) query.$expand = 'attachments($select=id,name,contentType,size,isInline)';
  const { accessToken } = await getAccessToken();
  return graphRequest(accessToken, 'GET', `/me/messages/${encodeURIComponent(id)}`, { query });
}

/** Toggle the isRead flag on a message. */
export async function markRead({ id, isRead = true } = {}) {
  if (!id) throw new Error('markRead: "id" is required');
  const { accessToken } = await getAccessToken();
  await graphRequest(accessToken, 'PATCH', `/me/messages/${encodeURIComponent(id)}`, {
    body: { isRead: Boolean(isRead) },
  });
  return { id, isRead: Boolean(isRead) };
}

/**
 * Escape hatch: return a fresh access token plus the cached account info so
 * other skills can issue arbitrary Graph calls.
 *
 * @returns {Promise<{ accessToken: string, account: object|null, expiresOn: Date|null, scopes: string[] }>}
 */
export async function getAuthenticatedClient(opts = {}) {
  return getAccessToken(opts);
}

/**
 * Look up the signed-in user's mailbox. Useful for `doctor`/`setup` UI.
 */
export async function getMe() {
  const { accessToken } = await getAccessToken();
  return graphRequest(accessToken, 'GET', '/me', {
    query: { $select: 'id,displayName,userPrincipalName,mail' },
  });
}
