// Tiny fetch-based Microsoft Graph client.
//
// Why not @microsoft/microsoft-graph-client? Built-in fetch + careful header
// handling covers every endpoint this skill needs and keeps the dep tree small
// (just @azure/msal-node).

const GRAPH_BASE = 'https://graph.microsoft.com/v1.0';

export class GraphError extends Error {
  constructor({ status, code, message, requestId, body }) {
    super(message || `Graph request failed (${status}${code ? ` ${code}` : ''})`);
    this.name = 'GraphError';
    this.status = status;
    this.code = code || null;
    this.requestId = requestId || null;
    this.body = body || null;
  }
  toJSON() {
    return {
      error: {
        status: this.status,
        code: this.code,
        message: this.message,
        requestId: this.requestId,
      },
    };
  }
}

function buildUrl(pathOrUrl, query) {
  const isAbs = /^https?:\/\//i.test(pathOrUrl);
  const url = new URL(isAbs ? pathOrUrl : `${GRAPH_BASE}${pathOrUrl.startsWith('/') ? '' : '/'}${pathOrUrl}`);
  if (query && typeof query === 'object') {
    for (const [k, v] of Object.entries(query)) {
      if (v === undefined || v === null) continue;
      const key = k.startsWith('$') ? k : k;
      if (Array.isArray(v)) {
        for (const item of v) url.searchParams.append(key, String(item));
      } else {
        url.searchParams.set(key, String(v));
      }
    }
  }
  return url.toString();
}

async function parseBody(res) {
  const ct = res.headers.get('content-type') || '';
  if (res.status === 204 || res.status === 202) return null;
  if (ct.includes('application/json')) {
    try { return await res.json(); } catch { return null; }
  }
  try { return await res.text(); } catch { return null; }
}

/**
 * Issue a Graph request.
 *
 * @param {string} accessToken
 * @param {'GET'|'POST'|'PATCH'|'DELETE'|'PUT'} method
 * @param {string} pathOrUrl - either a path (e.g. "/me/messages") or a full URL
 * @param {object} [opts]
 * @param {Record<string, any>} [opts.query]
 * @param {any} [opts.body] - JSON-serialised automatically
 * @param {Record<string, string>} [opts.headers]
 * @returns {Promise<any>} parsed JSON, or null for empty responses
 * @throws {GraphError}
 */
export async function graphRequest(accessToken, method, pathOrUrl, opts = {}) {
  if (!accessToken) throw new Error('graphRequest requires an accessToken');
  const url = buildUrl(pathOrUrl, opts.query);
  const headers = {
    Authorization: `Bearer ${accessToken}`,
    Accept: 'application/json',
    ...(opts.headers || {}),
  };
  let body;
  if (opts.body !== undefined && opts.body !== null) {
    if (typeof opts.body === 'string' || opts.body instanceof Uint8Array) {
      body = opts.body;
    } else {
      body = JSON.stringify(opts.body);
      if (!headers['Content-Type'] && !headers['content-type']) {
        headers['Content-Type'] = 'application/json';
      }
    }
  }

  let res;
  try {
    res = await fetch(url, { method, headers, body });
  } catch (err) {
    throw new GraphError({
      status: 0,
      code: 'NetworkError',
      message: `network error contacting Microsoft Graph: ${err.message}`,
    });
  }

  if (!res.ok) {
    const parsed = await parseBody(res);
    const errObj = parsed && typeof parsed === 'object' && parsed.error ? parsed.error : {};
    throw new GraphError({
      status: res.status,
      code: errObj.code || null,
      message: errObj.message || (typeof parsed === 'string' ? parsed : null) || res.statusText,
      requestId: res.headers.get('request-id') || res.headers.get('x-ms-ags-diagnostic') || null,
      body: parsed,
    });
  }

  return parseBody(res);
}

/**
 * Page through a Graph list endpoint until `limit` items are accumulated or the
 * server runs out. Honours `@odata.nextLink`.
 */
export async function graphList(accessToken, pathOrUrl, opts = {}) {
  const limit = opts.limit ?? Infinity;
  const items = [];
  let url = pathOrUrl;
  let query = opts.query;
  let headers = opts.headers;
  while (items.length < limit) {
    const page = await graphRequest(accessToken, 'GET', url, { query, headers });
    const value = (page && page.value) || [];
    for (const it of value) {
      items.push(it);
      if (items.length >= limit) break;
    }
    const next = page && page['@odata.nextLink'];
    if (!next || items.length >= limit) break;
    url = next;
    query = undefined; // nextLink already carries query params
  }
  return items;
}
