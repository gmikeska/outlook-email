// MSAL device-code authentication for personal Microsoft Accounts (and work/school
// accounts) plus a small token-cache persistence layer that transparently encrypts
// at rest when OUTLOOK_CACHE_PASSPHRASE is set.
//
// Single public entry point: `getAccessToken({ scopes, forceInteractive })` returns
// a Bearer access token, refreshing silently when possible and falling through to
// device-code only when no usable cached account exists (or the caller explicitly
// requests interactive).

import { mkdir, readFile, writeFile, chmod, stat } from 'node:fs/promises';
import { Buffer } from 'node:buffer';
import path from 'node:path';

import { PublicClientApplication, LogLevel } from '@azure/msal-node';

import { loadConfig, getCachePath } from './config.mjs';
import { encryptString, decryptString, looksEncrypted } from './crypto.mjs';

/** Default delegated scopes used across every command. */
export const DEFAULT_SCOPES = [
  'Mail.ReadWrite',
  'Mail.Send',
  'User.Read',
  'offline_access',
];

const _appCache = new Map(); // clientId|authority -> PublicClientApplication
let _warnedPlaintext = false;

function buildAuthority(tenant) {
  return `https://login.microsoftonline.com/${tenant || 'consumers'}`;
}

async function readCacheFile(filePath, passphrase) {
  let raw;
  try {
    raw = await readFile(filePath);
  } catch (err) {
    if (err.code === 'ENOENT') return null;
    throw err;
  }
  if (raw.length === 0) return null;
  if (looksEncrypted(raw)) {
    if (!passphrase) {
      throw new Error(
        `token cache at ${filePath} is encrypted but OUTLOOK_CACHE_PASSPHRASE is not set`,
      );
    }
    return decryptString(raw, passphrase);
  }
  return raw.toString('utf8');
}

async function writeCacheFile(filePath, serialized, passphrase) {
  await mkdir(path.dirname(filePath), { recursive: true, mode: 0o700 });
  if (passphrase) {
    const blob = encryptString(serialized, passphrase);
    await writeFile(filePath, blob, { mode: 0o600 });
  } else {
    if (!_warnedPlaintext && process.stderr.isTTY) {
      process.stderr.write(
        '[outlook-email] warning: OUTLOOK_CACHE_PASSPHRASE not set; ' +
        `token cache stored UNENCRYPTED at ${filePath} (chmod 600)\n`,
      );
      _warnedPlaintext = true;
    }
    await writeFile(filePath, serialized, { mode: 0o600 });
  }
  try { await chmod(filePath, 0o600); } catch { /* best effort */ }
}

function makeCachePlugin(filePath, passphrase) {
  return {
    beforeCacheAccess: async (cacheContext) => {
      const data = await readCacheFile(filePath, passphrase);
      if (data) {
        cacheContext.tokenCache.deserialize(data);
      }
    },
    afterCacheAccess: async (cacheContext) => {
      if (cacheContext.cacheHasChanged) {
        const serialized = cacheContext.tokenCache.serialize();
        await writeCacheFile(filePath, serialized, passphrase);
      }
    },
  };
}

function getApp(config) {
  const key = `${config.clientId}|${config.authority}`;
  if (_appCache.has(key)) return _appCache.get(key);

  const cachePlugin = makeCachePlugin(config.cachePath, config.cachePassphrase);

  const pca = new PublicClientApplication({
    auth: {
      clientId: config.clientId,
      authority: config.authority,
    },
    cache: { cachePlugin },
    system: {
      loggerOptions: {
        loggerCallback: (level, message, containsPii) => {
          if (containsPii || !process.env.OUTLOOK_VERBOSE) return;
          if (level === LogLevel.Error) process.stderr.write(`[msal] ${message}\n`);
        },
        piiLoggingEnabled: false,
        logLevel: process.env.OUTLOOK_VERBOSE ? LogLevel.Info : LogLevel.Warning,
      },
    },
  });
  _appCache.set(key, pca);
  return pca;
}

async function pickAccount(pca, preferredUsername) {
  const accounts = await pca.getTokenCache().getAllAccounts();
  if (accounts.length === 0) return null;
  if (preferredUsername) {
    const match = accounts.find((a) =>
      a.username && a.username.toLowerCase() === preferredUsername.toLowerCase(),
    );
    if (match) return match;
  }
  return accounts[0];
}

/**
 * Acquire an access token. Tries silent refresh first, falls back to device-code
 * only when no cached account exists or `forceInteractive` is true.
 *
 * @param {object} [opts]
 * @param {string[]} [opts.scopes] - defaults to DEFAULT_SCOPES
 * @param {boolean} [opts.forceInteractive] - skip silent refresh and prompt
 * @param {(info: import('@azure/msal-node').DeviceCodeResponse) => void} [opts.onDeviceCode]
 *   - called with the device-code response so the caller can render it
 * @returns {Promise<{accessToken: string, account: import('@azure/msal-common').AccountInfo, expiresOn: Date|null, scopes: string[]}>}
 */
export async function getAccessToken(opts = {}) {
  const scopes = opts.scopes && opts.scopes.length ? opts.scopes : DEFAULT_SCOPES;
  const config = await loadConfig();
  const pca = getApp(config);

  if (!opts.forceInteractive) {
    const account = await pickAccount(pca, config.preferredUsername);
    if (account) {
      try {
        const res = await pca.acquireTokenSilent({ account, scopes });
        if (res && res.accessToken) {
          return {
            accessToken: res.accessToken,
            account: res.account,
            expiresOn: res.expiresOn ?? null,
            scopes: res.scopes ?? scopes,
          };
        }
      } catch (err) {
        // Fall through to device-code on InteractionRequiredAuthError or expired RT.
        if (process.env.OUTLOOK_VERBOSE) {
          process.stderr.write(`[outlook-email] silent acquire failed: ${err.message}\n`);
        }
      }
    }
  }

  const onDeviceCode = opts.onDeviceCode || ((info) => {
    process.stderr.write(`\n${info.message}\n\n`);
  });

  const res = await pca.acquireTokenByDeviceCode({
    scopes,
    deviceCodeCallback: onDeviceCode,
  });
  if (!res || !res.accessToken) {
    throw new Error('device-code authentication did not return an access token');
  }
  return {
    accessToken: res.accessToken,
    account: res.account,
    expiresOn: res.expiresOn ?? null,
    scopes: res.scopes ?? scopes,
  };
}

/** Convenience for `setup` and `doctor`: list cached accounts. */
export async function listAccounts() {
  const config = await loadConfig();
  const pca = getApp(config);
  return pca.getTokenCache().getAllAccounts();
}

/** Remove all cached accounts (used by `setup --reset`). */
export async function clearCache() {
  const config = await loadConfig();
  const cache = getApp(config).getTokenCache();
  const accounts = await cache.getAllAccounts();
  for (const a of accounts) {
    await cache.removeAccount(a);
  }
  // Also unlink the on-disk cache so the file goes away cleanly.
  try {
    const { unlink } = await import('node:fs/promises');
    await unlink(config.cachePath);
  } catch (err) {
    if (err.code !== 'ENOENT') throw err;
  }
}

/** Path used by setup/doctor to surface to the user. */
export async function cacheLocation() {
  return getCachePath();
}

// Re-exported for tests / advanced consumers.
export { Buffer };
