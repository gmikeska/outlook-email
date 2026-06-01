// Credential + path loading for the outlook-email skill.
//
// Precedence (highest first) for each individual field:
//   1. Process environment (OUTLOOK_CLIENT_ID, OUTLOOK_TENANT, OUTLOOK_CLIENT_SECRET,
//      OUTLOOK_USERNAME, OUTLOOK_AUTHORITY).
//   2. JSON file at $OUTLOOK_SECRETS_FILE.
//   3. Default file at $XDG_CONFIG_HOME/openclaw-outlook-email/secrets.json
//      (or .enc). When the file extension is .enc or the magic bytes match,
//      it is decrypted with OUTLOOK_CACHE_PASSPHRASE.
//
// The secrets file schema:
//   { "clientId": "...", "tenant": "consumers", "clientSecret": "optional",
//     "username": "user@outlook.com", "authority": "https://login.microsoftonline.com/consumers" }

import { readFile, stat } from 'node:fs/promises';
import { Buffer } from 'node:buffer';
import path from 'node:path';
import os from 'node:os';

import { decryptString, looksEncrypted } from './crypto.mjs';

const SECRETS_BASENAME = 'secrets.json';
const SECRETS_ENC_BASENAME = 'secrets.json.enc';
const CACHE_BASENAME = 'token-cache.bin';

let _cached;

function configDir() {
  const xdg = process.env.XDG_CONFIG_HOME;
  const base = xdg && xdg.length > 0 ? xdg : path.join(os.homedir(), '.config');
  return path.join(base, 'openclaw-outlook-email');
}

export function getCachePath() {
  if (process.env.OUTLOOK_CACHE_FILE) return process.env.OUTLOOK_CACHE_FILE;
  return path.join(configDir(), CACHE_BASENAME);
}

async function isWorldReadable(filePath) {
  try {
    const s = await stat(filePath);
    return (s.mode & 0o077) !== 0;
  } catch {
    return false;
  }
}

async function readSecretsFile(filePath) {
  let raw;
  try {
    raw = await readFile(filePath);
  } catch (err) {
    if (err.code === 'ENOENT') return null;
    throw err;
  }

  const encrypted = looksEncrypted(raw) || filePath.endsWith('.enc');
  let text;
  if (encrypted) {
    const passphrase = process.env.OUTLOOK_CACHE_PASSPHRASE;
    if (!passphrase) {
      throw new Error(
        `secrets file ${filePath} is encrypted but OUTLOOK_CACHE_PASSPHRASE is not set`,
      );
    }
    text = decryptString(raw, passphrase);
  } else {
    if (await isWorldReadable(filePath)) {
      throw new Error(
        `secrets file ${filePath} has too-open permissions; run: chmod 600 ${filePath}`,
      );
    }
    text = raw.toString('utf8');
  }

  let parsed;
  try {
    parsed = JSON.parse(text);
  } catch (err) {
    const e = new Error(`secrets file ${filePath} is not valid JSON: ${err.message}`);
    e.cause = err;
    throw e;
  }
  if (parsed == null || typeof parsed !== 'object') {
    throw new Error(`secrets file ${filePath} did not parse to an object`);
  }
  return parsed;
}

async function discoverSecretsFile() {
  if (process.env.OUTLOOK_SECRETS_FILE) {
    return process.env.OUTLOOK_SECRETS_FILE;
  }
  const dir = configDir();
  for (const candidate of [path.join(dir, SECRETS_ENC_BASENAME), path.join(dir, SECRETS_BASENAME)]) {
    try {
      await stat(candidate);
      return candidate;
    } catch {
      // continue
    }
  }
  return null;
}

/**
 * Load resolved configuration. Throws a descriptive error when the client ID
 * cannot be located (this is the only strictly-required field).
 *
 * @param {{ refresh?: boolean }} [opts]
 * @returns {Promise<{
 *   clientId: string,
 *   tenant: string,
 *   authority: string,
 *   clientSecret: string|null,
 *   preferredUsername: string|null,
 *   cachePath: string,
 *   cachePassphrase: string|null,
 *   secretsFile: string|null,
 * }>}
 */
export async function loadConfig(opts = {}) {
  if (_cached && !opts.refresh) return _cached;

  const secretsFile = await discoverSecretsFile();
  const fromFile = secretsFile ? await readSecretsFile(secretsFile) : null;

  const pick = (envKey, fileKey) => {
    const fromEnv = process.env[envKey];
    if (fromEnv && fromEnv.length > 0) return fromEnv;
    if (fromFile && typeof fromFile[fileKey] === 'string' && fromFile[fileKey].length > 0) {
      return fromFile[fileKey];
    }
    return null;
  };

  const clientId = pick('OUTLOOK_CLIENT_ID', 'clientId');
  if (!clientId) {
    const hint = secretsFile
      ? `(checked env OUTLOOK_CLIENT_ID and ${secretsFile})`
      : `(set env OUTLOOK_CLIENT_ID or create ${path.join(configDir(), SECRETS_BASENAME)})`;
    throw new Error(
      `missing client ID ${hint}. See references/azure-setup.md for the one-time setup steps.`,
    );
  }
  const tenant = pick('OUTLOOK_TENANT', 'tenant') || 'consumers';
  const explicitAuthority = pick('OUTLOOK_AUTHORITY', 'authority');
  const authority = explicitAuthority || `https://login.microsoftonline.com/${tenant}`;
  const clientSecret = pick('OUTLOOK_CLIENT_SECRET', 'clientSecret');
  const preferredUsername = pick('OUTLOOK_USERNAME', 'username');

  _cached = {
    clientId,
    tenant,
    authority,
    clientSecret,
    preferredUsername,
    cachePath: getCachePath(),
    cachePassphrase: process.env.OUTLOOK_CACHE_PASSPHRASE || null,
    secretsFile,
  };
  return _cached;
}

/** Test helper: reset memoised config. */
export function resetConfigCache() {
  _cached = undefined;
}
