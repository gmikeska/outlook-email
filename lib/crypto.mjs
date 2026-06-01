// AES-256-GCM helpers for the token cache and (optionally) the secrets file.
//
// On-disk format (Buffer, little-endian):
//   magic   "OEv1"        4 bytes
//   salt                  16 bytes  (per-file, used by scrypt KDF)
//   iv                    12 bytes  (per-write, random)
//   tag                   16 bytes  (GCM auth tag)
//   ciphertext            N bytes
//
// The passphrase is taken from OUTLOOK_CACHE_PASSPHRASE (or supplied directly to
// the encrypt/decrypt functions). The KDF cost parameters are conservative; the
// cache is read/written only a handful of times per process lifetime.

import { Buffer } from 'node:buffer';
import { randomBytes, scryptSync, createCipheriv, createDecipheriv } from 'node:crypto';

const MAGIC = Buffer.from('OEv1', 'utf8');
const SALT_BYTES = 16;
const IV_BYTES = 12;
const TAG_BYTES = 16;
const KEY_BYTES = 32; // AES-256
const SCRYPT_COST = 1 << 15; // N=32768
const SCRYPT_BLOCK_SIZE = 8;
const SCRYPT_PARALLEL = 1;

function deriveKey(passphrase, salt) {
  if (typeof passphrase !== 'string' || passphrase.length === 0) {
    throw new Error('passphrase must be a non-empty string');
  }
  return scryptSync(Buffer.from(passphrase, 'utf8'), salt, KEY_BYTES, {
    N: SCRYPT_COST,
    r: SCRYPT_BLOCK_SIZE,
    p: SCRYPT_PARALLEL,
    maxmem: 64 * 1024 * 1024,
  });
}

/** Encrypt a UTF-8 string. Returns a Buffer in the layout documented above. */
export function encryptString(plaintext, passphrase) {
  if (typeof plaintext !== 'string') {
    throw new TypeError('plaintext must be a string');
  }
  const salt = randomBytes(SALT_BYTES);
  const iv = randomBytes(IV_BYTES);
  const key = deriveKey(passphrase, salt);
  const cipher = createCipheriv('aes-256-gcm', key, iv);
  const ct = Buffer.concat([cipher.update(plaintext, 'utf8'), cipher.final()]);
  const tag = cipher.getAuthTag();
  return Buffer.concat([MAGIC, salt, iv, tag, ct]);
}

/** Decrypt a Buffer produced by encryptString. Returns the UTF-8 plaintext. */
export function decryptString(buffer, passphrase) {
  if (!Buffer.isBuffer(buffer)) {
    throw new TypeError('buffer must be a Buffer');
  }
  const headerLen = MAGIC.length + SALT_BYTES + IV_BYTES + TAG_BYTES;
  if (buffer.length < headerLen) {
    throw new Error('ciphertext too short');
  }
  if (!buffer.subarray(0, MAGIC.length).equals(MAGIC)) {
    throw new Error('bad magic: file is not an OEv1 encrypted blob');
  }
  let offset = MAGIC.length;
  const salt = buffer.subarray(offset, offset + SALT_BYTES); offset += SALT_BYTES;
  const iv = buffer.subarray(offset, offset + IV_BYTES); offset += IV_BYTES;
  const tag = buffer.subarray(offset, offset + TAG_BYTES); offset += TAG_BYTES;
  const ct = buffer.subarray(offset);

  const key = deriveKey(passphrase, salt);
  const decipher = createDecipheriv('aes-256-gcm', key, iv);
  decipher.setAuthTag(tag);
  try {
    const pt = Buffer.concat([decipher.update(ct), decipher.final()]);
    return pt.toString('utf8');
  } catch (err) {
    const e = new Error('decryption failed: wrong passphrase or corrupt file');
    e.cause = err;
    throw e;
  }
}

/** True if the first bytes of `buffer` are the OEv1 magic marker. */
export function looksEncrypted(buffer) {
  return Buffer.isBuffer(buffer) && buffer.length >= MAGIC.length && buffer.subarray(0, MAGIC.length).equals(MAGIC);
}
