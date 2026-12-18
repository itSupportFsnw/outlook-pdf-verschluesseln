// Remembers which password belongs to which encrypted file (PDF or Office), so the password
// is still there after the pane was closed or Outlook restarted. Stored only in this browser
// profile on this device (localStorage of the add-in), keyed by the SHA-256 of the encrypted
// file and by an ID inside the file (in case the sent copy's bytes differ): the PDF's
// document ID, or the random salt of an Office file's encryption. Forgotten after 30 days.
// Never sent anywhere.

const KEY = "pdfEncrypt.passwords.v1";
const MAX_AGE_MS = 30 * 24 * 60 * 60 * 1000;

function defaultStorage() {
  try {
    return globalThis.localStorage ?? null;
  } catch {
    return null; // storage blocked: the add-in still works, it just can't remember
  }
}

/** Bytes as a Latin-1 string (TextDecoder may be missing in classic Outlook's event runtime). */
function latin1(bytes) {
  if (typeof TextDecoder === "function") return new TextDecoder("latin1").decode(bytes);
  let s = "";
  for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  return s;
}

/** SHA-256 of the file as hex. */
export async function fingerprint(bytes) {
  const digest = await crypto.subtle.digest("SHA-256", bytes);
  return [...new Uint8Array(digest)].map((b) => b.toString(16).padStart(2, "0")).join("");
}

/**
 * A quick checksum of the file (length + two 32-bit FNV-1a hashes), plain JavaScript.
 * Not for security: it only tells one draft's attachments apart, for the lists the pane
 * shares with the send check via sessionData. Classic Outlook's send-check runtime has no
 * crypto, so it can't compute fingerprint() there.
 */
export function quickId(bytes) {
  let a = 0x811c9dc5;
  let b = 0x9747b28c;
  for (let i = 0; i < bytes.length; i++) {
    a = Math.imul(a ^ bytes[i], 0x01000193);
    b = Math.imul(b ^ bytes[i], 0x5bd1e995);
  }
  return "q:" + bytes.length.toString(16) + ":" + (a >>> 0).toString(16) + ":" + (b >>> 0).toString(16);
}

/**
 * The PDF's document ID (first entry of the trailer's /ID array, last occurrence wins for
 * incremental updates), lower-case hex, or null. It's stored unencrypted, also in
 * encrypted PDFs, and qpdf gives every encrypted file a fresh one.
 */
export function pdfDocumentId(bytes) {
  const text = latin1(bytes);
  const all = [...text.matchAll(/\/ID\s*\[\s*<([0-9A-Fa-f]{16,})>/g)];
  return all.length ? all[all.length - 1][1].toLowerCase() : null;
}

/**
 * The random salt of an Office file's password encryption (keyData saltValue in its
 * EncryptionInfo, stored as plain text), or null. Unique for each encryption.
 */
export function officeEncryptionId(bytes) {
  if (bytes.length < 8 || bytes[0] !== 0xd0 || bytes[1] !== 0xcf || bytes[2] !== 0x11 || bytes[3] !== 0xe0) return null;
  const m = /<keyData\b[^>]*\bsaltValue="([A-Za-z0-9+/=]{16,})"/.exec(latin1(bytes));
  return m ? m[1] : null;
}

async function keysFor(bytes) {
  const keys = [await fingerprint(bytes)];
  const office = officeEncryptionId(bytes);
  const id = office ? null : pdfDocumentId(bytes);
  if (id) keys.push("id:" + id);
  if (office) keys.push("salt:" + office);
  return keys;
}

function load(storage, now) {
  let entries = {};
  try {
    entries = JSON.parse(storage.getItem(KEY) || "{}") || {};
  } catch {
    entries = {};
  }
  for (const [k, v] of Object.entries(entries)) {
    if (!v || typeof v.pw !== "string" || !(now - v.at < MAX_AGE_MS)) delete entries[k];
  }
  return entries;
}

function save(storage, entries) {
  try {
    storage.setItem(KEY, JSON.stringify(entries));
  } catch {
    /* quota or blocked: ignore */
  }
}

/** Remembers `password` for this encrypted file. */
export async function rememberPassword(encryptedBytes, password, storage = defaultStorage(), now = Date.now()) {
  if (!storage) return;
  const entries = load(storage, now);
  for (const k of await keysFor(encryptedBytes)) entries[k] = { pw: password, at: now };
  save(storage, entries);
}

/** The remembered password for this encrypted file, or null. */
export async function recallPassword(encryptedBytes, storage = defaultStorage(), now = Date.now()) {
  if (!storage) return null;
  const entries = load(storage, now);
  save(storage, entries); // drops expired entries
  for (const k of await keysFor(encryptedBytes)) if (entries[k]) return entries[k].pw;
  return null;
}

// Files the user deliberately put back unencrypted ("Rückgängig" in the pane). The send
// check leaves these alone. This device only, by fingerprint; forgotten after 24 hours so a
// file isn't exempt forever.
const SKIP_KEY = "pdfEncrypt.leftUnencrypted.v1";
const SKIP_MAX_AGE_MS = 24 * 60 * 60 * 1000;

function loadSkips(storage, now) {
  let entries = {};
  try {
    entries = JSON.parse(storage.getItem(SKIP_KEY) || "{}") || {};
  } catch {
    entries = {};
  }
  for (const [k, at] of Object.entries(entries)) if (!(now - at < SKIP_MAX_AGE_MS)) delete entries[k];
  return entries;
}

/** Marks this (unencrypted) file as deliberately left unencrypted. */
export async function markLeftUnencrypted(bytes, storage = defaultStorage(), now = Date.now()) {
  if (!storage) return;
  const entries = loadSkips(storage, now);
  entries[await fingerprint(bytes)] = now;
  try {
    storage.setItem(SKIP_KEY, JSON.stringify(entries));
  } catch {
    /* ignore */
  }
}

/** True if the user deliberately left this file unencrypted. */
export async function isLeftUnencrypted(bytes, storage = defaultStorage(), now = Date.now()) {
  if (!storage) return false;
  return Boolean(loadSkips(storage, now)[await fingerprint(bytes)]);
}
