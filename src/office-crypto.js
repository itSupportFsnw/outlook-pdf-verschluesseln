// Password encryption for Word, Excel and PowerPoint files (.docx, .xlsx, .pptx, ...), the
// same as Office's own "Encrypt with password": ECMA-376 Agile Encryption ([MS-OFFCRYPTO]),
// AES-256-CBC with SHA-512 and 100,000 key derivation rounds, as Office 2013+ writes it.
// Word, Excel and PowerPoint (desktop, web, mobile) and LibreOffice ask for the password.
//
// Plain JavaScript with no imports and no platform crypto: classic Outlook runs the send
// check in a bare runtime (see scripts/bundle-launchevent.mjs), where only
// crypto.getRandomValues is available. Only "export function" so the bundler can include it.
//
// An unencrypted Office file is a ZIP package. The encrypted file is a Compound File
// (the old OLE container format) with two streams: EncryptionInfo (XML with salts and the
// encrypted key) and EncryptedPackage (the encrypted ZIP).

const SPIN_COUNT = 100000;
const SEGMENT = 4096; // EncryptedPackage is encrypted in 4096-byte segments
const BLOCK_KEY = {
  verifierInput: [0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79],
  verifierValue: [0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e],
  key: [0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6],
  hmacKey: [0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6],
  hmacValue: [0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33],
};
const PASSWORD_URI = "http://schemas.microsoft.com/office/2006/keyEncryptor/password";

// ---------------------------------------------------------------- public API

/**
 * How an Office file is protected:
 *  - "none":        a normal (ZIP) Office file: can be encrypted
 *  - "password":    already password-encrypted (needs a password to open)
 *  - "unsupported": anything else (old .doc/.xls/.ppt format, rights-managed, damaged):
 *                   left alone
 */
export function officeProtectionOf(bytes) {
  if (isZip(bytes)) return "none";
  if (!isCfb(bytes)) return "unsupported";
  try {
    const streams = readCfb(bytes, ["EncryptionInfo"]);
    return streams.has("EncryptionInfo") && streams.has("EncryptedPackage") ? "password" : "unsupported";
  } catch {
    return "unsupported";
  }
}

/** Encrypts an Office file (ZIP package) with `password`. Returns the encrypted file. */
export function encryptOffice(bytes, password, spinCount = SPIN_COUNT) {
  if (!password) throw new Error("Kein Passwort angegeben.");
  if (!isZip(bytes)) {
    throw new Error(isCfb(bytes) ? "Die Datei ist bereits geschützt oder im alten Office-Format." : "Keine gültige Office-Datei.");
  }
  const secretKey = randomBytes(32);
  const keyDataSalt = randomBytes(16);
  const keySalt = randomBytes(16);

  // The document, in 4096-byte segments, each with its own IV, after an 8-byte size field.
  const pkg = new Uint8Array(8 + paddedLength(bytes.length));
  writeUint64(pkg, 0, bytes.length);
  const aes = new Aes(secretKey);
  for (let i = 0, off = 0; off < bytes.length; i++, off += SEGMENT) {
    const segment = bytes.subarray(off, Math.min(off + SEGMENT, bytes.length));
    const iv = segmentIv(keyDataSalt, i);
    pkg.set(aes.encryptCbc(zeroPad(segment), iv), 8 + off);
  }

  // Data integrity: an HMAC over the whole EncryptedPackage stream.
  const hmacKey = randomBytes(64);
  const hmacValue = hmacSha512(hmacKey, pkg);
  const encryptedHmacKey = aes.encryptCbc(hmacKey, blockIv(keyDataSalt, BLOCK_KEY.hmacKey));
  const encryptedHmacValue = aes.encryptCbc(hmacValue, blockIv(keyDataSalt, BLOCK_KEY.hmacValue));

  // The secret key, encrypted with keys derived from the password, plus a verifier so
  // Office can tell a wrong password.
  const base = passwordHash(password, keySalt, spinCount);
  const verifierInput = randomBytes(16);
  const enc = (blockKey, data) => new Aes(derivedKey(base, blockKey, 32)).encryptCbc(data, keySalt);
  const encryptedVerifierHashInput = enc(BLOCK_KEY.verifierInput, verifierInput);
  const encryptedVerifierHashValue = enc(BLOCK_KEY.verifierValue, sha512(verifierInput));
  const encryptedKeyValue = enc(BLOCK_KEY.key, secretKey);

  const params = 'saltSize="16" blockSize="16" keyBits="256" hashSize="64" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512"';
  const xml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
    '<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password" xmlns:c="http://schemas.microsoft.com/office/2006/keyEncryptor/certificate">' +
    `<keyData ${params} saltValue="${b64(keyDataSalt)}"/>` +
    `<dataIntegrity encryptedHmacKey="${b64(encryptedHmacKey)}" encryptedHmacValue="${b64(encryptedHmacValue)}"/>` +
    `<keyEncryptors><keyEncryptor uri="${PASSWORD_URI}">` +
    `<p:encryptedKey spinCount="${spinCount}" ${params} saltValue="${b64(keySalt)}" ` +
    `encryptedVerifierHashInput="${b64(encryptedVerifierHashInput)}" encryptedVerifierHashValue="${b64(encryptedVerifierHashValue)}" ` +
    `encryptedKeyValue="${b64(encryptedKeyValue)}"/>` +
    "</keyEncryptor></keyEncryptors></encryption>";
  // Version 4.4 (Agile), flags 0x40.
  const info = new Uint8Array(8 + xml.length);
  info.set([4, 0, 4, 0, 0x40, 0, 0, 0]);
  for (let i = 0; i < xml.length; i++) info[8 + i] = xml.charCodeAt(i); // ASCII only

  return writeCfb([
    { name: "EncryptionInfo", data: info },
    { name: "EncryptedPackage", data: pkg },
  ]);
}

/** Decrypts a file encrypted with Agile encryption. Throws "Falsches Passwort." if wrong. */
export function decryptOffice(bytes, password) {
  const streams = readCfb(bytes);
  const info = streams.get("EncryptionInfo");
  const pkg = streams.get("EncryptedPackage");
  if (!info || !pkg) throw new Error("Die Datei ist nicht mit einem Passwort verschlüsselt.");
  if (info[0] !== 4 || info[2] !== 4) throw new Error("Nicht unterstützte Office-Verschlüsselung.");
  const xml = latin1(info.subarray(8));
  const keyData = attributes(xml, "keyData");
  const encKey = attributes(xml, "encryptedKey");
  for (const a of [keyData, encKey]) {
    if (a.cipherAlgorithm !== "AES" || a.cipherChaining !== "ChainingModeCBC" || a.hashAlgorithm !== "SHA512") {
      throw new Error("Nicht unterstützte Office-Verschlüsselung.");
    }
  }
  const keySalt = unb64(encKey.saltValue);
  const keyBytes = Number(encKey.keyBits) / 8;
  const base = passwordHash(password, keySalt, Number(encKey.spinCount));
  const dec = (blockKey, data) => new Aes(derivedKey(base, blockKey, keyBytes)).decryptCbc(data, keySalt.subarray(0, 16));

  const verifierInput = dec(BLOCK_KEY.verifierInput, unb64(encKey.encryptedVerifierHashInput)).subarray(0, Number(encKey.saltSize));
  const verifierHash = dec(BLOCK_KEY.verifierValue, unb64(encKey.encryptedVerifierHashValue)).subarray(0, 64);
  if (!equalBytes(sha512(verifierInput), verifierHash)) throw new Error("Falsches Passwort.");

  const secretKey = dec(BLOCK_KEY.key, unb64(encKey.encryptedKeyValue)).subarray(0, Number(keyData.keyBits) / 8);
  const keyDataSalt = unb64(keyData.saltValue);
  const size = readUint64(pkg, 0);
  if (size > pkg.length - 8) throw new Error("Beschädigte Office-Datei.");
  const out = new Uint8Array(size);
  const aes = new Aes(secretKey);
  for (let i = 0, off = 0; off < size; i++, off += SEGMENT) {
    const end = Math.min(off + SEGMENT, size);
    const encrypted = pkg.subarray(8 + off, 8 + off + paddedLength(end - off));
    out.set(aes.decryptCbc(encrypted, segmentIv(keyDataSalt, i)).subarray(0, end - off), off);
  }
  return out;
}

// ---------------------------------------------------------------- helpers

function isZip(b) {
  return b.length > 4 && b[0] === 0x50 && b[1] === 0x4b && b[2] === 0x03 && b[3] === 0x04;
}

const CFB_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
function isCfb(b) {
  return b.length >= 512 && CFB_MAGIC.every((v, i) => b[i] === v);
}

function randomBytes(n) {
  const b = new Uint8Array(n);
  crypto.getRandomValues(b);
  return b;
}

function paddedLength(n) {
  return Math.ceil(n / 16) * 16;
}

function zeroPad(b) {
  if (b.length % 16 === 0) return b;
  const out = new Uint8Array(paddedLength(b.length));
  out.set(b);
  return out;
}

function writeUint64(b, off, n) {
  b[off] = n & 255; b[off + 1] = (n >>> 8) & 255; b[off + 2] = (n >>> 16) & 255; b[off + 3] = (n >>> 24) & 255;
  const hi = Math.floor(n / 4294967296);
  b[off + 4] = hi & 255; b[off + 5] = (hi >>> 8) & 255; b[off + 6] = (hi >>> 16) & 255; b[off + 7] = (hi >>> 24) & 255;
}

function readUint64(b, off) {
  const lo = (b[off] | (b[off + 1] << 8) | (b[off + 2] << 16) | (b[off + 3] << 24)) >>> 0;
  const hi = (b[off + 4] | (b[off + 5] << 8) | (b[off + 6] << 16) | (b[off + 7] << 24)) >>> 0;
  return hi * 4294967296 + lo;
}

function concat(...parts) {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let off = 0;
  for (const p of parts) {
    out.set(p, off);
    off += p.length;
  }
  return out;
}

function equalBytes(a, b) {
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= a[i] ^ b[i];
  return diff === 0;
}

function latin1(bytes) {
  let s = "";
  for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  return s;
}

function b64(bytes) {
  return btoa(latin1(bytes));
}

function unb64(s) {
  if (!s) throw new Error("Beschädigte Office-Datei.");
  const bin = atob(s);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

/** Attributes of the first element with this local name (namespace prefix ignored). */
function attributes(xml, localName) {
  const m = new RegExp(`<(?:\\w+:)?${localName}\\b([^>]*)>`).exec(xml);
  if (!m) throw new Error("Beschädigte Office-Datei.");
  const out = {};
  for (const [, k, v] of m[1].matchAll(/([\w:]+)="([^"]*)"/g)) out[k] = v;
  return out;
}

/** H(salt + password), then H(iterator + H) spinCount times ([MS-OFFCRYPTO] 2.3.4.11). */
function passwordHash(password, salt, spinCount) {
  const pw = new Uint8Array(password.length * 2);
  for (let i = 0; i < password.length; i++) {
    const c = password.charCodeAt(i); // UTF-16LE, as Office does
    pw[2 * i] = c & 255;
    pw[2 * i + 1] = c >>> 8;
  }
  let h = sha512(concat(salt, pw));
  const buf = new Uint8Array(4 + 64);
  for (let i = 0; i < spinCount; i++) {
    buf[0] = i & 255; buf[1] = (i >>> 8) & 255; buf[2] = (i >>> 16) & 255; buf[3] = (i >>> 24) & 255;
    buf.set(h, 4);
    h = sha512(buf);
  }
  return h;
}

/** H(base + blockKey), cut to the key size (padded with 0x36 if shorter). */
function derivedKey(base, blockKey, keyBytes) {
  return fitTo(sha512(concat(base, Uint8Array.from(blockKey))), keyBytes, 0x36);
}

function blockIv(salt, blockKey) {
  return fitTo(sha512(concat(salt, Uint8Array.from(blockKey))), 16, 0x36);
}

function segmentIv(salt, index) {
  return blockIv(salt, [index & 255, (index >>> 8) & 255, (index >>> 16) & 255, (index >>> 24) & 255]);
}

function fitTo(bytes, n, pad) {
  if (bytes.length >= n) return bytes.slice(0, n);
  const out = new Uint8Array(n).fill(pad);
  out.set(bytes);
  return out;
}

// ---------------------------------------------------------------- SHA-512

// Round constants and initial values as 32-bit halves (high, low).
const K512 = Int32Array.from([
  0x428a2f98, 0xd728ae22, 0x71374491, 0x23ef65cd, 0xb5c0fbcf, 0xec4d3b2f, 0xe9b5dba5, 0x8189dbbc,
  0x3956c25b, 0xf348b538, 0x59f111f1, 0xb605d019, 0x923f82a4, 0xaf194f9b, 0xab1c5ed5, 0xda6d8118,
  0xd807aa98, 0xa3030242, 0x12835b01, 0x45706fbe, 0x243185be, 0x4ee4b28c, 0x550c7dc3, 0xd5ffb4e2,
  0x72be5d74, 0xf27b896f, 0x80deb1fe, 0x3b1696b1, 0x9bdc06a7, 0x25c71235, 0xc19bf174, 0xcf692694,
  0xe49b69c1, 0x9ef14ad2, 0xefbe4786, 0x384f25e3, 0x0fc19dc6, 0x8b8cd5b5, 0x240ca1cc, 0x77ac9c65,
  0x2de92c6f, 0x592b0275, 0x4a7484aa, 0x6ea6e483, 0x5cb0a9dc, 0xbd41fbd4, 0x76f988da, 0x831153b5,
  0x983e5152, 0xee66dfab, 0xa831c66d, 0x2db43210, 0xb00327c8, 0x98fb213f, 0xbf597fc7, 0xbeef0ee4,
  0xc6e00bf3, 0x3da88fc2, 0xd5a79147, 0x930aa725, 0x06ca6351, 0xe003826f, 0x14292967, 0x0a0e6e70,
  0x27b70a85, 0x46d22ffc, 0x2e1b2138, 0x5c26c926, 0x4d2c6dfc, 0x5ac42aed, 0x53380d13, 0x9d95b3df,
  0x650a7354, 0x8baf63de, 0x766a0abb, 0x3c77b2a8, 0x81c2c92e, 0x47edaee6, 0x92722c85, 0x1482353b,
  0xa2bfe8a1, 0x4cf10364, 0xa81a664b, 0xbc423001, 0xc24b8b70, 0xd0f89791, 0xc76c51a3, 0x0654be30,
  0xd192e819, 0xd6ef5218, 0xd6990624, 0x5565a910, 0xf40e3585, 0x5771202a, 0x106aa070, 0x32bbd1b8,
  0x19a4c116, 0xb8d2d0c8, 0x1e376c08, 0x5141ab53, 0x2748774c, 0xdf8eeb99, 0x34b0bcb5, 0xe19b48a8,
  0x391c0cb3, 0xc5c95a63, 0x4ed8aa4a, 0xe3418acb, 0x5b9cca4f, 0x7763e373, 0x682e6ff3, 0xd6b2b8a3,
  0x748f82ee, 0x5defb2fc, 0x78a5636f, 0x43172f60, 0x84c87814, 0xa1f0ab72, 0x8cc70208, 0x1a6439ec,
  0x90befffa, 0x23631e28, 0xa4506ceb, 0xde82bde9, 0xbef9a3f7, 0xb2c67915, 0xc67178f2, 0xe372532b,
  0xca273ece, 0xea26619c, 0xd186b8c7, 0x21c0c207, 0xeada7dd6, 0xcde0eb1e, 0xf57d4f7f, 0xee6ed178,
  0x06f067aa, 0x72176fba, 0x0a637dc5, 0xa2c898a6, 0x113f9804, 0xbef90dae, 0x1b710b35, 0x131c471b,
  0x28db77f5, 0x23047d84, 0x32caab7b, 0x40c72493, 0x3c9ebe0a, 0x15c9bebc, 0x431d67c4, 0x9c100d4c,
  0x4cc5d4be, 0xcb3e42b6, 0x597f299c, 0xfc657e2a, 0x5fcb6fab, 0x3ad6faec, 0x6c44198c, 0x4a475817,
]);
const IV512 = Int32Array.from([
  0x6a09e667, 0xf3bcc908, 0xbb67ae85, 0x84caa73b, 0x3c6ef372, 0xfe94f82b, 0xa54ff53a, 0x5f1d36f1,
  0x510e527f, 0xade682d1, 0x9b05688c, 0x2b3e6c1f, 0x1f83d9ab, 0xfb41bd6b, 0x5be0cd19, 0x137e2179,
]);
const W512 = new Int32Array(160);
const TWO32 = 4294967296;

/** Processes 128-byte blocks of `b` from `p` to `end` into the state `H`. */
function sha512Blocks(H, b, p, end) {
  const W = W512;
  for (; p < end; p += 128) {
    for (let t = 0; t < 32; t++) {
      const q = p + 4 * t;
      W[t] = (b[q] << 24) | (b[q + 1] << 16) | (b[q + 2] << 8) | b[q + 3];
    }
    for (let t = 32; t < 160; t += 2) {
      const xh = W[t - 30], xl = W[t - 29]; // W[i-15]
      const s0h = ((xh >>> 1) | (xl << 31)) ^ ((xh >>> 8) | (xl << 24)) ^ (xh >>> 7);
      const s0l = ((xl >>> 1) | (xh << 31)) ^ ((xl >>> 8) | (xh << 24)) ^ ((xl >>> 7) | (xh << 25));
      const yh = W[t - 4], yl = W[t - 3]; // W[i-2]
      const s1h = ((yh >>> 19) | (yl << 13)) ^ ((yl >>> 29) | (yh << 3)) ^ (yh >>> 6);
      const s1l = ((yl >>> 19) | (yh << 13)) ^ ((yh >>> 29) | (yl << 3)) ^ ((yl >>> 6) | (yh << 26));
      const lo = (s1l >>> 0) + (W[t - 13] >>> 0) + (s0l >>> 0) + (W[t - 31] >>> 0);
      W[t] = s1h + W[t - 14] + s0h + W[t - 32] + ((lo / TWO32) | 0);
      W[t + 1] = lo;
    }
    let ah = H[0], al = H[1], bh = H[2], bl = H[3], ch = H[4], cl = H[5], dh = H[6], dl = H[7];
    let eh = H[8], el = H[9], fh = H[10], fl = H[11], gh = H[12], gl = H[13], hh = H[14], hl = H[15];
    for (let t = 0; t < 160; t += 2) {
      const S1h = ((eh >>> 14) | (el << 18)) ^ ((eh >>> 18) | (el << 14)) ^ ((el >>> 9) | (eh << 23));
      const S1l = ((el >>> 14) | (eh << 18)) ^ ((el >>> 18) | (eh << 14)) ^ ((eh >>> 9) | (el << 23));
      const chh = (eh & fh) ^ (~eh & gh), chl = (el & fl) ^ (~el & gl);
      const t1l = (hl >>> 0) + (S1l >>> 0) + (chl >>> 0) + (K512[t + 1] >>> 0) + (W[t + 1] >>> 0);
      const t1h = hh + S1h + chh + K512[t] + W[t] + ((t1l / TWO32) | 0);
      const S0h = ((ah >>> 28) | (al << 4)) ^ ((al >>> 2) | (ah << 30)) ^ ((al >>> 7) | (ah << 25));
      const S0l = ((al >>> 28) | (ah << 4)) ^ ((ah >>> 2) | (al << 30)) ^ ((ah >>> 7) | (al << 25));
      const mjh = (ah & bh) ^ (ah & ch) ^ (bh & ch), mjl = (al & bl) ^ (al & cl) ^ (bl & cl);
      const t2l = (S0l >>> 0) + (mjl >>> 0);
      const t2h = S0h + mjh + ((t2l / TWO32) | 0);
      hh = gh; hl = gl; gh = fh; gl = fl; fh = eh; fl = el;
      const el2 = (dl >>> 0) + ((t1l | 0) >>> 0);
      eh = (dh + (t1h | 0) + ((el2 / TWO32) | 0)) | 0; el = el2 | 0;
      dh = ch; dl = cl; ch = bh; cl = bl; bh = ah; bl = al;
      const al2 = ((t1l | 0) >>> 0) + ((t2l | 0) >>> 0);
      ah = ((t1h | 0) + (t2h | 0) + ((al2 / TWO32) | 0)) | 0; al = al2 | 0;
    }
    const s = [ah, al, bh, bl, ch, cl, dh, dl, eh, el, fh, fl, gh, gl, hh, hl];
    for (let i = 0; i < 16; i += 2) {
      const lo = (H[i + 1] >>> 0) + (s[i + 1] >>> 0);
      H[i] = H[i] + s[i] + ((lo / TWO32) | 0);
      H[i + 1] = lo;
    }
  }
}

/** SHA-512 over the concatenation of `parts`, without copying large inputs. */
function sha512(...parts) {
  const H = Int32Array.from(IV512);
  const buf = new Uint8Array(128);
  let used = 0;
  let total = 0;
  for (const data of parts) {
    let p = 0;
    total += data.length;
    if (used) {
      const take = Math.min(128 - used, data.length);
      buf.set(data.subarray(0, take), used);
      used += take;
      p = take;
      if (used < 128) continue;
      sha512Blocks(H, buf, 0, 128);
      used = 0;
    }
    const full = p + Math.floor((data.length - p) / 128) * 128;
    sha512Blocks(H, data, p, full);
    buf.set(data.subarray(full), 0);
    used = data.length - full;
  }
  // Padding: 0x80, zeros, 128-bit length in bits.
  buf.fill(0, used);
  buf[used] = 0x80;
  if (used >= 112) {
    sha512Blocks(H, buf, 0, 128);
    buf.fill(0);
  }
  const bits = total * 8;
  const hi = Math.floor(bits / TWO32);
  buf[120] = hi >>> 24; buf[121] = hi >>> 16; buf[122] = hi >>> 8; buf[123] = hi;
  buf[124] = bits >>> 24; buf[125] = bits >>> 16; buf[126] = bits >>> 8; buf[127] = bits;
  sha512Blocks(H, buf, 0, 128);
  const out = new Uint8Array(64);
  for (let i = 0; i < 16; i++) {
    out[4 * i] = H[i] >>> 24; out[4 * i + 1] = H[i] >>> 16; out[4 * i + 2] = H[i] >>> 8; out[4 * i + 3] = H[i];
  }
  return out;
}

function hmacSha512(key, data) {
  const k = new Uint8Array(128);
  k.set(key.length > 128 ? sha512(key) : key);
  const ipad = k.map((x) => x ^ 0x36);
  const opad = k.map((x) => x ^ 0x5c);
  return sha512(opad, sha512(ipad, data));
}

// ---------------------------------------------------------------- AES (CBC)

// Lookup tables, built once: 4 round tables + S-box, for encryption and decryption.
let AES_TABLES = null;
function aesTables() {
  if (AES_TABLES) return AES_TABLES;
  const enc = [new Int32Array(256), new Int32Array(256), new Int32Array(256), new Int32Array(256), new Int32Array(256)];
  const dec = [new Int32Array(256), new Int32Array(256), new Int32Array(256), new Int32Array(256), new Int32Array(256)];
  const sbox = enc[4], inv = dec[4];
  const d = new Int32Array(256), th = new Int32Array(256);
  for (let i = 0; i < 256; i++) th[(d[i] = (i << 1) ^ ((i >> 7) * 283)) ^ i] = i;
  for (let x = 0, xInv = 0, x2, x4, x8; !sbox[x]; x ^= x2 || 1, xInv = th[xInv] || 1) {
    let s = xInv ^ (xInv << 1) ^ (xInv << 2) ^ (xInv << 3) ^ (xInv << 4);
    s = (s >> 8) ^ (s & 255) ^ 99;
    sbox[x] = s;
    inv[s] = x;
    x8 = d[(x4 = d[(x2 = d[x])])];
    let tDec = (x8 * 0x1010101) ^ (x4 * 0x10001) ^ (x2 * 0x101) ^ (x * 0x1010100);
    let tEnc = (d[s] * 0x101) ^ (s * 0x1010100);
    for (let i = 0; i < 4; i++) {
      enc[i][x] = tEnc = (tEnc << 24) ^ (tEnc >>> 8);
      dec[i][s] = tDec = (tDec << 24) ^ (tDec >>> 8);
    }
  }
  return (AES_TABLES = [enc, dec]);
}

function Aes(key) {
  const [enc, dec] = aesTables();
  const sbox = enc[4];
  const n = key.length / 4;
  if (n !== 4 && n !== 6 && n !== 8) throw new Error("Ungültige Schlüssellänge.");
  const ek = [];
  for (let i = 0; i < n; i++) ek[i] = (key[4 * i] << 24) | (key[4 * i + 1] << 16) | (key[4 * i + 2] << 8) | key[4 * i + 3];
  let rcon = 1, i;
  for (i = n; i < 4 * n + 28; i++) {
    let tmp = ek[i - 1];
    if (i % n === 0 || (n === 8 && i % n === 4)) {
      tmp = (sbox[tmp >>> 24] << 24) ^ (sbox[(tmp >> 16) & 255] << 16) ^ (sbox[(tmp >> 8) & 255] << 8) ^ sbox[tmp & 255];
      if (i % n === 0) {
        tmp = (tmp << 8) ^ (tmp >>> 24) ^ (rcon << 24);
        rcon = (rcon << 1) ^ ((rcon >> 7) * 283);
      }
    }
    ek[i] = ek[i - n] ^ tmp;
  }
  const dk = [];
  for (let j = 0; i; j++, i--) {
    const tmp = ek[j & 3 ? i : i - 4];
    dk[j] = i <= 4 || j < 4 ? tmp
      : dec[0][sbox[tmp >>> 24]] ^ dec[1][sbox[(tmp >> 16) & 255]] ^ dec[2][sbox[(tmp >> 8) & 255]] ^ dec[3][sbox[tmp & 255]];
  }
  this.keys = [Int32Array.from(ek), Int32Array.from(dk)];
  this.tables = [enc, dec];
}

/** One block (4 words in `w`, in place). dir 0 = encrypt, 1 = decrypt. */
Aes.prototype.block = function (w, dir) {
  const key = this.keys[dir];
  const [t0, t1, t2, t3, sbox] = this.tables[dir];
  let a = w[0] ^ key[0], b = w[dir ? 3 : 1] ^ key[1], c = w[2] ^ key[2], d = w[dir ? 1 : 3] ^ key[3];
  const rounds = key.length / 4 - 2;
  let k = 4;
  for (let i = 0; i < rounds; i++) {
    const a2 = t0[a >>> 24] ^ t1[(b >> 16) & 255] ^ t2[(c >> 8) & 255] ^ t3[d & 255] ^ key[k];
    const b2 = t0[b >>> 24] ^ t1[(c >> 16) & 255] ^ t2[(d >> 8) & 255] ^ t3[a & 255] ^ key[k + 1];
    const c2 = t0[c >>> 24] ^ t1[(d >> 16) & 255] ^ t2[(a >> 8) & 255] ^ t3[b & 255] ^ key[k + 2];
    d = t0[d >>> 24] ^ t1[(a >> 16) & 255] ^ t2[(b >> 8) & 255] ^ t3[c & 255] ^ key[k + 3];
    k += 4;
    a = a2; b = b2; c = c2;
  }
  for (let i = 0; i < 4; i++) {
    w[dir ? 3 & -i : i] = (sbox[a >>> 24] << 24) ^ (sbox[(b >> 16) & 255] << 16) ^ (sbox[(c >> 8) & 255] << 8) ^ sbox[d & 255] ^ key[k++];
    const t = a; a = b; b = c; c = d; d = t;
  }
};

/** AES-CBC without padding; `data` must be a multiple of 16 bytes. */
Aes.prototype.encryptCbc = function (data, iv) {
  return this.cbc(data, iv, 0);
};

Aes.prototype.decryptCbc = function (data, iv) {
  return this.cbc(data, iv, 1);
};

Aes.prototype.cbc = function (data, iv, dir) {
  if (data.length % 16) throw new Error("Beschädigte Office-Datei.");
  const out = new Uint8Array(data.length);
  const word = (b, p) => (b[p] << 24) | (b[p + 1] << 16) | (b[p + 2] << 8) | b[p + 3];
  let p0 = word(iv, 0), p1 = word(iv, 4), p2 = word(iv, 8), p3 = word(iv, 12);
  const w = new Int32Array(4);
  for (let p = 0; p < data.length; p += 16) {
    const c0 = word(data, p), c1 = word(data, p + 4), c2 = word(data, p + 8), c3 = word(data, p + 12);
    if (dir === 0) {
      w[0] = c0 ^ p0; w[1] = c1 ^ p1; w[2] = c2 ^ p2; w[3] = c3 ^ p3;
      this.block(w, 0);
      p0 = w[0]; p1 = w[1]; p2 = w[2]; p3 = w[3];
    } else {
      w[0] = c0; w[1] = c1; w[2] = c2; w[3] = c3;
      this.block(w, 1);
      w[0] ^= p0; w[1] ^= p1; w[2] ^= p2; w[3] ^= p3;
      p0 = c0; p1 = c1; p2 = c2; p3 = c3;
    }
    for (let i = 0; i < 4; i++) {
      out[p + 4 * i] = w[i] >>> 24; out[p + 4 * i + 1] = w[i] >>> 16; out[p + 4 * i + 2] = w[i] >>> 8; out[p + 4 * i + 3] = w[i];
    }
  }
  return out;
};

// ---------------------------------------------------------------- Compound File

const SECTOR = 512;
const MINI = 64;
const CUTOFF = 4096;
const ENDOFCHAIN = -2, FREESECT = -1, FATSECT = -3, DIFSECT = -4, NOSTREAM = -1;

/** Compound file (version 3) with the given streams in the root storage. */
function writeCfb(streams) {
  const sectorsOf = (n, size) => Math.ceil(n / size);
  // Streams under 4096 bytes go into the mini stream (64-byte sectors), the rest into
  // normal 512-byte sectors.
  let miniCount = 0;
  for (const s of streams) if (s.data.length < CUTOFF) miniCount += sectorsOf(s.data.length, MINI);
  const miniStreamSectors = sectorsOf(miniCount * MINI, SECTOR);
  const miniFatSectors = sectorsOf(miniCount, SECTOR / 4);
  const dirSectors = sectorsOf(streams.length + 1, 4);
  let bigSectors = 0;
  for (const s of streams) if (s.data.length >= CUTOFF) bigSectors += sectorsOf(s.data.length, SECTOR);
  const content = dirSectors + miniStreamSectors + miniFatSectors + bigSectors;
  // FAT sectors (F) must also map themselves and the DIFAT sectors (D) needed beyond the
  // 109 FAT locations in the header.
  let F = 1, D = 0;
  for (;;) {
    D = F > 109 ? sectorsOf(F - 109, 127) : 0;
    const need = sectorsOf(content + F + D, 128);
    if (need <= F) break;
    F = need;
  }
  const total = F + D + content;
  const fat = new Int32Array(F * 128).fill(FREESECT);
  let next = 0;
  const chain = (count, mark) => {
    if (!count) return ENDOFCHAIN;
    const start = next;
    for (let i = 0; i < count; i++) fat[next + i] = mark ?? (i === count - 1 ? ENDOFCHAIN : next + i + 1);
    next += count;
    return start;
  };
  const fatStart = chain(F, FATSECT);
  const difatStart = D ? chain(D, DIFSECT) : ENDOFCHAIN;
  const dirStart = chain(dirSectors);
  const miniStreamStart = chain(miniStreamSectors);
  const miniFatStart = chain(miniFatSectors);

  const out = new Uint8Array(SECTOR * (1 + total));
  const dv = new DataView(out.buffer);
  const sectorOffset = (s) => SECTOR * (1 + s);

  // Stream data and directory entries.
  const miniFat = new Int32Array(miniFatSectors * 128).fill(FREESECT);
  let miniNext = 0;
  const entries = streams.map((s) => {
    const len = s.data.length;
    let start;
    if (len < CUTOFF) {
      const count = sectorsOf(len, MINI);
      start = count ? miniNext : ENDOFCHAIN;
      for (let i = 0; i < count; i++) miniFat[miniNext + i] = i === count - 1 ? ENDOFCHAIN : miniNext + i + 1;
      out.set(s.data, sectorOffset(miniStreamStart) + miniNext * MINI); // mini stream sectors are contiguous
      miniNext += count;
    } else {
      start = chain(sectorsOf(len, SECTOR));
      out.set(s.data, sectorOffset(start));
    }
    return { name: s.name, type: 2, start, size: len };
  });
  for (let i = 0; i < miniFat.length; i++) dv.setInt32(sectorOffset(miniFatStart) + 4 * i, miniFat[i], true);

  const root = { name: "Root Entry", type: 5, start: miniCount ? miniStreamStart : ENDOFCHAIN, size: miniCount * MINI };
  const all = [root, ...entries];
  for (const e of all) e.left = e.right = e.child = NOSTREAM;
  // Children of the root as a balanced binary tree, ordered as the format requires
  // (shorter names first, then by upper-case name). Nodes on the deepest level are red,
  // the rest black: a valid red-black tree.
  const order = entries.map((e, i) => ({ e, id: i + 1 })).sort((x, y) =>
    x.e.name.length - y.e.name.length || (x.e.name.toUpperCase() < y.e.name.toUpperCase() ? -1 : 1));
  const depth = Math.floor(Math.log2(order.length)) + 1;
  const full = order.length === 2 ** depth - 1;
  const build = (lo, hi, level) => {
    if (lo > hi) return NOSTREAM;
    const mid = (lo + hi) >> 1;
    const node = order[mid];
    node.e.color = !full && level === depth ? 0 : 1;
    node.e.left = build(lo, mid - 1, level + 1);
    node.e.right = build(mid + 1, hi, level + 1);
    return node.id;
  };
  root.child = build(0, order.length - 1, 1);
  root.color = 1;

  const dirOff = sectorOffset(dirStart);
  for (let i = 0; i < dirSectors * 4; i++) {
    const o = dirOff + 128 * i;
    const e = all[i];
    if (!e) {
      dv.setInt32(o + 68, NOSTREAM, true); dv.setInt32(o + 72, NOSTREAM, true); dv.setInt32(o + 76, NOSTREAM, true);
      continue;
    }
    for (let j = 0; j < e.name.length; j++) dv.setUint16(o + 2 * j, e.name.charCodeAt(j), true);
    dv.setUint16(o + 64, 2 * (e.name.length + 1), true);
    out[o + 66] = e.type;
    out[o + 67] = e.color;
    dv.setInt32(o + 68, e.left, true);
    dv.setInt32(o + 72, e.right, true);
    dv.setInt32(o + 76, e.child, true);
    dv.setInt32(o + 116, e.start, true);
    dv.setUint32(o + 120, e.size, true);
  }

  // FAT and DIFAT.
  for (let i = 0; i < fat.length; i++) dv.setInt32(sectorOffset(fatStart) + 4 * i, fat[i], true);
  const fatSectors = Array.from({ length: F }, (_, i) => fatStart + i);
  for (let d = 0; d < D; d++) {
    const o = sectorOffset(difatStart + d);
    for (let i = 0; i < 127; i++) dv.setInt32(o + 4 * i, fatSectors[109 + 127 * d + i] ?? FREESECT, true);
    dv.setInt32(o + 508, d === D - 1 ? ENDOFCHAIN : difatStart + d + 1, true);
  }

  // Header.
  out.set(CFB_MAGIC, 0);
  dv.setUint16(24, 0x3e, true); // minor version
  dv.setUint16(26, 3, true); // major version 3: 512-byte sectors
  dv.setUint16(28, 0xfffe, true); // little endian
  dv.setUint16(30, 9, true); // sector size 2^9
  dv.setUint16(32, 6, true); // mini sector size 2^6
  dv.setUint32(44, F, true);
  dv.setInt32(48, dirStart, true);
  dv.setUint32(56, CUTOFF, true);
  dv.setInt32(60, miniFatSectors ? miniFatStart : ENDOFCHAIN, true);
  dv.setUint32(64, miniFatSectors, true);
  dv.setInt32(68, difatStart, true);
  dv.setUint32(72, D, true);
  for (let i = 0; i < 109; i++) dv.setInt32(76 + 4 * i, fatSectors[i] ?? FREESECT, true);
  return out;
}

/**
 * Reads the streams of a compound file: Map name -> bytes. With `names`, only those are
 * read; the other streams are listed with the value null.
 */
function readCfb(bytes, names) {
  if (!isCfb(bytes)) throw new Error("Keine Compound-Datei.");
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const sectorSize = 1 << dv.getUint16(30, true);
  const miniSize = 1 << dv.getUint16(32, true);
  if (sectorSize !== 512 && sectorSize !== 4096) throw new Error("Beschädigte Compound-Datei.");
  const perSector = sectorSize / 4;
  const sectorCount = Math.floor((bytes.length - sectorSize) / sectorSize) + (bytes.length % sectorSize ? 1 : 0);
  const offset = (s) => {
    if (s < 0 || s >= sectorCount) throw new Error("Beschädigte Compound-Datei.");
    return sectorSize * (s + 1);
  };
  const int = (o) => (o + 4 <= bytes.length ? dv.getInt32(o, true) : FREESECT);

  // FAT sector locations: 109 in the header, the rest in the DIFAT chain.
  const fatSectors = [];
  for (let i = 0; i < 109; i++) {
    const s = dv.getInt32(76 + 4 * i, true);
    if (s >= 0) fatSectors.push(s);
  }
  for (let d = dv.getInt32(68, true), guard = 0; d >= 0 && guard <= sectorCount; guard++) {
    const o = offset(d);
    for (let i = 0; i < perSector - 1; i++) {
      const s = int(o + 4 * i);
      if (s >= 0) fatSectors.push(s);
    }
    d = int(o + sectorSize - 4);
  }
  const fat = new Int32Array(fatSectors.length * perSector);
  fatSectors.forEach((s, k) => {
    const o = offset(s);
    for (let i = 0; i < perSector; i++) fat[k * perSector + i] = int(o + 4 * i);
  });

  const readChain = (start, table, unit, read, limit) => {
    const parts = [];
    let total = 0;
    for (let s = start, guard = 0; s >= 0 && total < limit; guard++) {
      if (guard > table.length) throw new Error("Beschädigte Compound-Datei.");
      parts.push(read(s));
      total += unit;
      s = table[s];
    }
    const out = concat(...parts);
    return limit === Infinity ? out : out.subarray(0, limit);
  };
  const bigSector = (s) => bytes.subarray(offset(s), offset(s) + sectorSize);

  const dir = readChain(dv.getInt32(48, true), fat, sectorSize, bigSector, Infinity);
  const entries = [];
  for (let o = 0; o + 128 <= dir.length; o += 128) {
    const nameLen = Math.min(64, dir[o + 64] | (dir[o + 65] << 8));
    let name = "";
    for (let i = 0; i + 1 < nameLen - 1; i += 2) name += String.fromCharCode(dir[o + i] | (dir[o + i + 1] << 8));
    const size = (dir[o + 120] | (dir[o + 121] << 8) | (dir[o + 122] << 16) | (dir[o + 123] << 24)) >>> 0;
    const start = dir[o + 116] | (dir[o + 117] << 8) | (dir[o + 118] << 16) | (dir[o + 119] << 24);
    entries.push({ name, type: dir[o + 66], start, size });
  }
  const root = entries[0];
  if (!root || root.type !== 5) throw new Error("Beschädigte Compound-Datei.");
  const cutoff = dv.getUint32(56, true);
  const miniStream = readChain(root.start, fat, sectorSize, bigSector, root.size);
  const miniFatBytes = readChain(dv.getInt32(60, true), fat, sectorSize, bigSector, dv.getUint32(64, true) * sectorSize);
  const miniFat = new Int32Array(miniFatBytes.length / 4);
  for (let i = 0; i < miniFat.length; i++) {
    miniFat[i] = miniFatBytes[4 * i] | (miniFatBytes[4 * i + 1] << 8) | (miniFatBytes[4 * i + 2] << 16) | (miniFatBytes[4 * i + 3] << 24);
  }
  const miniSector = (s) => {
    if ((s + 1) * miniSize > miniStream.length) throw new Error("Beschädigte Compound-Datei.");
    return miniStream.subarray(s * miniSize, (s + 1) * miniSize);
  };

  const streams = new Map();
  for (const e of entries) {
    if (e.type !== 2 || streams.get(e.name)) continue;
    if (names && !names.includes(e.name)) {
      streams.set(e.name, null);
      continue;
    }
    const data = e.size < cutoff
      ? readChain(e.start, miniFat, miniSize, miniSector, e.size)
      : readChain(e.start, fat, sectorSize, bigSector, e.size);
    if (data.length < e.size) throw new Error("Beschädigte Compound-Datei.");
    streams.set(e.name, data);
  }
  return streams;
}
