// Office encryption is checked against independent implementations: officecrypto-tool
// (whose output Excel opens) and Node's own crypto, so a mistake in src/office-crypto.js
// can't hide behind a matching mistake in its own decryptor.
import { test } from "node:test";
import assert from "node:assert/strict";
import { createCipheriv, createDecipheriv, createHash, createHmac, randomFillSync } from "node:crypto";
import CFB from "cfb";
import officeCrypto from "officecrypto-tool";
import { decryptOffice, encryptOffice, officeProtectionOf } from "../src/office-crypto.js";
import { sampleXlsx } from "./make-sample.mjs";

const PW = "Pässwort-123 ✓";

/** ZIP-like test data of any size: ZIP signature, then random bytes. */
function zipLike(size) {
  const b = new Uint8Array(size);
  randomFillSync(b);
  b.set([0x50, 0x4b, 0x03, 0x04]);
  return b;
}

const streamsOf = (bytes) => {
  const cfb = CFB.read(Buffer.from(bytes), { type: "buffer" });
  const get = (name) => Buffer.from(CFB.find(cfb, name).content);
  return { info: get("EncryptionInfo"), pkg: get("EncryptedPackage") };
};

const attrs = (xml, tag) => {
  const m = new RegExp(`<(?:\\w+:)?${tag}\\b([^>]*)>`).exec(xml);
  return Object.fromEntries([...m[1].matchAll(/([\w:]+)="([^"]*)"/g)].map(([, k, v]) => [k, v]));
};

test("encrypted files open with the password in an independent implementation", async () => {
  // Sizes around the 4096-byte mini-stream cutoff, and one large enough (> 7 MB) that the
  // compound file needs extra FAT index sectors (DIFAT).
  for (const data of [sampleXlsx(), zipLike(4087), zipLike(4088), zipLike(70000), zipLike(8 * 1024 * 1024)]) {
    const enc = encryptOffice(data, PW);
    const dec = await officeCrypto.decrypt(Buffer.from(enc), { password: PW });
    assert.equal(Buffer.compare(dec, Buffer.from(data)), 0, `size ${data.length}`);
    assert.equal(officeCrypto.isEncrypted(Buffer.from(enc)), true);
    await assert.rejects(officeCrypto.decrypt(Buffer.from(enc), { password: "falsch" }));
  }
});

test("uses the settings of Office 2013 and later: Agile 4.4, AES-256, SHA-512, 100,000 rounds", () => {
  const { info } = streamsOf(encryptOffice(sampleXlsx(), PW));
  assert.deepEqual([...info.subarray(0, 8)], [4, 0, 4, 0, 0x40, 0, 0, 0]);
  const xml = info.subarray(8).toString("utf8");
  for (const tag of ["keyData", "encryptedKey"]) {
    const a = attrs(xml, tag);
    assert.equal(a.cipherAlgorithm, "AES");
    assert.equal(a.cipherChaining, "ChainingModeCBC");
    assert.equal(a.keyBits, "256");
    assert.equal(a.hashAlgorithm, "SHA512");
  }
  assert.equal(attrs(xml, "encryptedKey").spinCount, "100000");
});

test("key derivation, key encryption and data integrity (HMAC) match a Node crypto implementation", () => {
  const data = zipLike(10000);
  const { info, pkg } = streamsOf(encryptOffice(data, PW));
  const xml = info.subarray(8).toString("utf8");
  const kd = attrs(xml, "keyData");
  const ek = attrs(xml, "encryptedKey");
  const di = attrs(xml, "dataIntegrity");
  const sha = (...parts) => createHash("sha512").update(Buffer.concat(parts)).digest();
  const aes = (key, iv, data, decrypt = true) => {
    const c = (decrypt ? createDecipheriv : createCipheriv)("aes-256-cbc", key, iv).setAutoPadding(false);
    return Buffer.concat([c.update(data), c.final()]);
  };
  const b64 = (s) => Buffer.from(s, "base64");
  const keySalt = b64(ek.saltValue);
  let h = sha(keySalt, Buffer.from(PW, "utf16le"));
  for (let i = 0; i < Number(ek.spinCount); i++) {
    const it = Buffer.alloc(4);
    it.writeUInt32LE(i);
    h = sha(it, h);
  }
  const key = (blockKey) => sha(h, Buffer.from(blockKey)).subarray(0, 32);
  const verifierInput = aes(key([0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79]), keySalt, b64(ek.encryptedVerifierHashInput));
  const verifierHash = aes(key([0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e]), keySalt, b64(ek.encryptedVerifierHashValue));
  assert.deepEqual(sha(verifierInput), verifierHash, "password verifier");
  const secretKey = aes(key([0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6]), keySalt, b64(ek.encryptedKeyValue));

  const dataSalt = b64(kd.saltValue);
  const iv = (blockKey) => sha(dataSalt, Buffer.from(blockKey)).subarray(0, 16);
  const hmacKey = aes(secretKey, iv([0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6]), b64(di.encryptedHmacKey));
  const hmacValue = aes(secretKey, iv([0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33]), b64(di.encryptedHmacValue));
  assert.deepEqual(createHmac("sha512", hmacKey).update(pkg).digest(), hmacValue, "HMAC over EncryptedPackage");

  // First and last segment of the document, each with its own IV.
  assert.equal(pkg.readUInt32LE(0), data.length);
  const segIv = (i) => {
    const b = Buffer.alloc(4);
    b.writeUInt32LE(i);
    return sha(dataSalt, b).subarray(0, 16);
  };
  assert.deepEqual(aes(secretKey, segIv(0), pkg.subarray(8, 8 + 4096)), Buffer.from(data.subarray(0, 4096)));
  const last = aes(secretKey, segIv(2), pkg.subarray(8 + 8192)).subarray(0, data.length - 8192);
  assert.deepEqual(last, Buffer.from(data.subarray(8192)));
});

test("decryptOffice opens files from another implementation and rejects a wrong password", async () => {
  const data = sampleXlsx();
  const theirs = new Uint8Array(await officeCrypto.encrypt(Buffer.from(data), { password: PW }));
  assert.deepEqual(decryptOffice(theirs, PW), data);
  assert.throws(() => decryptOffice(theirs, "falsch"), /Falsches Passwort/);
  const ours = encryptOffice(data, PW);
  assert.deepEqual(decryptOffice(ours, PW), data);
  assert.throws(() => decryptOffice(ours, PW + " "), /Falsches Passwort/);
});

test("every encryption is different (fresh salts and key), even with the same password", () => {
  const data = sampleXlsx();
  assert.notDeepEqual(encryptOffice(data, PW), encryptOffice(data, PW));
});

test("officeProtectionOf: normal file, encrypted file, old format, rubbish", () => {
  const data = sampleXlsx();
  assert.equal(officeProtectionOf(data), "none");
  assert.equal(officeProtectionOf(encryptOffice(data, PW)), "password");
  // An old-format file (e.g. .xls) is a compound file without EncryptionInfo.
  const old = CFB.utils.cfb_new();
  CFB.utils.cfb_add(old, "Workbook", Buffer.alloc(5000, 1));
  assert.equal(officeProtectionOf(new Uint8Array(CFB.write(old, { type: "buffer" }))), "unsupported");
  assert.equal(officeProtectionOf(new Uint8Array(1000)), "unsupported");
  const broken = encryptOffice(data, PW).slice(0, 600);
  assert.equal(officeProtectionOf(broken), "unsupported");
});

test("refuses to encrypt what is not a normal Office file", () => {
  assert.throws(() => encryptOffice(encryptOffice(sampleXlsx(), PW), PW), /bereits geschützt|alten Office-Format/);
  assert.throws(() => encryptOffice(new Uint8Array(100), PW), /Keine gültige Office-Datei/);
  assert.throws(() => encryptOffice(sampleXlsx(), ""), /Kein Passwort/);
});
