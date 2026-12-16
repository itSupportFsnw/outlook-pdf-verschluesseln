import { test, before, after } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { samplePdf } from "./make-sample.mjs";
import createModule from "@neslinesli93/qpdf-wasm";
import { decryptPdf, encryptPdf, loadQpdf, protectionOf } from "../src/pdf-crypto.js";
import { fingerprint, officeEncryptionId, pdfDocumentId, recallPassword, rememberPassword } from "../src/password-store.js";
import { encryptOffice } from "../src/office-crypto.js";
import { sampleXlsx } from "./make-sample.mjs";

let qpdf;
let sample;

before(async () => {
  sample = samplePdf();
  qpdf = await loadQpdf(createModule);
});

function fakeStorage() {
  const m = new Map();
  return { getItem: (k) => (m.has(k) ? m.get(k) : null), setItem: (k, v) => m.set(k, String(v)), _m: m };
}

const DAY = 24 * 60 * 60 * 1000;

test("remembers the password per encrypted file", async () => {
  const store = fakeStorage();
  const a = encryptPdf(qpdf, sample, "passwort-A-123", "o");
  const b = encryptPdf(qpdf, sample, "passwort-B-456", "o");
  await rememberPassword(a, "passwort-A-123", store);
  await rememberPassword(b, "passwort-B-456", store);
  assert.equal(await recallPassword(a, store), "passwort-A-123");
  assert.equal(await recallPassword(b, store), "passwort-B-456");
  assert.equal(await recallPassword(sample, store), null, "unknown file");
});

test("only fingerprint and document ID are stored as keys, not the file", async () => {
  const store = fakeStorage();
  const a = encryptPdf(qpdf, sample, "passwort-A-123", "o");
  await rememberPassword(a, "passwort-A-123", store);
  const saved = JSON.parse([...store._m.values()][0]);
  assert.deepEqual(Object.keys(saved), [await fingerprint(a), "id:" + pdfDocumentId(a)]);
  assert.match(Object.keys(saved)[0], /^[0-9a-f]{64}$/);
});

test("each encryption gets its own document ID", () => {
  const a = encryptPdf(qpdf, sample, "passwort-A-123", "o");
  const b = encryptPdf(qpdf, sample, "passwort-A-123", "o");
  assert.ok(pdfDocumentId(a));
  assert.notEqual(pdfDocumentId(a), pdfDocumentId(b));
});

test("finds the password by document ID even if the sent file's bytes changed", async () => {
  const store = fakeStorage();
  const a = encryptPdf(qpdf, sample, "passwort-A-123", "o");
  await rememberPassword(a, "passwort-A-123", store);
  // e.g. the mail server appended a newline or re-saved the file
  const changed = new Uint8Array([...a, 0x0a]);
  assert.notEqual(await fingerprint(changed), await fingerprint(a));
  assert.equal(await recallPassword(changed, store), "passwort-A-123");
});

test("forgets passwords after 30 days", async () => {
  const store = fakeStorage();
  const a = encryptPdf(qpdf, sample, "passwort-A-123", "o");
  const t0 = Date.UTC(2026, 0, 1);
  await rememberPassword(a, "passwort-A-123", store, t0);
  assert.equal(await recallPassword(a, store, t0 + 29 * DAY), "passwort-A-123");
  assert.equal(await recallPassword(a, store, t0 + 31 * DAY), null);
  assert.equal(JSON.parse([...store._m.values()][0]) && Object.keys(JSON.parse([...store._m.values()][0])).length, 0, "expired entry removed");
});

test("works without storage and survives corrupt data", async () => {
  const a = encryptPdf(qpdf, sample, "passwort-A-123", "o");
  await rememberPassword(a, "x", null);
  assert.equal(await recallPassword(a, null), null);
  const store = fakeStorage();
  store.setItem("pdfEncrypt.passwords.v1", "{kaputt");
  assert.equal(await recallPassword(a, store), null);
  await rememberPassword(a, "passwort-A-123", store);
  assert.equal(await recallPassword(a, store), "passwort-A-123");
});

test("decryptPdf restores an openable PDF with the right password only", () => {
  const enc = encryptPdf(qpdf, sample, "passwort-A-123", "o");
  const dec = decryptPdf(qpdf, enc, "passwort-A-123");
  assert.equal(protectionOf(qpdf, dec), "none");
  // Content intact: unpack the (compressed) page content with qpdf and look for the text.
  qpdf.FS.writeFile("/dec.pdf", dec);
  qpdf.callMain(["--qdf", "--object-streams=disable", "/dec.pdf", "/dec-qdf.pdf"]);
  assert.match(Buffer.from(qpdf.FS.readFile("/dec-qdf.pdf")).toString("latin1"), /Vertraulich - Testdokument/);
  assert.throws(() => decryptPdf(qpdf, enc, "falsch"), /Falsches Passwort/);
});

after(() => {
  process.exitCode = 0;
});

test("Office files: remembered by fingerprint and by the encryption's salt", async () => {
  const store = fakeStorage();
  const a = encryptOffice(sampleXlsx(), "passwort-A-123");
  const b = encryptOffice(sampleXlsx(), "passwort-A-123");
  assert.ok(officeEncryptionId(a));
  assert.notEqual(officeEncryptionId(a), officeEncryptionId(b), "each encryption has its own salt");
  assert.equal(officeEncryptionId(sampleXlsx()), null);
  assert.equal(pdfDocumentId(a), null);
  await rememberPassword(a, "passwort-A-123", store);
  const saved = JSON.parse([...store._m.values()][0]);
  assert.deepEqual(Object.keys(saved), [await fingerprint(a), "salt:" + officeEncryptionId(a)]);
  // Found even if the sent copy's bytes differ (e.g. padding added at the end).
  assert.equal(await recallPassword(new Uint8Array([...a, 0, 0]), store), "passwort-A-123");
  assert.equal(await recallPassword(b, store), null);
});
