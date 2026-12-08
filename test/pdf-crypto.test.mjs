import { test, before, after } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { samplePdf } from "./make-sample.mjs";
import createModule from "@neslinesli93/qpdf-wasm";
import { encryptPdf, generatePassword, loadQpdf, looksLikePdf, needsPassword, protectionOf } from "../src/pdf-crypto.js";

let qpdf;
let sample;

before(async () => {
  sample = samplePdf();
  qpdf = await loadQpdf(createModule);
});

/** Tries to open `bytes` with `password`; returns qpdf's exit code (0 = ok). */
function openWith(bytes, password) {
  qpdf.FS.writeFile("/t.pdf", bytes);
  const errs = [];
  qpdf.__sink.errors = errs;
  try {
    return qpdf.callMain(["--check", `--password=${password}`, "/t.pdf"]);
  } catch (e) {
    return e.status ?? 2;
  } finally {
    qpdf.__sink.errors = null;
  }
}

test("sample is a plain, unencrypted PDF", () => {
  assert.ok(looksLikePdf(sample));
  assert.equal(protectionOf(qpdf, sample), "none");
});

test("encrypts with AES-256 and the user password opens it", () => {
  const out = encryptPdf(qpdf, sample, "Test-Passwort-123", "owner-secret");
  assert.ok(looksLikePdf(out));
  assert.equal(protectionOf(qpdf, out), "password");
  assert.equal(needsPassword(qpdf, out), true);
  assert.equal(openWith(out, "Test-Passwort-123"), 0);
  assert.notEqual(openWith(out, "falsch"), 0);
  assert.notEqual(openWith(out, ""), 0);
  // R=6 / AESv3 is the AES-256 scheme
  const text = Buffer.from(out).toString("latin1");
  assert.match(text, /\/R 6\b/);
  assert.doesNotMatch(text, /Vertraulich - Testdokument/, "content must not be readable in plain text");
});

test("passwords with spaces, umlauts and shell characters work", () => {
  const pw = 'Grüße & "Zitat" $HOME; @x';
  const out = encryptPdf(qpdf, sample, pw, "owner");
  assert.equal(openWith(out, pw), 0);
});

test("refuses a PDF that is already password-protected", () => {
  const once = encryptPdf(qpdf, sample, "erstes-passwort", "o");
  assert.throws(() => encryptPdf(qpdf, once, "zweites-passwort", "o"), /bereits passwortgeschützt/);
});

test("refuses non-PDF input", () => {
  const junk = new TextEncoder().encode("kein pdf");
  assert.equal(looksLikePdf(junk), false);
  assert.throws(() => encryptPdf(qpdf, junk, "passwort-123", "o"));
});

test("refuses an empty password", () => {
  assert.throws(() => encryptPdf(qpdf, sample, "", "o"), /Kein Passwort/);
});

test("can run many times on one qpdf instance and leaves no temp files", () => {
  const before = qpdf.FS.readdir("/").length;
  for (let i = 0; i < 20; i++) encryptPdf(qpdf, sample, `pw-${i}-abcdefgh`, "o");
  assert.equal(qpdf.FS.readdir("/").length, before);
});

test("generated passwords are long, readable and random", () => {
  const a = generatePassword();
  assert.match(a, /^[a-zA-Z2-9]{4}(-[a-zA-Z2-9]{4}){3}$/);
  assert.doesNotMatch(a, /[0O1lI]/);
  assert.notEqual(a, generatePassword());
});

/** A PDF with only permission restrictions: encrypted, but opens without a password. */
function permissionsOnly(bytes) {
  qpdf.FS.writeFile("/p-in.pdf", bytes);
  qpdf.callMain(["--encrypt", "--user-password=", "--owner-password=owner-secret", "--bits=256", "--modify=none", "--", "/p-in.pdf", "/p-out.pdf"]);
  return qpdf.FS.readFile("/p-out.pdf");
}

test("permissions-only PDF counts as unprotected ('open'), not as password-protected", () => {
  const p = permissionsOnly(sample);
  assert.equal(openWith(p, ""), 0, "opens without a password");
  assert.equal(protectionOf(qpdf, p), "open");
  assert.equal(needsPassword(qpdf, p), false);
});

test("a permissions-only PDF can be encrypted with a real password", () => {
  const out = encryptPdf(qpdf, permissionsOnly(sample), "Echtes-Passwort-42", "o");
  assert.equal(protectionOf(qpdf, out), "password");
  assert.equal(openWith(out, "Echtes-Passwort-42"), 0);
  assert.notEqual(openWith(out, ""), 0);
});

// qpdf-wasm sets process.exitCode to the status of its last run (e.g. 2 for "wrong password").
after(() => {
  process.exitCode = 0;
});
