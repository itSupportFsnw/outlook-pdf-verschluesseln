// Runs the bundled launchevent.js the way classic Outlook for Windows does: in a bare
// JavaScript engine without DOM, location, self, localStorage, TextDecoder, atob/btoa,
// fetch or XMLHttpRequest. Only Office.js (mocked here), timers, console, crypto and
// WebAssembly are there.
import { test, before, after } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { webcrypto } from "node:crypto";
import vm from "node:vm";
import { parse } from "acorn";
import createModule from "@neslinesli93/qpdf-wasm";
import { bundleLaunchEvent, TARGET } from "../scripts/bundle-launchevent.mjs";
import { fingerprint, quickId } from "../src/password-store.js";
import { encryptPdf, loadQpdf } from "../src/pdf-crypto.js";
import { decryptOffice } from "../src/office-crypto.js";
import { samplePdf, sampleXlsx } from "./make-sample.mjs";

let bundle;
let qpdf;
const plain = samplePdf();
const plainB64 = Buffer.from(plain).toString("base64");

before(async () => {
  bundle = bundleLaunchEvent();
  qpdf = await loadQpdf(createModule);
});

function opensWith(bytes, password) {
  qpdf.FS.writeFile("/le.pdf", bytes);
  qpdf.__sink.errors = [];
  try {
    return qpdf.callMain(["--check", `--password=${password}`, "/le.pdf"]);
  } catch (e) {
    return e.status ?? 2;
  } finally {
    qpdf.__sink.errors = null;
  }
}

/** Runs the bundle in a bare context and sends one email. */
async function sendInClassic({ to, session = {}, extra = [], strip = [], setup = "", pdf = plainB64 }) {
  const attachments = [
    { id: "a1", name: "Hilfeplan.pdf", contentType: "application/pdf", attachmentType: "file", isInline: false, content: pdf },
    ...extra,
  ];
  const ok = (value) => ({ status: "succeeded", value });
  const call = (cb, r) => setTimeout(() => cb(r), 1);
  const handlers = {};
  const sandbox = {
    console: { log() {}, error() {} },
    setTimeout,
    clearTimeout,
    crypto: webcrypto,
    Office: {
      AsyncResultStatus: { Succeeded: "succeeded" },
      MailboxEnums: { AttachmentType: { File: "file" }, AttachmentContentFormat: { Base64: "base64" } },
      actions: { associate: (name, fn) => (handlers[name] = fn) },
      onReady: () => {},
      context: {
        requirements: { isSetSupported: (set) => set === "Mailbox" },
        mailbox: {
          userProfile: { emailAddress: "anna@verein.example" },
          item: {
            to: { getAsync: (cb) => call(cb, ok(to.map((emailAddress) => ({ emailAddress })))) },
            cc: { getAsync: (cb) => call(cb, ok([])) },
            bcc: { getAsync: (cb) => call(cb, ok([])) },
            getAttachmentsAsync: (cb) => call(cb, ok(attachments.map(({ content, ...a }) => a))),
            getAttachmentContentAsync: (id, cb) => call(cb, ok({ format: "base64", content: attachments.find((a) => a.id === id).content })),
            addFileAttachmentFromBase64Async: (b64, name, opts, cb) => {
              const id = "new-" + name;
              attachments.push({ id, name, contentType: "application/octet-stream", attachmentType: "file", isInline: false, content: b64 });
              call(cb, ok(id));
            },
            removeAttachmentAsync: (id, cb) => {
              attachments.splice(attachments.findIndex((a) => a.id === id), 1);
              call(cb, ok());
            },
            sessionData: {
              getAsync: (key, cb) => call(cb, key in session ? ok(session[key]) : { status: "failed", error: { message: "not found" } }),
              setAsync: (key, value, cb) => {
                session[key] = value;
                call(cb, ok());
              },
            },
          },
        },
      },
    },
  };
  vm.createContext(sandbox);
  for (const g of ["window", "document", "location", "self", "localStorage", "TextDecoder", "atob", "btoa", "fetch", "XMLHttpRequest"]) {
    assert.equal(vm.runInContext(`typeof ${g}`, sandbox), "undefined", `${g} must not exist in the test runtime`);
  }
  // Simulate an older engine: remove built-ins newer than ES2016.
  for (const path of strip) vm.runInContext(`delete ${path}`, sandbox);
  vm.runInContext(bundle, sandbox, { filename: "launchevent.js" });
  if (setup) vm.runInContext(setup, sandbox);
  assert.equal(typeof handlers.onMessageSendHandler, "function", "handler registered");
  const result = await new Promise((resolve) => handlers.onMessageSendHandler({ completed: resolve }));
  return { result, attachments, session };
}

test("classic runtime: external email, PDF is encrypted on send and the password is shared with the pane", async () => {
  const { result, attachments, session } = await sendInClassic({ to: ["max@extern.example"] });
  assert.equal(result.allowEvent, false);
  const password = /Passwort:\s+(\S+)/.exec(result.errorMessage)?.[1];
  assert.ok(password, result.errorMessage);
  assert.equal(attachments.length, 1);
  const bytes = new Uint8Array(Buffer.from(attachments[0].content, "base64"));
  assert.equal(opensWith(bytes, password), 0, "opens with the shown password");
  assert.notEqual(opensWith(bytes, ""), 0, "needs a password");
  assert.equal(session["pdfEncrypt.password"], password, "pane can read the password");
});

test("classic runtime: Excel file is encrypted on send with the same password as the PDF", async () => {
  const xlsx = sampleXlsx();
  const { result, attachments } = await sendInClassic({
    to: ["max@extern.example"],
    extra: [{ id: "a2", name: "Kosten.xlsx", contentType: "application/octet-stream", attachmentType: "file", isInline: false, content: Buffer.from(xlsx).toString("base64") }],
  });
  assert.equal(result.allowEvent, false);
  const password = /Passwort:\s+(\S+)/.exec(result.errorMessage)?.[1];
  assert.equal(attachments.length, 2);
  const bytes = (name) => new Uint8Array(Buffer.from(attachments.find((a) => a.name === name).content, "base64"));
  assert.deepEqual(decryptOffice(bytes("Kosten.xlsx"), password), xlsx, "opens with the shown password");
  assert.throws(() => decryptOffice(bytes("Kosten.xlsx"), "falsch"));
  assert.equal(opensWith(bytes("Hilfeplan.pdf"), password), 0);
});

test("classic runtime: internal email goes out unchanged", async () => {
  const { result, attachments } = await sendInClassic({ to: ["ben@verein.example"] });
  assert.equal(result.allowEvent, true);
  assert.equal(attachments[0].content, plainB64);
});

test("classic runtime: PDF put back with Rückgängig (sessionData) is left alone", async () => {
  const fp = await fingerprint(plain);
  const { result, attachments } = await sendInClassic({
    to: ["max@extern.example"],
    session: { "pdfEncrypt.leftUnencrypted": JSON.stringify([fp]) },
  });
  assert.equal(result.allowEvent, true);
  assert.equal(attachments[0].content, plainB64);
});

test("classic runtime: the bundle is ES2016, since newer syntax keeps the whole file from loading", () => {
  assert.equal(TARGET, "es2016");
  assert.doesNotThrow(() => parse(bundle, { ecmaVersion: 2016, sourceType: "script" }));
});

test("classic runtime: works without library functions newer than ES2016", async () => {
  const xlsx = sampleXlsx();
  const { result, attachments } = await sendInClassic({
    to: ["max@extern.example"],
    extra: [{ id: "a2", name: "Kosten.xlsx", contentType: "application/octet-stream", attachmentType: "file", isInline: false, content: Buffer.from(xlsx).toString("base64") }],
    strip: ["globalThis.globalThis", "Array.prototype.flat", "Promise.prototype.finally", "Object.entries", "String.prototype.padStart", "String.prototype.matchAll"],
  });
  assert.equal(result.allowEvent, false, result.errorMessage);
  const password = /Passwort:\s+(\S+)/.exec(result.errorMessage)?.[1];
  assert.ok(password, result.errorMessage);
  const bytes = (name) => new Uint8Array(Buffer.from(attachments.find((a) => a.name === name).content, "base64"));
  assert.deepEqual(decryptOffice(bytes("Kosten.xlsx"), password), xlsx);
  assert.equal(opensWith(bytes("Hilfeplan.pdf"), password), 0);
});

/** The send check could not encrypt: asks, offers the pane, and leaves the PDF untouched. */
function assertOffersPane(result, attachments) {
  assert.equal(result.allowEvent, false, "must not send the PDF unencrypted");
  assert.equal(result.cancelLabel, "Anhänge verschlüsseln");
  assert.equal(result.commandId, "pdfEncryptOpenPane");
  assert.match(result.errorMessage, /Hilfeplan\.pdf/);
  assert.equal(attachments.length, 1);
  assert.equal(attachments[0].content, plainB64);
}

test("classic runtime without WebAssembly: offers the pane right away instead of sending", async () => {
  const started = Date.now();
  const { result, attachments } = await sendInClassic({ to: ["max@extern.example"], strip: ["globalThis.WebAssembly"] });
  assertOffersPane(result, attachments);
  assert.ok(Date.now() - started < 5000, "no waiting for qpdf");
});

test("classic runtime: qpdf that never finishes loading leads to the pane, not to an unencrypted send", async () => {
  const { result, attachments } = await sendInClassic({
    to: ["max@extern.example"],
    setup: "self.PdfToolsFactory = function () { return new Promise(function () {}); }; self.PdfAddinConfig.qpdfLoadTimeoutMs = 200;",
  });
  assertOffersPane(result, attachments);
});

// Classic Outlook as seen in its runtime log: WebAssembly exists but qpdf never loads, and
// there is no crypto at all.
const CLASSIC = { strip: ["globalThis.crypto"], setup: "self.PdfToolsFactory = function () { return new Promise(function () {}); };" };

test("classic runtime without crypto: offers the pane right away, no waiting for qpdf", async () => {
  const started = Date.now();
  const { result, attachments } = await sendInClassic({ to: ["max@extern.example"], ...CLASSIC });
  assertOffersPane(result, attachments);
  assert.ok(Date.now() - started < 5000, "no waiting for qpdf");
});

test("classic runtime without crypto: a PDF the pane encrypted goes out (sessionData list, no qpdf)", async () => {
  const encrypted = await encryptPdf(qpdf, plain, "Geheim-Passwort-1", "owner-pw-123");
  const { result, attachments } = await sendInClassic({
    to: ["max@extern.example"],
    pdf: Buffer.from(encrypted).toString("base64"),
    session: { "pdfEncrypt.encrypted": JSON.stringify([quickId(encrypted)]), "pdfEncrypt.password": "Geheim-Passwort-1" },
    ...CLASSIC,
  });
  assert.equal(result.allowEvent, true, result.errorMessage);
  assert.equal(attachments.length, 1);
});

test("classic runtime without crypto: an encrypted PDF the pane doesn't know still asks", async () => {
  const encrypted = await encryptPdf(qpdf, plain, "Geheim-Passwort-1", "owner-pw-123");
  const { result } = await sendInClassic({ to: ["max@extern.example"], pdf: Buffer.from(encrypted).toString("base64"), ...CLASSIC });
  assert.equal(result.allowEvent, false);
  assert.equal(result.cancelLabel, "Anhänge verschlüsseln");
});

test("classic runtime without crypto: PDF put back with Rückgängig goes out unchanged (quickId)", async () => {
  const { result, attachments } = await sendInClassic({
    to: ["max@extern.example"],
    session: { "pdfEncrypt.leftUnencrypted": JSON.stringify([quickId(plain)]) },
    ...CLASSIC,
  });
  assert.equal(result.allowEvent, true, result.errorMessage);
  assert.equal(attachments[0].content, plainB64);
});

test("manifest gives classic Outlook a JavaScript file for the send check", () => {
  const xml = readFileSync("manifest.xml", "utf8");
  const m = /<Runtime resid="([^"]+)">\s*<Override type="javascript" resid="([^"]+)"\/>/.exec(xml);
  assert.ok(m, "Runtime with Override type=javascript");
  const url = (id) => new RegExp(`<bt:Url id="${id}" DefaultValue="([^"]+)"`).exec(xml)?.[1];
  assert.match(url(m[1]), /\/commands\.html$/);
  assert.match(url(m[2]), /\/launchevent\.js$/);
  assert.match(xml, new RegExp(`<SourceLocation resid="${m[1]}"/>\\s*</ExtensionPoint>`), "LaunchEvent uses the HTML runtime id");
});

// qpdf-wasm sets process.exitCode to the status of its last run (e.g. 2 for "wrong password").
after(() => {
  process.exitCode = 0;
});
