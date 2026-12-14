// Runs the bundled launchevent.js the way classic Outlook for Windows does: in a bare
// JavaScript engine without DOM, location, self, localStorage, TextDecoder, atob/btoa,
// fetch or XMLHttpRequest. Only Office.js (mocked here), timers, console, crypto and
// WebAssembly are there.
import { test, before, after } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { webcrypto } from "node:crypto";
import vm from "node:vm";
import createModule from "@neslinesli93/qpdf-wasm";
import { bundleLaunchEvent } from "../scripts/bundle-launchevent.mjs";
import { fingerprint } from "../src/password-store.js";
import { loadQpdf } from "../src/pdf-crypto.js";
import { samplePdf } from "./make-sample.mjs";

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
async function sendInClassic({ to, session = {} }) {
  const attachments = [{ id: "a1", name: "Hilfeplan.pdf", contentType: "application/pdf", attachmentType: "file", isInline: false, content: plainB64 }];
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
              attachments.push({ id: "new", name, contentType: "application/pdf", attachmentType: "file", isInline: false, content: b64 });
              call(cb, ok("new"));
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
  vm.runInContext(bundle, sandbox, { filename: "launchevent.js" });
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
