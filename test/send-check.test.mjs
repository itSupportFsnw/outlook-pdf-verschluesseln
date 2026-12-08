import { test, before, after } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import vm from "node:vm";
import createModule from "@neslinesli93/qpdf-wasm";
import { encryptPdf, generatePassword, loadQpdf, protectionOf } from "../src/pdf-crypto.js";
import { isLeftUnencrypted, markLeftUnencrypted, recallPassword, rememberPassword } from "../src/password-store.js";
import { samplePdf } from "./make-sample.mjs";

const SRC = (f) => readFileSync(new URL(`../src/${f}`, import.meta.url), "utf8");

let qpdf;
let plainB64;
let lockedB64; // encrypted with a password nobody here knows
let openB64; // permissions only: encrypted, but opens without a password

before(async () => {
  const plain = samplePdf();
  qpdf = await loadQpdf(createModule);
  plainB64 = Buffer.from(plain).toString("base64");
  lockedB64 = Buffer.from(encryptPdf(qpdf, plain, "fremdes-passwort", "o")).toString("base64");
  qpdf.FS.writeFile("/p.pdf", plain);
  qpdf.callMain(["--encrypt", "--user-password=", "--owner-password=x", "--bits=256", "--modify=none", "--", "/p.pdf", "/p-out.pdf"]);
  openB64 = Buffer.from(qpdf.FS.readFile("/p-out.pdf")).toString("base64");
});

function fakeStorage() {
  const m = new Map();
  return { getItem: (k) => (m.has(k) ? m.get(k) : null), setItem: (k, v) => m.set(k, String(v)) };
}

/** Real qpdf + password store, as the browser would load them. */
function realTools(storage) {
  return {
    protectionOf: (bytes) => protectionOf(qpdf, bytes),
    encrypt: (bytes, pw) => encryptPdf(qpdf, bytes, pw, generatePassword(6, 6)),
    generatePassword: () => generatePassword(),
    recall: (bytes) => recallPassword(bytes, storage),
    remember: (bytes, pw) => rememberPassword(bytes, pw, storage),
    leftUnencrypted: (bytes) => isLeftUnencrypted(bytes, storage),
  };
}

/** A compose window. `draft.attachments` is the live list, so a test can send twice. */
function makeDraft({ sender = "anna@verein.example", to = [], cc = [], bcc = [], attachments = [] }) {
  return { sender, to, cc, bcc, attachments: attachments.map((a) => ({ ...a })), next: 1 };
}

/** Loads config.js + send-check.js + commands.js into a sandbox with a mock Office.js. */
function loadHandler(draft, { tools, config, req14 = true, failRecipients = false, failAdd = false, hang = false, storage = fakeStorage() } = {}) {
  const ok = (value) => ({ status: "succeeded", value });
  const fail = (message) => ({ status: "failed", error: { message } });
  const call = (cb, r) => setTimeout(() => cb(r), 1);
  const recip = (list) => ({
    getAsync: (cb) => call(cb, failRecipients ? fail("boom") : ok(list.map((emailAddress) => ({ emailAddress, displayName: emailAddress })))),
  });
  const handlers = {};
  const sandbox = {
    console: { error() {}, log() {} },
    atob: (s) => Buffer.from(s, "base64").toString("latin1"),
    btoa: (s) => Buffer.from(s, "latin1").toString("base64"),
    TextDecoder,
    URL,
    setTimeout,
    clearTimeout,
    Office: {
      AsyncResultStatus: { Succeeded: "succeeded" },
      MailboxEnums: { AttachmentType: { File: "file", Cloud: "cloud" }, AttachmentContentFormat: { Base64: "base64" } },
      actions: { associate: (name, fn) => (handlers[name] = fn) },
      onReady: (cb) => setTimeout(() => cb({ host: "Outlook" }), 0),
      context: {
        requirements: { isSetSupported: (set, v) => set === "Mailbox" && (req14 || Number(v) < 1.14) },
        mailbox: {
          userProfile: { emailAddress: draft.sender },
          item: {
            to: recip(draft.to), cc: recip(draft.cc), bcc: recip(draft.bcc),
            getAttachmentsAsync: (cb) => (hang ? undefined : call(cb, ok(draft.attachments.map(({ content, ...a }) => a)))),
            getAttachmentContentAsync: (id, cb) => call(cb, ok({ format: "base64", content: draft.attachments.find((a) => a.id === id).content })),
            addFileAttachmentFromBase64Async: (b64, name, opts, cb) => {
              if (failAdd) return call(cb, fail("not allowed during send"));
              const id = "new" + draft.next++;
              draft.attachments.push({ id, name, contentType: "application/pdf", attachmentType: "file", isInline: false, content: b64 });
              call(cb, ok(id));
            },
            removeAttachmentAsync: (id, cb) => {
              draft.attachments = draft.attachments.filter((a) => a.id !== id);
              call(cb, ok());
            },
          },
        },
      },
    },
  };
  sandbox.self = sandbox;
  vm.createContext(sandbox);
  vm.runInContext(SRC("config.js"), sandbox);
  if (config) sandbox.PdfAddinConfig = config;
  sandbox.PdfTools = tools === undefined ? realTools(storage) : tools;
  vm.runInContext(SRC("send-check.js"), sandbox);
  vm.runInContext(SRC("commands.js"), sandbox);
  return { handler: handlers.onMessageSendHandler, sandbox };
}

function send(draft, opts) {
  const { handler } = loadHandler(draft, opts);
  return new Promise((resolve) => handler({ completed: resolve }));
}

const pdf = (name, content, extra = {}) => ({ id: name, name, contentType: "application/pdf", attachmentType: "file", isInline: false, size: 1, content, ...extra });
const bytesOf = (draft, name) => new Uint8Array(Buffer.from(draft.attachments.find((a) => a.name === name).content, "base64"));
const passwordIn = (msg) => /Passwort:\s+(\S+)/.exec(msg)?.[1];

/** Opens a PDF with qpdf; returns the exit code (0 = ok). */
function openWith(bytes, password) {
  qpdf.FS.writeFile("/t.pdf", bytes);
  qpdf.__sink.errors = [];
  try {
    return qpdf.callMain(["--check", `--password=${password}`, "/t.pdf"]);
  } catch (e) {
    return e.status ?? 2;
  } finally {
    qpdf.__sink.errors = null;
  }
}

// ---------- pure logic ----------

test("domain logic: sender domain, subdomains, configured domains", () => {
  const { sandbox } = loadHandler(makeDraft({}));
  const c = sandbox.PdfSendCheck;
  assert.equal(c.domainOf("Max <Max@Verein.Example>"), "verein.example");
  assert.deepEqual([...c.internalDomains("a@verein.example", [])], ["verein.example"]);
  assert.deepEqual([...c.internalDomains("a@verein.example", ["@Other.org", " x.de "])], ["other.org", "x.de"]);
  const d = ["verein.example"];
  assert.equal(c.isInternal("b@verein.example", d), true);
  assert.equal(c.isInternal("b@mail.verein.example", d), true);
  assert.equal(c.isInternal("b@notverein.example", d), false, "suffix without dot is not internal");
  assert.equal(c.isInternal("Max Mustermann", d), false, "no address: treated as external");
});

test("dialog texts stay within Outlook's 500 characters and keep the password", () => {
  const { sandbox } = loadHandler(makeDraft({}));
  const names = Array.from({ length: 50 }, (_, i) => `Sehr_langer_Dateiname_Nummer_${i}_mit_viel_Text.pdf`);
  const addrs = Array.from({ length: 50 }, (_, i) => `person${i}@extern-${i}.example`);
  assert.ok(sandbox.PdfSendCheck.fallbackMessage(names, addrs).length <= 500);
  const longName = ["x".repeat(600) + ".pdf"];
  const enc = sandbox.PdfSendCheck.encryptedMessage(longName, "kT7m-Wq4z-Hb9p-Xn3r");
  assert.ok(enc.length <= 500);
  assert.match(sandbox.PdfSendCheck.encryptedMessage(names, "kT7m-Wq4z-Hb9p-Xn3r"), /Passwort:\s+kT7m-Wq4z-Hb9p-Xn3r/);
});

// ---------- encrypt on send ----------

test("internal only: sends unchanged, even with unprotected PDFs", async () => {
  const draft = makeDraft({ to: ["b@verein.example"], cc: ["c@mail.verein.example"], attachments: [pdf("Hilfeplan.pdf", plainB64)] });
  const r = await send(draft);
  assert.equal(r.allowEvent, true);
  assert.equal(draft.attachments[0].content, plainB64, "not touched");
});

test("external + unprotected PDF: encrypts it and shows the password", async () => {
  const draft = makeDraft({ to: ["b@verein.example"], bcc: ["jugendamt@stadt.example"], attachments: [pdf("Hilfeplan.pdf", plainB64), pdf("Fremd.pdf", lockedB64)] });
  const r = await send(draft);
  assert.equal(r.allowEvent, false, "dialog shown");
  assert.equal(r.cancelLabel, "Passwort anzeigen");
  assert.equal(r.commandId, "pdfEncryptOpenPane");
  const pw = passwordIn(r.errorMessage);
  assert.ok(pw && pw.length >= 16, r.errorMessage);
  const sent = bytesOf(draft, "Hilfeplan.pdf");
  assert.equal(protectionOf(qpdf, sent), "password");
  assert.equal(openWith(sent, pw), 0);
  assert.notEqual(openWith(sent, ""), 0);
  assert.equal(draft.attachments.find((a) => a.name === "Fremd.pdf").content, lockedB64, "PDF with someone else's password untouched");
  assert.equal(draft.attachments.length, 2, "original removed, no duplicates");
});

test("sending again after the dialog goes through without changes", async () => {
  const storage = fakeStorage();
  const draft = makeDraft({ to: ["x@stadt.example"], attachments: [pdf("Hilfeplan.pdf", plainB64)] });
  assert.equal((await send(draft, { storage })).allowEvent, false);
  const snapshot = JSON.stringify(draft.attachments);
  assert.equal((await send(draft, { storage })).allowEvent, true);
  assert.equal(JSON.stringify(draft.attachments), snapshot);
});

test("password is remembered, so the task pane can show it later", async () => {
  const storage = fakeStorage();
  const draft = makeDraft({ to: ["x@stadt.example"], attachments: [pdf("Hilfeplan.pdf", plainB64)] });
  const r = await send(draft, { storage });
  assert.equal(await recallPassword(bytesOf(draft, "Hilfeplan.pdf"), storage), passwordIn(r.errorMessage));
});

test("a PDF added later gets the same password the email already uses", async () => {
  const storage = fakeStorage();
  const draft = makeDraft({ to: ["x@stadt.example"], attachments: [pdf("Erster.pdf", plainB64)] });
  const pw1 = passwordIn((await send(draft, { storage })).errorMessage);
  draft.attachments.push(pdf("Nachtrag.pdf", plainB64));
  const pw2 = passwordIn((await send(draft, { storage })).errorMessage);
  assert.equal(pw2, pw1);
  assert.equal(openWith(bytesOf(draft, "Nachtrag.pdf"), pw1), 0);
});

test("all unprotected PDFs get one password", async () => {
  const draft = makeDraft({ to: ["x@stadt.example"], attachments: [pdf("A.pdf", plainB64), pdf("B.pdf", plainB64)] });
  const r = await send(draft);
  const pw = passwordIn(r.errorMessage);
  assert.match(r.errorMessage, /2 PDFs sind jetzt verschlüsselt/);
  assert.equal(openWith(bytesOf(draft, "A.pdf"), pw), 0);
  assert.equal(openWith(bytesOf(draft, "B.pdf"), pw), 0);
});

test("permissions-only PDF (opens without password) gets encrypted", async () => {
  const draft = makeDraft({ to: ["x@stadt.example"], attachments: [pdf("Wiki-Export.pdf", openB64)] });
  const r = await send(draft);
  assert.equal(r.allowEvent, false);
  assert.equal(openWith(bytesOf(draft, "Wiki-Export.pdf"), passwordIn(r.errorMessage)), 0);
  assert.notEqual(openWith(bytesOf(draft, "Wiki-Export.pdf"), ""), 0);
});

test("external + only password-protected PDFs: sends", async () => {
  const draft = makeDraft({ to: ["x@stadt.example"], attachments: [pdf("Fremd.pdf", lockedB64)] });
  assert.equal((await send(draft)).allowEvent, true);
});

test("external + no PDFs (other files, inline, cloud): sends", async () => {
  const draft = makeDraft({
    to: ["x@stadt.example"],
    attachments: [
      { id: "1", name: "Foto.jpg", contentType: "image/jpeg", attachmentType: "file", isInline: false, content: "AAAA" },
      pdf("Inline.pdf", plainB64, { isInline: true }),
      pdf("OneDrive.pdf", plainB64, { attachmentType: "cloud" }),
    ],
  });
  assert.equal((await send(draft)).allowEvent, true);
});

test("configured partner domain counts as internal", async () => {
  const draft = makeDraft({ to: ["x@partner.example"], attachments: [pdf("Hilfeplan.pdf", plainB64)] });
  assert.equal((await send(draft, { config: { internalDomains: ["verein.example", "partner.example"] } })).allowEvent, true);
});

test("a PDF the user put back unencrypted (Rückgängig) is sent as is", async () => {
  const storage = fakeStorage();
  await markLeftUnencrypted(new Uint8Array(Buffer.from(plainB64, "base64")), storage);
  const draft = makeDraft({ to: ["x@stadt.example"], attachments: [pdf("Flyer.pdf", plainB64), pdf("Hilfeplan.pdf", openB64)] });
  const r = await send(draft, { storage });
  assert.equal(draft.attachments.find((a) => a.name === "Flyer.pdf").content, plainB64, "left alone");
  assert.equal(r.allowEvent, false, "the other PDF is still encrypted");
  assert.match(r.errorMessage, /Hilfeplan.pdf/);
});

test("'left unencrypted' marks expire after 24 hours", async () => {
  const storage = fakeStorage();
  const bytes = new Uint8Array(Buffer.from(plainB64, "base64"));
  const t0 = Date.UTC(2026, 0, 1);
  await markLeftUnencrypted(bytes, storage, t0);
  assert.equal(await isLeftUnencrypted(bytes, storage, t0 + 23 * 3600e3), true);
  assert.equal(await isLeftUnencrypted(bytes, storage, t0 + 25 * 3600e3), false);
});

test("new Outlook (Mailbox 1.15) gets the Markdown text with the same password", async () => {
  const draft = makeDraft({ to: ["x@stadt.example"], attachments: [pdf("Hilfe_plan (final).pdf", plainB64)] });
  const r = await send(draft);
  const pw = passwordIn(r.errorMessage);
  assert.match(r.errorMessage, /^🔒 Erledigt:/);
  assert.ok(r.errorMessageMarkdown.includes("`" + pw + "`"), r.errorMessageMarkdown);
  assert.ok(r.errorMessageMarkdown.includes("Hilfe\\_plan (final).pdf"), "only formatting characters escaped");
  assert.ok(!/\\[.()-]/.test(r.errorMessageMarkdown), "no stray backslashes before punctuation");
  assert.ok(r.errorMessageMarkdown.length <= 500);
});

test("dialog offers 'Passwort anzeigen' to open the pane", async () => {
  const draft = makeDraft({ to: ["x@stadt.example"], attachments: [pdf("Hilfeplan.pdf", plainB64)] });
  const r = await send(draft);
  assert.equal(r.cancelLabel, "Passwort anzeigen");
  assert.match(r.errorMessage, /doch unverschlüsselt senden: „Passwort anzeigen“/);
});

// ---------- safety ----------

test("if Outlook refuses to change attachments during send: asks, never sends unencrypted silently", async () => {
  const draft = makeDraft({ to: ["x@stadt.example"], attachments: [pdf("Hilfeplan.pdf", plainB64)] });
  const r = await send(draft, { failAdd: true });
  assert.equal(r.allowEvent, false);
  assert.match(r.errorMessage, /nicht automatisch verschlüsselt/);
  assert.equal(r.cancelLabel, "PDFs verschlüsseln");
});

test("if qpdf cannot be loaded: asks about the unprotected PDF", async () => {
  const draft = makeDraft({ to: ["x@stadt.example"], attachments: [pdf("Hilfeplan.pdf", plainB64)] });
  const { handler, sandbox } = loadHandler(draft, { tools: null });
  sandbox.document = { createElement: () => ({}), head: { appendChild: (s) => setTimeout(() => s.onerror(), 1) } };
  sandbox.location = { href: "https://example.invalid/commands.html", hostname: "example.invalid" };
  const r = await new Promise((resolve) => handler({ completed: resolve }));
  assert.equal(r.allowEvent, false);
  assert.match(r.errorMessage, /Hilfeplan\.pdf/);
  assert.equal(draft.attachments[0].content, plainB64);
});

test("older Outlook without Mailbox 1.14: dialog without the custom button", async () => {
  const draft = makeDraft({ to: ["x@stadt.example"], attachments: [pdf("Hilfeplan.pdf", plainB64)] });
  const r = await send(draft, { req14: false });
  assert.equal(r.allowEvent, false);
  assert.equal(r.commandId, undefined);
});

test("error before any PDF is looked at lets the email through", async () => {
  const draft = makeDraft({ to: ["x@stadt.example"], attachments: [pdf("Hilfeplan.pdf", plainB64)] });
  assert.equal((await send(draft, { failRecipients: true })).allowEvent, true);
});

test("a hanging Outlook call does not block the email (timeout)", async () => {
  const draft = makeDraft({ to: ["x@stadt.example"], attachments: [pdf("Hilfeplan.pdf", plainB64)] });
  const r = await send(draft, { hang: true, config: { internalDomains: [], sendCheckTimeoutMs: 100 } });
  assert.equal(r.allowEvent, true);
});

test("send handler calls Office.onReady (needed in Outlook's event runtime)", () => {
  assert.ok(SRC("commands.js").includes("Office.onReady("));
});

// qpdf-wasm sets process.exitCode to the status of its last run (e.g. 2 for "wrong password").
after(() => {
  process.exitCode = 0;
});
