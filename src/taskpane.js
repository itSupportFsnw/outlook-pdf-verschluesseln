// One click: opening the pane encrypts every unprotected PDF, Word, Excel and PowerPoint
// attachment with a fresh password. Files attached later (while the pane is open) get the
// same password. The originals stay in memory while the pane is open, for "new password"
// and "undo".

import { decryptPdf, encryptPdf, generatePassword, loadQpdf, looksLikePdf, needsPassword } from "./pdf-crypto.js";
import { decryptOffice, encryptOffice, officeProtectionOf } from "./office-crypto.js";
import { fingerprint, markLeftUnencrypted, quickId, recallPassword, rememberPassword } from "./password-store.js";

const MIN_OWN_PASSWORD = 10;

const $ = (id) => document.getElementById(id);
const els = {
  card: $("card"), cardTitle: $("card-title"), cardText: $("card-text"),
  pwBox: $("pw-box"), pw: $("pw"), copy: $("copy"), copySend: $("copy-send"), sendPlain: $("send-plain"),
  files: $("files"), more: $("more"),
  newPw: $("new-pw"), ownPw: $("own-pw"), undo: $("undo"),
  ownForm: $("own-form"), ownInput: $("own-input"),
};

let password = null;
/** attachment id -> { name, kind, original: Uint8Array } for files this pane encrypted */
const managed = new Map();
/** attachment id -> name, for files that were already protected before */
const foreign = new Map();
/** attachment id -> { name, error } */
const failed = new Map();
let paused = false; // after "undo": don't re-encrypt automatically
let busy = false;
let copied = false;
let lastError = null;

// ---------- qpdf ----------

let qpdfPromise;
function getQpdf() {
  qpdfPromise ??= new Promise((resolve, reject) => {
    const s = document.createElement("script");
    s.src = new URL("vendor/qpdf.js", location.href).href;
    s.onload = resolve;
    s.onerror = () => reject(new Error("Verschlüsselungs-Modul konnte nicht geladen werden."));
    document.head.appendChild(s);
  }).then(() =>
    loadQpdf(window.Module, { locateFile: () => new URL("vendor/qpdf.wasm", location.href).href })
  );
  return qpdfPromise;
}

// ---------- File formats ----------

/** Per format: how protected a file is ("none" or "password"), encrypt, decrypt. */
const formats = {
  pdf: {
    async protection(bytes) {
      const qpdf = await getQpdf();
      if (!looksLikePdf(bytes)) throw new Error("kein gültiges PDF");
      return needsPassword(qpdf, bytes) ? "password" : "none";
    },
    encrypt: async (bytes, pw) => encryptPdf(await getQpdf(), bytes, pw, generatePassword(6, 6)),
    decrypt: async (bytes, pw) => decryptPdf(await getQpdf(), bytes, pw),
  },
  office: {
    async protection(bytes) {
      const p = officeProtectionOf(bytes);
      if (p === "unsupported") throw new Error("Dieses Dateiformat kann nicht verschlüsselt werden.");
      return p;
    },
    encrypt: async (bytes, pw) => encryptOffice(bytes, pw),
    decrypt: async (bytes, pw) => decryptOffice(bytes, pw),
  },
};

// ---------- Office.js helpers ----------

const item = () => Office.context.mailbox.item;

function officeAsync(target, method, ...args) {
  return new Promise((resolve, reject) => {
    target[method](...args, (r) =>
      r.status === Office.AsyncResultStatus.Succeeded
        ? resolve(r.value)
        : reject(new Error(r.error?.message || `${method} fehlgeschlagen`))
    );
  });
}

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

// ---------- Per-email data shared with the send check (same keys in commands.js) ----------
// Classic Outlook runs the send check in a runtime without localStorage, so the password
// and the "Rückgängig" list also travel with the draft via sessionData (Mailbox 1.11).

const SESSION_PASSWORD = "pdfEncrypt.password";
const SESSION_LEFT_UNENCRYPTED = "pdfEncrypt.leftUnencrypted";
// quickIds of the files this pane encrypted: classic Outlook's send check can't load qpdf to
// see that they need a password, so it goes by this list.
const SESSION_ENCRYPTED = "pdfEncrypt.encrypted";

function hasSessionData() {
  return Boolean(item().sessionData && Office.context.requirements.isSetSupported("Mailbox", "1.11"));
}

async function sessionGet(key) {
  if (!hasSessionData()) return null;
  try {
    return (await officeAsync(item().sessionData, "getAsync", key)) || null;
  } catch {
    return null; // key not set
  }
}

async function sessionSet(key, value) {
  if (!hasSessionData()) return;
  try {
    await officeAsync(item().sessionData, "setAsync", key, value);
  } catch {
    /* the send check then just can't see it */
  }
}

const OFFICE_EXT = /\.(docx|docm|dotx|dotm|xlsx|xlsm|xlsb|xltx|xltm|pptx|pptm|ppsx|ppsm|potx|potm)$/i;
const OLD_OFFICE_EXT = /\.(doc|dot|xls|xlt|ppt|pps|pot)$/i;

/** "pdf", "office", "old-office" (can't be encrypted) or null (not handled). */
function kindOf(a) {
  if (a.attachmentType !== Office.MailboxEnums.AttachmentType.File || a.isInline) return null;
  if (/\.pdf$/i.test(a.name) || a.contentType === "application/pdf") return "pdf";
  if (OFFICE_EXT.test(a.name)) return "office";
  if (OLD_OFFICE_EXT.test(a.name)) return "old-office";
  return null;
}

async function listFiles() {
  const all = await officeAsync(item(), "getAttachmentsAsync", {});
  return all.filter((a) => kindOf(a));
}

/** Reads an attachment; retries briefly because a just-added file may still be uploading. */
async function readAttachment(id) {
  let lastError;
  for (let attempt = 0; attempt < 4; attempt++) {
    try {
      const c = await officeAsync(item(), "getAttachmentContentAsync", id, {});
      if (c.format !== Office.MailboxEnums.AttachmentContentFormat.Base64) {
        throw new Error("Anhang kann nicht gelesen werden.");
      }
      return base64ToBytes(c.content);
    } catch (e) {
      lastError = e;
      await sleep(800 * (attempt + 1));
    }
  }
  throw lastError;
}

async function replaceAttachment(oldId, name, bytes) {
  // Add first, then remove: if anything fails, the user still has a file attached.
  const newId = await officeAsync(
    item(), "addFileAttachmentFromBase64Async", bytesToBase64(bytes), name, { isInline: false }
  );
  await officeAsync(item(), "removeAttachmentAsync", oldId, {});
  return newId;
}

function base64ToBytes(b64) {
  const bin = atob(b64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return bytes;
}

function bytesToBase64(bytes) {
  let bin = "";
  for (let i = 0; i < bytes.length; i += 0x8000) {
    bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  }
  return btoa(bin);
}

// ---------- Work queue (one task at a time) ----------

let queue = Promise.resolve();
function enqueue(task) {
  queue = queue.then(async () => {
    busy = true;
    lastError = null;
    render();
    try {
      await task();
    } catch (e) {
      lastError = e.message;
    } finally {
      busy = false;
      render();
    }
  });
  return queue;
}

/** Encrypts every attachment that is not protected yet. */
async function encryptNew() {
  const files = await listFiles();
  const present = new Set(files.map((a) => a.id));
  // Forget attachments the user removed.
  for (const map of [managed, foreign, failed]) {
    for (const id of map.keys()) if (!present.has(id)) map.delete(id);
  }
  if (paused) return;

  const todo = files.filter((a) => !managed.has(a.id) && !foreign.has(a.id) && !failed.has(a.id));
  if (!todo.length) return;

  // Pass 1: read and classify. Files this add-in encrypted earlier (pane closed, Outlook
  // restarted) are recognised by their remembered password.
  const plain = [];
  const recalled = [];
  let sessionPassword; // read once, only if needed
  for (const a of todo) {
    try {
      const kind = kindOf(a);
      if (kind === "old-office") {
        throw new Error("Altes Office-Format: bitte als .docx, .xlsx oder .pptx speichern und neu anhängen.");
      }
      const format = formats[kind];
      const bytes = await readAttachment(a.id);
      if ((await format.protection(bytes)) === "none") {
        plain.push({ a, kind, bytes });
        continue;
      }
      let pw = await recallPassword(bytes);
      if (!pw) {
        // Encrypted by the send check in classic Outlook, which can't write localStorage.
        sessionPassword ??= await sessionGet(SESSION_PASSWORD);
        if (sessionPassword && (await opensWith(format, bytes, sessionPassword))) {
          pw = sessionPassword;
          await rememberPassword(bytes, pw); // so "Anhang-Passwort" finds it after sending
        }
      }
      if (pw) recalled.push({ a, kind, pw, bytes, original: await format.decrypt(bytes, pw) });
      else foreign.set(a.id, a.name);
    } catch (e) {
      failed.set(a.id, { name: a.name, error: e.message });
    }
  }

  // Keep the password the user may already have shared, if there is one.
  password ??= recalled[0]?.pw ?? (plain.length ? generatePassword() : null);

  // Pass 2: everything in this email gets the same password.
  let encryptedNow = 0;
  for (const { a, kind, pw, bytes, original } of recalled) {
    try {
      const entry = { name: a.name, kind, original };
      if (pw === password) {
        managed.set(a.id, entry);
        await shareEncrypted(bytes);
      } else {
        managed.set(await encryptAndReplace(a.id, entry), entry);
      }
    } catch (e) {
      failed.set(a.id, { name: a.name, error: e.message });
    }
  }
  for (const { a, kind, bytes } of plain) {
    try {
      const entry = { name: a.name, kind, original: bytes };
      managed.set(await encryptAndReplace(a.id, entry), entry);
      encryptedNow++;
    } catch (e) {
      failed.set(a.id, { name: a.name, error: e.message });
    }
  }
  // Also when the pane only recognised earlier encrypted files (e.g. opened from the send
  // dialog's "Passwort kopieren"): copy right away, no second click.
  if (password) await tryAutoCopy();
}

async function opensWith(format, bytes, pw) {
  try {
    await format.decrypt(bytes, pw);
    return true;
  } catch {
    return false;
  }
}

/** Encrypts with the current password, swaps the attachment, remembers the password. */
async function encryptAndReplace(id, { name, kind, original }) {
  const encrypted = await formats[kind].encrypt(original, password);
  const newId = await replaceAttachment(id, name, encrypted);
  await rememberPassword(encrypted, password);
  await sessionSet(SESSION_PASSWORD, password); // files added later get the same one on send
  await shareEncrypted(encrypted);
  return newId;
}

/** Adds ids to a JSON list in sessionData (newest last, at most 50). */
async function sessionAddToList(key, ids) {
  let list = [];
  try {
    list = JSON.parse((await sessionGet(key)) || "[]");
  } catch {
    list = [];
  }
  await sessionSet(key, JSON.stringify([...new Set([...list, ...ids])].slice(-50)));
}

/** Tells classic Outlook's send check that this attachment is encrypted by us. */
async function shareEncrypted(bytes) {
  await sessionAddToList(SESSION_ENCRYPTED, [quickId(bytes)]);
}

/** Re-encrypts all files from their originals with a new password. */
async function changePassword(newPassword) {
  password = newPassword;
  copied = false;
  for (const [id, entry] of [...managed]) {
    const newId = await encryptAndReplace(id, entry);
    managed.delete(id);
    managed.set(newId, entry);
  }
  await tryAutoCopy();
}

/** Puts the original, unencrypted files back. */
async function undoAll() {
  paused = true;
  const skipped = [];
  for (const [id, entry] of [...managed]) {
    await replaceAttachment(id, entry.name, entry.original);
    await markLeftUnencrypted(entry.original); // so "Send" doesn't encrypt it again
    // fingerprint: send check with crypto; quickId: classic Outlook's, which has none.
    skipped.push(await fingerprint(entry.original), quickId(entry.original));
    managed.delete(id);
  }
  // Same for classic Outlook's send check, which can't read localStorage.
  await sessionAddToList(SESSION_LEFT_UNENCRYPTED, skipped);
  await sessionSet(SESSION_PASSWORD, "");
  password = null;
  copied = false;
}

// ---------- Clipboard ----------

async function writeClipboard(text) {
  try {
    await navigator.clipboard.writeText(text);
    return true;
  } catch {
    // Fallback for hosts that block the async clipboard API
    const ta = document.createElement("textarea");
    ta.value = text;
    ta.setAttribute("readonly", "");
    ta.style.position = "fixed";
    ta.style.opacity = "0";
    document.body.append(ta);
    ta.select();
    let ok = false;
    try { ok = document.execCommand("copy"); } catch { ok = false; }
    ta.remove();
    return ok;
  }
}

/**
 * Copies the password as soon as the pane shows one, so the user doesn't have to click
 * "Passwort kopieren" again. Browsers only allow this while the pane has focus: if it
 * doesn't, the copy is retried when the pane gets focus or the user clicks anywhere in it.
 */
async function tryAutoCopy() {
  if (!password || copied) return;
  try {
    await navigator.clipboard.writeText(password);
    copied = true;
  } catch {
    copyOnFirstInteraction();
  }
}

let waitingForInteraction = false;
function copyOnFirstInteraction() {
  if (waitingForInteraction) return;
  waitingForInteraction = true;
  const retry = async () => {
    if (!password || copied) return done();
    copied = await writeClipboard(password);
    if (copied) {
      done();
      render();
    }
  };
  const done = () => {
    window.removeEventListener("focus", retry);
    document.removeEventListener("pointerdown", retry, true);
    waitingForInteraction = false;
  };
  window.addEventListener("focus", retry);
  document.addEventListener("pointerdown", retry, true);
}

/** Outlook lets add-ins send the message (Mailbox 1.15). */
function canSend() {
  try {
    return typeof item().sendAsync === "function" && Office.context.requirements.isSetSupported("Mailbox", "1.15");
  } catch {
    return false;
  }
}

// ---------- Rendering ----------

function setCard(kind, title, text = "") {
  els.card.className = `card ${kind}`;
  els.cardTitle.textContent = title;
  els.cardText.replaceChildren(text);
}

function render() {
  const n = managed.size;
  const plural = (k, one, many) => `${k} ${k === 1 ? one : many}`;

  if (busy) {
    setCard("working", "Verschlüssele …");
  } else if (lastError) {
    setCard("err", "Das hat nicht geklappt", lastError);
  } else if (paused) {
    const again = document.createElement("button");
    again.className = "link";
    again.type = "button";
    again.textContent = "Wieder verschlüsseln";
    again.addEventListener("click", () => {
      paused = false;
      enqueue(encryptNew);
    });
    setCard("", "Verschlüsselung rückgängig gemacht", again);
  } else if (n) {
    setCard(
      "ok",
      `✓ ${plural(n, "Datei", "Dateien")} verschlüsselt`,
      copied
        ? "Passwort ist kopiert. Sie können die E-Mail jetzt senden."
        : canSend()
          ? "Ein Klick kopiert das Passwort und sendet die E-Mail."
          : "Passwort kopieren, dann die E-Mail senden."
    );
  } else if (failed.size) {
    setCard("err", "Nicht verschlüsselt", "Siehe Hinweis unten.");
  } else {
    setCard(
      "",
      "Keine ungeschützten Anhänge",
      "Hängen Sie eine PDF-, Word-, Excel- oder PowerPoint-Datei an, sie wird dann automatisch verschlüsselt."
    );
  }

  const showPw = !paused && n > 0;
  els.pwBox.hidden = !showPw;
  els.more.hidden = !showPw;
  if (!showPw) els.ownForm.hidden = true;
  els.pw.textContent = password ?? "";
  // With "copy & send" available it's the main button and plain copying becomes secondary.
  const sendable = canSend();
  els.copySend.hidden = !sendable;
  els.sendPlain.hidden = !sendable;
  els.copy.className = sendable ? "secondary" : "primary";
  els.copy.textContent = copied ? "✓ Kopiert" : sendable ? "Nur kopieren" : "Passwort kopieren";
  els.copy.classList.toggle("done", copied && !sendable);
  for (const b of [els.copy, els.copySend, els.sendPlain, els.newPw, els.ownPw, els.undo]) b.disabled = busy;

  const rows = [];
  for (const { name } of managed.values()) rows.push(["🔒", name, "verschlüsselt"]);
  for (const name of foreign.values()) rows.push(["🔒", name, "hatte schon ein Passwort"]);
  for (const { name, error } of failed.values()) rows.push(["⚠", name, error, true]);
  els.files.replaceChildren(
    ...rows.map(([icon, name, note, isErr]) => {
      const li = document.createElement("li");
      const i = Object.assign(document.createElement("span"), { className: "icon", textContent: icon });
      const nm = Object.assign(document.createElement("span"), { className: "name", textContent: name, title: name });
      const nt = Object.assign(document.createElement("span"), { className: isErr ? "note err" : "note", textContent: note });
      li.append(i, nm, nt);
      return li;
    })
  );
}

// ---------- Start ----------

Office.onReady(({ host }) => {
  if (host !== Office.HostType.Outlook) {
    lastError = "Dieses Add-in läuft nur in Outlook.";
    render();
    return;
  }

  // One click: copy (needs this click, browsers allow the clipboard only then) and send.
  els.copySend.addEventListener("click", async () => {
    if (!password || busy) return;
    copied = await writeClipboard(password);
    render();
    if (!copied) {
      getSelection().selectAllChildren(els.pw);
      lastError = "Kopieren war nicht möglich. Bitte das markierte Passwort mit Strg+C kopieren, dann senden.";
      render();
      return; // don't send without the password in hand
    }
    enqueue(async () => {
      await officeAsync(item(), "sendAsync", {});
      // On success Outlook closes the compose window, and this pane with it.
    });
  });

  // Deliberate opt-out: put the original files back (marked so the send check leaves them
  // alone) and send. Encryption stays the default everywhere else.
  els.sendPlain.addEventListener("click", () => {
    if (busy) return;
    enqueue(async () => {
      await undoAll();
      await officeAsync(item(), "sendAsync", {});
    });
  });

  els.copy.addEventListener("click", async () => {
    if (!password) return;
    copied = await writeClipboard(password);
    if (!copied) {
      // Select the text so Ctrl+C works.
      getSelection().selectAllChildren(els.pw);
    }
    render();
  });
  els.newPw.addEventListener("click", () => enqueue(() => changePassword(generatePassword())));
  els.ownPw.addEventListener("click", () => {
    els.ownForm.hidden = !els.ownForm.hidden;
    if (!els.ownForm.hidden) els.ownInput.focus();
  });
  els.ownForm.addEventListener("submit", (ev) => {
    ev.preventDefault();
    const pw = els.ownInput.value.trim();
    if (pw.length < MIN_OWN_PASSWORD) {
      els.ownInput.setCustomValidity(`Mindestens ${MIN_OWN_PASSWORD} Zeichen.`);
      els.ownInput.reportValidity();
      return;
    }
    els.ownInput.value = "";
    els.ownForm.hidden = true;
    enqueue(() => changePassword(pw));
  });
  els.ownInput.addEventListener("input", () => els.ownInput.setCustomValidity(""));
  els.undo.addEventListener("click", () => enqueue(undoAll));

  // New attachments while the pane is open are encrypted too (Mailbox 1.8).
  item().addHandlerAsync(Office.EventType.AttachmentsChanged, () => enqueue(encryptNew));

  enqueue(encryptNew);
});
