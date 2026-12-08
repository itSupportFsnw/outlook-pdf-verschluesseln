// Encrypt on send (Outlook Smart Alerts). Runs in Outlook's hidden event runtime when the
// user clicks Send. Plain script; needs office.js, config.js and send-check.js loaded first.
//
// If the email goes to at least one recipient outside the organization and has PDFs that
// open without a password, they are encrypted right here with one password. Outlook then
// shows that password: "Send anyway" sends, "Passwort anzeigen" opens the task pane to copy
// it (the dialog text can't be selected, and a dialog button can't copy by itself).
// Sending again afterwards goes through, because nothing is left to encrypt.
//
// Safety rules:
//  - Problems before any unprotected PDF is found (reading recipients etc.): let it go.
//  - Unprotected PDF found but encrypting fails: never send silently; ask the user instead.
(function () {
  "use strict";

  const TASKPANE_BUTTON_ID = "pdfEncryptOpenPane"; // id of the ribbon button in manifest.xml
  const TIMEOUT_MS = (self.PdfAddinConfig && self.PdfAddinConfig.sendCheckTimeoutMs) || 45000;

  // Development only: report each step to the dev server (shown in its console).
  const DEBUG = typeof location !== "undefined" && location.hostname === "localhost";
  function debug(message) {
    if (!DEBUG) return;
    try {
      fetch("log", { method: "POST", body: String(message), keepalive: true }).catch(() => {});
    } catch (e) {
      /* ignore */
    }
  }

  function officeAsync(target, method, ...args) {
    return new Promise((resolve, reject) => {
      target[method](...args, (r) =>
        r.status === Office.AsyncResultStatus.Succeeded
          ? resolve(r.value)
          : reject(new Error(r.error && r.error.message ? r.error.message : method + " failed"))
      );
    });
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

  // qpdf + password store, loaded on demand. Tests inject self.PdfTools instead.
  let toolsPromise;
  function getTools() {
    if (self.PdfTools) return Promise.resolve(self.PdfTools);
    toolsPromise =
      toolsPromise ||
      (async () => {
        await new Promise((resolve, reject) => {
          const s = document.createElement("script");
          s.src = new URL("vendor/qpdf.js", location.href).href;
          s.onload = resolve;
          s.onerror = () => reject(new Error("qpdf could not be loaded"));
          document.head.appendChild(s);
        });
        const [pc, ps] = await Promise.all([
          import(new URL("pdf-crypto.js", location.href).href),
          import(new URL("password-store.js", location.href).href),
        ]);
        const qpdf = await pc.loadQpdf(self.Module, {
          locateFile: () => new URL("vendor/qpdf.wasm", location.href).href,
        });
        return {
          protectionOf: (bytes) => pc.protectionOf(qpdf, bytes),
          encrypt: (bytes, pw) => pc.encryptPdf(qpdf, bytes, pw, pc.generatePassword(6, 6)),
          generatePassword: () => pc.generatePassword(),
          recall: (bytes) => ps.recallPassword(bytes),
          remember: (bytes, pw) => ps.rememberPassword(bytes, pw),
          leftUnencrypted: (bytes) => ps.isLeftUnencrypted(bytes),
        };
      })();
    toolsPromise.catch(() => (toolsPromise = null)); // retry on the next send
    return toolsPromise;
  }

  const ALLOW = { allowEvent: true };

  /** cancelLabel null = Outlook's standard "Don't send" button. */
  function ask(message, cancelLabel, markdown) {
    const options = { allowEvent: false, errorMessage: message };
    if (markdown && Office.context.requirements.isSetSupported("Mailbox", "1.15")) {
      options.errorMessageMarkdown = markdown;
    }
    if (cancelLabel && Office.context.requirements.isSetSupported("Mailbox", "1.14")) {
      options.cancelLabel = cancelLabel;
      options.commandId = TASKPANE_BUTTON_ID;
    }
    return options;
  }

  /** state.unprotected is set once unprotected PDFs are known (used for error handling). */
  async function run(state) {
    const check = self.PdfSendCheck;
    const item = Office.context.mailbox.item;

    // 1. Anyone outside the organization?
    const fields = ["to", "cc", "bcc"].filter((f) => item[f] && item[f].getAsync);
    const lists = await Promise.all(fields.map((f) => officeAsync(item[f], "getAsync")));
    const addresses = lists.flat().map((r) => r.emailAddress || r.displayName || "");
    const domains = check.internalDomains(
      Office.context.mailbox.userProfile.emailAddress,
      (self.PdfAddinConfig || {}).internalDomains
    );
    const external = check.externalRecipients(addresses, domains);
    debug(`recipients: ${addresses.length}, external: ${external.length}, internal domains: ${domains.join(",")}`);
    if (!external.length) return ALLOW;

    // 2. Read the PDFs.
    const attachments = await officeAsync(item, "getAttachmentsAsync");
    const pdfs = [];
    for (const a of attachments) {
      if (a.attachmentType !== Office.MailboxEnums.AttachmentType.File || a.isInline) continue;
      if (!check.isPdfName(a.name, a.contentType)) continue;
      const c = await officeAsync(item, "getAttachmentContentAsync", a.id);
      if (c.format !== Office.MailboxEnums.AttachmentContentFormat.Base64) continue;
      pdfs.push({ a, bytes: base64ToBytes(c.content) });
    }
    debug(`PDF attachments: ${pdfs.length}`);
    if (!pdfs.length) return ALLOW;

    // 3. Which ones open without a password? No encryption marker = certainly unprotected;
    //    with a marker, qpdf tells a real password from mere permission flags.
    let tools = null;
    let toolsError = null;
    try {
      tools = await getTools();
    } catch (e) {
      toolsError = e;
      debug("loading qpdf failed: " + (e && e.message));
    }
    const unprotected = [];
    let knownPassword = null;
    for (const p of pdfs) {
      let kind;
      if (!check.looksEncrypted(p.bytes)) kind = "none";
      else if (tools) kind = tools.protectionOf(p.bytes);
      else kind = "unknown"; // can't tell: treat as unprotected
      debug(`PDF ${p.a.name}: ${kind}`);
      if (kind === "password") {
        if (tools && !knownPassword) knownPassword = await tools.recall(p.bytes);
      } else if (tools && (await tools.leftUnencrypted(p.bytes))) {
        debug(`PDF ${p.a.name}: left unencrypted on purpose (Rückgängig)`);
      } else {
        unprotected.push(p);
      }
    }
    if (!unprotected.length) return ALLOW;
    state.unprotected = unprotected.map((p) => p.a.name);
    state.external = external;
    if (!tools) throw toolsError || new Error("PDF tools unavailable");

    // 4. Encrypt them, all with one password (reuse the one this email already uses).
    const password = knownPassword || tools.generatePassword();
    for (const p of unprotected) {
      const encrypted = tools.encrypt(p.bytes, password);
      await officeAsync(item, "addFileAttachmentFromBase64Async", bytesToBase64(encrypted), p.a.name, { isInline: false });
      await officeAsync(item, "removeAttachmentAsync", p.a.id);
      await tools.remember(encrypted, password);
      debug(`encrypted ${p.a.name}`);
    }
    // The dialog can't copy and this hidden page can't either ("Document is not focused"),
    // and Outlook refuses add-in dialog windows during send (tested: error 9032). So the
    // dialog shows the password, and "Passwort anzeigen" opens the pane, whose
    // "Passwort kopieren & senden" copies and sends with one click.
    return ask(
      check.encryptedMessage(state.unprotected, password),
      "Passwort anzeigen",
      check.encryptedMarkdown(state.unprotected, password)
    );
  }

  async function onMessageSendHandler(event) {
    debug("send handler started");
    const state = { unprotected: null, external: null };
    let result;
    try {
      let timer;
      const timeout = new Promise((_, reject) => {
        timer = setTimeout(() => reject(new Error("timed out")), TIMEOUT_MS);
      });
      result = await Promise.race([run(state), timeout]).finally(() => clearTimeout(timer));
    } catch (e) {
      debug("failed: " + (e && e.message));
      console.error("PDF send check failed:", e);
      result = state.unprotected
        ? ask(self.PdfSendCheck.fallbackMessage(state.unprotected, state.external || []), "PDFs verschlüsseln")
        : ALLOW;
    }

    debug(result.allowEvent ? "completed: allow" : "completed: show dialog");
    event.completed(result);
  }

  // Event runtimes must initialize Office.js; without this the handler may never run.
  Office.onReady(() => debug("Office ready"));
  debug("commands.js loaded");
  Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
})();
