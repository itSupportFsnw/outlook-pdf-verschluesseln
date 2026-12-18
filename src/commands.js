// Encrypt on send (Outlook Smart Alerts). Runs in Outlook's hidden event runtime when the
// user clicks Send. Plain script. Deployed as part of launchevent.js (built by
// scripts/bundle-launchevent.mjs together with config.js, send-check.js, qpdf and the
// Office encryption).
//
// If the email goes to at least one recipient outside the organization and has PDFs or
// Word/Excel/PowerPoint files that open without a password, they are encrypted right here
// with one password. Outlook then
// shows that password: "Send anyway" sends, "Passwort anzeigen" opens the task pane to copy
// it (the dialog text can't be selected, and a dialog button can't copy by itself).
// Sending again afterwards goes through, because nothing is left to encrypt.
//
// Safety rules:
//  - Problems before any unprotected file is found (reading recipients etc.): let it go.
//  - Unprotected file found but encrypting fails: never send silently; ask the user instead.
//  - Old Office formats (.doc, .xls, .ppt) are not looked at: they can't be encrypted here.
(function () {
  "use strict";

  const TASKPANE_BUTTON_ID = "pdfEncryptOpenPane"; // id of the ribbon button in manifest.xml
  const TIMEOUT_MS = (self.PdfAddinConfig && self.PdfAddinConfig.sendCheckTimeoutMs) || 45000;

  // Each step goes to the console with the time since start (classic Outlook: runtime log,
  // see README) and, in development, to the dev server's console.
  const DEBUG = typeof location !== "undefined" && location.hostname === "localhost";
  const T0 = Date.now();
  function debug(message) {
    try {
      console.log(`[pdf-addin +${Date.now() - T0} ms] ${message}`);
    } catch (e) {
      /* ignore */
    }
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

  // launchevent.js (built from this file, see scripts/bundle-launchevent.mjs) provides
  // AttachmentTools (Office encryption, password store) and PdfToolsFactory (qpdf, embedded),
  // so nothing is loaded over the network: classic Outlook's runtime has no DOM and no
  // relative URLs. Tests inject self.PdfTools instead of the factory.
  //
  // Classic Outlook's runtime may have no WebAssembly, or never finish loading qpdf (seen:
  // still loading after 45 s). So loading gets its own, shorter limit; after a timeout it is
  // not tried again in this runtime, and the user is offered the pane instead.
  let toolsPromise;
  let toolsTimedOut = null;
  function getPdfTools() {
    if (self.PdfTools) return Promise.resolve(self.PdfTools);
    if (typeof self.PdfToolsFactory !== "function") return Promise.reject(new Error("PDF tools not bundled"));
    if (typeof WebAssembly !== "object") return Promise.reject(new Error("no WebAssembly in this runtime"));
    if (toolsTimedOut) return Promise.reject(toolsTimedOut);
    if (!toolsPromise) {
      const limit = (self.PdfAddinConfig && self.PdfAddinConfig.qpdfLoadTimeoutMs) || 15000;
      toolsPromise = withTimeout(Promise.resolve().then(() => self.PdfToolsFactory()), limit, "loading qpdf timed out");
      toolsPromise.catch((e) => {
        if (e && e.timedOut) toolsTimedOut = e;
        toolsPromise = null; // other errors: retry on the next send
      });
    }
    return toolsPromise;
  }

  /** Rejects with an error (timedOut: true) if the promise takes longer than ms. */
  function withTimeout(promise, ms, message) {
    let timer;
    const timeout = new Promise((_, reject) => {
      timer = setTimeout(() => {
        const e = new Error(message);
        e.timedOut = true;
        reject(e);
      }, ms);
    });
    return Promise.race([promise, timeout]).finally(() => clearTimeout(timer));
  }

  // Per-email data shared with the task pane (same keys in taskpane.js). Needed because
  // classic Outlook's event runtime can't read the pane's localStorage (and vice versa).
  const SESSION_PASSWORD = "pdfEncrypt.password";
  const SESSION_LEFT_UNENCRYPTED = "pdfEncrypt.leftUnencrypted";
  const SESSION_ENCRYPTED = "pdfEncrypt.encrypted"; // quickIds of files the pane encrypted

  /** JSON list from sessionData, [] if missing or unreadable. */
  async function sessionList(item, key) {
    try {
      const list = JSON.parse((await sessionGet(item, key)) || "[]");
      return Array.isArray(list) ? list : [];
    } catch (e) {
      return [];
    }
  }

  function hasSessionData(item) {
    return Boolean(item.sessionData && Office.context.requirements.isSetSupported("Mailbox", "1.11"));
  }

  /** Value stored for this email, or null (missing key, unsupported, any error). */
  function sessionGet(item, key) {
    if (!hasSessionData(item)) return Promise.resolve(null);
    return officeAsync(item.sessionData, "getAsync", key).then((v) => v || null, () => null);
  }

  function sessionSet(item, key, value) {
    if (!hasSessionData(item)) return Promise.resolve();
    return officeAsync(item.sessionData, "setAsync", key, value).catch(() => {});
  }

  /** Store calls are extras: a failure (no storage, no crypto.subtle) must not stop encryption. */
  function quietly(promiseFn, fallback) {
    try {
      return Promise.resolve(promiseFn()).catch(() => fallback);
    } catch (e) {
      return Promise.resolve(fallback);
    }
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

  async function isLeftUnencrypted(tools, bytes, sessionSkips) {
    if (!tools) return false;
    if (sessionSkips.length && tools.quickId && sessionSkips.includes(tools.quickId(bytes))) return true;
    if (await quietly(() => tools.leftUnencrypted(bytes), false)) return true;
    if (!sessionSkips.length || !tools.fingerprint) return false;
    return sessionSkips.includes(await quietly(() => tools.fingerprint(bytes), null));
  }

  /** state.unprotected is set once unprotected files are known (used for error handling). */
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

    // 2. Read the PDFs and Office files.
    const attachments = await officeAsync(item, "getAttachmentsAsync");
    const files = [];
    for (const a of attachments) {
      if (a.attachmentType !== Office.MailboxEnums.AttachmentType.File || a.isInline) continue;
      const kind = check.attachmentKind(a.name, a.contentType);
      if (!kind) continue;
      const c = await officeAsync(item, "getAttachmentContentAsync", a.id);
      if (c.format !== Office.MailboxEnums.AttachmentContentFormat.Base64) continue;
      files.push({ a, kind, bytes: base64ToBytes(c.content) });
    }
    debug(`attachments to check: ${files.length}`);
    if (!files.length) return ALLOW;

    // 3. Which ones open without a password? PDFs: no encryption marker = certainly
    //    unprotected; with a marker, qpdf tells a real password from mere permission flags.
    //    Office files: a ZIP package is unprotected, an encrypted one is a compound file.
    //    Files that need no qpdf come first, so that state.unprotected is set before qpdf
    //    loads: if anything stalls after that, the user is asked instead of the email going
    //    out unencrypted.
    const tools = self.AttachmentTools || null; // Office encryption + password store
    state.external = external;
    // Shared by the pane via sessionData: files it put back with "Rückgängig" (fingerprints
    // and quickIds) and files it encrypted (quickIds).
    const sessionSkips = await sessionList(item, SESSION_LEFT_UNENCRYPTED);
    const sessionEncrypted = await sessionList(item, SESSION_ENCRYPTED);
    // Classic Outlook's runtime has no crypto: no passwords can be made there, and qpdf
    // doesn't load either. Then only sort the files and leave encrypting to the pane.
    // (Passwords and Office encryption need crypto.getRandomValues: try making one.)
    let canEncrypt = false;
    try {
      canEncrypt = Boolean(tools && tools.generatePassword());
    } catch (e) {
      debug("no passwords in this runtime: " + (e && e.message));
    }
    const unprotected = [];
    let knownPassword = null;
    let anyPassword = false;
    async function sort(f, kind) {
      debug(`${f.a.name}: ${kind}`);
      if (kind === "unsupported") return; // old Office format or rights-managed: left alone
      if (kind === "password") {
        anyPassword = true;
        if (tools && !knownPassword) knownPassword = await quietly(() => tools.recall(f.bytes), null);
      } else if (await isLeftUnencrypted(tools, f.bytes, sessionSkips)) {
        debug(`${f.a.name}: left unencrypted on purpose (Rückgängig)`);
      } else {
        unprotected.push(f);
        state.unprotected = unprotected.map((u) => u.a.name);
      }
    }
    const needQpdf = []; // PDFs with an encryption marker
    for (const f of files) {
      if (f.kind === "office") await sort(f, tools ? tools.office.protectionOf(f.bytes) : "unknown");
      else if (!check.looksEncrypted(f.bytes)) await sort(f, "none");
      else if (sessionEncrypted.length && tools && sessionEncrypted.includes(tools.quickId(f.bytes))) await sort(f, "password");
      else needQpdf.push(f);
    }
    let pdfTools = null;
    let pdfToolsError = canEncrypt ? null : new Error("no crypto in this runtime: encrypt in the pane");
    if (canEncrypt && (needQpdf.length || unprotected.some((f) => f.kind === "pdf"))) {
      try {
        debug(`loading qpdf (WebAssembly: ${typeof WebAssembly}, crypto: ${typeof crypto})`);
        pdfTools = await getPdfTools();
        debug("qpdf loaded");
      } catch (e) {
        pdfToolsError = e;
        debug("loading qpdf failed: " + (e && e.message));
      }
    }
    for (const f of needQpdf) await sort(f, pdfTools ? pdfTools.protectionOf(f.bytes) : "unknown"); // unknown: treat as unprotected
    if (!unprotected.length) return ALLOW;
    if (!canEncrypt) throw pdfToolsError;
    if (!tools) throw new Error("attachment tools unavailable");
    if (unprotected.some((f) => f.kind === "pdf") && !pdfTools) throw pdfToolsError || new Error("PDF tools unavailable");

    // 4. Encrypt them, all with one password (reuse the one this email already uses).
    if (!knownPassword && anyPassword) knownPassword = await sessionGet(item, SESSION_PASSWORD);
    const password = knownPassword || tools.generatePassword();
    for (const f of unprotected) {
      debug(`encrypting ${f.a.name} (${f.bytes.length} bytes)`);
      const encrypted = f.kind === "pdf" ? pdfTools.encrypt(f.bytes, password) : tools.office.encrypt(f.bytes, password);
      debug(`attaching encrypted ${f.a.name}`);
      await officeAsync(item, "addFileAttachmentFromBase64Async", bytesToBase64(encrypted), f.a.name, { isInline: false });
      debug(`removing original ${f.a.name}`);
      await officeAsync(item, "removeAttachmentAsync", f.a.id);
      await quietly(() => tools.remember(encrypted, password));
      debug(`encrypted ${f.a.name}`);
    }
    // The pane ("Passwort anzeigen") reads it from here in classic Outlook.
    await sessionSet(item, SESSION_PASSWORD, password);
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
      result = await withTimeout(run(state), TIMEOUT_MS, "timed out");
    } catch (e) {
      debug("failed: " + (e && e.message));
      console.error("Send check failed:", e);
      result = state.unprotected
        ? ask(self.PdfSendCheck.fallbackMessage(state.unprotected, state.external || []), "Anhänge verschlüsseln")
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
