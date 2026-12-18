// Decision logic for the on-send check (PDF and Office attachments). Plain script (no
// modules, no Office.js) so it runs in Outlook's event runtime and in Node tests.
// Exposes self.PdfSendCheck.
(function (root) {
  "use strict";

  /** "Name <a@b.de>" or "a@b.de" -> "b.de" (lower case), or null. */
  function domainOf(address) {
    const m = /@([^@\s<>]+?)\s*>?\s*$/.exec(String(address || ""));
    return m ? m[1].toLowerCase() : null;
  }

  /** Configured domains, or the sender's own domain when none are configured. */
  function internalDomains(senderAddress, configured) {
    const list = (configured || []).map((d) => String(d).trim().toLowerCase().replace(/^@/, "")).filter(Boolean);
    if (list.length) return list;
    const own = domainOf(senderAddress);
    return own ? [own] : [];
  }

  function isInternal(address, domains) {
    const d = domainOf(address);
    if (!d) return false; // unknown address: be careful, treat as external
    return domains.some((x) => d === x || d.endsWith("." + x));
  }

  /** Returns the recipient addresses that are outside the organization. */
  function externalRecipients(addresses, domains) {
    return addresses.filter((a) => !isInternal(a, domains));
  }

  /** Bytes as a Latin-1 string. TextDecoder may be missing in classic Outlook's event runtime. */
  function latin1(bytes) {
    if (typeof TextDecoder === "function") return new TextDecoder("latin1").decode(bytes);
    let s = "";
    for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    return s;
  }

  /**
   * True if the PDF carries an encryption dictionary. Encrypted PDFs reference it from the
   * trailer or the xref stream dictionary, which are never compressed, so a text search is
   * reliable and avoids loading qpdf in the send handler.
   */
  function looksEncrypted(bytes) {
    const text = latin1(bytes);
    return /\/Encrypt\s*(\d+\s+\d+\s+R|<<)/.test(text);
  }

  function isPdfName(name, contentType) {
    return /\.pdf$/i.test(name || "") || contentType === "application/pdf";
  }

  // Word, Excel and PowerPoint in the current (ZIP-based) format, incl. macro and template
  // variants. The old binary formats (.doc, .xls, .ppt) can't be encrypted this way.
  const OFFICE_EXT = /\.(docx|docm|dotx|dotm|xlsx|xlsm|xlsb|xltx|xltm|pptx|pptm|ppsx|ppsm|potx|potm)$/i;

  function isOfficeName(name) {
    return OFFICE_EXT.test(name || "");
  }

  /** "pdf", "office" or null (not a file this add-in encrypts). */
  function attachmentKind(name, contentType) {
    if (isPdfName(name, contentType)) return "pdf";
    if (isOfficeName(name)) return "office";
    return null;
  }

  function listShort(items, max) {
    return items.length <= max ? items.join(", ") : items.slice(0, max).join(", ") + ` und ${items.length - max} weitere`;
  }

  // Outlook allows at most 500 characters in the Smart Alerts dialog.
  function fit(msg) {
    return msg.length <= 500 ? msg : msg.slice(0, 497) + "…";
  }

  function shortName(name) {
    return name.length > 60 ? name.slice(0, 57) + "…" : name;
  }

  /**
   * Dialog after the attachments were encrypted on send: shows the password. Outlook always shows
   * its warning icon here, so the text opens with a clear "done".
   */
  function encryptedMessage(fileNames, password, copied = false) {
    const what = fileNames.length === 1 ? `„${shortName(fileNames[0])}“ ist` : `${fileNames.length} Dateien sind`;
    const howToCopy = copied ? "Das Passwort ist bereits in der Zwischenablage." : "Kopieren & senden oder doch unverschlüsselt senden: „Passwort anzeigen“.";
    return fit(
      `🔒 Erledigt: ${what} jetzt verschlüsselt.\n\nPasswort:  ${password}\n\n` +
        "Teilen Sie das Passwort dem Empfänger getrennt mit (Telefon, SMS), nicht per E-Mail. " +
        `${howToCopy} Später finden Sie es in der gesendeten E-Mail unter „Anhang-Passwort“.`
    );
  }

  /** Same text with Markdown (Mailbox 1.15): bold "done" and password. */
  function encryptedMarkdown(fileNames, password, copied = false) {
    // Outlook supports only a small Markdown subset: neutralise just the formatting
    // characters in file names, nothing else, so no stray backslashes show up.
    const safe = (t) => t.replace(/[*_`[\]]/g, (c) => "\\" + c);
    const what = fileNames.length === 1 ? `„${safe(shortName(fileNames[0]))}“ ist` : `${fileNames.length} Dateien sind`;
    return fit(
      `🔒 **Erledigt:** ${what} jetzt verschlüsselt.\n\n**Passwort:** \`${password}\`\n\n` +
        "Teilen Sie das Passwort dem Empfänger **getrennt** mit (Telefon, SMS), nicht per E-Mail. " +
        (copied ? "Das Passwort ist **bereits in der Zwischenablage**." : "Kopieren & senden oder doch unverschlüsselt senden: **Passwort anzeigen**.") +
        " Später finden Sie es in der gesendeten E-Mail unter **Anhang-Passwort**."
    );
  }

  /** Dialog when attachments could not be encrypted automatically. */
  function fallbackMessage(fileNames, externalAddresses) {
    return fit(
      `Diese E-Mail geht an externe Empfänger (${listShort(externalAddresses, 2)}) ` +
        `und enthält ungeschützte Anhänge: ${listShort(fileNames, 3)}. ` +
        "Sie konnten nicht automatisch verschlüsselt werden. Klicken Sie auf „Anhänge verschlüsseln“, " +
        "um sie im Seitenbereich zu verschlüsseln."
    );
  }

  root.PdfSendCheck = {
    domainOf, internalDomains, isInternal, externalRecipients, looksEncrypted, isPdfName, isOfficeName, attachmentKind,
    encryptedMessage, encryptedMarkdown, fallbackMessage,
  };
})(typeof self !== "undefined" ? self : globalThis);
