// Read mode (e.g. Sent Items): shows the remembered password for each PDF and Office
// attachment, so a password can be looked up again after sending. Only finds passwords
// stored on this PC.

import { recallPassword } from "./password-store.js";

const $ = (id) => document.getElementById(id);
const OFFICE_EXT = /\.(docx|docm|dotx|dotm|xlsx|xlsm|xlsb|xltx|xltm|pptx|pptm|ppsx|ppsm|potx|potm)$/i;

function officeAsync(target, method, ...args) {
  return new Promise((resolve, reject) => {
    target[method](...args, (r) =>
      r.status === Office.AsyncResultStatus.Succeeded
        ? resolve(r.value)
        : reject(new Error(r.error?.message || `${method} fehlgeschlagen`))
    );
  });
}

function base64ToBytes(b64) {
  const bin = atob(b64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return bytes;
}

function setCard(kind, title, text = "") {
  $("card").className = `card ${kind}`;
  $("card-title").textContent = title;
  $("card-text").textContent = text;
}

async function copy(text, button) {
  let ok = false;
  try {
    await navigator.clipboard.writeText(text);
    ok = true;
  } catch {
    const ta = Object.assign(document.createElement("textarea"), { value: text });
    ta.style.position = "fixed";
    ta.style.opacity = "0";
    document.body.append(ta);
    ta.select();
    try { ok = document.execCommand("copy"); } catch { ok = false; }
    ta.remove();
  }
  button.textContent = ok ? "✓ Kopiert" : "Bitte markieren und Strg+C";
  button.classList.toggle("done", ok);
}

function row(name, password) {
  const li = document.createElement("li");
  const title = Object.assign(document.createElement("div"), { className: "pw-file", textContent: `🔒 ${name}`, title: name });
  li.append(title);
  if (password) {
    const pw = Object.assign(document.createElement("div"), { className: "pw", textContent: password });
    pw.setAttribute("translate", "no");
    const btn = Object.assign(document.createElement("button"), { className: "primary", type: "button", textContent: "Passwort kopieren" });
    btn.addEventListener("click", () => copy(password, btn));
    li.append(pw, btn);
  } else {
    li.append(Object.assign(document.createElement("div"), { className: "note", textContent: "Kein Passwort auf diesem PC gespeichert." }));
  }
  return li;
}

async function show() {
  const item = Office.context.mailbox.item;
  const files = (item.attachments || []).filter(
    (a) =>
      a.attachmentType === Office.MailboxEnums.AttachmentType.File &&
      !a.isInline &&
      (/\.pdf$/i.test(a.name) || a.contentType === "application/pdf" || OFFICE_EXT.test(a.name))
  );
  if (!files.length) {
    setCard("", "Keine passenden Anhänge", "Diese E-Mail hat keine PDF-, Word-, Excel- oder PowerPoint-Dateien angehängt.");
    return;
  }

  const rows = [];
  const passwords = new Set();
  let found = 0;
  for (const a of files) {
    let password = null;
    try {
      const c = await officeAsync(item, "getAttachmentContentAsync", a.id, {});
      if (c.format === Office.MailboxEnums.AttachmentContentFormat.Base64) {
        password = await recallPassword(base64ToBytes(c.content));
      }
    } catch {
      /* unreadable attachment: shown as "no password" */
    }
    if (password) {
      found++;
      passwords.add(password);
    }
    rows.push(row(a.name, password));
  }
  $("list").replaceChildren(...rows);

  // One password for everything (the usual case): copy it right away.
  if (passwords.size === 1) {
    const [pw] = passwords;
    const markCopied = () => {
      for (const b of document.querySelectorAll(".pw-list .primary")) {
        b.textContent = "✓ Kopiert";
        b.classList.add("done");
      }
    };
    try {
      await navigator.clipboard.writeText(pw);
      markCopied();
    } catch {
      // No focus yet: copy on the first click anywhere in the pane (or when it gets focus).
      const retry = async () => {
        try {
          await navigator.clipboard.writeText(pw);
          markCopied();
          window.removeEventListener("focus", retry);
          document.removeEventListener("pointerdown", retry, true);
        } catch {
          /* still not allowed: the buttons are there */
        }
      };
      window.addEventListener("focus", retry);
      document.addEventListener("pointerdown", retry, true);
    }
  }

  if (found === files.length) {
    setCard("ok", found === 1 ? "Passwort gefunden" : `${found} Passwörter gefunden`);
  } else if (found) {
    setCard("ok", `${found} von ${files.length} Passwörtern gefunden`);
  } else {
    setCard(
      "",
      "Kein Passwort gespeichert",
      "Für diese Anhänge ist auf diesem PC kein Passwort bekannt. Das ist so, wenn sie nicht von hier verschlüsselt wurden, das Verschlüsseln länger als 30 Tage her ist oder die E-Mail empfangen statt gesendet wurde."
    );
  }
}

Office.onReady(({ host }) => {
  if (host !== Office.HostType.Outlook) {
    setCard("err", "Dieses Add-in läuft nur in Outlook.");
    return;
  }
  show().catch((e) => setCard("err", "Das hat nicht geklappt", e.message));
});
