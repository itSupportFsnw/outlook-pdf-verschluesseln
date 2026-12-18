# Anhänge verschlüsseln – Outlook add-in

A button in the compose window of **new Outlook for Windows** (also works in Outlook on
the web and classic Outlook). It encrypts the **PDF, Word, Excel and PowerPoint**
attachments of the email being written with a password, using **AES-256**. The encryption
runs on the user's device, so files are never sent to a server: PDFs in WebAssembly
([qpdf](https://github.com/qpdf/qpdf), Apache 2.0), Office files in plain JavaScript
(`src/office-crypto.js`, the same encryption as Office's own "Encrypt with password").

## How it works

1. **Click 1:** the user clicks **Anhänge verschlüsseln** in the ribbon. The pane opens and
   immediately replaces every unprotected PDF and Office attachment with an encrypted copy of the
   same name, using a fresh password (e.g. `kT7m-Wq4z-Hb9p-Xn3r`).
2. **Click 2:** **Passwort kopieren & senden** copies the password and sends the email
   (Mailbox 1.15 `sendAsync`; on older clients the button is **Passwort kopieren** and the
   user sends as usual). The user passes the password on by phone, SMS or in person, never
   in the same email.

Copying always needs one click inside the pane: browsers refuse clipboard access from
pages without focus. That's why the send dialog can't copy: tested in new Outlook, the
send handler's attempt fails with "Document is not focused", and Outlook refuses add-in
dialog windows during sending (error 9032). If the user just presses
Send, the flow is: **Send** → **Passwort anzeigen** (in the dialog) → **Passwort kopieren
& senden** (in the pane).

Details:
- Files attached while the pane is open are encrypted automatically with the same password.
- Files that need a password to open are left alone. PDFs that are only "encrypted" with
  permission flags (e.g. "no editing", which some PDF exporters add) open without a
  password, so they count as unprotected and are encrypted.
- The encrypted copy is added before the original is removed, so a failure never loses a file.
- **Neues Passwort** or **Eigenes Passwort** (at least 10 characters) re-encrypts
  everything; **Rückgängig** puts unencrypted files back.
- **The password is remembered on this PC for 30 days.** After closing the pane or
  restarting Outlook, reopening the pane on the same draft shows the password again. It is
  stored in the add-in's local browser storage, keyed by a SHA-256 fingerprint of the
  encrypted file, never sent anywhere, and deleted after 30 days.

### Word, Excel and PowerPoint

Handled: `.docx .docm .dotx .dotm .xlsx .xlsm .xlsb .xltx .xltm .pptx .pptm .ppsx .ppsm
.potx .potm`. The file keeps its name; inside it becomes what Office writes for **Datei →
Informationen → Mit Kennwort verschlüsseln** (ECMA-376 Agile Encryption: AES-256-CBC,
SHA-512, 100,000 key derivation rounds, as in Office 2013 and later). The recipient
double-clicks it and Word, Excel or PowerPoint asks for the password. Tested to open in
desktop Excel and Excel for the web; LibreOffice reads it too. Google Sheets/Docs can't
open password-protected Office files.

- **Old formats** (`.doc .xls .ppt` and their templates) can't be encrypted this way. The
  send check leaves them alone; the pane shows a hint to save them as `.docx/.xlsx/.pptx`.
- Office files that are already password-protected, or rights-managed (sensitivity labels
  with encryption), are left alone.
- Office encryption needs neither qpdf nor platform crypto (only `crypto.getRandomValues`),
  so it also runs in classic Outlook's bare send-check runtime. It is tested against Node's
  crypto and against the independent `officecrypto-tool` (dev dependency only, not shipped).

### Encrypt on send

When the user clicks **Send** (Outlook "Smart Alerts") and the email goes to **at least
one recipient outside the organization**, every attached PDF and Office file that opens
without a password is **encrypted automatically**, all with one password. Outlook then shows:

> 🔒 **Erledigt:** „Hilfeplan.pdf“ ist jetzt verschlüsselt.
> **Passwort:** `kT7m-Wq4z-Hb9p-Xn3r`
> Teilen Sie das Passwort dem Empfänger **getrennt** mit (Telefon, SMS), nicht per E-Mail.
> Zum Kopieren: **Passwort anzeigen**. Später finden Sie es in der gesendeten E-Mail unter
> **Anhang-Passwort**.
> **[Send anyway]** **[Passwort anzeigen]**

**Send anyway** (Outlook's label) sends the email with the encrypted files.
**Passwort anzeigen** goes back to the email and opens the pane with the password and a
copy button (the dialog text itself can't be selected, and a dialog button can't copy).
The pane copies the password as soon as it can: right away if it has focus, otherwise on
the first click anywhere in it. Pressing Send again then goes through without a dialog.

- Internal emails, and emails without unprotected files, go out without a dialog.
- If the email already has files this add-in encrypted, new ones get the same password.
- Files with someone else's password are left alone.
- **Safety:** if files could not be encrypted automatically (e.g. qpdf failed to load or
  Outlook refused to change attachments), the dialog asks instead ("Anhänge verschlüsseln"
  opens the pane). Unencrypted files are never sent silently. Errors *before* any file is
  looked at, or a check running longer than 45 seconds, let the email through. If only qpdf
  fails, Office files are still encrypted (they don't need it).

Every unprotected file to external recipients is encrypted, not only sensitive ones; the
add-in can't judge content. To send one unencrypted, open the pane and click
**Rückgängig**: the restored files are marked as "deliberately unencrypted" on this PC
(by fingerprint, for 24 hours), and Send leaves them alone.

"Inside the organization" means the sender's own email domain and its subdomains. If your
organization uses more than one domain, list them in `src/config.js` (`internalDomains`).

The check needs Mailbox 1.12. The "Anhänge verschlüsseln" button in the dialog needs
Mailbox 1.14. On older clients, the dialog only offers "Don't send" and "Send anyway". New
Outlook supports both.

The check is one self-contained file, `launchevent.js`, built by
`scripts/bundle-launchevent.mjs` from `config.js`, `send-check.js`, `commands.js`,
`office-crypto.js`, `password-store.js`, qpdf and its WebAssembly binary. New Outlook and Outlook on the web load it through the hidden page
`commands.html`. **Classic Outlook for Windows** loads the file directly: the manifest names it
in `<Override type="javascript">`. Without that entry, classic Outlook reports the add-in as
not installed correctly and Send hangs. Classic Outlook's event runtime has no DOM, no
relative URLs and no `localStorage`, so everything is bundled into that one file. The password
and the "Rückgängig" list reach the pane through the draft's `sessionData` (Mailbox 1.11).

### Looking up a password later

Open a sent email (e.g. in **Gesendete Elemente**) and click **Anhang-Passwort** in the
ribbon. The pane shows the password for each attached PDF and Office file and copies it if
there is only one. This works for 30 days after encrypting, and **only on the PC (and
Outlook profile) where the file was encrypted**: passwords are never stored in the mailbox
or sent anywhere. Files are matched by file fingerprint and, as a fallback, by an ID inside
the file (the PDF's document ID, or the random salt of the Office encryption).

Panes copy the password by themselves as soon as they show it. Browsers allow that only
while the pane has focus; otherwise the first click anywhere in the pane copies it.

Office.js APIs used (Mailbox requirement set 1.8): `getAttachmentsAsync`,
`getAttachmentContentAsync`, `addFileAttachmentFromBase64Async`, `removeAttachmentAsync`,
`AttachmentsChanged` event.

## Project layout

| Path | What it is |
|---|---|
| `manifest.xml` | Add-in manifest (points to `https://localhost:3000` for development) |
| `src/taskpane.html/.css/.js` | Task pane UI and Outlook logic |
| `src/pdf-crypto.js` | PDF encryption and checks via qpdf; no Office.js, tested in Node |
| `src/office-crypto.js` | Word/Excel/PowerPoint encryption (Agile, AES-256), plain JS; tested in Node |
| `src/readpane.html/.js` | Read-mode pane: passwords for files in sent emails |
| `src/commands.html/.js` | Check on send (Smart Alerts): hidden page and handler |
| `scripts/bundle-launchevent.mjs` | Bundles the send check into `dist/launchevent.js` (classic Outlook needs one file) |
| `src/send-check.js` | Decision logic for the send check (external recipients, which attachments) |
| `src/config.js` | Settings: extra internal email domains |
| `src/password-store.js` | Remembers passwords locally (30 days) by file fingerprint |
| `scripts/build.mjs` | Assembles the deployable static site in `dist/` |
| `scripts/serve.mjs` | HTTPS dev server for `dist/` on port 3000 |
| `scripts/manifest-for.mjs` | Writes `manifest.prod.xml` for your production URL |
| `test/` | Node tests: encryption modules, send check, bundled classic-Outlook runtime |

## Try it on your PC (development)

Requires Node.js 20+.

```powershell
npm install
```

```powershell
npm test
```

Outlook only loads add-ins over trusted HTTPS, so `localhost` needs a certificate that
Windows trusts. The dev server reads it from `%USERPROFILE%\.office-addin-dev-certs`
and never creates or installs one itself.

If that folder is empty, `npm run certs` creates and installs one. **If your Windows user
path contains umlauts or other non-ASCII characters**, that installer step fails, and the
tool may regenerate (overwrite) existing certificates. In that case, trust the CA by hand
(Windows asks you to confirm):

```powershell
Import-Certificate -FilePath "$env:USERPROFILE\.office-addin-dev-certs\ca.crt" -CertStoreLocation Cert:\CurrentUser\Root
```

```powershell
npm start
```

Then sideload the add-in into new Outlook:

1. In new Outlook, open **Apps → Add-ins** (or open https://aka.ms/olksideload in a browser
   signed in with the same account).
2. Go to **My add-ins → Custom add-ins → Add a custom add-in → Add from file…**
3. Pick `manifest.xml`.
4. Write a new email, attach a PDF or Excel file, and click **Anhänge verschlüsseln** in the ribbon
   (it may sit under the "…" / Apps button).

If "Custom add-ins" is missing, your Exchange admin has disabled user sideloading
(the "My Custom Apps" role). Use admin deployment instead (see below).

**Classic Outlook for Windows:** **Home → Get Add-ins** (or **File → Manage Add-ins**) →
**My add-ins → Custom add-ins → Add from file…**. If an older version of the manifest was
installed before, remove it first. If classic Outlook still shows the old behaviour, close
Outlook and empty `%LOCALAPPDATA%\Microsoft\Office\16.0\Wef\`, its add-in cache.

## Deploy for the organization (GitHub Pages)

The add-in is a static site. `.github/workflows/pages.yml` runs on every push to `main`:
install → **tests** → build → production manifest → publish to GitHub Pages. The published
site contains the production manifest at `<site>/manifest.xml`, with every URL pointing to
the Pages address (e.g. `https://<account>.github.io/<repo>/`).

What's public: the add-in's code and the site. No secrets are in it, and no attachments or
passwords ever reach the server; encryption happens in Outlook on each PC. Free GitHub
plans need a public repository for Pages.

### One-time setup

1. Create a GitHub repository and push this project to `main`.
2. Repository **Settings → Pages → Build and deployment → Source: GitHub Actions**.
3. Wait for the workflow (tab **Actions**) to finish. The site address is shown there.
4. Check the production manifest with Microsoft's validator (sends it to a Microsoft
   service). Outlook rejects invalid manifests with only "taking longer than expected":

   ```powershell
   npx --yes office-addin-manifest validate https://<account>.github.io/<repo>/manifest.xml
   ```

### Updates

Push to `main`. Changes to the pages and scripts go live within about 10 minutes (GitHub
caches files); users get them the next time Outlook loads the add-in. Only changes to
`manifest.xml` (buttons, permissions, events) need a new upload in the admin center;
then raise `<Version>`.

The footer of both panes shows the version from `<Version>` plus the commit it was built
from, e.g. `Version 1.4.0.1 (2e90763)`, so you can see which build a user has loaded.

## Rollout plan

**Before the pilot**

- If you sideloaded the development version (`localhost`), remove it from your own Outlook
  first: both share the same add-in ID.
- Optional: list additional internal email domains in `src/config.js`.

**1. Pilot (3–5 people, 1–2 weeks)**

1. **Microsoft 365 admin center → Settings → Integrated apps → Upload custom apps**
   → *Office Add-in* → *Provide link to manifest file* → `https://<account>.github.io/<repo>/manifest.xml`.
2. Assign it to the pilot users (or a pilot group). It can take **up to 24 hours** to
   appear in their Outlook; restarting Outlook helps.
3. Pilot checklist, per person:
   - Internal email with PDF → goes out without a dialog.
   - External email with PDF → dialog with password → **Passwort anzeigen** →
     **Passwort kopieren & senden** → the recipient can open the PDF with it.
   - **Send anyway** in the dialog → email goes out, PDF encrypted.
   - External email with PDF **and** Excel/Word file → one password for both; the recipient
     opens the Office file in Word/Excel with it (also try Excel for the web and a phone).
   - Sent email → **Anhang-Passwort** shows the same password.
   - A large PDF and a large Excel file (typical maximum in your work, e.g. 10–20 MB).
   - A PDF or Excel file that already has a password → left alone.
   - An old `.xls`/`.doc` → goes out unchanged (the pane shows a hint).
   - **Rückgängig** in the pane → the files go out unencrypted.
4. Collect problems; fix; push (no new admin upload needed unless the manifest changed).

**2. Everyone**

1. Admin center → the add-in → **Edit users** → *Entire organization* (or the staff group).
2. Short info to staff: what happens on Send, that the password goes by phone or SMS, and
   where to find it later (**Anhang-Passwort** in the sent email). Recipients without Office
   (e.g. Google Sheets only) can't open encrypted Office files: send them a PDF instead.

**Roll back**: admin center → the add-in → *Remove* (or unassign users). Encrypted files that
were already sent stay encrypted; their passwords stay findable on the sending PC for 30 days.

## Known limits

- **Passwords are stored only on the PC (and Outlook profile) that encrypted the file**, for
  30 days. On another PC, or after 30 days, **Anhang-Passwort** can't show them.
- **Copying needs a click in the pane.** Outlook's send dialog can't copy, and Outlook
  refuses clipboard access and add-in windows during sending.
- Every unprotected file to external recipients is encrypted by default, not only sensitive
  ones (the add-in can't judge content). To send one unencrypted on purpose: in the send
  dialog **Passwort anzeigen** → **Unverschlüsselt senden** in the pane (puts the originals
  back, exempts them for 24 hours on this PC, and sends). **Send anyway** in the dialog always
  sends the encrypted version, so a reflex click never sends sensitive data unprotected.
- **Large attachments** are not tested yet. Everything is held in memory as base64; test
  with your typical file sizes in the pilot.
- PDFs: the owner password (needed to change permissions) is random and discarded. Anyone
  with the user password can open, print and copy the document.
- **Office files** need Word/Excel/PowerPoint (desktop, web or mobile) or LibreOffice to
  open. Google Docs/Sheets can't open them. Old formats (`.doc .xls .ppt`) are not encrypted.
- Office encryption runs in plain JavaScript: about 0.2 s for the password step plus roughly
  0.02 s per MB on a typical PC (measured in Node; Outlook's runtimes may be slower).
- Only regular file attachments are handled, not OneDrive/cloud links.
- **Classic Outlook for Windows** needs version 2403 (build 17425) or later for the send
  check: older builds run only ES2016 there and time out on `async`/`await`. The pane works
  in all versions.
- **Classic Outlook encrypts in the pane, not on send.** Its send-check runtime has no
  `crypto` (so no passwords can be made) and doesn't finish loading qpdf. There, Send shows
  the dialog right away; **Anhänge verschlüsseln** opens the pane, which encrypts, and the next
  Send goes through. The pane tells the send check which files it encrypted or put back
  (quick checksums in the draft's `sessionData`), since the send check can't verify an
  encrypted PDF without qpdf. Where qpdf loads but slowly, the send check waits at most
  15 seconds for it (`qpdfLoadTimeoutMs` in `src/config.js`). Nothing is sent unencrypted
  without the user choosing to.
- **Classic Outlook, "Send anyway" right away:** the send check there can't write the
  PC's password store, so the password is only in the dialog. **Anhang-Passwort** finds it later
  only if the pane was opened before sending (e.g. via **Passwort anzeigen**), which stores it.
- The send check is skipped (email goes out unchanged) if it runs into an error before
  looking at the attachments, or takes longer than 45 seconds. Once it has found an
  unprotected file, it never sends it silently.

## Licenses

See [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md). qpdf is Apache 2.0, and its
WebAssembly build is ISC. Both allow internal use and redistribution with the notices.
The Office encryption is this project's own code, written from Microsoft's published
specification [MS-OFFCRYPTO]; `officecrypto-tool` and `cfb` are used only in tests.
