// PDF encryption with qpdf (compiled to WebAssembly). No Office.js here, so this
// module runs unchanged in the add-in and in Node tests.

/**
 * Encrypts a PDF with AES-256 (PDF 2.0 / qpdf "--bits=256").
 * @param {object} qpdf        An initialised qpdf-wasm module instance.
 * @param {Uint8Array} input   The original PDF bytes.
 * @param {string} userPassword  Password the recipient needs to open the file.
 * @param {string} ownerPassword Password for changing permissions (kept secret).
 * @returns {Uint8Array} The encrypted PDF bytes.
 */
export function encryptPdf(qpdf, input, userPassword, ownerPassword) {
  if (!userPassword) throw new Error("Kein Passwort angegeben.");
  const id = Math.random().toString(36).slice(2);
  const inPath = `/in-${id}.pdf`;
  const outPath = `/out-${id}.pdf`;
  qpdf.FS.writeFile(inPath, input);
  try {
    const rc = runQpdf(qpdf, [
      "--encrypt",
      `--user-password=${userPassword}`,
      `--owner-password=${ownerPassword}`,
      "--bits=256",
      "--",
      inPath,
      outPath,
    ]);
    // qpdf: 0 = ok, 3 = ok with warnings, 2 = error
    if (rc.code !== 0 && rc.code !== 3) {
      const msg = rc.errors.join(" ").replace(/\/in-\w+\.pdf:\s*/g, "");
      if (/password/i.test(msg)) {
        throw new Error("Die Datei ist bereits passwortgeschützt.");
      }
      throw new Error(msg || `qpdf-Fehler (Code ${rc.code})`);
    }
    return qpdf.FS.readFile(outPath);
  } finally {
    safeUnlink(qpdf, inPath);
    safeUnlink(qpdf, outPath);
  }
}

/**
 * How a PDF is protected:
 *  - "password": a password is needed to open it (really protected)
 *  - "open":     encrypted, but opens without a password (only permission flags such as
 *                "no editing"; anyone can read it, so it counts as unprotected)
 *  - "none":     not encrypted
 * Uses `qpdf --requires-password`: 0 = needs password, 3 = encrypted without one,
 * 2 = not encrypted. This qpdf-wasm build reports a file that needs a password as
 * exit 2 with "invalid password", so that error also means "password".
 */
export function protectionOf(qpdf, input) {
  const path = `/chk-${Math.random().toString(36).slice(2)}.pdf`;
  qpdf.FS.writeFile(path, input);
  try {
    const { code, errors } = runQpdf(qpdf, ["--requires-password", path]);
    if (code === 0 || errors.some((e) => /invalid password/i.test(e))) return "password";
    if (code === 3) return "open";
    return "none";
  } finally {
    safeUnlink(qpdf, path);
  }
}

/** Removes the encryption using the known password. Throws if the password is wrong. */
export function decryptPdf(qpdf, input, password) {
  const id = Math.random().toString(36).slice(2);
  const inPath = `/dec-in-${id}.pdf`;
  const outPath = `/dec-out-${id}.pdf`;
  qpdf.FS.writeFile(inPath, input);
  try {
    const { code } = runQpdf(qpdf, ["--decrypt", `--password=${password}`, "--", inPath, outPath]);
    if (code !== 0 && code !== 3) throw new Error("Falsches Passwort.");
    return qpdf.FS.readFile(outPath);
  } finally {
    safeUnlink(qpdf, inPath);
    safeUnlink(qpdf, outPath);
  }
}

/** True if opening the PDF needs a password. */
export function needsPassword(qpdf, input) {
  return protectionOf(qpdf, input) === "password";
}

/** True if the bytes look like a PDF (header within the first 1 KB, as readers allow). */
export function looksLikePdf(bytes) {
  const head = new TextDecoder("latin1").decode(bytes.subarray(0, 1024));
  return head.includes("%PDF-");
}

/**
 * Generates a readable random password such as "kT7m-Wq4z-Hb9p-Xn3r".
 * Leaves out characters that are easy to confuse (0/O, 1/l/I).
 */
export function generatePassword(groups = 4, groupLength = 4) {
  const alphabet = "abcdefghijkmnopqrstuvwxyzABCDEFGHJKLMNPQRSTUVWXYZ23456789";
  const parts = [];
  for (let g = 0; g < groups; g++) {
    let part = "";
    const rnd = new Uint32Array(groupLength);
    crypto.getRandomValues(rnd);
    for (const r of rnd) part += alphabet[r % alphabet.length];
    parts.push(part);
  }
  return parts.join("-");
}

/**
 * Initialises qpdf-wasm. `createModule` is the package's factory (the global `Module`
 * in the browser, the default export in Node). Error output is captured per call.
 */
export async function loadQpdf(createModule, options = {}) {
  const sink = { errors: null };
  // This qpdf-wasm build ignores the print/printErr options and binds console.log /
  // console.error once, while the module factory runs. Swap in forwarders for that moment.
  const { log, error } = console;
  console.log = () => {};
  console.error = (...a) => (sink.errors ? sink.errors.push(a.join(" ")) : error(...a));
  let pending;
  try {
    pending = createModule({ noInitialRun: true, ...options });
  } finally {
    console.log = log;
    console.error = error;
  }
  const qpdf = await pending;
  qpdf.__sink = sink;
  return qpdf;
}

function runQpdf(qpdf, args) {
  const errors = [];
  if (qpdf.__sink) qpdf.__sink.errors = errors;
  let code;
  try {
    code = qpdf.callMain(args);
  } catch (e) {
    code = typeof e?.status === "number" ? e.status : 2;
    if (typeof e?.status !== "number") errors.push(String(e?.message || e));
  } finally {
    if (qpdf.__sink) qpdf.__sink.errors = null;
  }
  return { code, errors };
}

function safeUnlink(qpdf, path) {
  try {
    qpdf.FS.unlink(path);
  } catch {
    /* not there */
  }
}
