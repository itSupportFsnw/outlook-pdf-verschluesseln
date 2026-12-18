// Builds launchevent.js: the on-send check as ONE plain script with everything inside
// (settings, decision logic, qpdf and its WebAssembly binary, Office encryption, password
// store, handler).
//
// Why one file: classic Outlook for Windows runs the on-send check in a JavaScript-only
// runtime. It loads exactly the file named in the manifest's <Override type="javascript">,
// and that runtime has no DOM (no <script> tags), no `location` (no relative URLs), no
// `import`, and no localStorage. New Outlook and Outlook on the web load the same file
// through commands.html, so both run the same code.
//
// The ES modules only use `export function`, which is stripped here, and qpdf.js is a
// CommonJS/UMD file that gets a local `module` object.
//
// Language level: Microsoft documents that this runtime supports ECMAScript 2016 only. A
// newer construct anywhere in the file (class fields in qpdf.js, `?.`, object spread) makes
// the WHOLE script fail to load: the handler is never registered and Outlook waits until it
// gives up ("... dauert länger als erwartet"). So the finished file is lowered to ES2016
// with esbuild (syntax only), and PRELUDE adds the few newer library functions we use.
import { readFileSync } from "node:fs";
import { transformSync } from "esbuild";

export const TARGET = "es2016";

const QPDF = "node_modules/@neslinesli93/qpdf-wasm/dist";
const read = (path) => readFileSync(new URL(`../${path}`, import.meta.url), "utf8");

/** ES module source -> function body that returns the exported functions. */
function moduleBody(path) {
  const src = read(path);
  if (/^\s*import\s/m.test(src)) throw new Error(`${path}: imports are not supported by the bundler`);
  const names = [];
  const body = src.replace(/^export\s+((?:async\s+)?function\s+(\w+))/gm, (_, decl, name) => {
    names.push(name);
    return decl;
  });
  if (/^\s*export\s/m.test(body)) throw new Error(`${path}: only "export function" is supported by the bundler`);
  return `${body}\nreturn { ${names.join(", ")} };`;
}

/**
 * qpdf.js (Emscripten) only knows how to fetch its .wasm in a browser, a worker or Node.
 * The JavaScript-only runtime is none of these, so teach it to take the bytes from
 * `wasmBinary` (the usual Emscripten option, left out of this build).
 */
function patchedQpdf() {
  const src = read(`${QPDF}/qpdf.js`);
  const hook = "async function Da(a){try{";
  if (src.split(hook).length !== 2) {
    throw new Error("qpdf.js changed: update the wasmBinary patch in scripts/bundle-launchevent.mjs");
  }
  return src.replace(hook, "async function Da(a){if(f.wasmBinary)return f.wasmBinary;try{");
}

// Small stand-ins for browser globals and post-ES2016 library functions the JavaScript-only
// runtime may lack. Plain ES5: this must run before anything else, in any engine.
const PRELUDE = `(function (g) {
  if (typeof g.globalThis === "undefined") g.globalThis = g;
  if (typeof g.self === "undefined") g.self = g;
})(typeof globalThis !== "undefined" ? globalThis : Function("return this")());
(function () {
  function define(proto, name, fn) {
    if (typeof proto[name] !== "function") Object.defineProperty(proto, name, { value: fn, configurable: true, writable: true });
  }
  define(Array.prototype, "flat", function () {
    return Array.prototype.concat.apply([], this);
  });
  if (typeof Promise === "function") {
    define(Promise.prototype, "finally", function (fn) {
      return this.then(
        function (v) { return Promise.resolve(fn()).then(function () { return v; }); },
        function (e) { return Promise.resolve(fn()).then(function () { throw e; }); }
      );
    });
  }
  define(Object, "entries", function (o) {
    return Object.keys(o).map(function (k) { return [k, o[k]]; });
  });
  define(String.prototype, "padStart", function (len, fill) {
    var s = String(this), pad = "";
    fill = fill === undefined ? " " : String(fill);
    if (s.length >= len || !fill) return s;
    while (pad.length < len - s.length) pad += fill;
    return pad.slice(0, len - s.length) + s;
  });
  // Returns an array (iterable and spreadable) instead of an iterator; enough for our use.
  define(String.prototype, "matchAll", function (re) {
    var r = new RegExp(re.source, re.flags.indexOf("g") < 0 ? re.flags + "g" : re.flags), m, out = [];
    while ((m = r.exec(this)) !== null) {
      out.push(m);
      if (m[0] === "") r.lastIndex++;
    }
    return out;
  });
})();
(function () {
  var A = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
  if (typeof globalThis.atob !== "function") {
    globalThis.atob = function (s) {
      s = String(s).replace(/[^A-Za-z0-9+/]/g, "");
      var out = [], buf = 0, bits = 0;
      for (var i = 0; i < s.length; i++) {
        buf = (buf << 6) | A.indexOf(s[i]); bits += 6;
        if (bits >= 8) { bits -= 8; out.push(String.fromCharCode((buf >> bits) & 255)); }
      }
      return out.join("");
    };
  }
  if (typeof globalThis.btoa !== "function") {
    globalThis.btoa = function (s) {
      var out = [];
      for (var i = 0; i < s.length; i += 3) {
        var a = s.charCodeAt(i), b = s.charCodeAt(i + 1), c = s.charCodeAt(i + 2);
        var n = (a << 16) | ((b || 0) << 8) | (c || 0);
        out.push(A[(n >> 18) & 63] + A[(n >> 12) & 63] + (i + 1 < s.length ? A[(n >> 6) & 63] : "=") + (i + 2 < s.length ? A[n & 63] : "="));
      }
      return out.join("");
    };
  }
})();
`;

export function bundleLaunchEvent() {
  const wasm = readFileSync(new URL(`../${QPDF}/qpdf.wasm`, import.meta.url)).toString("base64");
  const source = [
    "// Generated by scripts/bundle-launchevent.mjs. Do not edit; edit the files in src/.",
    PRELUDE,
    "// ---- src/config.js ----",
    read("src/config.js"),
    "// ---- src/send-check.js ----",
    read("src/send-check.js"),
    "// ---- pdf-crypto + office-crypto + password-store, then qpdf (Apache 2.0, see vendor/THIRD-PARTY-NOTICES.md) ----",
    `(function () {
  var PdfCrypto = (function () {\n${moduleBody("src/pdf-crypto.js")}\n})();
  var OfficeCrypto = (function () {\n${moduleBody("src/office-crypto.js")}\n})();
  var PdfStore = (function () {\n${moduleBody("src/password-store.js")}\n})();

  /** Everything that needs no qpdf: Office files, passwords, the password store. */
  self.AttachmentTools = {
    generatePassword: function () { return PdfCrypto.generatePassword(); },
    fingerprint: function (bytes) { return PdfStore.fingerprint(bytes); },
    quickId: function (bytes) { return PdfStore.quickId(bytes); },
    recall: function (bytes) { return PdfStore.recallPassword(bytes); },
    remember: function (bytes, pw) { return PdfStore.rememberPassword(bytes, pw); },
    leftUnencrypted: function (bytes) { return PdfStore.isLeftUnencrypted(bytes); },
    office: {
      protectionOf: function (bytes) { return OfficeCrypto.officeProtectionOf(bytes); },
      encrypt: function (bytes, pw) { return OfficeCrypto.encryptOffice(bytes, pw); },
    },
  };

  var module = { exports: {} };
  var exports = module.exports;
  ${patchedQpdf()}
  var createQpdf = module.exports;
  var WASM_BASE64 = "${wasm}";

  function wasmBytes() {
    var bin = atob(WASM_BASE64);
    var bytes = new Uint8Array(bin.length);
    for (var i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    return bytes;
  }

  /** Loads qpdf from the embedded binary; no network, no DOM. Used by commands.js for PDFs. */
  self.PdfToolsFactory = async function () {
    var qpdf = await PdfCrypto.loadQpdf(createQpdf, {
      wasmBinary: wasmBytes(),
      // A data: URL makes Emscripten skip streaming compilation (which needs a real URL).
      locateFile: function () { return "data:application/octet-stream;base64,"; },
    });
    return {
      protectionOf: function (bytes) { return PdfCrypto.protectionOf(qpdf, bytes); },
      encrypt: function (bytes, pw) { return PdfCrypto.encryptPdf(qpdf, bytes, pw, PdfCrypto.generatePassword(6, 6)); },
    };
  };
})();`,
    "// ---- src/commands.js ----",
    read("src/commands.js"),
  ].join("\n");
  // Syntax only; library functions newer than ES2016 come from PRELUDE.
  return transformSync(source, { target: TARGET, charset: "utf8", legalComments: "inline" }).code;
}
