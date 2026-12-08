// Development server: serves dist/ at https://localhost:3000 with a trusted
// localhost certificate from office-addin-dev-certs.
import https from "node:https";
import { readFile } from "node:fs/promises";
import { extname, join, normalize } from "node:path";
import { existsSync, readFileSync } from "node:fs";
import { homedir } from "node:os";

const PORT = 3000;
const ROOT = "dist";
const TYPES = {
  ".html": "text/html; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
  ".mjs": "text/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".wasm": "application/wasm",
  ".png": "image/png",
  ".md": "text/plain; charset=utf-8",
  ".xml": "application/xml",
};

// Read the existing dev certificate directly. We deliberately do NOT call
// office-addin-dev-certs' getHttpsServerOptions(): when its PowerShell check fails
// (e.g. a user path with umlauts), it silently regenerates and overwrites the certificates.
const CERT_DIR = join(homedir(), ".office-addin-dev-certs");
const files = { key: "localhost.key", cert: "localhost.crt", ca: "ca.crt" };
const missing = Object.values(files).filter((f) => !existsSync(join(CERT_DIR, f)));
if (missing.length) {
  console.error(`Missing dev certificate files in ${CERT_DIR}: ${missing.join(", ")}`);
  console.error("Create and trust them first, see README.md (\"Try it on your PC\").");
  process.exit(1);
}
const options = Object.fromEntries(
  Object.entries(files).map(([k, f]) => [k, readFileSync(join(CERT_DIR, f))])
);

https
  .createServer(options, async (req, res) => {
    const urlPath = decodeURIComponent(new URL(req.url, "https://localhost").pathname);
    res.on("finish", () =>
      console.log(`${new Date().toLocaleTimeString()} ${res.statusCode} ${req.method} ${urlPath}`)
    );
    const rel = normalize(urlPath === "/" ? "/taskpane.html" : urlPath).replace(/^([/\\])+/, "");
    // Diagnostics from the send check (commands.js), development only.
    if (req.method === "POST" && urlPath === "/log") {
      let body = "";
      req.on("data", (c) => (body += c).length > 2000 && req.destroy());
      req.on("end", () => {
        console.log(`  [send check] ${body}`);
        res.writeHead(204).end();
      });
      return;
    }
    if (rel.startsWith("..")) {
      res.writeHead(403).end();
      return;
    }
    try {
      const body = await readFile(join(ROOT, rel));
      res.writeHead(200, {
        "Content-Type": TYPES[extname(rel)] || "application/octet-stream",
        "Cache-Control": "no-store",
      });
      res.end(body);
    } catch {
      res.writeHead(404).end("Not found");
    }
  })
  .listen(PORT, () => console.log(`Add-in served at https://localhost:${PORT}/taskpane.html`));
