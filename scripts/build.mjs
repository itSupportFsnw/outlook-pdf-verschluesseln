// Assembles the deployable static site in dist/: the task pane files plus qpdf-wasm.
// Upload the contents of dist/ to any HTTPS web server (IIS, Azure Static Web Apps, ...).
import { cpSync, rmSync, mkdirSync, copyFileSync, writeFileSync, readFileSync, readdirSync } from "node:fs";
import { execSync } from "node:child_process";
import { bundleLaunchEvent } from "./bundle-launchevent.mjs";

const QPDF = "node_modules/@neslinesli93/qpdf-wasm/dist";

rmSync("dist", { recursive: true, force: true });
cpSync("src", "dist", { recursive: true });
mkdirSync("dist/vendor", { recursive: true });
copyFileSync(`${QPDF}/qpdf.js`, "dist/vendor/qpdf.js");
copyFileSync(`${QPDF}/qpdf.wasm`, "dist/vendor/qpdf.wasm");
copyFileSync("THIRD-PARTY-NOTICES.md", "dist/vendor/THIRD-PARTY-NOTICES.md");
// The on-send check as one self-contained file (classic Outlook needs that, see the script).
writeFileSync("dist/launchevent.js", bundleLaunchEvent());

// Version stamp shown in every pane's footer. Source of truth: <Version> in manifest.xml
// (what Outlook shows and compares); the commit tells builds of the same version apart.
const version = readFileSync("manifest.xml", "utf8").match(/<Version>(\d+\.\d+\.\d+)(?:\.\d+)?<\/Version>/)[1];
let commit = "";
try { commit = execSync("git rev-parse --short HEAD", { stdio: ["ignore", "pipe", "ignore"] }).toString().trim(); } catch {}
const stamp = commit ? `${version} (${commit})` : version;
for (const f of readdirSync("dist").filter((f) => f.endsWith(".html"))) {
  const html = readFileSync(`dist/${f}`, "utf8");
  writeFileSync(`dist/${f}`, html.replaceAll("__VERSION__", stamp));
}

console.log(`Built dist/ (version ${stamp})`);
