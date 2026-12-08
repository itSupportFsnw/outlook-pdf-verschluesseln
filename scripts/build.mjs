// Assembles the deployable static site in dist/: the task pane files plus qpdf-wasm.
// Upload the contents of dist/ to any HTTPS web server (IIS, Azure Static Web Apps, ...).
import { cpSync, rmSync, mkdirSync, copyFileSync } from "node:fs";

const QPDF = "node_modules/@neslinesli93/qpdf-wasm/dist";

rmSync("dist", { recursive: true, force: true });
cpSync("src", "dist", { recursive: true });
mkdirSync("dist/vendor", { recursive: true });
copyFileSync(`${QPDF}/qpdf.js`, "dist/vendor/qpdf.js");
copyFileSync(`${QPDF}/qpdf.wasm`, "dist/vendor/qpdf.wasm");
copyFileSync("THIRD-PARTY-NOTICES.md", "dist/vendor/THIRD-PARTY-NOTICES.md");
console.log("Built dist/");
