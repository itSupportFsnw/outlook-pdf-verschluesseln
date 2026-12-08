// Writes manifest.prod.xml with every https://localhost:3000 URL replaced by your host.
// Usage: npm run manifest -- https://pdf-addin.example.org
import { readFileSync, writeFileSync } from "node:fs";

const base = (process.argv[2] || "").replace(/\/+$/, "");
if (!/^https:\/\/[^/]+(\/.*)?$/.test(base)) {
  console.error("Usage: npm run manifest -- https://your-host[/path]   (must be https)");
  process.exit(1);
}
const xml = readFileSync("manifest.xml", "utf8").replaceAll("https://localhost:3000", base);
writeFileSync("manifest.prod.xml", xml);
console.log(`Wrote manifest.prod.xml for ${base}`);
