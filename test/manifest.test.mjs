import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

const xml = readFileSync("manifest.xml", "utf8");

test("manifest comments contain no '--' (invalid XML, Outlook rejects the file silently)", () => {
  for (const [, body] of xml.matchAll(/<!--([\s\S]*?)-->/g)) {
    assert.ok(!body.includes("--") && !body.endsWith("-"), `bad comment: ${body.trim().slice(0, 60)}`);
  }
});

test("manifest has no empty <AppDomains/> (schema requires at least one <AppDomain>)", () => {
  assert.doesNotMatch(xml, /<AppDomains\s*\/>|<AppDomains>\s*<\/AppDomains>/);
});

test("manifest has a GUID id and only https URLs", () => {
  assert.match(xml, /<Id>[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}<\/Id>/);
  const urls = [...xml.matchAll(/DefaultValue="(\w+:\/\/[^"]+)"/g)].map((m) => m[1]);
  assert.ok(urls.length > 5);
  for (const u of urls) assert.match(u, /^https:\/\//, u);
});

test("manifest <Version> is stamped into every pane (scripts/build.mjs)", () => {
  assert.match(xml, /<Version>\d+\.\d+\.\d+(\.\d+)?<\/Version>/);
  for (const f of ["src/taskpane.html", "src/readpane.html"]) {
    assert.match(readFileSync(f, "utf8"), /__VERSION__/, `${f} has no version footer`);
  }
});
