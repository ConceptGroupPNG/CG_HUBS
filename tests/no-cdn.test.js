// jsDelivr's bot check blocked our connection on 28 Dec 2026, so no page may
// load anything from it or another public CDN, and every library copy a page
// points at must exist.
"use strict";
const test = require("node:test");
const assert = require("node:assert");
const fs = require("node:fs");
const path = require("node:path");

const ROOT = path.join(__dirname, "..");
const APPS = ["", "training", "psp", "csa", "sla", "time", "mobile", "attendance", "control"];

for (const app of APPS) {
  const page = path.join(app, "index.html");
  test(page + " uses no CDN address and its local libraries exist", () => {
    const html = fs.readFileSync(path.join(ROOT, page), "utf8");
    for (const cdn of ["cdn.jsdelivr.net", "cdnjs.cloudflare.com", "unpkg.com"])
      assert.ok(!html.includes(cdn), "still loads something from " + cdn);
    for (const [, ref] of html.matchAll(/["']((?:\.\.\/)?shared\/lib\/[^"'`$]+)["']/g))
      assert.ok(fs.existsSync(path.join(ROOT, app, ref)), "missing file: " + ref);
  });
}

test("CSA's PDF reader files exist for the version the page asks for", () => {
  const html = fs.readFileSync(path.join(ROOT, "csa/index.html"), "utf8");
  const v = html.match(/PDFJS_VERSION = "([^"]+)"/)[1];
  for (const f of ["pdf.min.mjs", "pdf.worker.min.mjs"])
    assert.ok(fs.existsSync(path.join(ROOT, "shared/lib/pdfjs-" + v, f)), f + " is missing");
});

test("the icon font sits where its stylesheet looks for it", () => {
  assert.ok(fs.existsSync(path.join(ROOT, "shared/lib/tabler-icons-2.44.0/fonts/tabler-icons.woff2")));
});
