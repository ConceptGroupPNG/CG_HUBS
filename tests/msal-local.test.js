// Every page must load Microsoft's sign-in library (MSAL) from this repository.
// On 28 Dec 2026 jsDelivr's bot check blocked the CDN copy and sign-in failed.
"use strict";
const test = require("node:test");
const assert = require("node:assert");
const fs = require("node:fs");
const path = require("node:path");
const crypto = require("node:crypto");

const ROOT = path.join(__dirname, "..");
const FILE = "msal-browser-3.28.1.min.js";
const SHA256 = "81fc17a81c9c822131db9bf3a3cb64ff35a5096b8e6b059ef18b2439ceaf058f";
const APPS = ["training", "psp", "csa", "sla", "time", "mobile", "attendance", "control"];
const read = (f) => fs.readFileSync(path.join(ROOT, f), "utf8");

for (const app of ["", ...APPS]) {
  const page = app ? app + "/index.html" : "index.html";
  test(page + " loads the local MSAL before cg-core.js", () => {
    const html = read(page);
    const shared = app ? "../shared/" : "shared/";
    const msal = html.indexOf('<script src="' + shared + FILE + '"></script>');
    const core = html.indexOf('<script src="' + shared + 'cg-core.js"></script>');
    assert.ok(msal >= 0, "local MSAL script tag is missing");
    assert.ok(core > msal, "MSAL must come before cg-core.js");
    assert.ok(!/https?:[^"'\s]*msal-browser/.test(html), "MSAL is still loaded from a CDN");
  });
}

test("the local MSAL file is Microsoft's published 3.28.1 and works", () => {
  const code = fs.readFileSync(path.join(ROOT, "shared", FILE));
  assert.equal(crypto.createHash("sha256").update(code).digest("hex"), SHA256);
  const msal = require(path.join(ROOT, "shared", FILE));
  assert.equal(msal.version, "3.28.1");
  assert.equal(typeof msal.PublicClientApplication, "function");
});

test("both phone apps save the local MSAL for offline start-up", () => {
  for (const app of ["mobile", "attendance"]) assert.ok(read(app + "/sw.js").includes('"../shared/' + FILE + '"'));
});
