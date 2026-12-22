// Tests for time/paygroup-access.js. Made-up people only.
const { test } = require("node:test");
const assert = require("node:assert/strict");
const P = require("../time/paygroup-access.js");

test("group name and wanted members", () => {
  assert.equal(P.groupName("drw"), "CG Time DRW Payroll");
  assert.deepEqual(P.wanted({ PayMaster: "Ana@Example.com", PayrollOfficers: "ben@example.com; ana@example.com", Approvers: "cal@example.com,  not-an-email" }),
    ["ana@example.com", "ben@example.com", "cal@example.com"]);
  assert.deepEqual(P.wanted({}), []);
});

test("diff adds the missing and removes the extra, leaving non-people alone", () => {
  const members = [
    { LoginName: "i:0#.f|membership|ana@example.com" },
    { LoginName: "i:0#.f|membership|old@example.com" },
    { LoginName: "c:0o.c|federateddirectoryclaimprovider|1234" },
  ];
  const d = P.diff(members, ["ana@example.com", "ben@example.com"]);
  assert.deepEqual(d.add, ["ben@example.com"]);
  assert.deepEqual(d.remove, [{ email: "old@example.com", loginName: "i:0#.f|membership|old@example.com" }]);
  assert.deepEqual(P.diff(members.slice(0, 1), ["ana@example.com"]), { add: [], remove: [] });
  assert.equal(P.loginOf("Ben@Example.com"), "i:0#.f|membership|ben@example.com");
});

test("who prepared the timesheets", () => {
  const recs = [
    { createdBy: { user: { email: "ana@example.com" } }, lastModifiedBy: { user: { email: "ana@example.com" } } },
    { createdBy: { user: { email: "ben@example.com" } }, lastModifiedBy: { user: { email: "Ana@example.com" } } },
    { createdBy: { user: { email: "ben@example.com" } } },
  ];
  assert.equal(P.preparedBy(recs, "ana@example.com"), 2);
  assert.equal(P.preparedBy(recs, "cal@example.com"), 0);
  assert.equal(P.isPreparer({ PayMaster: "ana@example.com", PayrollOfficers: "ben@example.com" }, "BEN@example.com"), true);
  assert.equal(P.isPreparer({ PayMaster: "ana@example.com" }, "cal@example.com"), false);
});
