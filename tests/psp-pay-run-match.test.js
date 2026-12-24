// Tests for PSP HUB pay run matching (psp/pay-run-match.js) - made-up records only (this repo is public).
const { test } = require("node:test");
const assert = require("node:assert/strict");
const { samePayRun, findBilling, billingToDelete } = require("../psp/pay-run-match.js");

const step = (ppe, extra = {}) => ({ PSPClient: "Client A", PayGroup: "PG1", PayNo: 1, PayEndDate: ppe, ...extra });
const bill = (id, ppe, extra = {}) => ({ id, PSPClient: "Client A", "Pay_x0020_Group": "PG1", PayNo: 1, PayEnddate: ppe, ...extra });

test("Pay 1 of 2027 does not match Pay 1 of 2026", () => {
  assert.equal(samePayRun(step("2027-01-08T00:00:00Z"), step("2026-01-09T00:00:00Z")), false);
  const found = findBilling(step("2027-01-08T00:00:00Z"),
    [bill("old", "2026-01-09T00:00:00Z", { Process: true }), bill("new", "2027-01-08T00:00:00Z")]);
  assert.equal(found.id, "new");
});
test("no billing record this year finds nothing, not last year's", () => {
  assert.equal(findBilling(step("2027-01-08T00:00:00Z"), [bill("old", "2026-01-09T00:00:00Z")]), null);
});
test("a main run is chosen ahead of its Exception Pay", () => {
  const found = findBilling(step("2027-01-08T00:00:00Z"),
    [bill("exception", "2027-01-09T00:00:00Z"), bill("main", "2027-01-08T00:00:00Z")]);
  assert.equal(found.id, "main");
});
test("a corrected date or a time zone shift still matches", () => {
  assert.equal(samePayRun(step("2027-01-08T00:00:00Z"), bill("b", "2027-01-06T14:00:00Z")), true);
});
test("Pay No matches as number or text; other clients and groups do not match", () => {
  const s = step("2027-01-08T00:00:00Z");
  assert.equal(samePayRun(s, bill("b", "2027-01-08T00:00:00Z", { PayNo: "1" })), true);
  assert.equal(samePayRun(s, step("2027-01-08T00:00:00Z", { PSPClient: "Client B" })), false);
  assert.equal(samePayRun(s, step("2027-01-08T00:00:00Z", { PayGroup: "PG2" })), false);
});
test("a record with no date matches only itself", () => {
  const s = step(null);
  assert.equal(samePayRun(s, s), true);
  assert.equal(samePayRun(s, step("2027-01-08T00:00:00Z")), false);
});
test("deleting 2027 activities never takes 2026, processed or invoiced billing records", () => {
  const found = billingToDelete([step("2027-01-08T00:00:00Z")], [
    bill("old", "2026-01-09T00:00:00Z"),
    bill("new", "2027-01-08T00:00:00Z"),
    bill("processed", "2027-01-08T00:00:00Z", { Process: true }),
    bill("invoiced", "2027-01-08T00:00:00Z", { Billing: true }),
    bill("undated", null),
  ]);
  assert.deepEqual(found.map(b => b.id), ["new"]);
});
