// Tests for PSP HUB pay run matching (psp/pay-run-match.js) - made-up records only (this repo is public).
const { test } = require("node:test");
const assert = require("node:assert/strict");
const { samePayRun, findBilling, runActivities, billingToDelete, groupByPayNo } = require("../psp/pay-run-match.js");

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
  const s = step("2027-01-08T00:00:00Z");
  const found = billingToDelete([s], [s], [
    bill("old", "2026-01-09T00:00:00Z"),
    bill("new", "2027-01-08T00:00:00Z"),
    bill("processed", "2027-01-08T00:00:00Z", { Process: true }),
    bill("invoiced", "2027-01-08T00:00:00Z", { Billing: true }),
    bill("undated", null),
  ]);
  assert.deepEqual(found.map(b => b.id), ["new"]);
});

// A main run dated 8 Jan and its Exception Pay dated 9 Jan, both Pay 1
const MAIN = "2027-01-08T00:00:00Z", EXC = "2027-01-09T00:00:00Z";
const m1 = step(MAIN, { id: "m1" }), m2 = step(MAIN, { id: "m2" });
const e1 = step(EXC, { id: "e1" }), e2 = step(EXC, { id: "e2" });
const bMain = bill("main", MAIN), bExc = bill("exception", EXC);
const ids = list => list.map(r => r.id);

test("a main run and its Exception Pay are separate runs", () => {
  const cal = [m1, e1, m2, e2];
  assert.deepEqual(ids(runActivities(m1, cal, [bExc, bMain])), ["m1", "m2"]);
  assert.deepEqual(ids(runActivities(e1, cal, [bExc, bMain])), ["e1", "e2"]);
});
test("with one billing record, or none, they are treated as one run", () => {
  assert.deepEqual(ids(runActivities(m1, [m1, e1], [bMain])), ["m1", "e1"]);
  assert.deepEqual(ids(runActivities(m1, [m1, e1], [])), ["m1", "e1"]);
});
test("deleting an Exception Pay's steps keeps the main run's billing record", () => {
  assert.deepEqual(ids(billingToDelete([e1, e2], [m1, m2, e1, e2], [bMain, bExc])), ["exception"]);
});
test("a run with a step left keeps its billing record", () => {
  assert.deepEqual(billingToDelete([m2], [m1, m2], [bMain]), []);
});
test("clearing a calendar generated twice removes both billing records", () => {
  assert.deepEqual(ids(billingToDelete([m1, m2], [m1, m2], [bMain, bill("copy", MAIN)])), ["main", "copy"]);
});
test("method E: one group per Pay No across pay groups, but years kept apart", () => {
  const groups = groupByPayNo([
    bill("p2", "2027-01-22T00:00:00Z", { PayNo: 2 }),
    bill("new", MAIN),
    bill("newPG2", MAIN, { "Pay_x0020_Group": "PG2", PayNo: "1" }),
    bill("old", "2026-01-09T00:00:00Z"),
  ]);
  assert.deepEqual(groups.map(ids), [["old"], ["new", "newPG2"], ["p2"]]);
});
test("method E: a record with no date does not add a second charge", () => {
  assert.equal(groupByPayNo([bill("a", MAIN), bill("b", null)]).length, 1);
});
