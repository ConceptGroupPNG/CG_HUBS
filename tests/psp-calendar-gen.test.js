// Tests for PSP HUB Generate Calendar (psp/calendar-gen.js) - made-up records only (this repo is public).
const { test } = require("node:test");
const assert = require("node:assert/strict");
const G = require("../psp/calendar-gen.js");

const show = runs => runs.map(r => `${r.payNo}:${r.ppe}`);
const Q1 = "2027-03-31";
function plan(records, cycle, until = Q1) {
  return show(G.listRuns({ start: G.suggestStart(records, cycle), cycle, until, records }));
}

test("fortnightly: first period ending in the new year is Pay 1", () => {
  assert.deepEqual(plan([{ ppe: "2026-12-19", payNo: 26 }], "Fortnightly"),
    ["1:2027-01-02", "2:2027-01-16", "3:2027-01-30", "4:2027-02-13", "5:2027-02-27", "6:2027-03-13", "7:2027-03-27"]);
});
test("a period ending 31 Dec stays in the old year", () => {
  assert.deepEqual(plan([{ ppe: "2026-12-17", payNo: 26 }], "Fortnightly", "2027-01-14"), ["27:2026-12-31", "1:2027-01-14"]);
});
test("monthly on the 29th uses 28 Feb, then goes back to the 29th", () => {
  assert.deepEqual(plan([{ ppe: "2026-12-29", payNo: 12 }], "Monthly"), ["1:2027-01-29", "2:2027-02-28", "3:2027-03-29"]);
});
test("monthly on the 28th stays on the 28th after February", () => {
  assert.deepEqual(plan([{ ppe: "2026-12-28", payNo: 12 }], "Monthly"), ["1:2027-01-28", "2:2027-02-28", "3:2027-03-28"]);
});
test("monthly at month end stays at month end, including leap years", () => {
  assert.deepEqual(plan([{ ppe: "2026-12-31", payNo: 12 }, { ppe: "2026-11-30", payNo: 11 }], "Monthly"),
    ["1:2027-01-31", "2:2027-02-28", "3:2027-03-31"]);
  assert.equal(G.nextPPE("2028-01-31", "Monthly", 31), "2028-02-29");
});
test("generating again from 28 Feb remembers the usual day", () => {
  const past = [{ ppe: "2027-02-28", payNo: 2 }, { ppe: "2027-01-29", payNo: 1 }, { ppe: "2026-12-29", payNo: 12 }];
  assert.deepEqual(plan(past, "Monthly", "2027-04-30"), ["3:2027-03-29", "4:2027-04-29"]);
});
test("an Exception Pay does not move the next date", () => {
  assert.deepEqual(G.suggestStart([{ ppe: "2027-01-09", payNo: 1 }, { ppe: "2027-01-08", payNo: 1 }], "Fortnightly"),
    { ppe: "2027-01-22", payNo: 2 });
});
test("Pay No held as text still counts up", () => {
  assert.equal(G.suggestStart([{ ppe: "2027-01-08", payNo: "1" }], "Fortnightly").payNo, 2);
});
test("no history, or an unknown cycle, gives no suggestion", () => {
  assert.equal(G.suggestStart([], "Monthly"), null);
  assert.equal(G.suggestStart([{ ppe: "2027-01-08", payNo: 1 }], "Quarterly"), null);
});
test("already generated past the end date: nothing to do", () => {
  assert.deepEqual(plan([{ ppe: "2027-03-20", payNo: 6 }], "Fortnightly"), []);
});

function review(records, start, cycle = "Fortnightly") {
  const runs = G.listRuns({ start: start || G.suggestStart(records, cycle), cycle, until: Q1, records });
  return G.reviewRuns({ runs, records, cycle, today: "2026-12-27" });
}
test("an ordinary pay group has nothing to check", () => {
  assert.deepEqual(review([{ ppe: "2026-12-19", payNo: 26 }]), { block: [], check: [] });
});
test("Pay 27 and a long gap since the last pay are flagged", () => {
  assert.match(review([{ ppe: "2026-12-17", payNo: 26 }]).check[0], /Pay 27 in 2026/);
  assert.match(review([{ ppe: "2026-10-17", payNo: 21 }]).check[0], /inactive/);
});
test("repeating a period or a Pay No is blocked", () => {
  const last = [{ ppe: "2027-01-02", payNo: 1 }];
  assert.equal(review(last, { ppe: "2027-01-02", payNo: 1 }).block.length, 2);
  assert.match(review(last, { ppe: "2027-01-16", payNo: 1 }).block[0], /Pay 1 would be used twice/);
  assert.match(review([{ ppe: "2026-12-17", payNo: 26 }], { ppe: "2026-12-31", payNo: 1 }).block[0], /Pay 1 would be used twice/);
});
test("an interrupted run only gets the steps it is missing", () => {
  const t = [{ o: 1 }, { o: 2 }, { o: 2 }, { o: 3 }];
  assert.deepEqual(G.missingSteps(t, [{ o: 1 }, { o: 2 }], x => String(x.o)), [t[2], t[3]]);
  assert.deepEqual(G.missingSteps(t, t, x => String(x.o)), []);
});
