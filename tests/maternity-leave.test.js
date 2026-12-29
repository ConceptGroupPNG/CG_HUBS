// Tests for maternity leave (MATL): 30 paid working days, Monday to Friday,
// paid fortnightly or in advance. Made-up people and amounts only (this repo is public).
const { test } = require("node:test");
const assert = require("node:assert/strict");
const S = require("../time/payroll-setup.js");
const engine = require("../shared/png-payroll.js");
const R27 = require("../shared/png-payroll-rules-2027.js");
const EMP = { fields: { Title: "Test Person", EmployeeNumber: "XX0001" } }, r2 = engine.r2;
const day = (from, n) => new Date(Date.parse(from) + n * 864e5).toISOString().slice(0, 10);
const P = n => [day("2027-02-08", 14 * n), day("2027-02-08", 14 * n + 13)];
const MATL = (Days, FromDate, ToDate) => ({ fields: { EntryType: "Leave", Code: "MATL", Days, FromDate, ToDate } });
const pay = (p, entries, extra = {}, pf = {}) => S.calculate(EMP, { fields: Object.assign({ HourlyRate: 15, SuperMember: false }, pf) }, [], [], {}, [], Object.assign({
  periodStart: p[0], periodEnd: p[1], overtimePolicy: "Not paid", paidBy: "Hours", engine, rules: R27, entries, rulesForFortnight: () => R27 }, extra));
const tax = n => engine.periodTax(n, {}, R27).tax;
const each = [0, 1, 2].map(n => MATL(10, P(n)[0], day(P(n)[1], -2)));

test("fortnightly: each pay's 10 days are paid and taxed in that pay", () => {
  each.forEach((e, n) => {
    const r = pay(P(n), [e], { earlierEntries: each.slice(0, n) });
    assert.equal(r.result.gross, 1200); assert.equal(r.result.tax, tax(1200)); assert.equal(r.result.warnings.length, 0);
    assert.match(r.notes.join(), new RegExp(`${10 * (n + 1)} of 30 paid days used`));
    assert.equal(r.result.lines.find(l => l.code === "MATL").label, "Maternity leave 10 d x 8 h");
  });
});

test("in advance: 30 days in one pay take the same tax as three fortnights", () => {
  const all = [MATL(30, P(0)[0], day(P(2)[1], -2))], r = pay(P(0), all).result;
  assert.equal(r.gross, 3600); assert.equal(r.tax, r2(3 * tax(1200))); assert.ok(r.tax < tax(3600));
  const next = pay(P(1), [], { earlierEntries: all }).result; assert.equal(next.gross, 0); assert.equal(next.tax, 0);
});

test("Monday to Friday whatever the Shift, for the days, the tax and the holidays", () => {
  const six = { workDays: [1, 2, 3, 4, 5, 6] }, tueSat = { workDays: [2, 3, 4, 5, 6] }, all = [MATL(30, P(0)[0], day(P(2)[1], -2))];
  assert.equal(pay(P(0), all, six).result.tax, r2(3 * tax(1200)));
  const mon = P(1)[0], sat = day(mon, 5);
  for (const [holiday, gross] of [[mon, 9 * 120 + 120], [sat, 10 * 120]])
    assert.equal(pay(P(1), [MATL(holiday === mon ? 9 : 10, mon, day(P(1)[1], -2))], Object.assign({ holidays: [holiday] }, tueSat)).result.gross, gross, holiday);
  assert.equal(pay(P(1), [], Object.assign({ holidays: [sat] }, tueSat)).result.gross, 120, "not on leave: the Shift decides, as before");
});

test("a public holiday in the leave is paid as usual and doesn't use up a day", () => {
  const mon = P(0)[0], last = S.maternityEnd(mon, 30, [day(mon, 2)]);
  assert.equal(S.maternityEnd(mon, 30, []), day(mon, 39)); assert.equal(last, day(mon, 42));
  assert.equal(S.workingDays(mon, last, S.MATERNITY.workDays, [day(mon, 2)]), 30);
  // Paid in advance: the holiday is paid once, in its own pay.
  const hol = [day(P(1)[0], 2)], all = [MATL(29, mon, day(mon, 39))], c = { allHolidays: hol };
  const a = pay(P(0), all, c).result, b = pay(P(1), [], Object.assign({ earlierEntries: all, holidays: hol }, c)).result;
  assert.equal(a.gross + b.gross, 3600); assert.equal(b.gross, 120);
});

test("counting the 30 days: another birth starts again, and more than 30 days is a warning", () => {
  assert.deepEqual([S.maternityLeave(each, P(2)[1]).used, S.maternityLeave(each, P(2)[1]).left], [30, 0]);
  assert.equal(S.maternityLeave(each.slice(0, 1), P(0)[1]).left, 20);
  assert.equal(S.maternityLeave(each, "2028-03-01").left, 30);
  assert.match(pay(P(3), [MATL(1, P(3)[0], P(3)[0])], { earlierEntries: each }).result.warnings.join(), /comes to 31 days.*30 paid days/);
  assert.match(pay(P(0), [{ fields: { EntryType: "Leave", Code: "MATL", Days: 5 } }]).problems.join(), /first and last day/);
});

test("MATL paid earlier as a one-off allowance is pointed out, because it has no days", () => {
  const old = [{ fields: { EntryType: "Allowance", Code: "MATL", Amount: 3600, FromDate: "2027-01-25", ToDate: "2027-02-07" } }];
  assert.equal(S.maternityLeave(old, P(0)[0]).used, 0);
  assert.match(pay(P(0), [each[0]], { earlierEntries: old }).result.warnings.join(), /1 MATL one-off allowance isn't counted/);
});

test("salaried: the salary carries on, with nothing added", () => {
  const o = { paidBy: "Salary" }, f = { AnnualSalary: 52000 };
  assert.equal(pay(P(0), [MATL(30, P(0)[0], day(P(2)[1], -2))], o, f).result.net, pay(P(0), [], o, f).result.net);
});

test("a warning when the days don't fit the dates", () => {
  const w = (e, o) => pay(P(0), [e], o).result.warnings.join();
  assert.match(w(MATL(30, P(0)[0], day(P(0)[1], -2))), /30 days is dated 2027-02-08 to 2027-02-19, which has only 10 working days/);
  assert.equal(w(MATL(30, P(0)[0], day(P(2)[1], -2))), ""); assert.equal(w(MATL(9.5, P(0)[0], day(P(0)[1], -2))), "");
});

test("a warning when other paid leave is entered for the same days, in this pay or an earlier one", () => {
  const REC = (code, n) => ({ fields: { EntryType: "Leave", Code: code, Days: 10, FromDate: P(n)[0], ToDate: day(P(n)[1], -2) } }), all = [MATL(30, P(0)[0], day(P(2)[1], -2))];
  assert.match(pay(P(0), [each[0], REC("REC", 0)]).result.warnings.join(), /10 days have maternity leave and another paid leave entry/);
  assert.match(pay(P(1), [REC("SLFP", 1)], { earlierEntries: all }).result.warnings.join(), /10 days have maternity leave/);
  assert.match(pay(P(1), [each[1]], { earlierEntries: all }).result.warnings.join(), /10 days have maternity leave/);
  assert.equal(pay(P(1), [REC("LWOP", 1)], { earlierEntries: all }).result.warnings.length, 0);
  assert.equal(pay(P(3), [REC("REC", 3)], { earlierEntries: all }).result.warnings.length, 0);
});

test("the days and dates are checked for all paid leave", () => {
  const w = (Code, Days, from, to, o) => pay(P(0), [{ fields: { EntryType: "Leave", Code, Days, FromDate: from, ToDate: to } }], o).result.warnings.join(), a = P(0)[0], z = day(P(0)[1], -2);
  for (const [code, name] of [["REC", "Recreation leave"], ["SLFP", "Sick leave full pay"], ["LSL", "Long service leave"], ["TOIL", "Time off in lieu"]]) {
    assert.match(w(code, 30, a, z), new RegExp(`${name} of 30 days is dated 2027-02-08 to 2027-02-19, which has only 10 working days`)); assert.equal(w(code, 10, a, z), "");
  }
  assert.equal(w("REC", 12, a, day(a, 13), { workDays: [1, 2, 3, 4, 5, 6] }), "", "the person's own work days count"); assert.match(w("REC", 10, a, z, { allHolidays: [a] }), /only 9 working days/);
  assert.equal(w("REC", 2.11, a, day(a, 1)), "", "hours turned into days"); assert.equal(w("REC", 30), "", "no dates, nothing to check"); assert.equal(w("LWOP", 30, a, z), "");
  assert.equal(pay(P(0), [{ fields: { EntryType: "Leave", Code: "REC", Days: 30, FromDate: a, ToDate: z } }], { paidBy: "Salary" }, { AnnualSalary: 52000 }).result.warnings.join(), "");
});
