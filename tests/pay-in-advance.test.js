// Tests for pay in advance: its tax, and public holidays it already covers.
// Made-up people and amounts only (this repo is public).
const { test } = require("node:test");
const assert = require("node:assert/strict");
const S = require("../time/payroll-setup.js");
const engine = require("../shared/png-payroll.js");
const R26 = require("../shared/png-payroll-rules.js"), R27 = require("../shared/png-payroll-rules-2027.js");
const codes = Object.fromEntries(S.DEFAULT_CODES.map(c => [c.code, S.codeFromItem({ id: c.code, fields: {
  Title: c.code, Description: c.description, CodeType: c.type, Taxable: c.taxable !== false, Cash: c.cash !== false, Superable: !!c.superable, IsActive: true } })]));
const EMP = { fields: { Title: "Test Person", EmployeeNumber: "XX0001" } }, HOL = ["2026-12-25", "2026-12-26", "2027-01-01"];
const A = ["2026-11-30", "2026-12-13"], B = ["2026-12-14", "2026-12-27"], C = ["2026-12-28", "2027-01-10"];
const work = ([from, to], skip = []) => Array.from({ length: 14 }, (_, i) => new Date(Date.parse(from) + i * 864e5)).filter(d => d.getUTCDay() % 6).map(d => d.toISOString().slice(0, 10)).filter(d => !skip.includes(d)).map(date => ({ date, hours: 8 }));
const pay = (p, days, entries, extra = {}, pf = {}) => S.calculate(EMP, { fields: Object.assign({ HourlyRate: 7, SuperMember: false }, pf) }, [], [], codes, days, Object.assign({ periodStart: p[0], periodEnd: p[1],
  overtimePolicy: "Not paid", paidBy: "Hours", engine, rules: p === C ? R27 : R26, entries, holidays: HOL.filter(h => h >= p[0] && h <= p[1]), allHolidays: HOL, rulesForFortnight: s => s >= C[0] ? R27 : R26 }, extra));
const SAL = (Hours, FromDate, ToDate = FromDate) => ({ fields: { EntryType: "Allowance", Code: "SAL", Hours, FromDate, ToDate } });
const REC = (Days, FromDate, ToDate) => ({ fields: { EntryType: "Leave", Code: "REC", Days, FromDate, ToDate } });
const tax = (n, r = R26) => engine.periodTax(n, {}, r).tax;

test("the IRC's example: K2,000 for five weeks in advance is taxed K17.30", () => {
  const t = engine.advanceTax([{ amount: 800 }, { amount: 800 }, { amount: 400, share: 0.5 }], {}, R26);
  assert.deepEqual(t.parts.map(p => p.tax), [6.92, 6.92, 3.46]); assert.equal(t.tax, 17.3); assert.equal(t.amount, 2000);
});

test("two fortnights in one pay are taxed as two, not as one", () => {
  const r = pay(A, work(A), [SAL(80, ...B)]).result;
  assert.equal(r.gross, 1120); assert.equal(tax(1120), 102.92); assert.equal(r.tax, 0); assert.equal(r.net, 1120);
  assert.match(r.lines.find(l => l.code === "SAL").label, /80 h paid in advance \(2026-12-14 to 2026-12-27\)/);
  const high = pay(A, work(A), [SAL(80, ...B)], {}, { HourlyRate: 15 }).result; assert.equal(high.tax, 2 * tax(1200));
});

test("the next pay doesn't pay a public holiday again, and taxes the whole fortnight once", () => {
  const first = [SAL(80, ...B)], next = pay(B, [], [], { earlierEntries: first });
  assert.equal(next.result.gross, 0); assert.equal(next.result.tax, 0); assert.match(next.notes.join(), /1 public holiday was paid in advance/);
  assert.equal(pay(B, [], []).result.gross, 56, "without an advance the holiday is paid");
  // The holiday alone, typed with its own date.
  assert.equal(pay(B, work(B, HOL), [], { earlierEntries: [SAL(8, "2026-12-25")] }).result.gross, 9 * 56);
  // Something extra in the next pay is taxed on top of what was advanced.
  const more = pay(B, [], [SAL(20, "2026-12-01")], { earlierEntries: first, }, { HourlyRate: 15 }).result;
  assert.equal(more.gross, 300); assert.equal(more.tax, engine.r2(tax(1500) - tax(1200)));
});

test("a holiday worked after it was paid in advance: only the hours worked are paid", () => {
  const o = { overtimePolicy: "Approved only" }, ph = { fields: { EntryType: "Overtime", Code: "PH", Hours: 8, Treatment: "Pay" } }, day = [{ date: "2026-12-25", hours: 8 }];
  assert.equal(pay(B, day, [ph], o).result.gross, 112);
  const r = pay(B, day, [ph], Object.assign({ earlierEntries: [SAL(8, "2026-12-25")] }, o)).result;
  assert.equal(r.gross, 56); assert.match(r.warnings.join(), /1 day worked in this pay was already paid in advance/);
});

test("leave past the end of the pay is taxed in its own fortnights, by each fortnight's rules", () => {
  // Five weeks from 14 Dec: 25 work days less two holidays.
  const D = { HourlyRate: 15 }, r = pay(A, work(A), [REC(23, "2026-12-14", "2027-01-15")], {}, D).result, p = r.advance.parts;
  assert.deepEqual(p.map(x => [x.amount, x.share, x.rules.id]), [[1080, 0.9, "PG-2026"], [1080, 0.9, "PG-2027"], [600, 0.5, "PG-2027"]]);
  assert.equal(r.tax, engine.r2(tax(1200) + engine.r2(tax(1200) * 0.9) + engine.r2(tax(1200, R27) * 0.9) + engine.r2(tax(1200, R27) * 0.5)));
  // The holiday in the leave is paid in its own pay, at the rest of that fortnight's tax.
  const n = pay(B, [], [], { earlierEntries: [REC(23, "2026-12-14", "2027-01-15")] }, D).result;
  assert.equal(n.gross, 120); assert.equal(n.tax, engine.r2(tax(1200) - engine.r2(tax(1200) * 0.9)));
});

test("an entry across the end of the pay is split, and nothing else changes", () => {
  const r = pay(A, work(A).slice(0, 5), [SAL(80, "2026-12-07", "2026-12-18")]).result;
  assert.equal(r.advance.amount, 280); assert.equal(r.taxableNow, 560); assert.equal(r.tax, 0);
  const old = pay(A, work(A), [SAL(80, "2026-11-20")]).result; assert.equal(old.tax, tax(1120)); assert.equal(old.advance.amount, 0);
  assert.match(old.lines.find(l => l.code === "SAL").label, /from an earlier pay/);
});

test("it stops instead of guessing: too many hours for the dates, or a year with no rules", () => {
  assert.match(pay(A, work(A), [SAL(80, "2026-12-14")]).problems.join(), /for 1 work day .*first and last day/);
  assert.match(pay(A, work(A), [SAL(80, ...B)], { rulesForFortnight: () => null }).problems.join(), /no tax rules yet for the fortnight from 2026-12-14/);
});

test("without a declaration, an advance is still 42%", () => {
  const r = pay(A, work(A), [SAL(80, ...B)], {}, { DeclarationLodged: false }).result; assert.equal(r.tax, 470.4);
});
