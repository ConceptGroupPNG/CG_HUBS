// Tests for the shared PNG payroll engine (shared/png-payroll.js) - run with:  node --test tests/*.test.js
// Run just these: node --test tests/png-payroll.test.js     (all people and numbers are made up)
const test = require("node:test"), assert = require("node:assert/strict");
const pay = require("../shared/png-payroll.js"), R = require("../shared/png-payroll-rules.js");
const near = (a, b, tol = 0.01) => assert.ok(Math.abs(a - b) <= tol, `${a} != ${b}`);
const clone = o => JSON.parse(JSON.stringify(o));

test("resident scale: band edges match the published cumulative tax", () => {
  near(pay.scaleTax(20000, R.tax.resident), 0);
  near(pay.scaleTax(33000, R.tax.resident), 3900);
  near(pay.scaleTax(70000, R.tax.resident), 16850);
  near(pay.scaleTax(250000, R.tax.resident), 88850);
  near(pay.scaleTax(300000, R.tax.resident), 88850 + 50000 * 0.42);
});

test("fortnight tax: nil up to K776.92, the IRC table's nil band (K20,000 + K200)", () => {
  near(pay.periodTax(776.92, {}, R).tax, 0);
  near(pay.periodTax(800, {}, R).tax, 6.92);
  near(pay.periodTax(1000, {}, R).tax, 66.92);        // (26,000 - 200 - 20,000) x 30% / 26
  near(pay.periodTax(2700, {}, R).tax, 648.08);
});

test("non-resident: 30% from the first kina, no K200, no rebate; no declaration: 42% flat", () => {
  near(pay.periodTax(1000, { resident: false, dependants: 3 }, R).tax, 300);      // IRC online calculator, Dec 2026
  near(pay.periodTax(500, { resident: false }, R).tax, 150);
  near(pay.periodTax(500, { declaration: false, dependants: 2 }, R).tax, 210);    // 500 x 42%
});

test("IRC online calculator (Dec 2026): resident, 1 dependant, K1,000 a fortnight = K56.87 (we get 56.88)", () => {
  // IRC's page taxes K5,799 (from K20,001) not K5,800, so it is K0.30 a year lower; their note says
  // small differences from the formula are acceptable. Rebate 15% matches.
  const t = pay.periodTax(1000, { dependants: 1 }, R);
  near(t.annual.gross, 1740); near(t.annual.rebate, 261); near(t.tax, 56.87, 0.011);
});

test("IRC formula 2023, example 2: K870 a fortnight, 2 dependants = K20.94", () => {
  near(pay.periodTax(870, { dependants: 2 }, R).tax, 20.94);
});

test("dependant rebate: % of tax between min and max, never more than the tax", () => {
  near(pay.dependantRebate(1000, 1, R), 150);
  near(pay.dependantRebate(100, 1, R), 45);           // min
  near(pay.dependantRebate(10000, 3, R), 1050);       // max
  near(pay.dependantRebate(20, 2, R), 20);            // capped at the tax itself
  const r = clone(R); r.tax.dependantRebate.notMoreThanTax = false;
  near(pay.dependantRebate(20, 2, r), 75);            // the workbook's behaviour
  near(pay.periodTax(800, { dependants: 3 }, R).tax, 2.88);
});

test("same results as the Self Validation workbook (made-up inputs, recalculated in LibreOffice)", () => {
  // workbook: salary 45,000, HSEB 150 (taxable, not cash), ATRAV 60, HSE 200, HSENT 100 (not taxable), sacrifice 50
  const ps = pay.payslip({ annualSalary: 45000, allowances: [
    { code: "HSEB", amount: 150, cash: false }, { code: "ATRAV", amount: 60 }, { code: "HSE", amount: 200 },
    { code: "HSENT", amount: 100, taxable: false }], sacrifices: [{ code: "SAC", amount: 50 }] }, {}, R);
  near(ps.gross, 2086.03); near(ps.taxable, 2086.03); near(ps.tax, 433.19); near(ps.superEmployee, 103.56); near(ps.net, 1499.28);
  // workbook: salary 90,000, 1 dependant, HSE 500, extra super 2%, external deductions 250
  const p2 = pay.payslip({ annualSalary: 90000, dependants: 1, superExtraPct: 2, allowances: [{ code: "HSE", amount: 500 }],
    deductions: [{ code: "EXT", amount: 250 }] }, {}, R);
  near(p2.tax, 1131.59); near(p2.net, 2294.30);
  // workbook: salary 300,000, 2 dependants, HSEB 800
  near(pay.payslip({ annualSalary: 300000, dependants: 2, allowances: [{ code: "HSEB", amount: 800, cash: false }] }, {}, R).tax, 4515.65);
});

test("workbook difference: low pay with dependants never gives negative tax", () => {
  const ps = pay.payslip({ annualSalary: 18000, dependants: 2 }, {}, R);
  assert.equal(ps.tax, 0);                              // workbook shows -2.88 and adds it to net pay
});

test("splitHours: 8 h a day ordinary, Sunday double, public holiday separate", () => {
  const s = pay.splitHours([
    { date: "2026-12-07", hours: 10 },                  // Monday: 8 + 2 OT
    { date: "2026-12-12", hours: 5 },                   // Saturday: ordinary
    { date: "2026-12-13", hours: 6 },                   // Sunday
    { date: "2026-12-25", hours: 4 }                    // Christmas (Friday)
  ], R);
  assert.deepEqual([s.ordinary, s.overtime, s.sunday, s.publicHoliday], [13, 2, 6, 4]);
});

test("splitHours: weekly basis for shift workers, overtime after 44 h", () => {
  const r = clone(R); r.hours.overtimeBasis = "weekly";
  const days = ["2026-12-07", "2026-12-08", "2026-12-09", "2026-12-10", "2026-12-11"].map(date => ({ date, hours: 10 }));
  const s = pay.splitHours(days, r);
  assert.deepEqual([s.ordinary, s.overtime], [44, 6]);
});

test("splitHours: warns past 12 h in a day", () => {
  assert.equal(pay.splitHours([{ date: "2026-12-07", hours: 13 }], R).warnings.length, 1);
});

test("hourly payslip: overtime x1.5, Sunday x2, super only on ordinary pay", () => {
  const ps = pay.payslip({ payType: "hourly", hourlyRate: 10 }, { hours: { ordinary: 80, overtime: 10, sunday: 8 } }, R);
  near(ps.gross, 800 + 150 + 160);
  near(ps.superEmployee, 48); near(ps.superEmployer, 67.2);
  near(ps.tax, pay.periodTax(1110, {}, R).tax);
});

test("hourly payslip: worked public holiday = usual day + hours worked (permanent), hours only (casual)", () => {
  const perm = pay.payslip({ payType: "hourly", hourlyRate: 10 }, { hours: { publicHoliday: 8 } }, R);
  near(perm.gross, 80 + 80);
  const cas = pay.payslip({ payType: "hourly", hourlyRate: 10, status: "casual" }, { hours: { publicHoliday: 8 } }, R);
  near(cas.gross, 80);
});

test("warnings: below minimum wage, deductions over 50%, advance over 25% of net", () => {
  assert.match(pay.payslip({ payType: "hourly", hourlyRate: 4 }, { hours: { ordinary: 80 } }, R).warnings.join(), /minimum wage/);
  assert.match(pay.payslip({ annualSalary: 20000, deductions: [{ code: "L", amount: 500 }] }, {}, R).warnings.join(), /50%/);
  assert.match(pay.payslip({ annualSalary: 20000, deductions: [{ code: "ADV", amount: 300, kind: "advance" }] }, {}, R).warnings.join(), /25%/);
});

test("salary: per-period method is a setting", () => {
  near(pay.payslip({ annualSalary: 36500 }, {}, R).gross, 1400);           // /365 x 14
  const r = clone(R); r.salaryPerPeriod = "periods";
  near(pay.payslip({ annualSalary: 36500 }, {}, r).gross, 1403.85);        // /26
});

test("leave payout: base only on termination, with allowances when taken; annual leave at marginal rate, LSL at lesser of concession or marginal", () => {
  const lp = pay.leavePayout({ annualTaxable: 90000 / 365 * 14 * 26, fortnightPay: 90000 / 365 * 14, annualLeaveDays: 20, longServiceDays: 60, yearsOfService: 11.9 }, R);
  near(lp.annualLeaveTax, 2761.64); near(lp.longServiceTax, 1656.99); assert.equal(lp.longServiceBasis, "8% concession");
  const low = pay.leavePayout({ annualTaxable: 18000, fortnightPay: 690.41, longServiceDays: 10, yearsOfService: 19 }, R);
  assert.equal(low.longServiceTax, 0);                 // workbook charges a flat 2% here
  const taken = pay.leavePayout({ annualTaxable: 50000, fortnightBase: 1000, fortnightAllowances: 200, annualLeaveDays: 10, on: "taken" }, R);
  near(taken.annualLeave, 1200); assert.equal(taken.payBasis, "baseAndAllowances");
  const term = pay.leavePayout({ annualTaxable: 50000, fortnightBase: 1000, fortnightAllowances: 200, annualLeaveDays: 10 }, R);
  near(term.annualLeave, 1000); assert.equal(term.payBasis, "base");
  const short = pay.leavePayout({ annualTaxable: 45000, fortnightPay: 1726.03, longServiceDays: 10, yearsOfService: 3 }, R);
  assert.equal(short.longServiceBasis, "marginal");
});

test("super is compulsory for employers with 15+ staff, after 3 months", () => {
  assert.equal(pay.superRequired(15, 3, R), true);
  assert.equal(pay.superRequired(14, 12, R), false);
  assert.equal(pay.superRequired(40, 2, R), false);
});

// ---- Checks against a current aPay/Alesco pay run (Nov 2026). Amounts are
// round example figures of the same kind; no real people. Alesco works from
// IRC's printed fortnightly tables, which can differ from the IRC formula by
// a toea (IRC: "small differences ... are acceptable"), hence the 1t tolerance.
test("agrees with aPay/Alesco to within 1 toea: K2,000 salaried fortnight, 0 and 3 dependants", () => {
  near(pay.periodTax(2000, { dependants: 0 }, R).tax, 403.08);
  near(pay.periodTax(2000, { dependants: 3 }, R).tax, 362.70, 0.011);   // Alesco 362.70, formula 362.69
});

test("hourly worker: super 6% / 8.4% on base pay only; a housing allowance is taxed but not superable", () => {
  // 87.5 h at K12.00 = K1,050 base, plus K400 housing allowance (taxable cash, no super).
  const ps = pay.payslip({ payType: "hourly", hourlyRate: 12, dependants: 2,
    allowances: [{ code: "HSE", amount: 400, taxable: true, cash: true, superable: false }] },
    { hours: { ordinary: 87.5 } }, R);
  near(ps.gross, 1450);
  near(ps.superEmployee, 63.00);
  near(ps.superEmployer, 88.20);
  near(ps.tax, 181.74, 0.011);                                            // Alesco 181.74, formula 181.73
});

test("taxWorkings shows the steps and lands on the same tax as periodTax", () => {
  const P = require("../shared/png-payroll.js"), R = require("../shared/png-payroll-rules.js");
  for (const [pay, dep] of [[500, 0], [1200, 0], [2000, 3], [3500, 1], [8000, 2], [700, 2]]) {
    const w = P.taxWorkings(pay, { dependants: dep }, R), t = P.periodTax(pay, { dependants: dep }, R);
    assert.equal(w.periodTax, t.tax, `pay ${pay} dep ${dep}`);
    assert.equal(w.annualTaxable, pay * 26);
    assert.equal(w.deduction, 200);
    const bandTax = w.bands.reduce((s, b) => s + b.tax, 0);
    assert.ok(Math.abs(bandTax - w.grossTax) < 1e-6);
    assert.ok(Math.abs(Math.max(0, w.grossTax - w.rebate) - w.annualTax) < 1e-6);
  }
  const w = P.taxWorkings(2000, { dependants: 3 }, R);
  assert.equal(w.rebateRule.dependants, 3);
  assert.equal(P.taxWorkings(2000, { declaration: false }, R).scale, "no declaration");
});
