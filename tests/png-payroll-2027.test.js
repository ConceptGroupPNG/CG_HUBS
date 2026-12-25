// The 2027 rules against the IRC's Annex 1 (effective 1 January 2027), and which rules a pay uses.
const test = require("node:test"), assert = require("node:assert/strict");
const P = require("../shared/png-payroll.js"), R = require("../shared/png-payroll-rules-2027.js"), R26 = require("../shared/png-payroll-rules.js");
const S = require("../time/payroll-setup.js");
const tax = (pay, who = {}) => P.periodTax(pay, who, R).tax;

test("the IRC's seven worked examples", () => {
  assert.equal(tax(19500 / 26), 0);
  assert.equal(tax(26000 / 26, { dependants: 3 }), 37.31);
  assert.equal(tax(40000 / 26, { dependants: 3 }), 178.58);
  assert.equal(tax(100000 / 26, { dependants: 3 }), 1043.93);
  assert.equal(tax(260000 / 26), 3553.55);
  assert.equal(tax(1538.46, { resident: false }), 388.36);
  assert.equal(tax(1538.46, { declaration: false }), 646.15);
});

test("the pay date chooses the rules, and a year without rules has none", () => {
  const sets = [R26, R];
  assert.equal(S.rulesFor(sets, "2026-12-31T00:00:00Z").id, "PG-2026");
  assert.equal(S.rulesFor(sets, "2027-01-01").id, "PG-2027");
  assert.equal(S.rulesFor(sets, "2028-01-05"), null);
  assert.equal(S.rulesFor(sets, ""), null);
});

test("2026 is unchanged", () => { assert.equal(P.periodTax(1000, {}, R26).tax, 66.92); assert.equal(R26.minimumWageHourly, 5); assert.equal(R.minimumWageHourly, 5.25); });

test("the workings add up to the tax", () => {
  for (const who of [{}, { dependants: 2 }, { resident: false }, { declaration: false }]) for (const pay of [700, 1000, 3000, 12000]) {
    const w = P.taxWorkings(pay, who, R), t = w.bands.reduce((s, b) => s + b.tax, 0) - w.rebate / 26;
    assert.equal(w.perPeriod, true); assert.equal(w.periodTax, tax(pay, who)); assert.ok(Math.abs(t - w.periodTax) < 0.006);
  }
});
