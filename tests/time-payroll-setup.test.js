// Tests for CG Time payroll set-up (time/payroll-setup.js) - run with:  node --test tests/*.test.js
// Made-up people and amounts only (this repo is public).
const { test } = require("node:test");
const assert = require("node:assert/strict");
const S = require("../time/payroll-setup.js");
const engine = require("../shared/png-payroll.js");
const rules = require("../shared/png-payroll-rules.js");
const near = (a, b, tol = 0.01) => assert.ok(Math.abs(a - b) <= tol, `${a} != ${b}`);

const codes = Object.fromEntries(S.DEFAULT_CODES.map(c => [c.code, S.codeFromItem({ id: c.code, fields: {
  Title: c.code, Description: c.description, CodeType: c.type, Taxable: c.taxable !== false, Cash: c.cash !== false,
  Superable: !!c.superable, InLeavePay: !!c.inLeavePay, DeductionKind: c.kind || "", IsActive: true } })]));
const ctx = extra => Object.assign({ periodStart: "2026-11-30", periodEnd: "2026-12-13", overtimePolicy: "Not paid", paidBy: "Hours", engine, rules }, extra);
const EMP = { fields: { Title: "Test Person", EmployeeNumber: "XX0001", PayGroup: "XX" } };

test("one set of locked lists per Pay Group; codes list is shared", () => {
  assert.deepEqual(S.listsFor("drw"), { employees: "CG_Pay_DRW_Employees", items: "CG_Pay_DRW_Items", loans: "CG_Pay_DRW_Loans" });
  assert.equal(S.isPayList("CG_Pay_CS_Loans"), true);
  assert.equal(S.isPayList("CG_PayCodes"), true);
  assert.equal(S.isPayList("CG_PayGroups"), false);
  assert.equal(S.isPayList("CG_Pay_cs_Loans"), false);
});

test("default codes: unique, Alesco types, loans and external payees marked", () => {
  const seen = new Set();
  for (const c of S.DEFAULT_CODES) { assert.ok(!seen.has(c.code), c.code); seen.add(c.code); assert.ok(S.CODE_TYPES.includes(c.type)); }
  assert.equal(codes.SLOAN.kind, "Loan");
  assert.equal(codes.S1.kind, "External");
  assert.equal(codes.HSEB.cash, false);
  assert.equal(codes.HSENT.taxable, false);
  assert.equal(codes.SAL.kind, "", "only Deductions have a kind");
});

test("loan repayment: capped at what's left, nothing before its first date or once not Active", () => {
  assert.equal(S.loanRepayment({ Principal: 500, Repayment: 100 }, "2026-12-13"), 100);
  assert.equal(S.loanRepayment({ Principal: 60, Repayment: 100 }, "2026-12-13"), 60);
  assert.equal(S.loanRepayment({ Principal: 500, Repayment: 100 }, "2026-12-13", 450), 50);
  assert.equal(S.loanRepayment({ Principal: 500, Repayment: 100 }, "2026-12-13", 500), 0);
  assert.equal(S.loanRepayment({ Principal: 500, Repayment: 100, FirstDeductionDate: "2026-12-20" }, "2026-12-13"), 0);
  assert.equal(S.loanRepayment({ Principal: 500, Repayment: 100, Status: "Paid off" }, "2026-12-13"), 0);
  assert.equal(S.loanBalance({ Principal: 500 }, 120), 380);
});

test("recurring items apply only inside their dates", () => {
  assert.equal(S.itemApplies({ StartDate: "2026-12-01" }, "2026-11-30", "2026-12-13"), true);
  assert.equal(S.itemApplies({ StartDate: "2026-12-14" }, "2026-11-30", "2026-12-13"), false);
  assert.equal(S.itemApplies({ EndDate: "2026-11-29" }, "2026-11-30", "2026-12-13"), false);
  assert.equal(S.itemApplies({ IsActive: false }, "2026-11-30", "2026-12-13"), false);
});

test("overtime 'Not paid': every hour at the ordinary rate, Sundays included", () => {
  const days = [{ date: "2026-12-01", hours: 11.5 }, { date: "2026-12-06", hours: 8 }]; // 6 Dec 2026 is a Sunday
  const h = S.hoursFor(days, "Not paid", engine, rules);
  assert.deepEqual(h.hours, { ordinary: 19.5, overtime: 0, sunday: 0, publicHoliday: 0 });
  assert.equal(h.pendingOvertime, 0);
  assert.equal(S.hoursFor(days, "Approved only", engine, rules).pendingOvertime, 11.5);   // 3.5 over 8 h + 8 Sunday
});

test("hourly fortnight: allowance, external deduction and loan go through to nett", () => {
  const pay = { fields: { HourlyRate: 12, Dependants: 2, EmploymentStatus: "Permanent" } };
  const items = [{ fields: { Code: "HSE", Amount: 400 } }, { fields: { Code: "S1", Amount: 20 } }];
  const loans = [{ id: "L1", fields: { Code: "SLOAN", Principal: 150, Repayment: 200 } }];
  const days = Array.from({ length: 10 }, (_, i) => ({ date: `2026-12-${String(i + 1).padStart(2, "0")}`, hours: 8.75 }));
  const r = S.calculate(EMP, pay, items, loans, codes, days, ctx());
  assert.deepEqual(r.problems, []);
  near(r.result.gross, 1450);                    // 87.5 h x 12 + 400 housing
  near(r.result.superEmployee, 63);              // 6% of base only
  near(r.result.tax, 181.73);                    // 2 dependants
  assert.equal(r.loanLines[0].amount, 150, "loan capped at its balance");
  assert.equal(r.loanLines[0].balanceAfter, 0);
  near(r.result.net, 1450 - 63 - 181.73 - 20 - 150);
});

test("salaried: hours ignored; problems stop the calculation instead of guessing", () => {
  const r = S.calculate(EMP, { fields: { AnnualSalary: 52000 } }, [], [], codes, [{ date: "2026-12-01", hours: 99 }], ctx({ paidBy: "Salary" }));
  near(r.result.gross, 52000 / 365 * 14);
  assert.match(S.calculate(EMP, null, [], [], codes, [], ctx()).problems[0], /No pay details/);
  assert.match(S.calculate(EMP, { fields: {} }, [], [], codes, [], ctx()).problems[0], /hourly rate/);
  assert.match(S.calculate(EMP, { fields: { HourlyRate: 6, Resident: false } }, [], [], codes, [], ctx()).problems[0], /Non-resident/);
  const unknown = S.calculate(EMP, { fields: { HourlyRate: 6 } }, [{ fields: { Code: "ZZZ", Amount: 5 } }], [], codes, [], ctx());
  assert.match(unknown.problems[0], /ZZZ/);
});

test("sacrifice is taken before tax; a loan code entered as a recurring item is ignored with a note", () => {
  const pay = { fields: { AnnualSalary: 52000 } };
  const base = S.calculate(EMP, pay, [], [], codes, [], ctx({ paidBy: "Salary" })).result;
  const r = S.calculate(EMP, pay, [{ fields: { Code: "AFSAC", Amount: 100 } }, { fields: { Code: "SLOAN", Amount: 50 } }], [], codes, [], ctx({ paidBy: "Salary" }));
  near(r.result.taxable, base.taxable - 100);
  assert.ok(r.result.tax < base.tax);
  assert.ok(r.notes.some(n => /loan code/.test(n)));
});

test("totals add up calculated Employees and count the ones that couldn't be", () => {
  const ok = S.calculate(EMP, { fields: { AnnualSalary: 26000 } }, [], [], codes, [], ctx({ paidBy: "Salary" }));
  const bad = S.calculate(EMP, null, [], [], codes, [], ctx());
  const t = S.totals([ok, ok, bad]);
  assert.equal(t.employees, 2);
  assert.equal(t.problems, 1);
  near(t.net, ok.result.net * 2);
});

test("nett split: fixed amounts to the 2nd/3rd accounts, the rest to the 1st; cash is one line", () => {
  const pay = { Bank1: "BSP", Account1: "111", Account2: "222", Bank2: "WBC", Amount2: 50, Account3: "333", Amount3: 100 };
  const d = S.disbursements(pay, 400);
  assert.deepEqual(d.map(x => [x.account, x.amount]), [["111", 250], ["222", 50], ["333", 100]]);
  assert.deepEqual(S.disbursements(pay, 120).map(x => x.amount), [0, 50, 70], "never pays out more than the nett");
  assert.deepEqual(S.disbursements({ PayMethod: "Cash" }, 355.4), [{ method: "Cash", amount: 355.4 }]);
});
