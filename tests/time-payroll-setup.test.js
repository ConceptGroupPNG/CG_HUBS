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
  assert.deepEqual(S.listsFor("drw"), { employees: "CG_Pay_DRW_Employees", items: "CG_Pay_DRW_Items", loans: "CG_Pay_DRW_Loans",
    entries: "CG_Pay_DRW_Entries", leave: "CG_Pay_DRW_Leave" });
  assert.equal(S.isPayList("CG_Pay_DRW_Entries"), true);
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
  assert.equal(h.unpaid, 0);
});

test("overtime 'Approved only': extra hours aren't paid until approved; approved hours paid as overtime", () => {
  const days = [{ date: "2026-12-01", hours: 11.5 }, { date: "2026-12-06", hours: 8 }]; // 6 Dec 2026 is a Sunday
  const none = S.hoursFor(days, "Approved only", engine, rules);
  assert.deepEqual(none.hours, { ordinary: 8, overtime: 0, sunday: 0, publicHoliday: 0 });
  assert.deepEqual(none.pending, { OT: 3.5, REST: 8, PH: 0 });
  assert.equal(none.unpaid, 11.5);
  const some = S.hoursFor(days, "Approved only", engine, rules, { approved: { OT: 2, REST: 8 } });
  assert.deepEqual(some.hours, { ordinary: 8, overtime: 2, sunday: 8, publicHoliday: 0 });
  assert.equal(some.unpaid, 1.5);
  const over = S.hoursFor(days, "Approved only", engine, rules, { approved: { OT: 99 } });
  assert.equal(over.hours.overtime, 3.5, "never more than was worked");
});

test("rest day can be Saturday instead of Sunday", () => {
  const days = [{ date: "2026-12-05", hours: 6 }, { date: "2026-12-06", hours: 6 }];   // Sat 5, Sun 6 Dec
  const sun = S.hoursFor(days, "Approved only", engine, rules, { approved: { REST: 6, OT: 0 } });
  assert.deepEqual([sun.hours.ordinary, sun.hours.sunday], [6, 6]);
  const sat = S.hoursFor(days, "Approved only", engine, rules, { restDay: 6, approved: { REST: 6 } });
  assert.deepEqual([sat.hours.ordinary, sat.hours.sunday], [6, 6]);
  assert.equal(sat.rules.hours.sundayDays[0], 6);
  assert.equal(rules.hours.sundayDays[0], 0, "the shared rules are not changed");
});

test("public holiday worked: OT100 when paid, or banked as TOIL with the usual day still paid", () => {
  const pay = { fields: { HourlyRate: 10, Dependants: 0 } };
  const days = [{ date: "2026-12-25", hours: 8 }];                                     // Christmas Day
  const c = extra => ctx(Object.assign({ overtimePolicy: "Approved only", holidays: ["2026-12-25"], periodStart: "2026-12-14", periodEnd: "2026-12-27" }, extra));
  const paid = S.calculate(EMP, pay, [], [], codes, days, c({ entries: [{ EntryType: "Overtime", Code: "PH", Hours: 8, Treatment: "Pay" }] }));
  near(paid.result.gross, 160);                                                        // usual 8 h + 8 h worked
  const toil = S.calculate(EMP, pay, [], [], codes, days, c({ entries: [{ EntryType: "Overtime", Code: "PH", Hours: 8, Treatment: "TOIL" }] }));
  near(toil.result.gross, 80);                                                         // usual day only
  assert.equal(toil.overtime.toilBanked, 8);
  const none = S.calculate(EMP, pay, [], [], codes, days, c({}));
  near(none.result.gross, 0);
  assert.ok(none.notes.some(n => /not paid/.test(n)));
});

test("public holiday not worked on a work day: usual day's pay for permanent hourly staff", () => {
  const pay = { fields: { HourlyRate: 10 } };
  const days = [{ date: "2026-12-24", hours: 8 }];                                     // worked Thu, off Fri 25 (holiday)
  const r = S.calculate(EMP, pay, [], [], codes, days, ctx({ holidays: ["2026-12-25"], periodStart: "2026-12-14", periodEnd: "2026-12-27" }));
  near(r.result.gross, 160);
});

test("two public holidays in one pay: usual day's pay for each, worked or not", () => {
  const pay = { fields: { HourlyRate: 10, EmploymentStatus: "Permanent", SuperMember: true, Resident: true, DeclarationLodged: true } };
  const usual = (dates, extra) => { const days = dates.map(date => ({ date, hours: 8 })), entries = [{ fields: { EntryType: "Overtime", Code: "PH", Hours: 8 * dates.length, Treatment: "Pay" } }];
    return S.calculate(EMP, pay, [], [], codes, days, ctx(Object.assign({ overtimePolicy: "Approved only", entries, holidays: ["2026-12-25", "2027-01-01"], periodStart: "2026-12-21", periodEnd: "2027-01-03" }, extra))).result.lines.find(l => l.code === "PHPAID").amount; };
  for (const dates of [[], ["2026-12-25"], ["2027-01-01"], ["2026-12-25", "2027-01-01"]]) near(usual(dates), 160);
  near(usual(["2026-12-25", "2026-12-25"], { holidays: ["2026-12-25"] }), 80);            // two shifts on one holiday are one day
});

test("working days leave out weekends, non-work days and public holidays", () => {
  assert.equal(S.workingDays("2026-12-21", "2026-12-27", [1, 2, 3, 4, 5], ["2026-12-25"]), 4);
  assert.equal(S.workingDays("2026-12-21", "2026-12-27", [1, 2, 3, 4, 5, 6], []), 6);
  assert.equal(S.workingDays("2026-12-21", "2026-12-20", null, []), 0);
});

test("leave taken: hourly paid per day at the usual hours; salaried keeps salary, LWOP takes days off", () => {
  const hourly = S.calculate(EMP, { fields: { HourlyRate: 10 } }, [], [], codes, [], ctx({ hoursPerDay: 8,
    entries: [{ EntryType: "Leave", Code: "REC", Days: 3 }, { EntryType: "Leave", Code: "LWOP", Days: 2 }] }));
  near(hourly.result.gross, 240);
  near(hourly.result.superEmployee, 14.4, 0.01);                                       // leave pay counts for super
  const base = S.calculate(EMP, { fields: { AnnualSalary: 52000 } }, [], [], codes, [], ctx({ paidBy: "Salary" })).result.gross;
  const rec = S.calculate(EMP, { fields: { AnnualSalary: 52000 } }, [], [], codes, [], ctx({ paidBy: "Salary", entries: [{ EntryType: "Leave", Code: "REC", Days: 5 }] }));
  near(rec.result.gross, base);
  const lwop = S.calculate(EMP, { fields: { AnnualSalary: 52000 } }, [], [], codes, [], ctx({ paidBy: "Salary", entries: [{ EntryType: "Leave", Code: "LWOP", Days: 1 }] }));
  near(lwop.result.gross, base - base / 10);
});

test("one-off allowance and deduction on Entries", () => {
  const r = S.calculate(EMP, { fields: { AnnualSalary: 52000 } }, [], [], codes, [], ctx({ paidBy: "Salary",
    entries: [{ EntryType: "Allowance", Code: "EGP", Amount: 100 }, { EntryType: "Deduction", Code: "OTHER", Amount: 30 }] }));
  const base = S.calculate(EMP, { fields: { AnnualSalary: 52000 } }, [], [], codes, [], ctx({ paidBy: "Salary" })).result;
  near(r.result.gross, base.gross + 100);
  near(r.result.otherDeductions, 30);
});

test("leave balances: REC 15, sick 9, LSL 9 working days a year, accrued daily; taken and TOIL counted", () => {
  const pay = { StartDate: "2026-01-01" };
  const yr = S.leaveBalance("REC", pay, null, [], "2027-01-01");
  near(yr.balance, 15);
  near(S.leaveBalance("SLFP", pay, null, [], "2027-01-01").balance, 9);
  near(S.leaveBalance("LSL", pay, null, [], "2026-07-02").balance, 4.5, 0.02);
  const opening = { Opening: 10, AsAt: "2026-12-01" };
  const taken = [{ EntryType: "Leave", Code: "REC", FromDate: "2026-12-08", Days: 3 }, { EntryType: "Leave", Code: "REC", FromDate: "2026-11-20", Days: 9 }];
  const b = S.leaveBalance("REC", pay, opening, taken, "2026-12-14");
  near(b.balance, 10 + 15 * 13 / 365 - 3);                                             // leave before the opening date isn't counted again
  assert.equal(S.leaveBalance("REC", { StartDate: "2026-01-01", EmploymentStatus: "Casual" }, null, [], "2027-01-01").balance, 0, "casuals don't accrue");
  assert.equal(S.leaveBalance("REC", {}, null, [], "2027-01-01").known, false, "no start date or opening balance: unknown");
  const toil = S.leaveBalance("TOIL", pay, null, [{ EntryType: "Overtime", Code: "PH", Hours: 8, Treatment: "TOIL", ToDate: "2026-12-27" },
    { EntryType: "Leave", Code: "TOIL", FromDate: "2027-01-05", Days: 0.5 }], "2027-01-10", 8);
  near(toil.balance, 4);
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

test("non-residents: calculated on the 2027 rules, still stopped on 2026", () => {
  const calc = (fields, r, extra) => S.calculate(EMP, { fields: Object.assign({ Resident: false }, fields) }, [], [], codes, [], ctx(Object.assign({ rules: r }, extra)));
  const days = [{ date: "2027-01-11", hours: 80 }], rules27 = require("../shared/png-payroll-rules-2027.js");
  const pay = f => S.calculate(EMP, { fields: Object.assign({ Resident: false, HourlyRate: 12.5 }, f) }, [], [], codes, days, ctx({ rules: rules27, periodStart: "2027-01-11", periodEnd: "2027-01-24" }));
  near(pay({}).result.tax, 226.9, 0.001);                          // K1,000: 770 x 22% + 230 x 25%
  near(pay({ Dependants: 3 }).result.tax, 226.9, 0.001);           // no dependant credit
  near(pay({ DeclarationLodged: false }).result.tax, 420, 0.001);  // 42% of everything
  near(calc({ AnnualSalary: 52000 }, rules27, { paidBy: "Salary" }).result.gross, 52000 / 365 * 14);
  const old = calc({ HourlyRate: 12.5 }, rules);
  assert.equal(old.result, null);
  assert.match(old.problems[0], /Non-resident tax for 2026/);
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
  assert.equal(S.disbursements({ Branch1: "088-317", Account1: "1" }, 10)[0].branch, "088-317");
});
