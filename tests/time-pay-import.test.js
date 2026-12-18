// Tests for CG Time's pay set-up import (time/pay-import.js) - run with:  node --test tests/*.test.js
// Made-up people, accounts and amounts only (this repo is public).
const { test } = require("node:test");
const assert = require("node:assert/strict");
const P = require("../time/pay-import.js");
const S = require("../time/payroll-setup.js");
const engine = require("../shared/png-payroll.js");
const rules = require("../shared/png-payroll-rules.js");

const codes = Object.fromEntries(S.DEFAULT_CODES.map(c => [c.code, S.codeFromItem({ id: c.code, fields: {
  Title: c.code, Description: c.description, CodeType: c.type, Taxable: c.taxable !== false, Cash: c.cash !== false,
  Superable: !!c.superable, InLeavePay: !!c.inLeavePay, DeductionKind: c.kind || "", IsActive: true } })]));
const periods = [{ id: "p1", fields: { PayNumber: 25, PPEStart: "2026-11-23", PPEEnd: "2026-12-06T00:00:00Z" } }];
const ctx = extra => Object.assign({ payGroup: "XX", employees: [], pay: [], items: [], loans: [], leave: [], entries: [], codes, periods,
  periodKey: p => `${p.fields.PayNumber}-2026` }, extra);

const book = {
  Employees: [
    ["Employee#", "Name", "Job#", "Pay Group", "Paid By", "Hourly Rate", "Annual Salary", "Dependants", "Super Member", "Pay Method",
      "Bank1", "Branch1", "Account1", "Account Name1", "Bank2", "Branch2", "Account2", "Amount2", "Something else"],
    ["xx001", "Ana Tester", "01", "XX", "Hours", 5.5, "", "", "Yes", "Bank", "BSP", "088317", "0000111222", "Ana Tester", "Westpac", "038-008", "6000333444", 50, "ignored"],
    ["XX002", "Ben Sample", "01", "XX", "Salary", "", "52,142.86", 2, "No", "Cash"],
    ["XX003", "Cal Other", "01", "YY", "Hours", 6],
    ["XX001", "Ana Twice"],
  ],
  Deductions: [["Employee#", "Code", "Amount", "Start Date"], ["XX001", "S1", 20, "23/11/2026"], ["XX001", "SLOAN", 50, ""], ["XX009", "S1", 20, ""]],
  Loans: [["Employee#", "Code", "Repayment", "Balance owing", "aPay ref"], ["XX001", "SLOAN", 100, 450, "A1"], ["XX002", "RCASH", 50, "", "A2"]],
  Leave: [["Employee#", "Leave Type", "Opening", "As At"], ["XX001", "REC", 11.5, "06-DEC-2026"]],
  Entries: [["Employee#", "PPE End", "Entry Type", "Code", "Hours", "Days", "Amount", "From Date"],
    ["XX001", "2026-12-06", "Leave", "SLFP", "", 2, "", "2026-11-30"],
    ["XX001", "2026-12-06", "Allowance", "SAL", 7.75, "", "", "2026-11-09"],
    ["XX001", "2026-11-22", "Allowance", "EGP", "", "", 100, ""]],
  "aPay Results": [["Employee#", "Gross", "Tax", "Super", "Net"], ["XX001", 100, 0, 6, 94]],
};

test("reads values the way people type them", () => {
  assert.equal(P.toDate("06-DEC-2026"), "2026-12-06");
  assert.equal(P.toDate("23/11/2026"), "2026-11-23");
  assert.equal(P.toDate(46362), "2026-12-06");
  assert.equal(P.toDate("next week"), null);
  assert.equal(P.toNum("K1,234.50"), 1234.5);
  assert.equal(P.toYesNo("y"), true);
  assert.equal(P.branch("088317"), "088-317");
});

test("workbook: finds the sheets by name and reads rows", () => {
  const d = P.readWorkbook(book);
  assert.deepEqual(d.found, ["Employees", "Deductions", "Loans", "Leave", "Entries", "aPay Results"]);
  assert.equal(d.employees.length, 4);
  assert.equal(d.employees[0].employeeNumber, "XX001");
  assert.equal(d.employees[0].Branch1, "088-317");
  assert.equal(d.employees[0].Account1, "0000111222", "account numbers keep their leading zeros");
  assert.equal(d.employees[1].AnnualSalary, 52142.86);
  assert.equal(d.employees[1].SuperMember, false);
  assert.equal(d.leave[0].AsAt, "2026-12-06");
  assert.deepEqual(P.readWorkbook({ Sheet1: [["a"]] }).found, []);
});

test("plan: adds new Employees, sets up pay, and leaves out what doesn't fit", () => {
  const p = P.plan(P.readWorkbook(book), ctx());
  assert.deepEqual(p.employees.map(e => e.employeeNumber), ["XX001", "XX002"]);
  assert.equal(p.employees[1].fields.PaidBy, "Salary");
  assert.equal(p.employees[0].fields.PaidBy, undefined, "blank Paid By means Hours");
  assert.ok(p.problems.some(m => /XX003.*Pay Group YY/.test(m)));
  assert.ok(p.problems.some(m => /XX001.*listed twice/.test(m)));
  assert.equal(p.pay.length, 2);
  assert.equal(p.pay[0].action, "create");
  assert.equal(p.pay[0].fields.Amount2, 50);
  assert.deepEqual(p.pay[1].warnings, [], "cash: no account needed");
  assert.ok(p.problems.some(m => /SLOAN is a loan code/.test(m)));
  assert.ok(p.problems.some(m => /XX009/.test(m)));
  assert.ok(p.problems.some(m => /no CG Time Pay Period ends on 2026-11-22/.test(m)));
  assert.equal(p.entries.length, 2);
  assert.equal(p.entries[0].fields.PayPeriodKey, "25-2026");
});

test("plan: a loan with no balance goes in as one repayment, flagged", () => {
  const p = P.plan(P.readWorkbook(book), ctx());
  const known = p.loans.find(l => l.code === "SLOAN"), unknown = p.loans.find(l => l.code === "RCASH");
  assert.equal(known.fields.Principal, 450);
  assert.equal(unknown.fields.Principal, 50);
  assert.match(unknown.fields.Note, /BALANCE NOT KNOWN/);
  assert.ok(p.warnings.some(w => /XX002 RCASH/.test(w)));
});

test("plan: running it again changes nothing that's already there", () => {
  const p1 = P.plan(P.readWorkbook(book), ctx());
  const asItems = (list, extra) => list.map((x, i) => ({ id: "i" + i, fields: Object.assign({}, x.fields, extra) }));
  const emps = p1.employees.map((e, i) => ({ id: "e" + i, fields: e.fields }));
  const p2 = P.plan(P.readWorkbook(book), ctx({ employees: emps, pay: asItems(p1.pay), items: asItems(p1.items),
    loans: asItems(p1.loans), leave: asItems(p1.leave, { AsAt: "2026-12-06T00:00:00Z" }), entries: asItems(p1.entries) }));
  assert.equal(p2.writes, 0, JSON.stringify(p2.counts));
  assert.equal(p2.employees.length, 0);
});

test("plan: a changed rate is an update; blank cells don't clear what's on file", () => {
  const d = P.readWorkbook({ Employees: [["Employee#", "Hourly Rate", "Dependants"], ["XX001", 6, ""]] });
  const p = P.plan(d, ctx({ employees: [{ id: "e1", fields: { EmployeeNumber: "XX001", PayGroup: "XX", Title: "Ana" } }],
    pay: [{ id: "p1", fields: { Title: "XX001", HourlyRate: 5.5, Dependants: 2, Account1: "1", Branch1: "088-317" } }] }));
  assert.equal(p.pay[0].action, "update");
  assert.deepEqual(p.pay[0].changes, ["HourlyRate"]);
  assert.equal(p.pay[0].fields.Dependants, undefined);
});

test("hours from an earlier pay: an Allowance entry with code SAL pays Hours x rate", () => {
  const pay = { fields: { HourlyRate: 5, Dependants: 0 } };
  const entries = [{ fields: { EntryType: "Allowance", Code: "SAL", Hours: 7.75, FromDate: "2026-11-09" } }];
  const c = S.calculate({ fields: {} }, pay, [], [], codes, [{ date: "2026-11-24", hours: 8 }],
    { periodStart: "2026-11-23", periodEnd: "2026-12-06", overtimePolicy: "Not paid", paidBy: "Hours", engine, rules, entries });
  assert.equal(c.result.gross, 78.75);
  assert.equal(c.result.superEmployee, 4.72, "super is on it too, as aPay does");
  assert.ok(c.result.lines.some(l => /from an earlier pay \(2026-11-09\)/.test(l.label)));
});

test("compare with aPay: within 2 toea is a match", () => {
  const res = [
    { employeeNumber: "XX001", result: { gross: 100.01, tax: 0, superEmployee: 6, superExtra: 0, superEmployer: 8.4, otherDeductions: 0, sacrifice: 0, net: 94.01 } },
    { employeeNumber: "XX002", result: { gross: 200, tax: 10, superEmployee: 12, superExtra: 0, superEmployer: 16.8, otherDeductions: 0, sacrifice: 0, net: 178 } },
    { employeeNumber: "XX004", result: { gross: 1, tax: 0, superEmployee: 0, superExtra: 0, superEmployer: 0, otherDeductions: 0, sacrifice: 0, net: 1 } },
  ];
  const apay = P.readWorkbook({ "aPay Results": [["Employee#", "Gross", "Tax", "Net"], ["XX001", 100, 0, 94], ["XX002", 200, 12, 176], ["XX003", 5, 0, 5]] }).apay;
  const c = P.compare(res, apay);
  assert.equal(c.match, 1);
  assert.equal(c.differ, 1);
  assert.deepEqual(c.rows.find(r => r.employeeNumber === "XX002").off, ["tax", "net"]);
  assert.equal(c.cgOnly, 1);
  assert.deepEqual(c.apayOnly, ["XX003"]);
  assert.equal(c.totals.net.apay, 270);
});

test("plan: a balance added to the file later corrects a loan that went in without one", () => {
  const first = P.plan(P.readWorkbook(book), ctx());
  const loans = first.loans.map((l, i) => ({ id: "l" + i, fields: Object.assign({}, l.fields) }));
  const withBalance = JSON.parse(JSON.stringify(book));
  withBalance.Loans[2][3] = 650;   // XX002 RCASH now has its balance owing
  const p = P.plan(P.readWorkbook(withBalance), ctx({ loans, employees: first.employees.map((e, i) => ({ id: "e" + i, fields: e.fields })) }));
  const upd = p.loans.filter(l => l.action === "update");
  assert.equal(upd.length, 1);
  assert.equal(upd[0].code, "RCASH");
  assert.equal(upd[0].fields.Principal, 650);
  assert.doesNotMatch(upd[0].fields.Note, /BALANCE NOT KNOWN/);
  assert.equal(upd[0].fields.Note, "aPay ref A2");
  assert.equal(p.loans.find(l => l.fields.Code === "SLOAN").action, "same", "a loan whose balance hasn't changed is left alone");
});
