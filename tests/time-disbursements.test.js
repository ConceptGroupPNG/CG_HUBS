// Tests for Payroll -> Disbursements (time/disbursements.js). Made-up people and accounts only.
const { test } = require("node:test");
const assert = require("node:assert/strict");
const D = require("../time/disbursements.js");
const B = require("../time/bank-file.js");

const res = (o) => Object.assign({ gross: 0, taxable: 0, tax: 0, superBase: 0, superEmployee: 0, superExtra: 0, superEmployer: 0, sacrifice: 0, deductions: [], lines: [], net: 0 }, o);
const rows = [
  { num: "XX001", name: "Ana", pay: { SuperFund: "Nasfund", SuperMemberNo: "N1" },
    result: res({ gross: 1000, taxable: 1000, tax: 50, superBase: 1000, superEmployee: 60, superEmployer: 84, deductions: [{ code: "S1", kind: "external", amount: 20 }, { code: "SLOAN", kind: "internal", amount: 100 }], net: 770 }),
    disbursements: [{ method: "Bank", bank: "BSP", branch: "088-317", account: "111", amount: 720 }, { method: "Bank", bank: "Westpac", branch: "038-008", account: "222", amount: 50 }] },
  { num: "XX002", name: "Ben", pay: { SuperFund: "Nasfund" },
    result: res({ gross: 500, taxable: 500, superBase: 500, superEmployee: 30, superEmployer: 42, lines: [{ cash: false, amount: 100 }], gross: 600, net: 470 }),
    disbursements: [{ method: "Cash", amount: 470 }] },
  { num: "XX003", name: "Cal", problems: ["No pay details yet."], result: null },
];
const codes = { S1: { description: "TISA savings", payeeName: "TISA", payeeBranch: "088-950", payeeAccount: "999", payeeReference: "S1-XX" }, SLOAN: { description: "Staff loan" } };

test("disbursements: groups bank, cash, tax, super, payees and kept deductions", () => {
  const d = D.build(rows, codes, a => B.cashBreakdown(a, false));
  assert.deepEqual(d.banks.map(b => [b.bank, b.total]), [["BSP", 720], ["Westpac", 50]]);
  assert.equal(d.cashTotal, 470);
  assert.deepEqual(d.cash[0].notes, { K50: 9, K20: 1 });
  assert.equal(d.notes.K50, 9);
  assert.equal(d.taxTotal, 50);
  assert.equal(d.funds[0].fund, "Nasfund");
  assert.equal(d.funds[0].employee, 90);
  assert.equal(d.funds[0].employer, 126);
  assert.equal(d.payees[0].payee, "TISA");
  assert.equal(d.payees[0].total, 20);
  assert.equal(d.kept[0].code, "SLOAN");
  assert.deepEqual(d.left.map(l => l.num), ["XX003"]);
});

test("disbursements: everything adds back to the gross", () => {
  const d = D.build(rows, codes, a => B.cashBreakdown(a, false));
  assert.equal(d.totals.gross, 1600);
  assert.equal(d.check.diff, 0, JSON.stringify(d.check));
  assert.equal(d.check.netDiff, 0);
  assert.equal(d.check.outflow, 720 + 50 + 470 + 50 + 90 + 126 + 20);
});
