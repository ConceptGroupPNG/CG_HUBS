// Tests for the Westpac PNG payroll bank file (time/bank-file.js) - run with:  node --test tests/*.test.js
// Made-up employer, people and accounts only (this repo is public). The layout has also been checked
// byte for byte against a real aPay file outside the repo.
const { test } = require("node:test");
const assert = require("node:assert/strict");
const B = require("../time/bank-file.js");

const settings = { userName: "Example Co EFPAY", userId: "123", description: "EXAMPLE", debitBranch: "038-008",
  debitAccount: "6000000000001", debitName: "Example Co Ltd", remitter: "EXAMPLE CO LTD", processDate: "2026-12-30", ppeEnd: "2026-12-27" };
const credits = [
  { branch: "088317", account: "1000000002", name: "Test Two", amount: 250.5, reference: B.employeeReference("EX002", "2026-12-27") },
  { branch: "038-008", account: "6000000009", name: "Test One", amount: 100, reference: B.employeeReference("EX001", "2026-12-27") },
  { branch: "088-951", account: "1000061109", name: "Example Savings Society", amount: 30, reference: "S1-EXSTAFF", payee: true },
  { branch: "088-950", account: "1001787413", name: "Example Super S&L", amount: 20, reference: "DNSLS-EXSTAFF", payee: true },
];

test("every line is 132 characters; CRLF; the trailer ends CR CR LF like aPay's", () => {
  const out = B.build(settings, credits);
  assert.deepEqual(out.problems, []);
  assert.ok(out.lines.every(l => l.length === 132), out.lines.map(l => l.length).join(","));
  assert.ok(out.text.endsWith("\r\r\n"));
  assert.equal(out.text.split("\r\n").length, out.lines.length + 1);   // + the empty piece after the last CRLF
});

test("header, credits, balancing debit and trailer", () => {
  const out = B.build(settings, credits);
  const [h, ...rest] = out.lines;
  assert.equal(h.slice(0, 23), "0                 01WBC");
  assert.equal(h.slice(30, 62), "Example Co EFPAY          000123");
  assert.equal(h.slice(74, 82), "20261230");
  const det = rest.filter(l => l[0] === "1"), t = rest[rest.length - 1];
  assert.equal(det.length, 5);
  // Employees by branch + account, then payees by reference, then the debit.
  assert.deepEqual(det.map(l => l.slice(1, 8)), ["038-008", "088-317", "088-950", "088-951", "038-008"]);
  assert.deepEqual(det.map(l => l.slice(24, 26)), ["53", "53", "53", "53", "13"]);
  assert.equal(det[1].slice(8, 23), "000001000000002");
  assert.equal(det[1].slice(26, 36), "0000025050");
  assert.equal(det[1].slice(68, 86), "EX002   2026 12 27");
  assert.equal(det[1].slice(86, 132), "038-008006000000000001EXAMPLE CO LTD  20261230");
  assert.equal(det[4].slice(26, 36), "0000040050");                       // 100 + 250.50 + 30 + 20
  assert.equal(det[4].slice(68, 86), "PAYROLL 2026 12 27");
  assert.equal(t.slice(0, 50), "7999-999            000000000000000400500000040050");
  assert.equal(t.slice(74, 80), "000005");
  assert.equal(out.totalCredits, 400.5);
});

test("problems instead of a bad file: branch codes, accounts, settings", () => {
  const out = B.build(Object.assign({}, settings, { userId: "", debitAccount: "" }),
    [{ branch: "88-317", account: "12", name: "No Branch", amount: 5 }, { branch: "088-317", account: "", name: "No Account", amount: 5 }]);
  assert.equal(out.problems.length, 4);
  assert.ok(out.problems.some(p => /No Branch.*088-317/.test(p)));
  assert.ok(out.problems.some(p => /No Account.*account number/.test(p)));
  assert.equal(B.build(settings, [{ branch: "088-317", account: "1", name: "Zero", amount: 0 }]).count, 1, "nothing paid, only the debit line");
});

test("names lose characters the bank may refuse; long ones are cut at 32", () => {
  const out = B.build(settings, [{ branch: "038-008", account: "1", name: "Zoë  O'Neil–Smith Xxxxxxxxxxxxxxxxxxxxxxxx", amount: 1, reference: "EX9" }]);
  assert.equal(out.lines[1].slice(36, 68), "Zoe O'Neil Smith Xxxxxxxxxxxxxxx");
});

test("branch codes, references, file name, cash breakdown", () => {
  assert.equal(B.branch("088 317"), "088-317");
  assert.equal(B.employeeReference("DRW1", "2026-11-22"), "DRW1    2026 11 22");
  assert.equal(B.fileName("drw", "2026-11-22"), "Bank_file_DRW_PPE_22.11.26.txt");
  assert.equal(B.fileName("drw", "2026-11-22", true), "DRAFT_Bank_file_DRW_PPE_22.11.26.txt");
  assert.deepEqual(B.cashBreakdown(388.87), { K50: 7, K20: 1, K10: 1, K5: 1, K2: 1, K1: 1, "50t": 1, "20t": 1, "10t": 1, "5t": 1, "2t": 1 });
  assert.deepEqual(B.cashBreakdown(150, true), { K100: 1, K50: 1 });
});
