// Tests for CG Time payroll approval / period close (time/payroll-approval.js) - run with:  node --test tests/*.test.js
// Made-up people and addresses only (this repo is public).
const { test } = require("node:test");
const assert = require("node:assert/strict");
const A = require("../time/payroll-approval.js");

const PG = (code, approvers) => ({ id: "pg-" + code, fields: { Title: code, Approvers: approvers } });
const rec = (title, fields, modified) => ({ id: title, lastModifiedDateTime: modified || "2026-12-01T00:00:00Z", fields: Object.assign({ Title: title }, fields) });
const ROWS = [
  { employeeNumber: "CS0001", job: "03", days: [{ date: "2026-11-30", hours: 8 }, { date: "2026-12-01", hours: 7.5 }] },
  { employeeNumber: "CS0002", job: "01", days: [] },
];

test("approver list is read from free text, case and separators ignored", () => {
  assert.deepEqual(A.parseApprovers("Ann@x.com; bob@X.com,  ann@x.com\ncarl@x.com nonsense"), ["ann@x.com", "bob@x.com", "carl@x.com"]);
  assert.deepEqual(A.parseApprovers(""), []);
  assert.deepEqual(A.parseApprovers(null), []);
  assert.equal(A.formatApprovers(" B@x.com ,a@x.com"), "b@x.com; a@x.com");
});

test("only listed approvers may approve a Pay Group", () => {
  const cs = PG("CS", "ann@x.com; bob@x.com");
  assert.equal(A.isApprover(cs, "BOB@x.com"), true);
  assert.equal(A.isApprover(cs, "eve@x.com"), false);
  assert.equal(A.isApprover(PG("DRW", ""), "ann@x.com"), false, "no approvers set means nobody can approve");
  assert.equal(A.isApprover(cs, ""), false);
  assert.equal(A.isApprover(null, "ann@x.com"), false);
});

test("one record per period + Pay Group; newest wins if duplicated", () => {
  assert.equal(A.recordTitle("2026-25", "cs"), "2026-25|CS");
  const list = [
    rec("2026-25|CS", { Status: "Approved" }, "2026-12-01T00:00:00Z"),
    rec("2026-25|CS", { Status: "Closed" }, "2026-12-05T00:00:00Z"),
    rec("2026-25|DRW", { Status: "Approved" }),
  ];
  assert.equal(A.findRecord(list, "2026-25", "CS").fields.Status, "Closed");
  assert.equal(A.findRecord(list, "2026-24", "CS"), null);
});

test("fingerprint changes with the hours, not with ordering or zero-hour days", () => {
  const fp = A.fingerprint(ROWS);
  assert.match(fp, /^[0-9a-f]{16}$/);
  const reordered = [ROWS[1], { ...ROWS[0], days: ROWS[0].days.slice().reverse().concat([{ date: "2026-12-02", hours: 0 }]) }];
  assert.equal(A.fingerprint(reordered), fp);
  const edited = [{ ...ROWS[0], days: [{ date: "2026-11-30", hours: 8 }, { date: "2026-12-01", hours: 7.75 }] }, ROWS[1]];
  assert.notEqual(A.fingerprint(edited), fp, "an hours change must show");
  const jobChanged = [{ ...ROWS[0], job: "04" }, ROWS[1]];
  assert.notEqual(A.fingerprint(jobChanged), fp, "the Job# is in the CSV, so it counts");
  const employeeAdded = ROWS.concat([{ employeeNumber: "CS0003", job: "", days: [] }]);
  assert.notEqual(A.fingerprint(employeeAdded), fp, "a new Employee in the Pay Group counts");
});

test("status: Pending -> Approved -> Changed when figures move -> Closed", () => {
  const fp = A.fingerprint(ROWS);
  assert.equal(A.status(null, fp), "Pending");
  assert.equal(A.status(rec("t", { Status: "Pending" }), fp), "Pending");
  assert.equal(A.status(rec("t", { Status: "Approved", Fingerprint: fp }), fp), "Approved");
  assert.equal(A.status(rec("t", { Status: "Approved", Fingerprint: fp }), "something-else"), "Changed");
  assert.equal(A.status(rec("t", { Status: "Approved" }), fp), "Changed", "an approval with no fingerprint is never trusted");
  assert.equal(A.status(rec("t", { Status: "Closed", Fingerprint: fp }), "something-else"), "Closed", "Closed is final");
  assert.equal(A.closedButDiffers(rec("t", { Status: "Closed", Fingerprint: fp }), "something-else"), true);
  assert.equal(A.closedButDiffers(rec("t", { Status: "Closed", Fingerprint: fp }), fp), false);
});

test("CSV only once approved (or closed)", () => {
  assert.equal(A.canDownload("Pending"), false);
  assert.equal(A.canDownload("Changed"), false);
  assert.equal(A.canDownload("Approved"), true);
  assert.equal(A.canDownload("Closed"), true);
});

test("Close needs a current approval and a period that has ended", () => {
  const period = { fields: { PPEStart: "2026-11-30", PPEEnd: "2026-12-13" } };
  assert.match(A.closeBlockReason("Pending", period, "2026-12-14"), /Approve/);
  assert.match(A.closeBlockReason("Changed", period, "2026-12-14"), /Approve/);
  assert.match(A.closeBlockReason("Approved", period, "2026-12-13"), /hasn't ended/);
  assert.equal(A.closeBlockReason("Approved", period, "2026-12-14"), "");
  assert.match(A.closeBlockReason("Closed", period, "2026-12-20"), /already closed/);
});

test("a closed period locks its Pay Group, and the Employees it held when closed", () => {
  const list = [
    rec("2026-25|CS", { PayGroup: "CS", Status: "Closed", Employees: "CS0001, CS0002" }),
    rec("2026-25|DRW", { PayGroup: "DRW", Status: "Approved", Employees: "" }),
  ];
  assert.ok(A.lockFor(list, "2026-25", "cs", "CS0009"), "anyone now in CS");
  assert.ok(A.lockFor(list, "2026-25", "DRW", "cs0002"), "moved from CS to DRW after closing - still locked");
  assert.equal(A.lockFor(list, "2026-25", "DRW", "DRW0001"), null, "DRW only approved, not closed");
  assert.equal(A.lockFor(list, "2026-24", "CS", "CS0001"), null, "other periods untouched");
  assert.equal(A.lockFor(list, "", "CS", "CS0001"), null, "no period covers the day");
  assert.equal(A.lockFor([rec("2026-250|CS", { PayGroup: "CS", Status: "Closed" })], "2026-25", "CS", "x"), null, "period keys match exactly");
});

test("stamps are local text, shown dd-mm-yyyy", () => {
  assert.equal(A.stamp(new Date(2026, 11, 4, 9, 5)), "2026-12-04 09:05");
  assert.equal(A.displayStamp("2026-12-04 09:05"), "04-12-2026 09:05");
  assert.equal(A.displayStamp(""), "");
});

test("Paid By: only an explicit Salary is salaried; blank or anything else is Hours", () => {
  assert.equal(A.paidBy({ PaidBy: "Salary" }), "Salary");
  assert.equal(A.paidBy({ PaidBy: " salary " }), "Salary");
  assert.equal(A.paidBy({ PaidBy: "Hours" }), "Hours");
  assert.equal(A.paidBy({}), "Hours", "Employees set up before the column existed stay on Hours");
  assert.equal(A.paidBy({ PaidBy: null }), "Hours");
  assert.equal(A.paidBy(null), "Hours");
  assert.equal(A.isSalaried({ PaidBy: "Salary" }), true);
  assert.equal(A.isSalaried({ PaidBy: "" }), false);
});

test("duplicate Employee#s are found, ignoring case and spaces", () => {
  const E = n => ({ fields: { EmployeeNumber: n } });
  assert.deepEqual(A.duplicateNumbers([E("CS0001"), E(" cs0001 "), E("CS0002"), E(""), E(null)]), ["CS0001"]);
  assert.deepEqual(A.duplicateNumbers([E("CS0001"), E("CS0002")]), []);
  assert.deepEqual(A.duplicateNumbers(null), []);
});

test("a Pay Group with hourly Employees but no hours can't be approved", () => {
  const rows = [{ employee: { fields: { EmployeeNumber: "XX001" } }, hours: 0, days: [] }];
  assert.equal(A.noHoursToPay(rows, 0), true);
  assert.equal(A.noHoursToPay(rows, 7.5), false);
  assert.equal(A.noHoursToPay([], 0), false, "salaried-only Pay Groups are unaffected");
  assert.match(A.NO_HOURS_MESSAGE, /upload the timesheets/);
});
