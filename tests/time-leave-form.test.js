// Tests for the Leave taken form on Payroll > Entries: typed days (a half day)
// are kept, and can't be more than the working days in the dates.
// Runs wirePayrollEntries from time/payroll-ui.js against a stand-in page.
// Made-up people only (this repo is public).
const { test } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs"), path = require("node:path"), vm = require("node:vm");
const S = require("../time/payroll-setup.js");
const src = fs.readFileSync(path.join(__dirname, "../time/payroll-ui.js"), "utf8").replace(/\r\n/g, "\n");
const at = src.indexOf("function wirePayrollEntries("), fn = src.slice(at, src.indexOf("\n}\n", at) + 3);
const WED = "2027-03-10", THU = "2027-03-11", SUN = "2027-03-14";

// Fills in the form in order, as [field, value], then presses Add.
async function addLeave(code, steps, holidays = []) {
  const els = {}, saved = [];
  let msg = "";
  for (const id of ["Emp", "Code", "From", "To", "Days", "Note", "Bal", "Msg", "Add"])
    els["entLv" + id] = { value: "", on: {}, addEventListener(type, f) { this.on[type] = f; } };
  els.entLvCode.value = code;
  const ctx = vm.createContext({
    PayrollSetup: S, PayrollApproval: { paidBy: f => f.PaidBy },
    document: { getElementById: id => els[id] || null, querySelectorAll: () => [] },
    allEmployees: [{ fields: { EmployeeNumber: "XX0001", PaidBy: "Hours" } }],
    payGroupHolidayDates: () => holidays, employeeWorkDays: () => [1, 2, 3, 4, 5], employeeHoursPerDay: () => 8,
    periodKey: () => "K", currentUserLabel: () => "Test", loadPayGroupPayData: async () => {}, renderPayrollEntriesBody: () => {},
    byEmpNo: (list, n) => (list || []).filter(x => x.fields.Title === n), fmtDateDMY: d => d, esc: String,
    reportRowMsg: (el, text) => { msg = text; }, graphCreateItem: async (list, fields) => { saved.push(fields); },
  });
  vm.runInContext(fn, ctx);
  ctx.wirePayrollEntries("XX", { fields: { PPEStart: "2027-03-08", PPEEnd: "2027-03-21" } }, { entries: [], pay: [], leave: [] }, []);
  for (const [field, value] of [["Emp", "XX0001"], ...steps]) { els["entLv" + field].value = value; els["entLv" + field].on.change(); }
  await els.entLvAdd.on.click();
  return { days: saved.length ? saved[0].Days : null, msg };
}
const oneDay = [["From", WED], ["To", WED]];

test("a typed half day is saved as a half day, for every type of leave", async () => {
  for (const code of S.LEAVE_TAKEN_CODES) assert.equal((await addLeave(code, [...oneDay, ["Days", "0.5"]])).days, 0.5, code);
});

test("days are worked out from the dates, and again if the dates change", async () => {
  assert.equal((await addLeave("REC", oneDay)).days, 1);
  assert.equal((await addLeave("REC", [...oneDay, ["Days", "0.5"], ["To", THU]])).days, 2);
});

test("more days than the dates hold are not saved", async () => {
  const r = await addLeave("REC", [...oneDay, ["Days", "5"]]);
  assert.equal(r.days, null); assert.match(r.msg, /only 1 working day\./);
  const h = await addLeave("REC", [["From", WED], ["To", THU], ["Days", "2"]], [THU]);
  assert.equal(h.days, null, "a public holiday is not a working day");
});

test("no days, or dates with no working days, are not saved", async () => {
  assert.match((await addLeave("REC", [...oneDay, ["Days", ""]])).msg, /Enter the days/);
  const r = await addLeave("REC", [["From", SUN], ["To", SUN], ["Days", "1"]]);
  assert.equal(r.days, null); assert.match(r.msg, /no working days/);
});
