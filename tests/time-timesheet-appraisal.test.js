// Tests for the timesheet appraisal checks (time/timesheet-appraisal.js). Made-up people only.
const { test } = require("node:test");
const assert = require("node:assert/strict");
const A = require("../time/timesheet-appraisal.js");

const day = (date, timeIn, timeOut, breakH, hours) => {
  const [a, b] = timeIn.split(":").map(Number), [c, d] = timeOut.split(":").map(Number);
  let m = (c * 60 + d) - (a * 60 + b); if (m <= 0) m += 1440;
  return { date, timeIn, timeOut, totalHours: m / 60, breakHours: breakH, hours: hours != null ? hours : m / 60 - breakH };
};
const fortnight = (fn) => Array.from({ length: 14 }, (_, i) => fn(new Date(Date.UTC(2026, 11, 7 + i)).toISOString().slice(0, 10), i)).filter(Boolean);
const base = { payGroup: "XX", periodStart: "2026-12-07", periodEnd: "2026-12-20", overtimePolicy: "Approved only" };

test("finds back-to-back shifts, long days, long breaks and short days", () => {
  const r = A.check(Object.assign({}, base, { rows: [
    { employeeNumber: "XX001", name: "Ana", days: [day("2026-12-09", "06:00", "05:59", 59 / 60, 23), day("2026-12-10", "06:00", "20:00", 0.5), day("2026-12-11", "06:00", "22:00", 4.5), day("2026-12-12", "08:00", "09:30", 0)] },
  ] }));
  const codes = r.findings.map(f => f.code);
  assert.ok(codes.includes("back-to-back"));
  assert.ok(codes.includes("long-day"));
  assert.ok(codes.includes("long-break"));
  assert.ok(codes.includes("short-day"));
  assert.equal(r.findings[0].severity, "high", "the most serious come first");
  assert.match(r.findings.find(f => f.code === "back-to-back").detail, /23:00 paid/);
});

test("no day off, days in a row, and public holidays depend on the overtime rule", () => {
  const rows = [{ employeeNumber: "XX002", name: "Ben", days: fortnight(d => day(d, "07:00", "15:30", 0.5)) }];
  const approved = A.check(Object.assign({}, base, { rows, holidays: ["2026-12-15"] }));
  assert.ok(approved.findings.some(f => f.code === "no-day-off"));
  const run = A.check(Object.assign({}, base, { rows: [{ employeeNumber: "XX009", name: "Gus", days: fortnight((d, i) => i !== 9 && day(d, "07:00", "15:30", 0.5)) }] }));
  assert.match(run.findings.find(f => f.code === "days-in-a-row").detail, /9 days in a row \(to 2026-12-15\)/);
  assert.match(approved.findings.find(f => f.code === "public-holiday").detail, /needs an Entry/);
  const notPaid = A.check(Object.assign({}, base, { overtimePolicy: "Not paid", rows, holidays: ["2026-12-15"] }));
  assert.match(notPaid.findings.find(f => f.code === "public-holiday").detail, /ordinary rate/);
});

test("no days, salaried hours, high hours and a big change from last pay", () => {
  const r = A.check(Object.assign({}, base, {
    rows: [{ employeeNumber: "XX003", name: "Cal", days: fortnight((d, i) => i % 7 !== 6 && day(d, "06:00", "16:00", 0.5)) }],
    noDays: [{ employeeNumber: "XX004", name: "Dan" }],
    salaried: [{ employeeNumber: "XX005", name: "Eve", days: [day("2026-12-08", "08:00", "17:00", 1)] }],
    previous: { XX003: 60 },
  }));
  const by = c => r.findings.find(f => f.code === c);
  assert.ok(by("no-days"));
  assert.match(by("salaried-hours").detail, /8:00 on 1 day/);
  assert.match(by("high-hours").detail, /114:00/);
  assert.match(by("change").detail, /\+90%/);
  assert.equal(r.summary.employees, 1);
  assert.equal(r.summary.hours, 114);
});

test("an ordinary fortnight has nothing to report, and the prompt says so", () => {
  const r = A.check(Object.assign({}, base, { rows: [{ employeeNumber: "XX006", name: "Fay", days: fortnight((d, i) => [5, 6, 12, 13].includes(i) ? null : day(d, "08:00", "16:30", 0.5)) }] }));
  assert.deepEqual(r.findings, []);
  const p = A.promptText(r);
  assert.match(p, /Pay Group: XX/);
  assert.match(p, /- none/);
  assert.ok(A.SCHEMA.required.includes("items"));
});

test("no timesheets loaded at all gives one finding, not one per Employee", () => {
  const noDays = Array.from({ length: 40 }, (_, i) => ({ employeeNumber: "XX" + (100 + i), name: "Person " + i }));
  const r = A.check(Object.assign({}, base, { rows: [], noDays }));
  assert.equal(r.findings.length, 1);
  assert.equal(r.findings[0].code, "no-timesheets");
  assert.match(r.findings[0].detail, /none of the 40/);
  assert.match(A.promptText(r), /- \[high\] No timesheets loaded/);
  // Some days loaded: the ones without days are still named one by one.
  const some = A.check(Object.assign({}, base, { rows: [{ employeeNumber: "XX001", name: "Ana", days: [day("2026-12-08", "08:00", "16:30", 0.5)] }], noDays: noDays.slice(0, 2) }));
  assert.equal(some.findings.filter(f => f.code === "no-days").length, 2);
});
