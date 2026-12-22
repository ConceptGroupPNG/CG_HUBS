/* =====================================================================
   CG TIME - Payroll approval and period close (per Pay Group)
   ---------------------------------------------------------------------
   For each Pay Period and Pay Group:

     Pending  --Approve-->  Approved  --Close Pay Period-->  Closed
                               |
                               +-- any change to the hours  -> Changed
                                   (must be approved again)

   - Only the Pay Group's approvers (CG_PayGroups.Approvers, a list of
     email addresses) can Approve, Withdraw an approval, or Close.
   - The Payroll CSV can be downloaded only while Approved (or Closed).
   - An approval is tied to the figures it approved (a fingerprint of
     every Employee#, Job# and day's hours in the export). If anything
     changes them afterwards - a manual edit, an Excel upload, a late
     biometric punch - the approval no longer matches and the Pay Group
     shows "Changed since approval" until it is approved again.
   - Closed is final: that Pay Group's timesheets for the period can no
     longer be changed in CG Time, and it cannot be re-opened (corrections
     go into the next period).

   Paid By (CG_Employees.PaidBy): "Hours" (blank counts as Hours) or
   "Salary". Salaried Employees still have their time recorded for
   attendance, but their hours are ignored for pay: they are left out
   of the Payroll CSV and out of what an approval covers.

   One CG_PayrollApprovals row per Pay Period + Pay Group, Title
   "<period key>|<Pay Group>" (e.g. "2026-25|CS").

   Nothing here talks to SharePoint. Works in the browser
   (window.PayrollApproval) and in Node (module.exports) for the tests.
   ===================================================================== */
(function (global) {
  "use strict";

  const LIST = "CG_PayrollApprovals";
  const STATUS = { PENDING: "Pending", APPROVED: "Approved", CHANGED: "Changed", CLOSED: "Closed" };

  const up = s => String(s == null ? "" : s).trim().toUpperCase();
  const low = s => String(s == null ? "" : s).trim().toLowerCase();

  // How an Employee is paid (CG_Employees.PaidBy). Anything other than
  // "Salary" - including blank, for everyone set up before this column
  // existed - counts as Hours, so nobody drops out of the CSV by accident.
  const PAID_BY = { HOURS: "Hours", SALARY: "Salary" };
  function paidBy(fields) {
    return low((fields || {}).PaidBy) === "salary" ? PAID_BY.SALARY : PAID_BY.HOURS;
  }
  function isSalaried(fields) { return paidBy(fields) === PAID_BY.SALARY; }

  // Employee#s used by more than one Employee (ignoring case and spaces).
  // Two Employees sharing a number would both pick up that number's time
  // records - paying the same hours twice - so a Pay Group with one can't
  // be approved. employees: SharePoint items ({ fields: { EmployeeNumber } }).
  function duplicateNumbers(employees) {
    const seen = {};
    (employees || []).forEach(e => {
      const n = up(((e || {}).fields || {}).EmployeeNumber);
      if (n) seen[n] = (seen[n] || 0) + 1;
    });
    return Object.keys(seen).filter(n => seen[n] > 1).sort();
  }

  // "a@x.com; B@x.com, c@x.com" -> ["a@x.com", "b@x.com", "c@x.com"]
  function parseApprovers(text) {
    return String(text == null ? "" : text)
      .split(/[\s,;]+/)
      .map(low)
      .filter(s => s && s.includes("@"))
      .filter((s, i, a) => a.indexOf(s) === i);
  }

  // Tidy form for saving back to SharePoint.
  function formatApprovers(text) { return parseApprovers(text).join("; "); }

  // Hourly Employees in the Pay Group but not one hour to pay: the
  // timesheets haven't been loaded yet, so there's nothing to approve.
  // (A Pay Group of salaried Employees only can still be approved.)
  const NO_HOURS_MESSAGE = "No hours to pay yet — upload the timesheets first.";
  function noHoursToPay(rows, grandTotal) { return (rows || []).length > 0 && !(Number(grandTotal) > 0); }

  function isApprover(payGroupItem, email) {
    if (!payGroupItem || !email) return false;
    return parseApprovers((payGroupItem.fields || {}).Approvers).includes(low(email));
  }

  function recordTitle(periodKey, payGroup) { return `${periodKey}|${up(payGroup)}`; }

  // The CG_PayrollApprovals row for one period + Pay Group (newest if, by
  // accident, there are two).
  function findRecord(approvals, periodKey, payGroup) {
    const title = recordTitle(periodKey, payGroup);
    const hits = (approvals || []).filter(a => (a.fields || {}).Title === title);
    if (!hits.length) return null;
    return hits.sort((a, b) => String(b.lastModifiedDateTime || "").localeCompare(String(a.lastModifiedDateTime || "")))[0];
  }

  // A short, stable fingerprint of exactly what the Payroll CSV would hold
  // for a Pay Group: every Employee# (with its Job#) and each day's hours.
  // rows: [{ employeeNumber, job, days: [{ date, hours }] }]
  function fingerprint(rows) {
    const text = (rows || [])
      .map(r => {
        const days = (r.days || [])
          .filter(d => Math.round((Number(d.hours) || 0) * 100) !== 0)
          .map(d => `${String(d.date).slice(0, 10)}=${(Number(d.hours) || 0).toFixed(2)}`)
          .sort()
          .join(",");
        return `${up(r.employeeNumber)}/${String(r.job || "").trim()}:${days}`;
      })
      .sort()
      .join(";");
    // FNV-1a, 32-bit, twice with different seeds -> 16 hex characters.
    const h = seed => {
      let x = seed >>> 0;
      for (let i = 0; i < text.length; i++) { x ^= text.charCodeAt(i); x = Math.imul(x, 16777619) >>> 0; }
      return x.toString(16).padStart(8, "0");
    };
    return h(2166136261) + h(0x9747b28c);
  }

  // Where a Pay Group stands for a period, given its record (or null) and
  // the fingerprint of the figures as they are right now.
  function status(record, currentFingerprint) {
    const f = record ? (record.fields || {}) : null;
    if (!f || !f.Status || f.Status === STATUS.PENDING) return STATUS.PENDING;
    if (f.Status === STATUS.CLOSED) return STATUS.CLOSED;
    if (f.Status === STATUS.APPROVED) {
      return f.Fingerprint && f.Fingerprint === currentFingerprint ? STATUS.APPROVED : STATUS.CHANGED;
    }
    return STATUS.PENDING;
  }

  // Closed, but the figures no longer match what was approved - only
  // possible through something outside CG Time (e.g. a device punch the
  // bridge sent late). Shown as a warning; never re-opens the period.
  function closedButDiffers(record, currentFingerprint) {
    const f = record ? (record.fields || {}) : {};
    return f.Status === STATUS.CLOSED && !!f.Fingerprint && f.Fingerprint !== currentFingerprint;
  }

  function canDownload(st) { return st === STATUS.APPROVED || st === STATUS.CLOSED; }

  // Close is allowed once the period has ended (the day after PPE End) and
  // the Pay Group is Approved with figures that still match.
  function closeBlockReason(st, period, today) {
    if (st === STATUS.CLOSED) return "This Pay Period is already closed for this Pay Group.";
    if (st !== STATUS.APPROVED) return "Approve the timesheets first.";
    const end = String(((period || {}).fields || {}).PPEEnd || "").slice(0, 10);
    if (end && String(today).slice(0, 10) <= end) {
      return "The Pay Period hasn't ended yet - it can be closed from the day after PPE End.";
    }
    return "";
  }

  // Employee#s stored on a closed record ("CS0001, CS0002").
  function closedEmployees(record) {
    return String(((record || {}).fields || {}).Employees || "")
      .split(/[\s,;]+/).map(up).filter(Boolean);
  }

  // The Closed record that locks this Employee's day, or null.
  // An Employee's day is locked when the period covering it is Closed
  // either for the Pay Group they're in now, or for a Pay Group they were
  // in when it was closed (so moving someone between Pay Groups can't
  // re-open their old timesheets).
  function lockFor(approvals, periodKey, payGroup, employeeNumber) {
    if (!periodKey) return null;
    const pg = up(payGroup);
    const num = up(employeeNumber);
    const prefix = `${periodKey}|`;
    return (approvals || []).find(a => {
      const f = a.fields || {};
      if (f.Status !== STATUS.CLOSED || !String(f.Title || "").startsWith(prefix)) return false;
      if (pg && up(f.PayGroup) === pg) return true;
      return !!num && closedEmployees(a).includes(num);
    }) || null;
  }

  // "2026-12-14 10:39" in local time - stored as text like other CG Time
  // stamps, so there's no UTC shift.
  function stamp(d) {
    const p = n => String(n).padStart(2, "0");
    d = d || new Date();
    return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`;
  }

  // "2026-12-14 10:39" -> "14-12-2026 10:39"
  function displayStamp(s) {
    const m = /^(\d{4})-(\d{2})-(\d{2})(.*)$/.exec(String(s || ""));
    return m ? `${m[3]}-${m[2]}-${m[1]}${m[4]}` : String(s || "");
  }

  const api = {
    LIST, STATUS, PAID_BY, NO_HOURS_MESSAGE, noHoursToPay, paidBy, isSalaried, duplicateNumbers, parseApprovers, formatApprovers, isApprover, recordTitle, findRecord,
    fingerprint, status, closedButDiffers, canDownload, closeBlockReason, closedEmployees,
    lockFor, stamp, displayStamp,
  };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else global.PayrollApproval = api;
})(typeof window !== "undefined" ? window : globalThis);
