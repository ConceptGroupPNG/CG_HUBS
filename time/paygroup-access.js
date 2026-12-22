/* =====================================================================
   CG TIME - who can open each Pay Group's pay lists
   ---------------------------------------------------------------------
   Each Pay Group's pay lists (CG_Pay_<code>_Employees, _Items, _Loans,
   _Entries, _Leave) are locked to two SharePoint groups:
     - CG Time Payroll Admins        (Full Control, every Pay Group)
     - CG Time <code> Payroll         (Contribute, this Pay Group only)
   setup/Setup-Payroll.ps1 creates the lists and groups once. After
   that, CG Time keeps the members of "CG Time <code> Payroll" equal to
   the Pay Group's Pay Master, Payroll Officers and Approvers whenever
   they're changed on Setup -> Pay Groups - no script to run.

   The groups are owned by CG Time Payroll Admins, so only a Payroll
   Admin can change their members (CG Time acts with the signed-in
   person's own rights).

   This file holds the rules; index.html does the SharePoint calls.
   Works in the browser (window.PayGroupAccess) and in Node.
   ===================================================================== */
(function (global) {
  "use strict";

  const EMAIL = /^[^@\s;,]+@[^@\s;,]+\.[^@\s;,]+$/;
  const emails = text => Array.from(new Set(String(text || "").split(/[;,\s]+/)
    .map(s => s.trim().toLowerCase()).filter(s => EMAIL.test(s))));

  function groupName(code) { return `CG Time ${String(code || "").toUpperCase().replace(/[^A-Z0-9]/g, "")} Payroll`; }

  // Who should be in the Pay Group's group: Pay Master, Payroll Officers, Approvers.
  function wanted(fields) {
    const f = fields || {};
    return emails([f.PayMaster, f.PayrollOfficers, f.Approvers].join(";"));
  }

  // "i:0#.f|membership|name@x.com" -> "name@x.com"; anything else (another
  // SharePoint group, an app) -> "" and is left alone.
  function emailOfLogin(login) {
    const m = /\|membership\|(.+)$/i.exec(String(login || ""));
    return m ? m[1].trim().toLowerCase() : "";
  }
  function loginOf(email) { return `i:0#.f|membership|${String(email).trim().toLowerCase()}`; }

  // members: [{ LoginName, Email }] as SharePoint returns them.
  function diff(members, wantedEmails) {
    const have = new Map();
    (members || []).forEach(m => { const e = emailOfLogin(m.LoginName) || ""; if (e) have.set(e, m.LoginName); });
    const want = new Set((wantedEmails || []).map(e => e.toLowerCase()));
    return {
      add: Array.from(want).filter(e => !have.has(e)),
      remove: Array.from(have.keys()).filter(e => !want.has(e)).map(e => ({ email: e, loginName: have.get(e) })),
    };
  }

  // Did this person prepare any of the timesheets being approved?
  // records: CG_EmployeeTimeRecords items (with createdBy / lastModifiedBy).
  function preparedBy(records, email) {
    const me = String(email || "").toLowerCase();
    if (!me) return 0;
    const who = r => [r.createdBy, r.lastModifiedBy].map(x => String(((x || {}).user || {}).email || "").toLowerCase());
    return (records || []).filter(r => who(r).includes(me)).length;
  }

  function isPreparer(fields, email) {
    const me = String(email || "").toLowerCase();
    return !!me && emails([fields && fields.PayMaster, fields && fields.PayrollOfficers].join(";")).includes(me);
  }

  const api = { groupName, wanted, emails, emailOfLogin, loginOf, diff, preparedBy, isPreparer };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else global.PayGroupAccess = api;
})(typeof window !== "undefined" ? window : globalThis);
