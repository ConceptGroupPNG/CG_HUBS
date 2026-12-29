/* =====================================================================
   CG TIME - Import pay set-up from Excel (Payroll -> Employee Pay)
   ---------------------------------------------------------------------
   Reads a workbook with one sheet per kind of pay data and works out
   what an import into a Pay Group would do before anything is written.
   Used to bring a Pay Group across from aPay (e.g. for the parallel
   run) without keying every Employee in by hand. Nothing here talks to
   SharePoint: the page reads the file (SheetJS), hands the sheets here,
   shows the plan and saves only on Import.

   Sheets (matched by name, case and spacing ignored; any can be left out):
     Employees     one row per Employee: name, job, Paid By, rate or
                   salary, tax, super, how they're paid, bank accounts
     Deductions    recurring allowances and deductions (the Items list)
     Loans         loans being repaid, with the balance still owing
     Leave         opening leave balances
     Entries       this pay's one-offs, leave taken, hours from an
                   earlier pay (Allowance with code SAL and Hours)
     aPay Results  what aPay paid, for Payroll -> Results to compare
     Timesheet     (not read here: Time & Attendance -> Upload Timesheets reads it)
   Columns are matched by header text, in any order. A blank cell never
   clears what is already on file.

   Works in the browser (window.PayImport) and in Node (module.exports).
   ===================================================================== */
(function (global) {
  "use strict";

  const up = s => String(s == null ? "" : s).trim().toUpperCase();
  const txt = v => (v == null ? "" : String(v).trim());
  const r2 = n => Math.round((n + Number.EPSILON) * 100) / 100;
  const norm = s => String(s == null ? "" : s).toLowerCase().replace(/#/g, "no").replace(/number/g, "no").replace(/[^a-z0-9]/g, "");

  // ---------- small conversions --------------------------------------
  const pad2 = n => String(n).padStart(2, "0");
  function serialToDate(n) {
    const d = new Date(Date.UTC(1899, 11, 30) + Math.floor(n) * 86400000);
    return `${d.getUTCFullYear()}-${pad2(d.getUTCMonth() + 1)}-${pad2(d.getUTCDate())}`;
  }
  const MONTHS = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"];
  // "" for blank, null for something that isn't a date.
  function toDate(v) {
    if (v == null || v === "") return "";
    if (typeof v === "number" && isFinite(v)) return v > 0 ? serialToDate(v) : null;
    if (v instanceof Date && !isNaN(v)) return `${v.getFullYear()}-${pad2(v.getMonth() + 1)}-${pad2(v.getDate())}`;
    const s = String(v).trim();
    let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    if (m) return `${m[1]}-${pad2(m[2])}-${pad2(m[3])}`;
    m = s.match(/^(\d{1,2})[\/\-. ](\d{1,2})[\/\-. ](\d{4})$/);
    if (m) return `${m[3]}-${pad2(m[2])}-${pad2(m[1])}`;
    m = s.match(/^(\d{1,2})[\s\-\/]+([a-z]{3})[a-z]*[\s\-\/,]+(\d{4})$/i);
    if (m && MONTHS.includes(m[2].toLowerCase())) return `${m[3]}-${pad2(MONTHS.indexOf(m[2].toLowerCase()) + 1)}-${pad2(m[1])}`;
    return null;
  }
  // "" for blank, null for something that isn't a number.
  function toNum(v) {
    if (v == null || v === "") return "";
    if (typeof v === "number") return isFinite(v) ? v : null;
    const s = String(v).replace(/[,K\s]/gi, "");
    if (s === "") return "";
    const n = Number(s);
    return isFinite(n) ? n : null;
  }
  // "" for blank, null for something that isn't yes/no.
  function toYesNo(v) {
    if (v == null || v === "") return "";
    if (typeof v === "boolean") return v;
    const s = String(v).trim().toLowerCase();
    if (["yes", "y", "true", "1"].includes(s)) return true;
    if (["no", "n", "false", "0"].includes(s)) return false;
    return null;
  }
  function branch(s) {
    const d = String(s == null ? "" : s).replace(/\D/g, "");
    return d.length === 6 ? `${d.slice(0, 3)}-${d.slice(3)}` : txt(s);
  }
  const pick = (v, options) => { const s = txt(v).toLowerCase(); return s === "" ? "" : (options.find(o => o.toLowerCase() === s) || null); };

  // ---------- sheet layouts ------------------------------------------
  // field: [header aliases]; kind: text | num | date | yesno | branch | [choices]
  const SHEETS = {
    employees: { names: ["employees", "employee", "staff"], cols: {
      employeeNumber: [["employee#", "employee no", "emp#"], "text"],
      name: [["name", "employee name"], "text"],
      job: [["job#", "job", "jobs"], "text"],
      payGroup: [["pay group", "paygroup"], "text"],
      paidBy: [["paid by"], ["Hours", "Salary"]],
      attendanceMethod: [["attendance method", "attendance"], ["Biometric", "Mobile", "Manual", "NA"]],
      HourlyRate: [["hourly rate", "rate"], "num"],
      AnnualSalary: [["annual salary", "salary pa", "salary"], "num"],
      EmploymentStatus: [["employment status", "status"], ["Permanent", "Casual", "Part-Time"]],
      StartDate: [["start date", "commencement date", "date started"], "date"],
      DateOfBirth: [["date of birth", "dob", "birth date"], "date"],
      Resident: [["resident"], "yesno"],
      DeclarationLodged: [["declaration lodged", "declaration", "tax declaration"], "yesno"],
      Dependants: [["dependants", "dependents"], "num"],
      SuperMember: [["super member"], "yesno"],
      SuperFund: [["super fund", "fund"], "text"],
      SuperMemberNo: [["super member no", "fund member no", "member no"], "text"],
      SuperExtraPct: [["super extra %", "super extra pct", "extra super %"], "num"],
      SuperExtraFixed: [["super extra fixed", "extra super fixed"], "num"],
      PayMethod: [["pay method", "paid to"], ["Bank", "Cash"]],
      RestDay: [["rest day"], ["Sunday", "Saturday"]],
      Bank1: [["bank1", "bank"], "text"], Branch1: [["branch1", "branch", "bsb"], "branch"], Account1: [["account1", "account"], "text"], AccountName1: [["account name1", "account name"], "text"],
      Bank2: [["bank2"], "text"], Branch2: [["branch2"], "branch"], Account2: [["account2"], "text"], AccountName2: [["account name2"], "text"], Amount2: [["amount2"], "num"],
      Bank3: [["bank3"], "text"], Branch3: [["branch3"], "branch"], Account3: [["account3"], "text"], AccountName3: [["account name3"], "text"], Amount3: [["amount3"], "num"],
      Notes: [["notes"], "text"],
    }, required: ["employeeNumber"] },
    items: { names: ["deductions", "items", "allowances and deductions", "recurring"], cols: {
      employeeNumber: [["employee#", "employee no"], "text"], Code: [["code", "pay code"], "text"], Amount: [["amount", "amount per pay"], "num"],
      StartDate: [["start date", "from"], "date"], EndDate: [["end date", "to"], "date"], Note: [["note", "notes"], "text"],
    }, required: ["employeeNumber", "Code", "Amount"] },
    loans: { names: ["loans"], cols: {
      employeeNumber: [["employee#", "employee no"], "text"], Code: [["code", "pay code"], "text"],
      Repayment: [["repayment", "repayment per pay", "amount per pay"], "num"],
      Principal: [["balance owing", "balance", "principal", "amount owing"], "num"],
      DateTaken: [["date taken"], "date"], FirstDeductionDate: [["first deduction date", "first deduction"], "date"],
      Ref: [["apay ref", "reference", "ref"], "text"], Note: [["note", "notes"], "text"],
    }, required: ["employeeNumber", "Code", "Repayment"] },
    leave: { names: ["leave", "leave balances"], cols: {
      employeeNumber: [["employee#", "employee no"], "text"], LeaveType: [["leave type", "type"], ["REC", "SLFP", "LSL", "TOIL"]],
      Opening: [["opening", "balance", "opening balance"], "num"], AsAt: [["as at", "date"], "date"], Note: [["note", "notes"], "text"],
    }, required: ["employeeNumber", "LeaveType", "Opening", "AsAt"] },
    entries: { names: ["entries", "one-offs", "this pay"], cols: {
      employeeNumber: [["employee#", "employee no"], "text"], ppeEnd: [["ppe end", "period end", "pay period end"], "date"],
      EntryType: [["entry type", "type"], ["Overtime", "Allowance", "Deduction", "Leave"]], Code: [["code", "pay code"], "text"],
      Hours: [["hours"], "num"], Days: [["days"], "num"], Amount: [["amount"], "num"],
      FromDate: [["from date", "from"], "date"], ToDate: [["to date", "to"], "date"],
      Treatment: [["treatment"], ["Pay", "TOIL"]], Note: [["note", "notes"], "text"],
    }, required: ["employeeNumber", "ppeEnd", "EntryType", "Code"] },
    apay: { names: ["apay results", "apay", "expected", "compare"], cols: {
      employeeNumber: [["employee#", "employee no"], "text"], name: [["name"], "text"], hours: [["hours"], "num"],
      gross: [["gross"], "num"], tax: [["tax"], "num"], super: [["super", "super employee"], "num"],
      superEmployer: [["employer super", "super employer"], "num"], deductions: [["deductions"], "num"], net: [["net", "nett"], "num"],
    }, required: ["employeeNumber", "net"] },
  };
  const SHEET_LABELS = { employees: "Employees", items: "Deductions", loans: "Loans", leave: "Leave", entries: "Entries", apay: "aPay Results" };

  function convert(kind, v) {
    if (Array.isArray(kind)) return pick(v, kind);
    if (kind === "num") return toNum(v);
    if (kind === "date") return toDate(v);
    if (kind === "yesno") return toYesNo(v);
    if (kind === "branch") return branch(v);
    return txt(v);
  }

  // One sheet (array of arrays, first non-blank row = headers) -> rows.
  function readSheet(which, aoa) {
    const spec = SHEETS[which], out = { rows: [], problems: [], unknownHeaders: [] };
    const hi = (aoa || []).findIndex(r => (r || []).some(c => txt(c) !== ""));
    if (hi < 0) return out;
    const alias = {};
    Object.keys(spec.cols).forEach(f => spec.cols[f][0].concat([f]).forEach(a => { if (!(norm(a) in alias)) alias[norm(a)] = f; }));
    const map = {};
    aoa[hi].forEach((h, i) => { const f = alias[norm(h)]; if (f && map[f] == null) map[f] = i; else if (txt(h) && !f) out.unknownHeaders.push(txt(h)); });
    const missing = spec.required.filter(f => map[f] == null);
    if (missing.length) { out.problems.push(`${SHEET_LABELS[which]}: no ${missing.map(f => spec.cols[f][0][0]).join(", ")} column.`); return out; }
    for (let r = hi + 1; r < aoa.length; r++) {
      const cells = aoa[r] || [];
      if (!cells.some(c => txt(c) !== "")) continue;
      const row = { row: r + 1, problems: [] };
      for (const f of Object.keys(map)) {
        const v = convert(spec.cols[f][1], cells[map[f]]);
        if (v === null) { row.problems.push(`${spec.cols[f][0][0]} "${txt(cells[map[f]])}" isn't valid`); row[f] = ""; }
        else row[f] = v;
      }
      row.employeeNumber = up(row.employeeNumber);
      for (const f of spec.required) if (row[f] === "" || row[f] == null) row.problems.push(`no ${spec.cols[f][0][0]}`);
      out.rows.push(row);
    }
    return out;
  }

  // sheets: { sheetName: aoa } -> { employees, items, loans, leave, entries, apay, found, problems }
  function readWorkbook(sheets) {
    const data = { found: [], problems: [] };
    const names = Object.keys(sheets || {});
    for (const which of Object.keys(SHEETS)) {
      const name = names.find(n => SHEETS[which].names.includes(String(n).trim().toLowerCase()));
      if (!name) { data[which] = []; continue; }
      const s = readSheet(which, sheets[name]);
      data[which] = s.rows;
      data.found.push(SHEET_LABELS[which]);
      data.problems.push(...s.problems);
    }
    if (!data.found.length) data.problems.push(`No sheets CG Time knows. Name them ${Object.values(SHEET_LABELS).join(", ")}.`);
    return data;
  }

  // ---------- what Import would do -----------------------------------
  const PAY_FIELDS = ["HourlyRate", "AnnualSalary", "EmploymentStatus", "StartDate", "DateOfBirth", "Resident", "DeclarationLodged", "Dependants",
    "SuperMember", "SuperFund", "SuperMemberNo", "SuperExtraPct", "SuperExtraFixed", "PayMethod", "RestDay",
    "Bank1", "Branch1", "Account1", "AccountName1", "Bank2", "Branch2", "Account2", "AccountName2", "Amount2",
    "Bank3", "Branch3", "Account3", "AccountName3", "Amount3", "Notes"];
  const BRANCH_RE = /^\d{3}-\d{3}$/;
  const isDay = s => /^\d{4}-\d{2}-\d{2}/.test(String(s == null ? "" : s));
  // Same value? Numbers to the toea; dates by day (SharePoint may add a time).
  const same = (a, b) => {
    if (typeof a === "number" || typeof b === "number") return (a === "" || a == null) === (b === "" || b == null) && Math.abs((Number(a) || 0) - (Number(b) || 0)) < 0.005;
    if (isDay(a) && isDay(b)) return String(a).slice(0, 10) === String(b).slice(0, 10);
    if (typeof a === "boolean" || typeof b === "boolean") return Boolean(a) === Boolean(b);
    return txt(a) === txt(b);
  };

  // ctx: {
  //   payGroup        e.g. "DRW"
  //   employees       CG_Employees items ({ id, fields })
  //   pay, items, loans, leave, entries   the Pay Group's CG_Pay_<PG>_ items
  //   codes           { CODE: code object from PayrollSetup.codeFromItem }
  //   periods         CG_PayPeriods items; periodKey(p) -> key
  //   leaveCodes      codes allowed for Leave entries
  // }
  function plan(data, ctx) {
    const pg = up(ctx.payGroup);
    const out = { employees: [], pay: [], items: [], loans: [], leave: [], entries: [], problems: (data.problems || []).slice(), warnings: [] };
    const cgEmp = num => (ctx.employees || []).find(e => up(e.fields.EmployeeNumber) === num) || null;
    const ofEmp = (list, num) => (list || []).filter(x => up(x.fields.Title) === num);
    const codes = ctx.codes || {};
    const sheetNums = new Set((data.employees || []).map(r => r.employeeNumber));
    // An Employee# a row can use: on CG Time in this Pay Group, or being added from the Employees sheet.
    const known = num => { const e = cgEmp(num); return (e && up(e.fields.PayGroup) === pg) || (sheetNums.has(num) && !e); };
    const rowProblem = (sheet, r, msg) => out.problems.push(`${sheet} row ${r.row} (${r.employeeNumber || "no Employee#"}): ${msg}`);
    const codeProblem = (code, okTypes) => {
      const c = codes[up(code)];
      if (!c) return `pay code ${up(code)} isn't on Setup -> Pay Codes`;
      if (!c.active) return `pay code ${c.code} is inactive`;
      if (okTypes && !okTypes.includes(c.type)) return `${c.code} is a ${c.type} code`;
      return "";
    };

    // Employees: CG_Employees (added if new) and the pay details row.
    const seen = new Set();
    for (const r of data.employees || []) {
      if (r.problems.length) { rowProblem("Employees", r, r.problems.join("; ")); continue; }
      if (seen.has(r.employeeNumber)) { rowProblem("Employees", r, "listed twice - only the first row is used"); continue; }
      seen.add(r.employeeNumber);
      if (r.payGroup && up(r.payGroup) !== pg) { rowProblem("Employees", r, `is for Pay Group ${up(r.payGroup)}, not ${pg} - left out`); continue; }
      const e = cgEmp(r.employeeNumber);
      if (e && up(e.fields.PayGroup) !== pg) { rowProblem("Employees", r, `is in Pay Group ${up(e.fields.PayGroup) || "(none)"} on CG Time - left out`); continue; }
      const paidBy = r.paidBy || (e && e.fields.PaidBy === "Salary" ? "Salary" : "Hours");
      if (!e) {
        if (!r.name) { rowProblem("Employees", r, "isn't on CG Time yet and has no Name to add them with"); continue; }
        const f = { Title: r.name, EmployeeNumber: r.employeeNumber, PayGroup: pg, JobAssignments: r.job || "", DefaultShift: "", IsActive: true };
        if (paidBy === "Salary") f.PaidBy = "Salary";
        if (r.attendanceMethod && r.attendanceMethod !== "Biometric") f.AttendanceMethod = r.attendanceMethod;
        out.employees.push({ employeeNumber: r.employeeNumber, fields: f });
      } else if (r.paidBy && (e.fields.PaidBy === "Salary" ? "Salary" : "Hours") !== r.paidBy) {
        out.warnings.push(`${r.employeeNumber} is Paid By ${e.fields.PaidBy === "Salary" ? "Salary" : "Hours"} on CG Time but ${r.paidBy} in the file - change it on Setup -> Employees if the file is right.`);
      }
      const fields = { Title: r.employeeNumber };
      for (const k of PAY_FIELDS) if (r[k] !== "" && r[k] != null) fields[k] = r[k];
      if (fields.Dependants !== undefined) fields.Dependants = Math.max(0, Math.min(3, Math.round(fields.Dependants)));
      const warn = [];
      if (paidBy === "Salary" && !(fields.AnnualSalary > 0)) warn.push("no annual salary");
      if (paidBy === "Hours" && !(fields.HourlyRate > 0)) warn.push("no hourly rate");
      for (const k of [1, 2, 3]) if (fields[`Account${k}`] && !BRANCH_RE.test(fields[`Branch${k}`] || "")) warn.push(`account ${k} has no six-digit branch code`);
      if ((fields.PayMethod || "Bank") === "Bank" && !fields.Account1) warn.push("paid by bank but no account");
      const existing = ofEmp(ctx.pay, r.employeeNumber)[0] || null;
      let action = "create", changes = Object.keys(fields).filter(k => k !== "Title");
      if (existing) {
        changes = changes.filter(k => !same(fields[k], existing.fields[k]));
        action = changes.length ? "update" : "same";
      }
      out.pay.push({ employeeNumber: r.employeeNumber, name: r.name || (e && e.fields.Title) || "", action, id: existing && existing.id, fields, changes, warnings: warn });
    }

    // Recurring allowances / deductions.
    for (const r of data.items || []) {
      if (r.problems.length) { rowProblem("Deductions", r, r.problems.join("; ")); continue; }
      if (!known(r.employeeNumber)) { rowProblem("Deductions", r, `isn't a ${pg} Employee on CG Time or in the Employees sheet`); continue; }
      const cp = codeProblem(r.Code, ["Allowance", "Deduction"]); if (cp) { rowProblem("Deductions", r, cp); continue; }
      const c = codes[up(r.Code)];
      if (c.kind === "Loan") { rowProblem("Deductions", r, `${c.code} is a loan code - put it on the Loans sheet`); continue; }
      const fields = { Title: r.employeeNumber, Code: c.code, Amount: r2(r.Amount), StartDate: r.StartDate || "", EndDate: r.EndDate || "", Note: r.Note || "", IsActive: true };
      const ex = ofEmp(ctx.items, r.employeeNumber).find(i => i.fields.IsActive !== false && up(i.fields.Code) === c.code);
      if (ex && same(ex.fields.Amount, fields.Amount)) out.items.push({ action: "same", fields, id: ex.id });
      else if (ex) out.items.push({ action: "update", fields: { Amount: fields.Amount }, id: ex.id, employeeNumber: r.employeeNumber, code: c.code, was: ex.fields.Amount });
      else out.items.push({ action: "create", fields, employeeNumber: r.employeeNumber, code: c.code });
    }

    // Loans. Principal = what is still owed when CG Time takes over.
    for (const r of data.loans || []) {
      if (r.problems.length) { rowProblem("Loans", r, r.problems.join("; ")); continue; }
      if (!known(r.employeeNumber)) { rowProblem("Loans", r, `isn't a ${pg} Employee on CG Time or in the Employees sheet`); continue; }
      const cp = codeProblem(r.Code, ["Deduction"]); if (cp) { rowProblem("Loans", r, cp); continue; }
      const c = codes[up(r.Code)];
      const refNote = r.Ref ? `aPay ref ${r.Ref}` : "";
      const ex = ofEmp(ctx.loans, r.employeeNumber).find(l => (refNote && String(l.fields.Note || "").includes(refNote)) ||
        (!refNote && up(l.fields.Code) === c.code && same(l.fields.Repayment, r.Repayment) && (l.fields.Status || "Active") === "Active"));
      const balanceKnown = r.Principal !== "" && r.Principal != null && r.Principal > 0;
      const note = [refNote, r.Note, balanceKnown ? "" : "BALANCE NOT KNOWN at import - set to one repayment; correct it before the next pay"].filter(Boolean).join(" · ");
      const fields = { Title: r.employeeNumber, Code: c.code, Principal: r2(balanceKnown ? r.Principal : r.Repayment), Repayment: r2(r.Repayment),
        DateTaken: r.DateTaken || "", FirstDeductionDate: r.FirstDeductionDate || "", Status: "Active", Note: note };
      if (ex) {
        // Already imported. If the file now has the balance owing and the loan went in
        // without one (or with a different one), correct it; nothing else is touched.
        const unknownBefore = /BALANCE NOT KNOWN/.test(String(ex.fields.Note || ""));
        if (balanceKnown && (unknownBefore || !same(ex.fields.Principal, fields.Principal))) {
          const upd = { Principal: fields.Principal };
          if (unknownBefore) upd.Note = String(ex.fields.Note || "").split(" · ").filter(x => !/BALANCE NOT KNOWN/.test(x)).join(" · ");
          out.loans.push({ action: "update", fields: upd, id: ex.id, employeeNumber: r.employeeNumber, code: c.code, was: ex.fields.Principal });
        } else out.loans.push({ action: "same", fields, id: ex.id });
        continue;
      }
      out.loans.push({ action: "create", fields, employeeNumber: r.employeeNumber, code: c.code, balanceKnown });
      if (!balanceKnown) out.warnings.push(`${r.employeeNumber} ${c.code} loan: no balance owing in the file - it goes in as one repayment (K${fields.Repayment}) so this pay is right; put in the real balance on Employee Pay before the next pay.`);
      if (c.kind !== "Loan") out.warnings.push(`${r.employeeNumber} ${c.code}: ${c.code} isn't a Loan code on Setup -> Pay Codes, but it goes on Loans because it has a balance.`);
    }

    // Opening leave balances.
    for (const r of data.leave || []) {
      if (r.problems.length) { rowProblem("Leave", r, r.problems.join("; ")); continue; }
      if (!known(r.employeeNumber)) { rowProblem("Leave", r, `isn't a ${pg} Employee on CG Time or in the Employees sheet`); continue; }
      const fields = { Title: r.employeeNumber, LeaveType: r.LeaveType, Opening: r.Opening, AsAt: r.AsAt, Note: r.Note || "" };
      const ex = ofEmp(ctx.leave, r.employeeNumber).find(l => up(l.fields.LeaveType) === r.LeaveType);
      if (ex && same(ex.fields.Opening, r.Opening) && same(ex.fields.AsAt, r.AsAt)) out.leave.push({ action: "same", fields, id: ex.id });
      else out.leave.push({ action: ex ? "update" : "create", fields, id: ex && ex.id, employeeNumber: r.employeeNumber });
    }

    // This pay's Entries, filed against the CG Time Pay Period ending on PPE End.
    const leaveCodes = ctx.leaveCodes || ["REC", "SLFP", "LSL", "TOIL", "MATL", "LWOP"];
    for (const r of data.entries || []) {
      if (r.problems.length) { rowProblem("Entries", r, r.problems.join("; ")); continue; }
      if (!known(r.employeeNumber)) { rowProblem("Entries", r, `isn't a ${pg} Employee on CG Time or in the Employees sheet`); continue; }
      const period = (ctx.periods || []).find(p => String(p.fields.PPEEnd || "").slice(0, 10) === r.ppeEnd);
      if (!period) { rowProblem("Entries", r, `no CG Time Pay Period ends on ${r.ppeEnd} (Setup -> Calendar)`); continue; }
      const code = up(r.Code);
      if (r.EntryType === "Leave") {
        if (!leaveCodes.includes(code)) { rowProblem("Entries", r, `${code} isn't a leave code (${leaveCodes.join(", ")})`); continue; }
        if (!(r.Days > 0)) { rowProblem("Entries", r, "leave needs the number of Days"); continue; }
        if (code === "MATL" && !(r.FromDate && r.ToDate)) { rowProblem("Entries", r, "maternity leave needs its first and last day"); continue; }
      } else if (r.EntryType === "Overtime") {
        if (!["OT", "REST", "PH"].includes(code)) { rowProblem("Entries", r, "overtime code must be OT, REST or PH"); continue; }
        if (!(r.Hours > 0)) { rowProblem("Entries", r, "overtime needs Hours"); continue; }
      } else {
        const cp = codeProblem(code, r.EntryType === "Allowance" ? ["Allowance", "Salary"] : ["Deduction"]); if (cp) { rowProblem("Entries", r, cp); continue; }
        const c = codes[code];
        if (c.type === "Salary" && !(r.Hours > 0) && !(r.Amount > 0)) { rowProblem("Entries", r, `${code} (hours from an earlier pay) needs Hours or an Amount`); continue; }
        if (c.type !== "Salary" && !(r.Amount > 0)) { rowProblem("Entries", r, "needs an Amount"); continue; }
      }
      const key = ctx.periodKey(period);
      const fields = { Title: r.employeeNumber, PayPeriodKey: key, EntryType: r.EntryType, Code: code,
        Hours: r.Hours === "" ? null : r.Hours, Days: r.Days === "" ? null : r.Days, Amount: r.Amount === "" ? null : r.Amount,
        FromDate: r.FromDate || "", ToDate: r.ToDate || "", Treatment: r.Treatment || "Pay", Note: r.Note || "" };
      const ex = ofEmp(ctx.entries, r.employeeNumber).find(x => String(x.fields.PayPeriodKey) === String(key) && x.fields.EntryType === r.EntryType &&
        up(x.fields.Code) === code && same(x.fields.FromDate || "", fields.FromDate) && same(x.fields.Hours, fields.Hours) && same(x.fields.Days, fields.Days) && same(x.fields.Amount, fields.Amount));
      out.entries.push({ action: ex ? "same" : "create", fields, id: ex && ex.id, employeeNumber: r.employeeNumber, periodLabel: key });
    }

    const count = list => ({ create: list.filter(x => x.action === "create").length, update: list.filter(x => x.action === "update").length, same: list.filter(x => x.action === "same").length });
    out.counts = { employees: { create: out.employees.length, update: 0, same: 0 }, pay: count(out.pay), items: count(out.items), loans: count(out.loans), leave: count(out.leave), entries: count(out.entries) };
    out.writes = out.employees.length + ["pay", "items", "loans", "leave", "entries"].reduce((n, k) => n + out.counts[k].create + out.counts[k].update, 0);
    return out;
  }

  // ---------- Payroll -> Results: compare with what aPay paid ---------
  // results: [{ employeeNumber, result }]; apay: rows from the aPay Results sheet.
  // A difference of up to `tolerance` (default 2 toea) is rounding.
  function compare(results, apay, tolerance) {
    const tol = tolerance == null ? 0.02 : tolerance;
    const byNum = {};
    (apay || []).forEach(a => { if (a.employeeNumber && !(a.problems || []).length) byNum[up(a.employeeNumber)] = a; });
    const rows = [], seen = new Set();
    let match = 0, differ = 0, cgOnly = 0;
    for (const r of results || []) {
      const num = up(r.employeeNumber), a = byNum[num];
      seen.add(num);
      if (!a) { if (r.result) { cgOnly++; rows.push({ employeeNumber: num, status: "cg-only" }); } continue; }
      if (!r.result) { rows.push({ employeeNumber: num, status: "not-calculated", apay: a }); differ++; continue; }
      const x = r.result;
      const cg = { gross: x.gross, tax: x.tax, super: r2(x.superEmployee + x.superExtra), superEmployer: x.superEmployer, deductions: r2(x.otherDeductions + x.sacrifice), net: x.net };
      const diff = {}; const off = [];
      for (const k of Object.keys(cg)) {
        if (a[k] === "" || a[k] == null) continue;
        diff[k] = r2(cg[k] - a[k]);
        if (Math.abs(diff[k]) > tol + 1e-9) off.push(k);
      }
      const status = off.length ? "differ" : "match";
      if (status === "match") match++; else differ++;
      rows.push({ employeeNumber: num, status, cg, apay: a, diff, off });
    }
    const apayOnly = Object.keys(byNum).filter(n => !seen.has(n));
    const sum = (k, side) => r2(rows.reduce((s, x) => s + (x[side] && typeof x[side][k] === "number" ? x[side][k] : 0), 0));
    const totals = {};
    for (const k of ["gross", "tax", "super", "superEmployer", "deductions", "net"]) totals[k] = { cg: sum(k, "cg"), apay: sum(k, "apay") };
    return { rows, match, differ, cgOnly, apayOnly, totals, tolerance: tol };
  }

  // Headers for a blank template, sheet by sheet.
  const TEMPLATE = {
    Employees: ["Employee#", "Name", "Job#", "Pay Group", "Paid By", "Attendance Method", "Hourly Rate", "Annual Salary", "Employment Status", "Start Date", "Date of Birth",
      "Resident", "Declaration Lodged", "Dependants", "Super Member", "Super Fund", "Super Member No", "Pay Method", "Rest Day",
      "Bank1", "Branch1", "Account1", "Account Name1", "Bank2", "Branch2", "Account2", "Account Name2", "Amount2", "Bank3", "Branch3", "Account3", "Account Name3", "Amount3", "Notes"],
    Deductions: ["Employee#", "Code", "Amount", "Start Date", "End Date", "Note"],
    Loans: ["Employee#", "Code", "Repayment", "Balance owing", "Date Taken", "First Deduction Date", "aPay ref", "Note"],
    Leave: ["Employee#", "Leave Type", "Opening", "As At", "Note"],
    Entries: ["Employee#", "PPE End", "Entry Type", "Code", "Hours", "Days", "Amount", "From Date", "To Date", "Note"],
    "aPay Results": ["Employee#", "Name", "Hours", "Gross", "Tax", "Super", "Employer Super", "Deductions", "Net"],
  };

  const api = { readWorkbook, readSheet, plan, compare, toDate, toNum, toYesNo, branch, SHEETS, SHEET_LABELS, PAY_FIELDS, TEMPLATE };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else global.PayImport = api;
})(typeof window !== "undefined" ? window : globalThis);
