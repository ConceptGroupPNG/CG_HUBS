/* =====================================================================
   CG TIME - Payroll set-up: pay codes, Employee pay details, recurring
   allowances / deductions, loans, and turning them into one fortnight's
   calculated pay with the shared PNG payroll engine (shared/png-payroll.js).

   Where the data lives (CG_Time site):
     CG_PayCodes                  one row per pay code (Title = code), open
                                  to everyone who runs payroll
     CG_Pay_<PG>_Employees        one row per Employee (Title = Employee#):
                                  rate, tax, super, payment method, bank
     CG_Pay_<PG>_Items            recurring allowances / deductions
     CG_Pay_<PG>_Loans            staff loans being paid off
   The three CG_Pay_<PG>_ lists are separate for each Pay Group and locked
   (setup/Setup-Payroll.ps1) to that Pay Group's Pay Master, its approvers
   and the "CG Time Payroll Admins" group. CG Time shows a Pay Group's pay
   only if SharePoint lets the signed-in person read its lists.

   Nothing here talks to SharePoint. Works in the browser
   (window.PayrollSetup) and in Node (module.exports) for the tests.
   ===================================================================== */
(function (global) {
  "use strict";

  const up = s => String(s == null ? "" : s).trim().toUpperCase();
  const num = v => { const n = Number(v); return isFinite(n) ? n : 0; };
  const r2 = n => Math.round((n + Number.EPSILON) * 100) / 100;
  const day = s => String(s || "").slice(0, 10);

  // ---------- lists -------------------------------------------------
  const CODES_LIST = "CG_PayCodes";
  // List names for one Pay Group. Codes are letters/digits only, so the
  // name is safe in a URL.
  function listsFor(payGroup) {
    const pg = up(payGroup).replace(/[^A-Z0-9]/g, "");
    return { employees: `CG_Pay_${pg}_Employees`, items: `CG_Pay_${pg}_Items`, loans: `CG_Pay_${pg}_Loans` };
  }
  function isPayList(listName) { return listName === CODES_LIST || /^CG_Pay_[A-Z0-9]+_(Employees|Items|Loans)$/.test(String(listName)); }

  // ---------- pay codes ---------------------------------------------
  // Types follow aPay/Alesco, so codes read the same on both systems
  // during the parallel run.
  const CODE_TYPES = ["Salary", "Allowance", "Deduction", "Benefit", "Tax"];
  // What a Deduction is:
  //   Internal  - kept by the employer (e.g. a cash loan recovery)
  //   External  - paid on to a third party (TISA, Nambawan Super S&L):
  //               needs the payee's bank account for the bank file
  //   Loan      - a staff loan: repaid through the Loans list, with a balance
  //   Sacrifice - taken before tax
  const DEDUCTION_KINDS = ["Internal", "External", "Loan", "Sacrifice"];

  // The codes in use on aPay (Nov 2026) and in the payroll team's
  // Self Validation workbook. Seeded once by Setup-Payroll.ps1; edited on
  // Settings -> Pay Codes after that.
  const DEFAULT_CODES = [
    { code: "SAL",   description: "Base Salary",                         type: "Salary" },
    { code: "REC",   description: "Recreation Leave",                    type: "Salary" },
    { code: "SLFP",  description: "Sick Leave Full Pay",                 type: "Salary" },
    { code: "HSE",   description: "Housing Allowance",                   type: "Allowance", taxable: true,  cash: true,  inLeavePay: true },
    { code: "HSEB",  description: "Housing Benefit (non-cash)",          type: "Allowance", taxable: true,  cash: false, inLeavePay: true },
    { code: "HSENT", description: "Housing Allowance (non-taxable)",     type: "Allowance", taxable: false, cash: true,  inLeavePay: true },
    { code: "ATRAV", description: "Travel Allowance",                    type: "Allowance", taxable: true,  cash: true,  inLeavePay: true },
    { code: "ATRAI", description: "Training Allowance",                  type: "Allowance", taxable: true,  cash: true },
    { code: "ACALL", description: "Call-out Allowance",                  type: "Allowance", taxable: true,  cash: true },
    { code: "EGP",   description: "Ex Gratia Pay",                       type: "Allowance", taxable: true,  cash: true },
    { code: "SLOAN", description: "Staff Loan",                          type: "Deduction", kind: "Loan" },
    { code: "DMED",  description: "Medical Loan",                        type: "Deduction", kind: "Loan" },
    { code: "RCASH", description: "Recovery Cash Loan",                  type: "Deduction", kind: "Loan" },
    { code: "SALES", description: "Staff Sales",                         type: "Deduction", kind: "Internal" },
    { code: "OTHER", description: "Other Deduction",                     type: "Deduction", kind: "Internal" },
    { code: "S1",    description: "General Savings - TISA",              type: "Deduction", kind: "External" },
    { code: "S2",    description: "Xmas Club - TISA",                    type: "Deduction", kind: "External" },
    { code: "TISA-L", description: "TISA Loan",                          type: "Deduction", kind: "External" },
    { code: "DNSLS", description: "Nambawan Super Savings and Loans",    type: "Deduction", kind: "External" },
    { code: "AFSAC", description: "Salary Sacrifice (AF)",               type: "Deduction", kind: "Sacrifice" },
    { code: "ASSAC", description: "Salary Sacrifice (AS)",               type: "Deduction", kind: "Sacrifice" },
    { code: "AASAC", description: "Salary Sacrifice (AA)",               type: "Deduction", kind: "Sacrifice" },
    { code: "BNASF", description: "Nasfund Super",                       type: "Benefit" },
    { code: "TAX",   description: "Salary or Wages Tax",                 type: "Tax" },
  ];

  // A CG_PayCodes item -> a plain code object (defaults for missing flags).
  function codeFromItem(item) {
    const f = (item && item.fields) || item || {};
    const type = CODE_TYPES.includes(f.CodeType) ? f.CodeType : "Deduction";
    return {
      id: item && item.id, code: up(f.Title), description: f.Description || "", type,
      taxable: f.Taxable !== false, cash: f.Cash !== false, superable: f.Superable === true,
      inLeavePay: f.InLeavePay === true,
      kind: type === "Deduction" ? (DEDUCTION_KINDS.includes(f.DeductionKind) ? f.DeductionKind : "Internal") : "",
      payeeName: f.PayeeName || "", payeeBank: f.PayeeBank || "", payeeAccount: f.PayeeAccount || "",
      active: f.IsActive !== false,
    };
  }

  // ---------- loans ---------------------------------------------------
  const LOAN_STATUS = { ACTIVE: "Active", PAID: "Paid off", WRITTEN_OFF: "Written off", RECOVERED: "Recovered" };

  // What a loan takes this pay. Until pay runs are stored, nothing has
  // been recorded as repaid in CG Time, so the balance is the amount
  // entered (for a loan already running when CG Time takes over: what is
  // still owed on that date). `repaid` lets the caller pass repayments
  // from stored pay runs later.
  function loanRepayment(loan, periodEnd, repaid) {
    const f = (loan && loan.fields) || loan || {};
    if ((f.Status || LOAN_STATUS.ACTIVE) !== LOAN_STATUS.ACTIVE) return 0;
    if (f.FirstDeductionDate && day(f.FirstDeductionDate) > day(periodEnd)) return 0;
    const balance = r2(num(f.Principal) - num(repaid));
    if (balance <= 0) return 0;
    return r2(Math.min(num(f.Repayment), balance));
  }
  function loanBalance(loan, repaid) {
    const f = (loan && loan.fields) || loan || {};
    return Math.max(0, r2(num(f.Principal) - num(repaid)));
  }

  // ---------- one fortnight ------------------------------------------
  // Is a recurring item (CG_Pay_<PG>_Items) running in this pay period?
  function itemApplies(item, periodStart, periodEnd) {
    const f = (item && item.fields) || item || {};
    if (f.IsActive === false) return false;
    if (f.StartDate && day(f.StartDate) > day(periodEnd)) return false;
    if (f.EndDate && day(f.EndDate) < day(periodStart)) return false;
    return true;
  }

  // Hours for the engine. Overtime (CG_PayGroups.Overtime):
  //   "Not paid"      - every hour at the ordinary rate (Driftwood today)
  //   "Approved only" - extra hours are paid as overtime only once approved
  //                     on Entries. Until approvals exist they are paid at
  //                     the ordinary rate and reported as pending.
  function hoursFor(days, overtimePolicy, engine, rules) {
    const total = r2((days || []).reduce((s, d) => s + num(d.hours), 0));
    const split = engine.splitHours(days || [], rules);
    const extra = r2(split.overtime + split.sunday + split.publicHoliday);
    return {
      hours: { ordinary: total, overtime: 0, sunday: 0, publicHoliday: 0 },
      pendingOvertime: overtimePolicy === "Approved only" ? extra : 0,
      warnings: split.warnings,
    };
  }

  // Builds the engine's employee + period input for one Employee and
  // runs it. Returns the engine's payslip plus what CG Time adds: loan
  // lines, problems that stop the pay being calculated, and notes.
  //   emp        CG_Employees item
  //   pay        CG_Pay_<PG>_Employees item (or null: not set up yet)
  //   items      that Employee's CG_Pay_<PG>_Items
  //   loans      that Employee's CG_Pay_<PG>_Loans
  //   codes      code objects (codeFromItem), by code
  //   days       [{ date, hours }] hours to pay from the Hours tab
  //   ctx        { periodStart, periodEnd, overtimePolicy, paidBy, engine, rules }
  function calculate(emp, pay, items, loans, codes, days, ctx) {
    const ef = (emp && emp.fields) || {};
    const pf = (pay && pay.fields) || null;
    const problems = [], notes = [];
    if (!pf) return { problems: ["No pay details yet - set them up on Employee Pay."], notes, result: null };

    const salaried = ctx.paidBy === "Salary";
    const e = {
      payType: salaried ? "salary" : "hourly",
      annualSalary: num(pf.AnnualSalary), hourlyRate: num(pf.HourlyRate),
      status: String(pf.EmploymentStatus || "Permanent").toLowerCase(),
      resident: pf.Resident !== false, declaration: pf.DeclarationLodged !== false,
      dependants: Math.max(0, Math.min(3, Math.round(num(pf.Dependants)))),
      superMember: pf.SuperMember !== false,
      superExtraPct: num(pf.SuperExtraPct), superExtraFixed: num(pf.SuperExtraFixed),
      allowances: [], sacrifices: [], deductions: [],
    };
    if (salaried && !(e.annualSalary > 0)) problems.push("No annual salary set.");
    if (!salaried && !(e.hourlyRate > 0)) problems.push("No hourly rate set.");
    if (!e.resident) problems.push("Non-resident tax isn't set up in CG Time yet - calculate this person outside CG Time.");

    const byCode = codes || {};
    for (const it of items || []) {
      if (!itemApplies(it, ctx.periodStart, ctx.periodEnd)) continue;
      const f = it.fields || it;
      const c = byCode[up(f.Code)];
      const amount = r2(num(f.Amount));
      if (!c) { problems.push(`Pay code ${f.Code || "(blank)"} isn't on Settings -> Pay Codes.`); continue; }
      if (!c.active) { notes.push(`${c.code} is inactive on Settings -> Pay Codes, so it was left out.`); continue; }
      if (c.type === "Allowance") e.allowances.push({ code: c.code, label: c.description, amount, taxable: c.taxable, cash: c.cash, superable: c.superable });
      else if (c.type === "Deduction" && c.kind === "Sacrifice") e.sacrifices.push({ code: c.code, amount });
      else if (c.type === "Deduction" && c.kind === "Loan") notes.push(`${c.code} is a loan code: enter it on Loans, not as a recurring deduction.`);
      else if (c.type === "Deduction") e.deductions.push({ code: c.code, kind: c.kind === "External" ? "external" : "internal", amount, label: c.description });
      else notes.push(`${c.code} (${c.type}) can't be a recurring item, so it was left out.`);
    }
    const loanLines = [];
    for (const ln of loans || []) {
      const f = ln.fields || ln;
      const amount = loanRepayment(ln, ctx.periodEnd, 0);
      if (!amount) continue;
      const c = byCode[up(f.Code)];
      loanLines.push({ id: ln.id, code: up(f.Code), label: c ? c.description : up(f.Code), amount,
        balanceBefore: loanBalance(ln, 0), balanceAfter: r2(loanBalance(ln, 0) - amount) });
      e.deductions.push({ code: up(f.Code), kind: "internal", amount, label: c ? c.description : up(f.Code) });
    }

    const h = hoursFor(days, ctx.overtimePolicy, ctx.engine, ctx.rules);
    if (h.pendingOvertime > 0) notes.push(`${h.pendingOvertime.toFixed(2)} h past the overtime threshold paid at the ordinary rate: overtime approval isn't built yet.`);
    if (problems.length) return { problems, notes, result: null, loanLines };
    const result = ctx.engine.payslip(e, salaried ? {} : { hours: h.hours }, ctx.rules);
    return { problems, notes: notes.concat(h.warnings || []), result, loanLines, pendingOvertime: h.pendingOvertime };
  }

  // Totals across a Pay Group's results (calculated Employees only).
  function totals(rows) {
    const t = { employees: 0, gross: 0, tax: 0, superEmployee: 0, superExtra: 0, superEmployer: 0, deductions: 0, sacrifice: 0, net: 0, problems: 0, warnings: 0 };
    for (const r of rows || []) {
      if (!r.result) { t.problems += 1; continue; }
      const x = r.result;
      t.employees += 1;
      t.gross += x.gross; t.tax += x.tax; t.superEmployee += x.superEmployee; t.superExtra += x.superExtra;
      t.superEmployer += x.superEmployer; t.deductions += x.otherDeductions; t.sacrifice += x.sacrifice; t.net += x.net;
      if ((x.warnings || []).length) t.warnings += 1;
    }
    for (const k of Object.keys(t)) if (!["employees", "problems", "warnings"].includes(k)) t[k] = r2(t[k]);
    return t;
  }

  // Bank accounts an Employee's nett is split across: fixed amounts to the
  // 2nd and 3rd accounts, whatever is left to the 1st. Cash: one line.
  function disbursements(pay, net) {
    const f = (pay && pay.fields) || pay || {};
    if (String(f.PayMethod || "Bank") === "Cash") return [{ method: "Cash", amount: r2(net) }];
    const out = [];
    let left = r2(net);
    for (const n of [2, 3]) {
      const amt = r2(num(f[`Amount${n}`]));
      if (f[`Account${n}`] && amt > 0) {
        const take = r2(Math.min(amt, Math.max(0, left)));
        out.push({ method: "Bank", bank: f[`Bank${n}`] || "", account: f[`Account${n}`], name: f[`AccountName${n}`] || "", amount: take });
        left = r2(left - take);
      }
    }
    out.unshift({ method: "Bank", bank: f.Bank1 || "", account: f.Account1 || "", name: f.AccountName1 || "", amount: left });
    return out;
  }

  const api = {
    CODES_LIST, listsFor, isPayList, CODE_TYPES, DEDUCTION_KINDS, DEFAULT_CODES, codeFromItem,
    LOAN_STATUS, loanRepayment, loanBalance, itemApplies, hoursFor, calculate, totals, disbursements,
  };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else global.PayrollSetup = api;
})(typeof window !== "undefined" ? window : globalThis);
