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
     CG_Pay_<PG>_Entries          this pay's one-offs: overtime approved,
                                  one-off allowances / deductions, leave taken
     CG_Pay_<PG>_Leave            opening leave balances (REC, SLFP, LSL, TOIL)
   The CG_Pay_<PG>_ lists are separate for each Pay Group and locked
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
    return { employees: `CG_Pay_${pg}_Employees`, items: `CG_Pay_${pg}_Items`, loans: `CG_Pay_${pg}_Loans`,
      entries: `CG_Pay_${pg}_Entries`, leave: `CG_Pay_${pg}_Leave` };
  }
  function isPayList(listName) { return listName === CODES_LIST || /^CG_Pay_[A-Z0-9]+_(Employees|Items|Loans|Entries|Leave)$/.test(String(listName)); }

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
  // Setup -> Pay Codes after that.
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
      payeeBranch: f.PayeeBranch || "", payeeReference: f.PayeeReference || "",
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

  // ---------- dates -----------------------------------------------
  const dayNum = d => Math.round(Date.UTC(+d.slice(0, 4), +d.slice(5, 7) - 1, +d.slice(8, 10)) / 86400000);
  const isoOf = n => new Date(n * 86400000).toISOString().slice(0, 10);
  const weekdayOf = d => new Date(dayNum(d) * 86400000).getUTCDay();   // 0 = Sunday
  // Working days from..to (inclusive): the Employee's work days (0-6,
  // Sunday = 0), leaving out public holidays. Leave is counted this way.
  function workingDays(from, to, workDays, holidays) {
    if (!from || !to || day(to) < day(from)) return 0;
    const wd = new Set(workDays && workDays.length ? workDays : [1, 2, 3, 4, 5]);
    const ph = new Set(holidays || []);
    let n = 0;
    for (let k = dayNum(day(from)); k <= dayNum(day(to)); k++) { const iso = isoOf(k); if (wd.has(weekdayOf(iso)) && !ph.has(iso)) n++; }
    return n;
  }

  // ---------- pay in advance ----------------------------------------
  // The days an entry is for: its work days, or every day if none is one.
  // Leave leaves out public holidays, as its Days do. For SAL they count,
  // because its Hours include them.
  function entryDates(f, workDays, holidays) {
    const from = day(f.FromDate || f.ToDate || ""), to = day(f.ToDate || f.FromDate || "");
    if (!from) return [];
    const all = [], wd = new Set(isMaternity(f) ? MATERNITY.workDays : workDays && workDays.length ? workDays : [1, 2, 3, 4, 5]);
    const ph = new Set(f.EntryType === "Leave" ? holidays || [] : []);
    for (let k = dayNum(from); k <= Math.max(dayNum(from), dayNum(to)); k++) all.push(isoOf(k));
    const work = all.filter(d => wd.has(weekdayOf(d)) && !ph.has(d));
    return work.length ? work : all;
  }
  // What a list of paid entries comes to in one fortnight.
  // paid: [{ f, amount, dates }]. Returns { amount, share } or null.
  function advanceIn(paid, start, end, workDays) {
    let amount = 0, week = workDays;
    const days = new Set();
    for (const p of paid) {
      const inside = p.dates.filter(d => d >= start && d <= end);
      if (!inside.length) continue;
      amount += r2(p.amount * inside.length / p.dates.length);
      inside.forEach(d => days.add(d));
      if (isMaternity(p.f)) week = MATERNITY.workDays;
    }
    const full = workingDays(start, end, week, []);
    return amount ? { amount: r2(amount), share: full ? Math.min(1, days.size / full) : 1, start, end } : null;
  }

  // ---------- overtime ----------------------------------------------
  // Overtime (CG_PayGroups.Overtime):
  //   "Not paid"      - every hour at the ordinary rate (Driftwood)
  //   "Approved only" - hours past 8 a day, rest-day and public-holiday
  //                     hours are NOT paid unless approved on Entries;
  //                     approved: overtime x1.5, rest day x2, public
  //                     holiday OT100 (usual day + hours worked) or banked
  //                     as TOIL (1 hour off for each hour worked).
  // restDay: 0 = Sunday (default) or 6 = Saturday (s.52(3): by agreement).
  // approved: { OT, REST, PH, phTreatment: "Pay" | "TOIL" } hours.
  const OT_CODES = { OT: "Overtime x1.5", REST: "Rest day x2", PH: "Public holiday worked" };
  function hoursFor(days, overtimePolicy, engine, rules, opts) {
    const o = opts || {};
    const r = withRestDay(rules, o.restDay);
    const split = engine.splitHours(days || [], r, { publicHolidays: o.holidays || [] });
    const phDaysWorked = new Set(split.days.filter(d => d.publicHoliday > 0).map(d => day(d.date))).size;      // two shifts on one holiday are one day
    if (overtimePolicy === "Not paid") {
      const total = r2((days || []).reduce((s, d) => s + num(d.hours), 0));
      return { hours: { ordinary: total, overtime: 0, sunday: 0, publicHoliday: 0 }, pending: { OT: 0, REST: 0, PH: 0 },
        unpaid: 0, toilBanked: 0, phDaysWorked: 0, warnings: split.warnings, rules: r };
    }
    const a = o.approved || {};
    const pending = { OT: split.overtime, REST: split.sunday, PH: split.publicHoliday };
    const ot = r2(Math.min(num(a.OT), pending.OT)), rest = r2(Math.min(num(a.REST), pending.REST)), ph = r2(Math.min(num(a.PH), pending.PH));
    const toil = a.phTreatment === "TOIL" ? ph : 0;
    const unpaid = r2(pending.OT - ot + pending.REST - rest + pending.PH - ph);
    return { hours: { ordinary: split.ordinary, overtime: ot, sunday: rest, publicHoliday: toil ? 0 : ph },
      pending, unpaid, toilBanked: toil, phDaysWorked: toil ? phDaysWorked : 0, warnings: split.warnings, rules: r };
  }
  function withRestDay(rules, restDay) {
    if (restDay == null || +restDay === 0) return rules;
    return Object.assign({}, rules, { hours: Object.assign({}, rules.hours, { sundayDays: [+restDay] }) });
  }

  // ---------- leave ---------------------------------------------------
  // Working days a year, accrued a little every day from the later of the
  // start date and the opening balance's date (no maximum carried).
  const LEAVE_TYPES = {
    REC:  { label: "Recreation leave", perYear: 15, unit: "days" },
    SLFP: { label: "Sick leave",       perYear: 9,  unit: "days" },
    LSL:  { label: "Long service leave", perYear: 9, unit: "days" },
    TOIL: { label: "Time off in lieu",  perYear: 0,  unit: "hours" },
  };
  const LEAVE_TAKEN_CODES = ["REC", "SLFP", "LSL", "TOIL", "MATL", "LWOP"];
  // Paid leave, as it is called on a pay.
  const LEAVE_NAMES = { REC: "Recreation leave", SLFP: "Sick leave full pay", LSL: "Long service leave", TOIL: "Time off in lieu", MATL: "Maternity leave" };

  // Maternity leave (MATL): 30 paid working days for each birth, Monday to
  // Friday whatever the Shift. It doesn't build up, so it has no balance on
  // CG_Pay_<PG>_Leave: what is used is counted from the Entries. Entries more
  // than `gapDays` apart are for different births.
  const MATERNITY = { code: "MATL", days: 30, workDays: [1, 2, 3, 4, 5], gapDays: 90 };
  const isMaternity = f => f.EntryType === "Leave" && up(f.Code) === MATERNITY.code;
  // The maternity leave that `date` belongs to, from all this Employee's Entries.
  // Returns { used, left, spans: [{ from, to }], oneOffs }. oneOffs: MATL typed as a
  // one-off allowance near that date, which has no days and so isn't in `used`.
  function maternityLeave(entries, date) {
    const all = (entries || []).map(en => en.fields || en), near = (from, to) => dayNum(day(date)) - dayNum(to) <= MATERNITY.gapDays && dayNum(from) - dayNum(day(date)) <= MATERNITY.gapDays;
    const span = f => ({ from: day(f.FromDate || f.ToDate || ""), to: day(f.ToDate || f.FromDate || "") });
    const births = [];
    all.filter(isMaternity).map(f => Object.assign(span(f), { days: num(f.Days) })).filter(s => s.from)
      .sort((a, b) => a.from < b.from ? -1 : a.from > b.from ? 1 : 0).forEach(s => {
        const b = births[births.length - 1];
        if (b && dayNum(s.from) - dayNum(b.to) <= MATERNITY.gapDays) { b.spans.push(s); if (s.to > b.to) b.to = s.to; }
        else births.push({ from: s.from, to: s.to, spans: [s] });
      });
    const spans = births.filter(b => near(b.from, b.to)).flatMap(b => b.spans);
    const used = r2(spans.reduce((n, s) => n + s.days, 0));
    const oneOffs = all.filter(f => f.EntryType === "Allowance" && up(f.Code) === MATERNITY.code && span(f).from && near(span(f).from, span(f).to));
    return { used, left: Math.max(0, r2(MATERNITY.days - used)), spans, oneOffs };
  }
  // The date the last of `days` working days falls on, counting from `from`.
  function maternityEnd(from, days, holidays) {
    const ph = new Set(holidays || []);
    let k = dayNum(day(from)), left = Math.ceil(num(days));
    if (!(left > 0)) return "";
    for (;; k++) { const d = isoOf(k); if (MATERNITY.workDays.includes(weekdayOf(d)) && !ph.has(d) && --left === 0) return d; }
  }
  // Balance of one leave type as at a date.
  //   pay      CG_Pay_<PG>_Employees fields (StartDate, EmploymentStatus)
  //   opening  CG_Pay_<PG>_Leave item for this type, or null
  //   entries  all this Employee's CG_Pay_<PG>_Entries (any period)
  //   asAt     YYYY-MM-DD
  //   hoursPerDay  for TOIL taken in days
  function leaveBalance(type, pay, opening, entries, asAt, hoursPerDay) {
    const t = LEAVE_TYPES[type]; if (!t) return null;
    const pf = (pay && pay.fields) || pay || {};
    const of = (opening && opening.fields) || opening || null;
    const casual = String(pf.EmploymentStatus || "").toLowerCase() === "casual";
    const from = of && of.AsAt ? day(of.AsAt) : (pf.StartDate ? day(pf.StartDate) : "");
    if (!from) return { type, known: false, balance: 0, accrued: 0, taken: 0, opening: 0, from: "" };
    const openingAmt = of ? num(of.Opening) : 0;
    const days = Math.max(0, dayNum(day(asAt)) - dayNum(from));
    const accrued = casual ? 0 : r2(t.perYear * days / 365);
    let taken = 0, banked = 0;
    for (const en of entries || []) {
      const f = en.fields || en;
      const d = day(f.FromDate || f.ToDate || "");
      if (type === "TOIL" && f.EntryType === "Overtime" && up(f.Code) === "PH" && f.Treatment === "TOIL") {
        const when = day(f.ToDate || f.FromDate || f.PeriodEnd || "");
        if (!when || (when > from && when <= day(asAt))) banked += num(f.Hours);
      }
      if (f.EntryType !== "Leave" || up(f.Code) !== type || !d || d <= from || d > day(asAt)) continue;
      taken += type === "TOIL" ? num(f.Days) * (hoursPerDay || 8) : num(f.Days);
    }
    return { type, known: true, opening: openingAmt, accrued: r2(accrued + banked), taken: r2(taken),
      balance: r2(openingAmt + accrued + banked - taken), from, casual, unit: t.unit };
  }

  // Builds the engine's employee + period input for one Employee and
  // runs it. Returns the engine's payslip plus what CG Time adds: loan
  // lines, overtime not paid, problems that stop the pay being
  // calculated, and notes.
  //   emp        CG_Employees item
  //   pay        CG_Pay_<PG>_Employees item (or null: not set up yet)
  //   items      that Employee's CG_Pay_<PG>_Items
  //   loans      that Employee's CG_Pay_<PG>_Loans
  //   codes      code objects (codeFromItem), by code
  //   days       [{ date, hours }] hours to pay from the Hours tab
  //   ctx        { periodStart, periodEnd, overtimePolicy, paidBy, engine, rules,
  //                entries (this Employee's Entries for this period),
  //                holidays [YYYY-MM-DD], workDays [0-6], hoursPerDay,
  //                earlierEntries (this Employee's Entries in earlier pays),
  //                allHolidays (holidays outside this period too),
  //                rulesForFortnight(start, end): rules for a later fortnight }
  function calculate(emp, pay, items, loans, codes, days, ctx) {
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
    // Only for years whose non-resident rates are confirmed (tax.nonResidentConfirmed in the rules file).
    if (!e.resident && !ctx.rules.tax.nonResidentConfirmed)
      problems.push(`Non-resident tax for ${ctx.rules.effectiveFrom.slice(0, 4)} isn't confirmed with the IRC yet - calculate this person outside CG Time.`);

    const byCode = codes || {};
    const addByCode = (codeText, amount, oneOff) => {
      const c = byCode[up(codeText)];
      const tag = oneOff ? " (this pay)" : "";
      if (!c) { problems.push(`Pay code ${codeText || "(blank)"} isn't on Setup -> Pay Codes.`); return; }
      if (!c.active) { notes.push(`${c.code} is inactive on Setup -> Pay Codes, so it was left out.`); return; }
      if (c.type === "Allowance") e.allowances.push({ code: c.code, label: c.description + tag, amount, taxable: c.taxable, cash: c.cash, superable: c.superable });
      else if (c.type === "Deduction" && c.kind === "Sacrifice") e.sacrifices.push({ code: c.code, amount });
      else if (c.type === "Deduction" && c.kind === "Loan" && !oneOff) notes.push(`${c.code} is a loan code: enter it on Loans, not as a recurring deduction.`);
      else if (c.type === "Deduction") e.deductions.push({ code: c.code, kind: c.kind === "External" ? "external" : "internal", amount, label: c.description + tag });
      else notes.push(`${c.code} (${c.type}) can't be added here, so it was left out.`);
    };
    for (const it of items || []) {
      if (!itemApplies(it, ctx.periodStart, ctx.periodEnd)) continue;
      const f = it.fields || it;
      addByCode(f.Code, r2(num(f.Amount)), false);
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

    // This pay's Entries: one-offs, overtime approved, leave taken.
    const approved = { OT: 0, REST: 0, PH: 0, phTreatment: "Pay" };
    const leave = [], paid = [];
    const pStart = day(ctx.periodStart), pEnd = day(ctx.periodEnd), hpd = num(ctx.hoursPerDay) || 8;
    const allHolidays = ctx.allHolidays || ctx.holidays || [];
    const salAmount = f => num(f.Amount) ? r2(num(f.Amount)) : r2(num(f.Hours) * e.hourlyRate);
    const leaveAmount = f => salaried || up(f.Code) === "LWOP" ? 0 : r2(num(f.Days) * hpd * e.hourlyRate);
    const isSal = f => f.EntryType === "Allowance" && (byCode[up(f.Code)] || {}).type === "Salary" && byCode[up(f.Code)].active;
    const isLeave = f => f.EntryType === "Leave" && LEAVE_TAKEN_CODES.includes(up(f.Code));
    const paidEntry = f => ({ f, amount: isSal(f) ? salAmount(f) : isLeave(f) ? leaveAmount(f) : 0, dates: entryDates(f, ctx.workDays, allHolidays) });
    for (const en of ctx.entries || []) {
      const f = en.fields || en;
      const ec = byCode[up(f.Code)];
      if (f.EntryType === "Allowance" && ec && ec.type === "Salary" && ec.active) {
        // Hours worked in an earlier pay, paid now (aPay's "retrospective
        // adjustment"): Hours x this pay's rate, or the Amount if one is given.
        // Dated after this pay, it is pay in advance.
        const amount = salAmount(f), last = day(f.ToDate || f.FromDate || ""), first = day(f.FromDate || f.ToDate || "");
        const what = first > pEnd ? "paid in advance" : last > pEnd ? "partly paid in advance" : "from an earlier pay";
        const when = f.FromDate ? ` (${day(f.FromDate)}${f.ToDate && day(f.ToDate) !== day(f.FromDate) ? " to " + day(f.ToDate) : ""})` : "";
        if (amount) e.allowances.push({ code: ec.code, label: `${ec.description}: ${num(f.Hours) ? num(f.Hours) + " h " : ""}${what}${when}`,
          amount, taxable: true, cash: true, superable: true });
      }
      else if (f.EntryType === "Allowance" || f.EntryType === "Deduction") addByCode(f.Code, r2(num(f.Amount)), true);
      else if (f.EntryType === "Overtime" && OT_CODES[up(f.Code)]) {
        approved[up(f.Code)] += num(f.Hours);
        if (up(f.Code) === "PH" && f.Treatment === "TOIL") approved.phTreatment = "TOIL";
      } else if (f.EntryType === "Leave" && LEAVE_TAKEN_CODES.includes(up(f.Code))) leave.push({ code: up(f.Code), days: num(f.Days) });
    }

    // Pay in advance: the part of SAL and leave entries dated after this pay,
    // fortnight by fortnight.
    const hourly = e.hourlyRate || (salaried ? e.annualSalary / ctx.rules.salaryHoursPerYear : 0);
    for (const en of ctx.entries || []) {
      const p = paidEntry(en.fields || en);
      if (!p.amount || !p.dates.length || p.dates[p.dates.length - 1] <= pEnd) continue;
      if (hourly > 0 && p.amount / hourly > p.dates.length * ctx.rules.hours.maxPerDay + 0.01) {
        const n = p.dates.length;
        problems.push(`${up(p.f.Code)} paid in advance is K${p.amount.toFixed(2)} for ${n} work day${n === 1 ? "" : "s"} (${day(p.f.FromDate)}${n > 1 ? " to " + day(p.f.ToDate) : ""}). Enter the first and last day it covers, so the tax is right.`);
        continue;
      }
      paid.push(p);
    }
    const advance = [], len = ctx.rules.periodDays || 14;
    const lastPaid = paid.reduce((m, p) => p.dates[p.dates.length - 1] > m ? p.dates[p.dates.length - 1] : m, pEnd);
    for (let k = dayNum(pEnd) + 1; k <= dayNum(lastPaid); k += len) {
      const part = advanceIn(paid, isoOf(k), isoOf(k + len - 1), ctx.workDays);
      if (!part) continue;
      part.rules = ctx.rulesForFortnight ? ctx.rulesForFortnight(part.start, part.end) : ctx.rules;
      if (part.rules) advance.push(part);
      else problems.push(`There are no tax rules yet for the fortnight from ${part.start}, which is paid in advance here.`);
    }
    // What earlier pays paid in advance for this fortnight.
    const before = (ctx.earlierEntries || []).map(en => paidEntry(en.fields || en)).filter(p => p.amount);
    const was = advanceIn(before, pStart, pEnd, ctx.workDays), advancePaid = was ? [was] : [];
    const salDates = new Set(before.filter(p => isSal(p.f)).flatMap(p => p.dates));

    // Maternity leave: 30 paid days a birth, and it needs its dates to be counted.
    const upToNow = (ctx.earlierEntries || []).concat(ctx.entries || []);
    const maternity = (ctx.entries || []).map(en => en.fields || en).filter(isMaternity), tooMany = [];
    if (maternity.some(f => !day(f.FromDate || "") || !day(f.ToDate || ""))) problems.push("Maternity leave needs its first and last day. Add it again on Entries with both.");
    else if (maternity.length) {
      const m = maternityLeave(upToNow, maternity.reduce((d, f) => day(f.ToDate) > d ? day(f.ToDate) : d, ""));
      if (m.used > MATERNITY.days) tooMany.push(`Maternity leave comes to ${m.used} days with this pay. It is ${MATERNITY.days} paid days`);
      else notes.push(`Maternity leave: ${m.used} of ${MATERNITY.days} paid days used up to this pay.`);
      if (m.oneOffs.length) tooMany.push(`${m.oneOffs.length} MATL one-off allowance${m.oneOffs.length === 1 ? " isn't" : "s aren't"} counted in the maternity leave days. Check the same days aren't paid twice`);
    }
    // Hourly staff: more days than the dates hold would be taxed in too few
    // fortnights, and other paid leave on the same days would be paid twice.
    // Under half a day over is left alone: hours turned into days don't always come out even.
    if (!salaried && !problems.length) {
      for (const f of (ctx.entries || []).map(en => en.fields || en).filter(x => isLeave(x) && up(x.Code) !== "LWOP" && day(x.FromDate || x.ToDate || ""))) {
        const n = entryDates(f, ctx.workDays, allHolidays).length;
        if (num(f.Days) - n >= 0.5) tooMany.push(`${LEAVE_NAMES[up(f.Code)]} of ${num(f.Days)} days is dated ${day(f.FromDate || f.ToDate)} to ${day(f.ToDate || f.FromDate)}, which has only ${n} working day${n === 1 ? "" : "s"}. Correct the dates or the days, or the tax will be wrong`);
      }
    }
    if (!salaried) {
      const now = (ctx.entries || []).map(en => en.fields || en), all = upToNow.map(en => en.fields || en).filter(f => isLeave(f) && up(f.Code) !== "LWOP" && num(f.Days) > 0);
      const twice = new Set();
      all.forEach((f, i) => all.slice(i + 1).forEach(g => {
        if (!(isMaternity(f) || isMaternity(g)) || !(now.includes(f) || now.includes(g))) return;
        const other = new Set(entryDates(g, ctx.workDays, allHolidays));
        entryDates(f, ctx.workDays, allHolidays).filter(d => other.has(d)).forEach(d => twice.add(d));
      }));
      if (twice.size) tooMany.push(`${twice.size} day${twice.size === 1 ? " has" : "s have"} maternity leave and another paid leave entry. Check they aren't paid twice`);
    }
    const onMaternity = d => upToNow.some(en => { const f = en.fields || en; return isMaternity(f) && day(f.FromDate || "") <= d && d <= day(f.ToDate || ""); });

    const holidays = ctx.holidays || [];
    const h = salaried ? { hours: {}, pending: { OT: 0, REST: 0, PH: 0 }, unpaid: 0, toilBanked: 0, phDaysWorked: 0, warnings: [], rules: ctx.rules }
      : hoursFor(days, ctx.overtimePolicy, ctx.engine, ctx.rules, { restDay: num(pf.RestDay === "Saturday" ? 6 : 0), holidays, approved });
    if (h.unpaid > 0) notes.push(`${h.unpaid.toFixed(2)} h of overtime, rest-day or public-holiday hours not paid: not approved on Entries.`);
    if (h.toilBanked > 0) notes.push(`${h.toilBanked.toFixed(2)} h banked as time off in lieu.`);

    // Public holidays on a work day that weren't worked: usual pay
    // (permanent / part-time hourly staff; salaried pay already covers them).
    // Each one that was worked gives it too, on top of the hours worked (phWorked).
    let phNotWorked = h.phDaysWorked, phWorked = 0, phInAdvance = 0;
    if (!salaried) {
      const worked = new Set((days || []).filter(d => num(d.hours) > 0).map(d => day(d.date)));
      const wd = new Set(ctx.workDays && ctx.workDays.length ? ctx.workDays : [1, 2, 3, 4, 5]);
      const due = holidays.filter(d => d >= day(ctx.periodStart) && d <= day(ctx.periodEnd) && (onMaternity(d) ? MATERNITY.workDays.includes(weekdayOf(d)) : wd.has(weekdayOf(d)))), off = due.filter(d => !worked.has(d)).length;
      phNotWorked += off; phWorked = due.length - off;
      phInAdvance = e.status === "casual" ? 0 : due.filter(d => salDates.has(d)).length;
      if (phInAdvance) notes.push(`${phInAdvance} public holiday${phInAdvance === 1 ? " was" : "s were"} paid in advance in an earlier pay, so not paid again.`);
    }

    // Leave taken this pay. Salaried: salary continues (LWOP takes days off).
    // Hourly: each day paid at the usual day's hours x rate (REC at base -
    // regular allowances keep being paid every pay anyway); LWOP unpaid.
    let unpaidDays = 0;
    for (const lv of leave) {
      if (lv.code === "LWOP") { if (salaried) unpaidDays += lv.days; continue; }
      if (salaried || !(lv.days > 0)) continue;
      const label = LEAVE_NAMES[lv.code];
      e.allowances.push({ code: lv.code, label: `${label} ${lv.days} d x ${hpd} h`, amount: r2(lv.days * hpd * e.hourlyRate), taxable: true, cash: true, superable: true });
    }

    if (problems.length) return { problems, notes, result: null, loanLines, leave, overtime: h };
    const period = Object.assign({ advance, advancePaid }, salaried ? { unpaidDays }
      : { hours: h.hours, publicHolidaysNotWorked: phNotWorked, publicHolidaysWorked: phWorked, publicHolidaysInAdvance: phInAdvance });
    const result = ctx.engine.payslip(e, period, h.rules || ctx.rules);
    result.warnings.push(...tooMany);
    const again = salaried ? 0 : (days || []).filter(d => num(d.hours) > 0 && before.some(p => p.dates.includes(day(d.date)))).length;
    if (again) result.warnings.push(`${again} day${again === 1 ? "" : "s"} worked in this pay ${again === 1 ? "was" : "were"} already paid in advance. Check they aren't paid twice`);
    if (!salaried && num(pf.RestDay === "Saturday" ? 6 : 0) === 6)
      result.lines.forEach(l => { if (l.code === "SUN") l.label = l.label.replace("Sunday", "Rest day (Saturday)"); });
    return { problems, notes: notes.concat(h.warnings || []), result, loanLines, leave, overtime: h };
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
        out.push({ method: "Bank", bank: f[`Bank${n}`] || "", branch: f[`Branch${n}`] || "", account: f[`Account${n}`], name: f[`AccountName${n}`] || "", amount: take });
        left = r2(left - take);
      }
    }
    out.unshift({ method: "Bank", bank: f.Bank1 || "", branch: f.Branch1 || "", account: f.Account1 || "", name: f.AccountName1 || "", amount: left });
    return out;
  }

  // The rules for a pay date: the set for that year, or null if there isn't one.
  function rulesFor(sets, date) {
    const year = day(date || "").slice(0, 4);
    return (sets || []).find(r => r.effectiveFrom.slice(0, 4) === year) || null;
  }

  const api = {
    rulesFor, CODES_LIST, listsFor, isPayList, CODE_TYPES, DEDUCTION_KINDS, DEFAULT_CODES, codeFromItem,
    LOAN_STATUS, loanRepayment, loanBalance, itemApplies, hoursFor, calculate, totals, disbursements,
    workingDays, OT_CODES, LEAVE_TYPES, LEAVE_TAKEN_CODES, leaveBalance, MATERNITY, maternityLeave, maternityEnd,
  };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else global.PayrollSetup = api;
})(typeof window !== "undefined" ? window : globalThis);
