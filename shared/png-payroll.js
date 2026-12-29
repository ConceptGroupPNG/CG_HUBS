/* =====================================================================
   Portable PNG payroll calculator. No screen code, no client names.
   Every rate comes from a rules object (png-payroll-rules.js), so the
   same code serves any client and any year.

   In node:    const pay = require("./png-payroll.js");
               const rules = require("./png-payroll-rules.js");
   In a page:  load png-payroll-rules.js then png-payroll.js;
               use window.PNGPayroll and window.PNG_PAYROLL_RULES_2026.

   Main calls
     splitHours(days, rules)              timesheet days -> ordinary / overtime / sunday / holiday hours
     payslip(employee, period, rules)     one fortnight's pay: gross, tax, super, deductions, net
     periodTax(taxablePay, opts, rules)   salary or wages tax for one fortnight
     advanceTax(parts, opts, rules)       tax on pay in advance, in the fortnights it is for
     leavePayout(input, rules)            annual / long service leave paid as a lump sum, with tax
   Money is rounded to the toea (2 decimals) at each line.
   ===================================================================== */
(function (root) {
  const r2 = n => Math.round((n + Number.EPSILON) * 100) / 100;
  const sum = (a, f) => a.reduce((s, x) => s + (f ? f(x) : x), 0);
  const dayNo = d => Math.round(Date.UTC(+d.slice(0, 4), +d.slice(5, 7) - 1, +d.slice(8, 10)) / 86400000);
  const weekday = d => (dayNo(d) + 4) % 7;   // 0 = Sunday

  /* ---------- tax ---------- */

  // Tax on a yearly amount under a scale of { upTo, rate } bands.
  function scaleTax(income, scale) {
    let tax = 0, low = 0;
    for (const b of scale) {
      const high = b.upTo == null ? Infinity : b.upTo;
      if (income > low) tax += (Math.min(income, high) - low) * b.rate;
      low = high;
    }
    return tax;
  }

  function scaleFor(opts, rules) {
    const t = rules.tax;
    if (opts.declaration === false && t.noDeclarationCoversNonResidents) return [{ upTo: null, rate: t.noDeclarationFlatRate }];
    if (opts.resident === false) return t.nonResident;
    if (opts.declaration === false) return [{ upTo: null, rate: t.noDeclarationFlatRate }];
    return t.resident;
  }

  // Yearly dependant rebate for a gross yearly tax.
  function dependantRebate(grossTax, dependants, rules) {
    const d = rules.tax.dependantRebate; if (!d || !d.enabled || !(dependants > 0) || grossTax <= 0) return 0;
    const n = Math.min(Math.floor(dependants), d.pct.length - 1);
    let r = Math.min(Math.max(grossTax * d.pct[n], d.min[n]), d.max[n]);
    if (d.notMoreThanTax) r = Math.min(r, grossTax);
    return r;
  }

  // Yearly tax on yearly taxable salary, before the K200 deduction is taken.
  // opts: { resident (default true), declaration (default true), dependants }
  function annualTax(annualTaxable, opts, rules) {
    const o = Object.assign({ resident: true, declaration: true, dependants: 0 }, opts);
    const t = rules.tax;
    const ded = o.resident === false ? (t.nonResidentGetsDeduction ? t.annualDeduction : 0) : (o.declaration === false ? 0 : t.annualDeduction);
    const income = Math.max(0, annualTaxable - ded);
    const gross = scaleTax(income, scaleFor(o, rules));
    const rebate = (o.resident && o.declaration) ? dependantRebate(gross, o.dependants, rules) : 0;
    return { income, gross, rebate, tax: Math.max(0, gross - rebate) };
  }

  // The same calculation as periodTax, step by step, for showing how a
  // fortnight's tax was worked out: yearly taxable pay, the deduction, tax
  // in each band, the dependant rebate and the fortnight's share.
  function taxWorkings(taxablePay, opts, rules) {
    const o = Object.assign({ resident: true, declaration: true, dependants: 0 }, opts);
    const t = rules.tax, P = rules.periodsPerYear;
    const annualTaxable = taxablePay * P;
    const a = annualTax(annualTaxable, o, rules);
    const pays = !!t.period;                // tax comes from a fortnightly table
    const scale = scaleFor(o, pays ? { tax: Object.assign({}, t, t.period) } : rules), base = pays ? taxablePay : a.income;
    const bands = []; let low = 0;
    for (const b of scale) {
      const high = b.upTo == null ? Infinity : b.upTo;
      if (base > low) bands.push({ from: low, to: b.upTo == null ? null : high, rate: b.rate, amount: Math.min(base, high) - low, tax: (Math.min(base, high) - low) * b.rate });
      low = high;
    }
    const d = t.dependantRebate || {};
    const n = Math.min(Math.floor(o.dependants || 0), (d.pct || [0]).length - 1);
    const rebateRule = (o.resident && o.declaration && d.enabled && o.dependants > 0) ? { dependants: n, pct: d.pct[n], min: d.min[n], max: d.max[n] } : null;
    return { periods: P, taxablePay, annualTaxable, deduction: annualTaxable - a.income > 0 ? Math.min(annualTaxable, annualTaxable - a.income) : 0,
      income: a.income, scale: o.resident === false ? "non-resident" : o.declaration === false ? "no declaration" : "resident", bands,
      grossTax: a.gross, rebateRule, rebate: a.rebate, annualTax: a.tax, periodTax: periodTax(taxablePay, opts, rules).tax, perPeriod: pays };
  }

  // Salary or wages tax on one fortnight's taxable pay. Rules with a fortnightly
  // table (tax.period, from 2027) use it for the tax, and the yearly scale only
  // for the dependant credit. It is rounded once, at the end.
  function periodTax(taxablePay, opts, rules) {
    const P = rules.periodsPerYear, a = annualTax(taxablePay * P, opts, rules);
    if (rules.tax.period) {
      const gross = scaleTax(Math.max(0, taxablePay), scaleFor(Object.assign({ resident: true, declaration: true }, opts), { tax: Object.assign({}, rules.tax, rules.tax.period) }));
      const rebate = Math.min(a.rebate / P, gross);
      return { tax: r2(gross - rebate), gross: r2(gross), rebate: r2(rebate), annual: a };
    }
    return { tax: r2(a.tax / P), gross: r2(a.gross / P), rebate: r2(a.rebate / P), annual: a };
  }

  // Tax on pay in advance. IRC, Salary and Wages Tax, "Payments in advance": tax it
  // as if it had been paid at the normal time. Each fortnight it covers is taxed by
  // itself; part of a fortnight takes that share of a full fortnight's tax.
  // parts: [{ amount, share (of the fortnight's work days, 0-1; default 1), rules (default: rules) }]
  function advanceTax(parts, opts, rules) {
    const out = (parts || []).map(p => {
      const share = p.share > 0 && p.share < 1 ? p.share : 1;
      return Object.assign({}, p, { share, tax: r2(periodTax(p.amount / share, opts, p.rules || rules).tax * share) });
    });
    return { parts: out, amount: r2(sum(out, p => p.amount)), tax: r2(sum(out, p => p.tax)) };
  }

  /* ---------- hours ---------- */

  // days: [{ date: "YYYY-MM-DD", hours, publicHoliday? }] for one person, one period
  // (paid hours, after unpaid breaks). Returns hour buckets and per-day detail.
  function splitHours(days, rules, opts) {
    const h = rules.hours, ph = new Set((opts && opts.publicHolidays) || rules.publicHolidays || []);
    const out = { ordinary: 0, overtime: 0, sunday: 0, publicHoliday: 0, days: [], warnings: [] };
    let weekOrd = 0, weekStart = null;
    for (const d of [...days].sort((a, b) => a.date < b.date ? -1 : 1)) {
      const hrs = +d.hours || 0, row = { date: d.date, hours: hrs, ordinary: 0, overtime: 0, sunday: 0, publicHoliday: 0 };
      if (hrs > h.maxPerDay) out.warnings.push(`${d.date}: ${hrs} h is over the ${h.maxPerDay} h daily limit`);
      if (weekStart == null || dayNo(d.date) - weekStart >= 7) { weekStart = dayNo(d.date); weekOrd = 0; }
      if (d.publicHoliday || ph.has(d.date)) row.publicHoliday = hrs;
      else if (h.sundayDays.includes(weekday(d.date))) row.sunday = hrs;
      else {
        let ord = Math.min(hrs, h.ordinaryPerDay);
        if (h.overtimeBasis === "weekly") ord = Math.max(0, Math.min(hrs, h.ordinaryPerWeek - weekOrd));
        weekOrd += ord; row.ordinary = ord; row.overtime = hrs - ord;
      }
      for (const k of ["ordinary", "overtime", "sunday", "publicHoliday"]) out[k] += row[k];
      out.days.push(row);
    }
    for (const k of ["ordinary", "overtime", "sunday", "publicHoliday"]) out[k] = r2(out[k]);
    return out;
  }

  /* ---------- one fortnight ---------- */

  // employee: {
  //   payType: "salary" | "hourly", annualSalary, hourlyRate, status: "permanent"|"casual"|"part-time",
  //   resident, declaration, dependants,
  //   superMember (bool), superExtraPct, superExtraFixed,          // employee's own extra contribution
  //   allowances: [{ code, amount, taxable, cash, superable }],     // fortnightly amounts
  //   sacrifices: [{ code, amount }],                               // pre-tax (salary packaging)
  //   deductions: [{ code, amount, kind: "internal"|"external"|"advance" }]
  // }
  // period: { hours: { ordinary, overtime, sunday, publicHoliday }, publicHolidaysNotWorked, unpaidDays, otherTaxable: [{code,amount}],
  //           publicHolidaysWorked: how many holidays the publicHoliday hours were worked on. Each also gives the usual day's pay. Left out, it is one,
  //           publicHolidaysInAdvance: how many of those usual days an earlier pay has already paid,
  //           advance: [{ amount, share, rules }],      // part of the pay above that is for later fortnights, see advanceTax
  //           advancePaid: [{ amount, share, rules }] } // what earlier pays paid in advance for this fortnight
  function payslip(employee, period, rules) {
    const e = Object.assign({ payType: "salary", status: "permanent", resident: true, declaration: true, dependants: 0,
      superMember: true, superExtraPct: 0, superExtraFixed: 0, allowances: [], sacrifices: [], deductions: [] }, employee);
    const p = Object.assign({ hours: {}, publicHolidaysNotWorked: 0, unpaidDays: 0, otherTaxable: [], publicHolidaysInAdvance: 0, advance: [], advancePaid: [] }, period);
    const h = rules.hours, hrs = Object.assign({ ordinary: 0, overtime: 0, sunday: 0, publicHoliday: 0 }, p.hours);
    const warnings = [], lines = [];
    const add = (code, label, qty, rate, amount, flags) => lines.push(Object.assign({ code, label, qty, rate, amount: r2(amount) }, flags));

    let rate, base;
    if (e.payType === "salary") {
      const perPeriod = rules.salaryPerPeriod === "periods" ? e.annualSalary / rules.periodsPerYear : e.annualSalary / 365 * rules.periodDays;
      rate = e.annualSalary / rules.salaryHoursPerYear;
      const dayRate = perPeriod / rules.leave.dayRateDivisor;
      base = perPeriod - dayRate * p.unpaidDays;
      add("BASE", "Base salary", null, null, base, { taxable: true, cash: true, superable: true });
    } else {
      rate = e.hourlyRate;
      add("ORD", "Ordinary hours", hrs.ordinary, rate, hrs.ordinary * rate, { taxable: true, cash: true, superable: true });
      const worked = hrs.publicHoliday > 0 ? Math.max(1, p.publicHolidaysWorked || 1) : 0;
      const days = Math.max(0, p.publicHolidaysNotWorked + worked - p.publicHolidaysInAdvance);
      if (e.status !== "casual" && days > 0) {
        add("PHPAID", "Public holiday (usual pay)", days * h.publicHolidayPaidHours, rate, days * h.publicHolidayPaidHours * rate, { taxable: true, cash: true, superable: true });
      }
      if (rate < rules.minimumWageHourly) warnings.push(`Hourly rate K${rate} is below the minimum wage K${rules.minimumWageHourly}`);
    }
    if (hrs.overtime) add("OT", `Overtime x${h.overtime}`, hrs.overtime, r2(rate * h.overtime), hrs.overtime * rate * h.overtime, { taxable: true, cash: true, superable: false });
    if (hrs.sunday) add("SUN", `Sunday x${h.sunday}`, hrs.sunday, r2(rate * h.sunday), hrs.sunday * rate * h.sunday, { taxable: true, cash: true, superable: false });
    if (hrs.publicHoliday) add("PH", `Public holiday worked x${h.publicHolidayWorked}`, hrs.publicHoliday, r2(rate * h.publicHolidayWorked), hrs.publicHoliday * rate * h.publicHolidayWorked, { taxable: true, cash: true, superable: false });
    for (const a of e.allowances) add(a.code, a.label || a.code, null, null, a.amount, { taxable: a.taxable !== false, cash: a.cash !== false, superable: !!a.superable });
    for (const a of p.otherTaxable) add(a.code, a.label || a.code, null, null, a.amount, { taxable: true, cash: true, superable: false });

    const gross = r2(sum(lines.filter(l => l.cash), l => l.amount));
    const sacrifice = r2(sum(e.sacrifices, s => +s.amount || 0));
    const taxable = r2(sum(lines.filter(l => l.taxable), l => l.amount) - sacrifice);
    const superBase = r2(sum(lines.filter(l => l.superable), l => l.amount));
    // Pay in advance is taxed in the fortnights it is for. This fortnight counts what
    // was already paid for it, less the tax already taken on that (never a refund).
    const advance = advanceTax(p.advance, e, rules), paid = advanceTax(p.advancePaid, e, rules);
    const taxableNow = r2(taxable - advance.amount + paid.amount);
    const tx = periodTax(taxableNow, e, rules);
    const tax = r2(Math.max(0, tx.tax - paid.tax) + advance.tax);

    const sup = rules.super, inSuper = e.superMember !== false;
    const superEmployee = inSuper ? r2(superBase * sup.employeePct / 100) : 0;
    const superExtra = inSuper ? r2(e.superExtraFixed > 0 ? e.superExtraFixed : superBase * (e.superExtraPct || 0) / 100) : 0;
    const superEmployer = inSuper ? r2(superBase * sup.employerPct / 100) : 0;

    const ded = e.deductions.map(d => ({ code: d.code, kind: d.kind || "external", amount: r2(+d.amount || 0) }));
    const otherDed = r2(sum(ded, d => d.amount));
    const net = r2(gross - sacrifice - tax - superEmployee - superExtra - otherDed);

    const voluntary = r2(otherDed + superExtra + sacrifice);
    if (voluntary > gross * rules.deductions.maxPctOfWages / 100)
      warnings.push(`Deductions K${voluntary} are over ${rules.deductions.maxPctOfWages}% of wages: needs the employee's written consent / Secretary's approval`);
    const adv = r2(sum(ded.filter(d => d.kind === "advance"), d => d.amount));
    if (adv > (net + adv) * rules.deductions.advanceMaxPctOfNet / 100)
      warnings.push(`Advance recovery K${adv} is over ${rules.deductions.advanceMaxPctOfNet}% of net wages`);
    if (net < 0) warnings.push("Net pay is below zero");

    return { lines, gross, sacrifice, taxable, superBase, tax, taxableNow, advance, advancePaid: paid, taxGross: tx.gross, rebate: tx.rebate,
      superEmployee, superExtra, superEmployer, deductions: ded, otherDeductions: otherDed, net, hourlyRate: r2(rate), warnings };
  }

  /* ---------- leave paid out as a lump sum ---------- */

  // input: { annualTaxable (the person's usual yearly taxable pay),
  //          fortnightBase, fortnightAllowances (regular cash allowances a fortnight),
  //          on: "termination" | "taken" (default "termination"),
  //          annualLeaveDays, longServiceDays, yearsOfService, resident, declaration, dependants }
  // The day rate uses rules.leave.payBasis: base only on termination, base + allowances when taken.
  // Annual leave: taxed at the marginal rate (as if spread over the year).
  // Long service leave: the lesser of the concession rate for the years of service or the marginal rate.
  function leavePayout(input, rules) {
    const o = Object.assign({ annualLeaveDays: 0, longServiceDays: 0, yearsOfService: 0, on: "termination", fortnightAllowances: 0 }, input);
    if (o.fortnightBase == null) o.fortnightBase = o.fortnightPay;           // older name
    const basis = (rules.leave.payBasis || {})[o.on] || "base";
    const fortnight = o.fortnightBase + (basis === "baseAndAllowances" ? o.fortnightAllowances : 0);
    const day = fortnight / rules.leave.dayRateDivisor;
    const annualLeave = r2(day * o.annualLeaveDays), longService = r2(day * o.longServiceDays);
    const t0 = annualTax(o.annualTaxable, o, rules).tax;
    const t1 = annualTax(o.annualTaxable + annualLeave, o, rules).tax;
    const t2 = annualTax(o.annualTaxable + annualLeave + longService, o, rules).tax;
    const annualLeaveTax = r2(t1 - t0), lslMarginal = r2(t2 - t1);
    const c = rules.lumpSum.concessions.find(x => o.yearsOfService >= x.minYears);
    let longServiceTax = lslMarginal, taxBasis = "marginal";
    if (c) {
      const conc = r2(longService * c.rate);
      if (!rules.lumpSum.lesserOfMarginal || conc < lslMarginal) { longServiceTax = conc; taxBasis = `${c.rate * 100}% concession`; }
    }
    return { payBasis: basis, dayRate: r2(day), annualLeave, annualLeaveTax, longService, longServiceTax, longServiceBasis: taxBasis,
      gross: r2(annualLeave + longService), tax: r2(annualLeaveTax + longServiceTax), net: r2(annualLeave + longService - annualLeaveTax - longServiceTax) };
  }

  /* ---------- super eligibility ---------- */
  function superRequired(employerHeadcount, monthsOfService, rules) {
    return employerHeadcount >= rules.super.mandatoryFromEmployees && monthsOfService >= rules.super.eligibleAfterMonths;
  }

  const api = { scaleTax, dependantRebate, annualTax, periodTax, advanceTax, taxWorkings, splitHours, payslip, leavePayout, superRequired, weekday, r2 };
  if (typeof module !== "undefined") module.exports = api; else root.PNGPayroll = api;
})(typeof window !== "undefined" ? window : globalThis);
