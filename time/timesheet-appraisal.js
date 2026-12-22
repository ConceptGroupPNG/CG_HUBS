/* =====================================================================
   CG TIME - Timesheet appraisal (Payroll -> Hours)
   ---------------------------------------------------------------------
   Before a Pay Group's timesheets are approved, CG Time looks through
   them for anything a payroll officer would want to question: very long
   days, back-to-back shifts, long breaks (split shifts), short days,
   staff with no days, salaried staff with hours, public holidays
   worked, long runs without a day off, and big changes from the
   last pay. Those checks are exact and run here, in the browser.

   Claude (on Amazon Bedrock, through the cg-time-appraisal service in
   AWS) then turns the findings into a short written appraisal: what to
   look at first and why. Claude only sees the findings and the figures
   below; it doesn't decide the numbers.

   Works in the browser (window.TimesheetAppraisal) and in Node.
   ===================================================================== */
(function (global) {
  "use strict";

  const r2 = n => Math.round((n + Number.EPSILON) * 100) / 100;
  const hm = h => { const m = Math.round(h * 60); return `${Math.floor(m / 60)}:${String(m % 60).padStart(2, "0")}`; };
  const WEEKDAY = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];
  const wd = d => new Date(d + "T00:00:00Z").getUTCDay();

  // What counts as worth a look. Kept in one place so they're easy to change.
  const LIMITS = {
    longDay: 12,          // hours paid in a day above this: check
    veryLongSpan: 20,     // clock in to clock out over this: back-to-back shifts
    longBreak: 2,         // a break this long (hours) usually means a split shift
    shortDay: 2,          // fewer hours paid than this in a day
    periodHigh: 110,      // hours in the fortnight above this
    changePct: 50,        // change from the last pay, in %, ...
    changeMin: 20,        // ... and at least this many hours
    daysInARow: 7,        // this many days running without a day off
  };

  // input: {
  //   payGroup, periodStart, periodEnd, overtimePolicy,
  //   rows:     [{ employeeNumber, name, days: [{ date, timeIn, timeOut, totalHours, breakHours, hours }] }]  hourly staff
  //   salaried: [{ employeeNumber, name, days }]
  //   noDays:   [{ employeeNumber, name }]       active hourly staff in the Pay Group with no days at all
  //   previous: { EMPNO: hours }                  last pay's hours (optional)
  //   holidays: ["YYYY-MM-DD"]
  // }
  function check(input) {
    const L = Object.assign({}, LIMITS, input.limits || {});
    const hol = new Set(input.holidays || []);
    const findings = [];
    const add = (severity, code, r, date, detail) => findings.push({ severity, code, employeeNumber: r.employeeNumber, name: r.name, date: date || "", detail });
    const periodDays = Math.round((Date.parse(input.periodEnd) - Date.parse(input.periodStart)) / 86400000) + 1;
    const totals = [];

    for (const r of input.rows || []) {
      const days = (r.days || []).slice().sort((a, b) => a.date < b.date ? -1 : 1);
      const hours = r2(days.reduce((s, d) => s + (d.hours || 0), 0));
      totals.push({ employeeNumber: r.employeeNumber, name: r.name, hours, days: days.length });
      for (const d of days) {
        const span = d.totalHours != null ? d.totalHours : d.hours;
        const brk = d.breakHours || 0;
        const when = `${WEEKDAY[wd(d.date)]} ${d.date}`;
        const times = d.timeIn ? ` (${d.timeIn}–${d.timeOut})` : "";
        if (span >= L.veryLongSpan) add("high", "back-to-back", r, d.date, `${when}: ${hm(span)} from clock in to clock out${times}, ${hm(d.hours)} paid - back-to-back shifts or a missed clock-out?`);
        else if (d.hours > L.longDay) add("medium", "long-day", r, d.date, `${when}: ${hm(d.hours)} paid in one day${times}.`);
        if (brk >= L.longBreak) add("low", "long-break", r, d.date, `${when}: ${hm(brk)} of breaks${times} - a split shift, or breaks clocked that weren't taken?`);
        if (d.hours > 0 && d.hours < L.shortDay) add("low", "short-day", r, d.date, `${when}: only ${hm(d.hours)} paid${times}.`);
        if (!d.timeOut && d.timeIn) add("high", "no-clock-out", r, d.date, `${when}: clocked in at ${d.timeIn} with no clock-out.`);
        if (hol.has(d.date)) add("medium", "public-holiday", r, d.date, `${when} is a public holiday and was worked (${hm(d.hours)})${input.overtimePolicy === "Not paid" ? " - paid at the ordinary rate under this Pay Group's rule" : " - double time or time in lieu needs an Entry"}.`);
      }
      // Days in a row without a day off (7 or more needs a look).
      let run = 0, best = 0, bestEnd = "", lastDate = "";
      for (const d of days) {
        if (d.date === lastDate) continue;
        run = lastDate && (Date.parse(d.date) - Date.parse(lastDate)) === 86400000 ? run + 1 : 1;
        if (run > best) { best = run; bestEnd = d.date; }
        lastDate = d.date;
      }
      const distinct = new Set(days.map(d => d.date)).size;
      if (distinct >= periodDays) add("medium", "no-day-off", r, "", `Worked all ${periodDays} days of the fortnight with no day off.`);
      else if (best >= L.daysInARow) add("low", "days-in-a-row", r, "", `Worked ${best} days in a row (to ${bestEnd}) with no day off.`);
      if (hours > L.periodHigh) add("medium", "high-hours", r, "", `${hm(hours)} in the fortnight.`);
      const prev = (input.previous || {})[r.employeeNumber];
      if (prev != null && prev > 0) {
        const diff = hours - prev, pct = Math.abs(diff) / prev * 100;
        if (pct >= L.changePct && Math.abs(diff) >= L.changeMin) add("low", "change", r, "", `${hm(hours)} this pay against ${hm(prev)} last pay (${diff > 0 ? "+" : "−"}${Math.round(pct)}%).`);
      }
    }
    const noDays = input.noDays || [];
    if (noDays.length && !(input.rows || []).length) {
      // Nobody has any days: the timesheets haven't been loaded, not 40 separate problems.
      findings.push({ severity: "high", code: "no-timesheets", employeeNumber: "", name: "", date: "",
        detail: `No timesheets loaded for this Pay Period - none of the ${noDays.length} active hourly Employees has any days. Upload the timesheets, then appraise again.` });
    } else {
      for (const r of noDays) add("medium", "no-days", r, "", "Active in this Pay Group but has no days in this Pay Period - leave, left, or timesheet missing?");
    }
    for (const r of input.salaried || []) {
      const h = r2((r.days || []).reduce((s, d) => s + (d.hours || 0), 0));
      if (h > 0) add("info", "salaried-hours", r, "", `Paid by salary; ${hm(h)} on ${r.days.length} day${r.days.length === 1 ? "" : "s"} recorded for attendance only (not paid by the hour).`);
    }

    const order = { high: 0, medium: 1, low: 2, info: 3 };
    findings.sort((a, b) => order[a.severity] - order[b.severity] || String(a.employeeNumber).localeCompare(String(b.employeeNumber)) || a.date.localeCompare(b.date));
    const hrs = totals.map(t => t.hours).sort((a, b) => a - b);
    const median = hrs.length ? (hrs.length % 2 ? hrs[(hrs.length - 1) / 2] : (hrs[hrs.length / 2 - 1] + hrs[hrs.length / 2]) / 2) : 0;
    const summary = {
      payGroup: input.payGroup, periodStart: input.periodStart, periodEnd: input.periodEnd, overtimePolicy: input.overtimePolicy || "",
      employees: totals.length, salaried: (input.salaried || []).length, noDays: (input.noDays || []).length,
      days: totals.reduce((s, t) => s + t.days, 0), hours: r2(hrs.reduce((s, h) => s + h, 0)), medianHours: r2(median),
      most: totals.slice().sort((a, b) => b.hours - a.hours).slice(0, 5).map(t => ({ employeeNumber: t.employeeNumber, name: t.name, hours: t.hours })),
      counts: findings.reduce((c, f) => (c[f.severity] = (c[f.severity] || 0) + 1, c), {}),
    };
    return { findings, summary };
  }

  // What is sent to Claude: the figures and the findings, as plain text,
  // with the shape of the answer it must give.
  const SCHEMA = {
    type: "object",
    properties: {
      overview: { type: "string", description: "Two or three sentences: is this Pay Group's timesheet ready to approve, and what stands out." },
      items: { type: "array", description: "What to look at before approving, most important first. Group the same issue across several Employees into one item.",
        items: { type: "object", properties: {
          priority: { type: "string", enum: ["high", "medium", "low"] },
          who: { type: "string", description: "Employee # and name, or 'several' with the list" },
          issue: { type: "string", description: "What was found, with the dates and figures" },
          action: { type: "string", description: "What the payroll officer should check or do" } },
          required: ["priority", "who", "issue", "action"] } },
      fine: { type: "string", description: "One sentence on what looks normal (so the officer knows it was considered)." },
    },
    required: ["overview", "items", "fine"],
  };
  const INSTRUCTIONS = "You are appraising one Pay Group's timesheets for one fortnight before the payroll approver approves them, " +
    "for a Papua New Guinea employer. The checks below were worked out exactly by CG Time; use only those figures and don't recalculate them. " +
    "Write for a busy payroll officer: put what could make the pay wrong first (missed clock-outs, back-to-back shifts, public holidays, overtime that needs an Entry), " +
    "then fatigue and welfare points (very long days, no day off), then anything merely unusual. Group the same issue across Employees. " +
    "Be specific (names, dates, hours) and brief. If there is nothing of concern, say so plainly. Record the result with the record_findings tool.";

  function promptText(result) {
    const s = result.summary;
    const lines = [
      `Pay Group: ${s.payGroup}`, `Pay Period: ${s.periodStart} to ${s.periodEnd}`,
      `Overtime rule: ${s.overtimePolicy || "not set"}${s.overtimePolicy === "Not paid" ? " (every hour paid at the ordinary rate)" : s.overtimePolicy === "Approved only" ? " (overtime and public-holiday rates are paid only when approved on Entries)" : ""}`,
      `Hourly Employees with days: ${s.employees}; salaried: ${s.salaried}; active but no days: ${s.noDays}`,
      `Days: ${s.days}; hours to pay: ${hm(s.hours)}; median per Employee: ${hm(s.medianHours)}`,
      `Most hours: ${s.most.map(m => `${m.employeeNumber} ${m.name} ${hm(m.hours)}`).join("; ") || "-"}`,
      "", `Findings (${result.findings.length}):`,
    ];
    for (const f of result.findings) lines.push(`- [${f.severity}] ${f.employeeNumber ? f.employeeNumber + " " + f.name + ": " : ""}${f.detail}`);
    if (!result.findings.length) lines.push("- none");
    return lines.join("\n");
  }

  const api = { check, promptText, SCHEMA, INSTRUCTIONS, LIMITS, hm };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else global.TimesheetAppraisal = api;
})(typeof window !== "undefined" ? window : globalThis);
