// Works out which pay runs to generate for a pay group (Generate Calendar).
// Dates here are plain "YYYY-MM-DD" text, so no time zone can shift a day.
(function (root) {
  const DAY = 86400000;
  const EXCEPTION_DAYS = 6;   // an Exception Pay is dated a day or so after its main run
  const STALE_DAYS = 45;      // no pay for this long: the pay group looks inactive
  const MAX_RUNS = 60;        // safety stop

  const pad = n => String(n).padStart(2, "0");
  const parts = s => s.split("-").map(Number);
  const time = s => { const [y, m, d] = parts(s); return Date.UTC(y, m - 1, d); };
  const text = t => { const d = new Date(t); return `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`; };
  const addDays = (s, n) => text(time(s) + n * DAY);
  const daysBetween = (a, b) => Math.round((time(b) - time(a)) / DAY);
  const yearOf = s => parts(s)[0];
  const dayOf = s => parts(s)[2];
  const lastDay = (y, m) => new Date(Date.UTC(y, m, 0)).getUTCDate();   // m is 1-12
  const isMonthEnd = s => { const [y, m, d] = parts(s); return d === lastDay(y, m); };

  function cycleType(cycle) {
    const c = String(cycle || "").toUpperCase();
    return c.includes("FORT") ? "F" : c.includes("MONTH") ? "M" : null;
  }

  // The day of the month a monthly group is paid to (31 = always month end).
  // dates: its pay period ends, newest first. A date that is itself a month end
  // is unclear (28 Feb may stand for the 28th, the 29th or month end), so the
  // earlier dates settle it.
  function anchorDay(dates) {
    const recent = dates.slice(0, 12);
    if (!recent.length) return 31;
    if (!isMonthEnd(recent[0])) return dayOf(recent[0]);
    if (recent.filter(isMonthEnd).length > recent.length / 2) return 31;
    return Math.max(...recent.map(dayOf));
  }

  // The pay period end after this one, or null if the cycle isn't known.
  // Monthly keeps the same day each month, or the last day of a shorter month
  // (29 Jan > 28 Feb > 29 Mar).
  function nextPPE(ppe, cycle, anchor) {
    const type = cycleType(cycle);
    if (type === "F") return addDays(ppe, 14);
    if (type !== "M") return null;
    let [y, m] = parts(ppe);
    if (++m > 12) { m = 1; y++; }
    return `${y}-${pad(m)}-${pad(Math.min(anchor || dayOf(ppe), lastDay(y, m)))}`;
  }

  // Pay numbers restart at 1 with the first pay period ending in a new year.
  const nextPayNo = (payNo, ppe, next) => yearOf(next) > yearOf(ppe) ? 1 : payNo + 1;

  // records: [{ ppe, payNo }]. Newest first, leaving out Exception Pays (same
  // Pay No, dated just after the main run) so they can't move the next date.
  function mainRuns(records) {
    return records
      .filter(r => !records.some(o => o !== r && Number(o.payNo) === Number(r.payNo) &&
        daysBetween(o.ppe, r.ppe) > 0 && daysBetween(o.ppe, r.ppe) <= EXCEPTION_DAYS))
      .sort((a, b) => time(b.ppe) - time(a.ppe) || b.payNo - a.payNo);
  }

  // Suggested first run to generate, or null if there is no history to go on.
  function suggestStart(records, cycle) {
    const runs = mainRuns(records);
    if (!runs.length) return null;
    const ppe = nextPPE(runs[0].ppe, cycle, anchorDay(runs.map(r => r.ppe)));
    return ppe && { ppe, payNo: nextPayNo(Number(runs[0].payNo) || 0, runs[0].ppe, ppe) };
  }

  // Every run from the first one, up to and including `until` (or `count` runs).
  function listRuns({ start, cycle, until, count, records = [] }) {
    const earlier = mainRuns(records).map(r => r.ppe).filter(p => time(p) < time(start.ppe));
    const anchor = anchorDay([start.ppe, ...earlier]);
    const out = [];
    let { ppe, payNo } = start;
    while (ppe && out.length < (count || MAX_RUNS) && (!until || time(ppe) <= time(until))) {
      out.push({ ppe, payNo });
      const next = nextPPE(ppe, cycle, anchor);
      if (next) payNo = nextPayNo(payNo, ppe, next);
      ppe = next;
    }
    return out;
  }

  // Things to check before generating these runs.
  // block: can't be generated as entered. check: left unticked until confirmed.
  function reviewRuns({ runs, records, cycle, today }) {
    const block = [], check = [];
    const last = mainRuns(records)[0];
    const max = cycleType(cycle) === "M" ? 12 : 26;
    if (last && runs.some(r => time(r.ppe) <= time(last.ppe))) block.push("Starts on or before the last pay already generated");
    const clash = runs.find((r, i) => runs.some((o, j) => j < i && o.payNo === r.payNo && daysBetween(o.ppe, r.ppe) <= 180) ||
      records.some(o => Number(o.payNo) === r.payNo && Math.abs(daysBetween(o.ppe, r.ppe)) <= 180));
    if (clash) block.push(`Pay ${clash.payNo} would be used twice`);
    const over = runs.find(r => r.payNo > max);
    if (over) check.push(`Pay ${over.payNo} in ${yearOf(over.ppe)} - is that right?`);
    if (last && daysBetween(last.ppe, today) > STALE_DAYS) check.push("No recent pays - looks inactive");
    return { block, check };
  }

  // Template steps this run doesn't have yet, so an interrupted run is completed
  // rather than repeated. key: gives the same text for a step and its activity.
  function missingSteps(template, existing, key) {
    const have = existing.map(key);
    return template.filter(t => {
      const i = have.indexOf(key(t));
      if (i < 0) return true;
      have.splice(i, 1);
      return false;
    });
  }

  const api = { cycleType, anchorDay, nextPPE, mainRuns, suggestStart, listRuns, reviewRuns, missingSteps, addDays, yearOf };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.CalendarGen = api;
})(typeof window !== "undefined" ? window : globalThis);
