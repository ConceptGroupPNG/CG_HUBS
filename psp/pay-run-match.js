// Which activities and billing records belong to the same pay run.
// Pay Nos restart at 1 each year, so client + pay group + pay no is not
// enough: the pay period end dates must also be close together. A window is
// used rather than an exact match because a date can be corrected on one list
// and not the other, and an Exception Pay is dated a day or so after its main run.
(function (root) {
  const DAY = 86400000;
  const WINDOW_DAYS = 180; // the same Pay No comes round again about a year later

  const payGroup = r => r.PayGroup || r["Pay_x0020_Group"] || r.field_1 || "";

  // PSP_Act_Calendar uses PayEndDate, PSP_Billing uses PayEnddate
  function ppe(r) {
    const v = r.PayEndDate || r.PayEnddate;
    if (!v) return null;
    const t = typeof v === "number" ? (v - 25569) * DAY : new Date(v).getTime();
    return Number.isNaN(t) ? null : t;
  }

  function daysApart(a, b) {
    const x = ppe(a), y = ppe(b);
    return x === null || y === null ? null : Math.abs(x - y) / DAY;
  }

  function samePayRun(a, b) {
    if (a === b) return true;
    if (a.PSPClient !== b.PSPClient || payGroup(a) !== payGroup(b)) return false;
    if (String(a.PayNo) !== String(b.PayNo)) return false;
    const gap = daysApart(a, b);
    return gap !== null && gap <= WINDOW_DAYS; // no date: not proven, so no match
  }

  // The billing records nearest in date to an activity (more than one only if
  // they carry the same date).
  function closestBilling(activity, billing) {
    const matches = billing.filter(b => samePayRun(activity, b));
    const nearest = Math.min(...matches.map(b => daysApart(activity, b)));
    return matches.filter(b => daysApart(activity, b) === nearest);
  }

  // The billing record for an activity: the closest period end date wins, so a
  // main run is chosen ahead of an Exception Pay with the same Pay No.
  function findBilling(activity, billing) {
    return closestBilling(activity, billing)[0] || null;
  }

  // All the activities in the same run as this one. A main run and its Exception
  // Pay share a Pay No, so they are told apart by which billing record each
  // activity is closest to.
  function runActivities(activity, calendar, billing) {
    const own = findBilling(activity, billing);
    return calendar.filter(a =>
      samePayRun(a, activity) && findBilling(a, billing) === own);
  }

  // Billing records to remove along with these deleted activities. A record is
  // kept if it has been processed or invoiced, or if any activity that is not
  // being deleted still belongs to it.
  function billingToDelete(deleted, calendar, billing) {
    const wanted = new Set(deleted.flatMap(a => closestBilling(a, billing)));
    calendar.filter(a => !deleted.includes(a))
      .forEach(a => closestBilling(a, billing).forEach(b => wanted.delete(b)));
    return billing.filter(b => wanted.has(b) && !b.Billing && !b.Process);
  }

  // Invoice method E charges one flat fee per Pay No across all pay groups.
  // Groups billing records by Pay No, keeping different years apart, in Pay No
  // then date order. A record with no date joins the first group for its Pay No.
  function groupByPayNo(records) {
    const groups = [];
    records.forEach(r => {
      const group = groups.find(g => {
        if (String(g[0].PayNo) !== String(r.PayNo)) return false;
        const gap = daysApart(g[0], r);
        return gap === null || gap <= WINDOW_DAYS;
      });
      if (group) group.push(r); else groups.push([r]);
    });
    return groups.sort((a, b) => (a[0].PayNo - b[0].PayNo) || (ppe(a[0]) - ppe(b[0])));
  }

  const api = { samePayRun, findBilling, runActivities, billingToDelete, groupByPayNo };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.PayRunMatch = api;
})(typeof window !== "undefined" ? window : globalThis);
