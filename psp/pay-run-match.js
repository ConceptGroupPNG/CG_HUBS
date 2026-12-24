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

  // The billing record for an activity: the closest period end date wins, so a
  // main run is chosen ahead of an Exception Pay with the same Pay No.
  function findBilling(activity, billing) {
    return billing
      .filter(b => samePayRun(activity, b))
      .sort((a, b) => daysApart(activity, a) - daysApart(activity, b))[0] || null;
  }

  // Billing records to remove along with these deleted activities. A record that
  // has been processed or invoiced is never included.
  function billingToDelete(activities, billing) {
    return billing.filter(b =>
      !b.Billing && !b.Process && activities.some(a => samePayRun(a, b)));
  }

  const api = { samePayRun, findBilling, billingToDelete };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.PayRunMatch = api;
})(typeof window !== "undefined" ? window : globalThis);
