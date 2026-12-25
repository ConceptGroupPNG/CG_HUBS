/* =====================================================================
   PNG payroll rules, 2027. Data only. Starts from the 2026 file, so only
   what differs is written here.

   Sources
   - Tax: IRC public notice "New Salary and Wages Tax Rates from 1 January
     2027", 15 Dec 2026, signed by the Commissioner General, and its Annex 1
     (irc.gov.pg/news/public-notices). ITA25 is the Income Tax Act 2025.
   - Minimum wage: Minimum Wages Board Determination No. 1 of 2025,
     National Gazette G893, 8 Sep 2025, as reported by The National,
     23 Dec 2026.
   - Public holidays: gazette circular No. 16 of 2026, as listed by
     Business Advantage PNG. Easter Sunday (28 March) is left out, as in
     the 2026 file.
   ===================================================================== */
(function (root) {
  const node = typeof module !== "undefined" && module.exports;
  const R = JSON.parse(JSON.stringify(node ? require("./png-payroll-rules.js") : root.PNG_PAYROLL_RULES_2026));
  R.id = "PG-2027";
  R.effectiveFrom = "2027-01-01";

  // Yearly scales. From 2027 they only set the dependant credit and leave paid
  // as a lump sum; a fortnight's tax comes from the table further down.
  // The K200 general deduction ended with the Income Tax Act 1959 (IRC notice).
  R.tax.annualDeduction = 0;
  // K20,001 to K33,000: 25%, was 30%. The other bands are unchanged.
  R.tax.resident = [
    { upTo: 20000, rate: 0 },
    { upTo: 33000, rate: 0.25 },
    { upTo: 70000, rate: 0.35 },
    { upTo: 250000, rate: 0.40 },
    { upTo: null, rate: 0.42 }
  ];
  // The notice gives non-residents 22% up to K20,000 (K770 a fortnight).
  R.tax.nonResident = [
    { upTo: 20000, rate: 0.22 },
    { upTo: 33000, rate: 0.25 },
    { upTo: 70000, rate: 0.35 },
    { upTo: 250000, rate: 0.40 },
    { upTo: null, rate: 0.42 }
  ];

  // CG Time calculates non-residents only when this is set. The 2026 file leaves it
  // out: the IRC's own sources disagree on the 2026 rate for the first K20,000.
  R.tax.nonResidentConfirmed = true;

  // The fortnightly table, ITA25 Schedule 1, Part I, clauses (3) and (4). It has
  // its own round thresholds, so the yearly scale divided by 26 is not the same.
  R.tax.period = {
    resident: [
      { upTo: 770, rate: 0 },
      { upTo: 1270, rate: 0.25 },
      { upTo: 2693, rate: 0.35 },
      { upTo: 9615, rate: 0.40 },
      { upTo: null, rate: 0.42 }
    ],
    nonResident: [
      { upTo: 770, rate: 0.22 },
      { upTo: 1270, rate: 0.25 },
      { upTo: 2693, rate: 0.35 },
      { upTo: 9615, rate: 0.40 },
      { upTo: null, rate: 0.42 }
    ]
  };
  // 42% without a declaration, residents and non-residents (Schedule 6, clause 2(4)).
  R.tax.noDeclarationCoversNonResidents = true;
  // Dependant credit (s.56): 15%, 25% or 35% of the yearly tax, up to K450, K750
  // or K1,050. The yearly minimums of the old rebate are gone.
  R.tax.dependantRebate.min = [0, 0, 0, 0];

  R.minimumWageHourly = 5.25;           // K5.50 from 1 Jan 2028

  R.publicHolidays = [
    "2027-01-01", "2027-02-26", "2027-03-26", "2027-03-27", "2027-03-29", "2027-06-17",
    "2027-07-23", "2027-08-26", "2027-09-16", "2027-12-25", "2027-12-26"
  ];

  if (node) module.exports = R;
  else root.PNG_PAYROLL_RULES_2027 = R;
})(typeof window !== "undefined" ? window : globalThis);
