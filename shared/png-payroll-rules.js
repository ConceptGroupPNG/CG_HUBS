/* =====================================================================
   PNG payroll rules, 2026. Data only: every number the calculator uses.
   Copy this file per year (or per client, when a client's award or
   contract differs) and change values here, never in png-payroll.js.
   Sources and dates: see README.md, section "Sources".
   ===================================================================== */
(function (root) {
  const PNG_PAYROLL_RULES_2026 = {
    id: "PG-2026",
    effectiveFrom: "2026-01-01",
    currency: "PGK",
    periodsPerYear: 26,              // fortnightly pay
    periodDays: 14,

    // How a yearly salary becomes one fortnight's pay.
    //   "days":    annual / 365 * 14  (the Self Validation workbook)
    //   "periods": annual / 26
    salaryPerPeriod: "days",
    // Hourly rate of a salaried person, for overtime: annual / this.
    // 52 weeks x 44 h (Employment Act s.52(4) deems a 44 h week).
    salaryHoursPerYear: 2288,

    tax: {
      // Salary or wages tax, IRC "Formula for computer calculation of
      // salary or wages tax" (released 5 Jan 2023): N = fortnight pay x 26
      // less K200 (residents with a declaration); gross tax on the annual
      // scale; less dependant rebate (not below 0); divided by 26.
      // The IRC tables' nil band ends at K776.92 = (20,000 + 200) / 26.
      annualDeduction: 200,             // "General Deduction, Income Tax Act s.299(E)3" (IRC calculator, Dec 2026)
      // Resident scale (Income Tax Act 2025 Sch. 1, same bands as 2024-25).
      resident: [
        { upTo: 20000, rate: 0 },
        { upTo: 33000, rate: 0.30 },
        { upTo: 70000, rate: 0.35 },
        { upTo: 250000, rate: 0.40 },
        { upTo: null, rate: 0.42 }
      ],
      // Non-resident scale: 30% from the first kina, no K200 deduction,
      // no rebate. Confirmed on the IRC online calculator (Dec 2026):
      // K1,000 a fortnight -> K300.00.
      nonResident: [
        { upTo: 33000, rate: 0.30 },
        { upTo: 70000, rate: 0.35 },
        { upTo: 250000, rate: 0.40 },
        { upTo: null, rate: 0.42 }
      ],
      // A resident who has not lodged a dependants declaration is treated
      // as a second job: 42% flat on every kina (IRC computer formula 2023, s.2.1).
      noDeclarationFlatRate: 0.42,
      nonResidentGetsDeduction: false,  // IRC formula: no K200 for non-residents
      // Dependant rebate, by number of dependants (0..3, 3 = 3 or more).
      // Yearly: a % of the gross tax, not less than min, not more than max.
      // Residents only, and only with a declaration.
      dependantRebate: {
        enabled: true,
        pct: [0, 0.15, 0.25, 0.35],
        min: [0, 45, 75, 105],
        max: [0, 450, 750, 1050],
        notMoreThanTax: true            // IRC formula: "subject to 0 minimum tax"; the workbook goes below zero
      },
      round: 0.01
    },

    super: {
      // Superannuation (General Provisions) Act 2000, BPNG notice 2025.
      employeePct: 6,
      employerPct: 8.4,
      mandatoryFromEmployees: 15,       // employers with 15+ staff
      eligibleAfterMonths: 3,           // continuous service
      // Contributions are on base (ordinary) pay: not overtime,
      // allowances, bonus or commission.
      base: "ordinary"
    },

    hours: {
      // Employment Act 1978 s.48, s.49, s.52.
      overtimeBasis: "daily",           // "daily": over 8 h a day; "weekly": over 44 h in 7 days (shift workers)
      ordinaryPerDay: 8,
      ordinaryPerWeek: 44,
      maxPerDay: 12,
      overtime: 1.5,                    // weekday / Saturday overtime
      sundayDays: [0],                  // 0 = Sunday; s.52(3) lets Saturday replace Sunday by agreement
      sunday: 2.0,                      // every hour worked on a Sunday
      // s.86: worked public holiday = usual wages + pay for the time worked.
      // Modelled as: usual day paid (publicHolidayPaidHours) + hours worked x publicHolidayWorked.
      publicHolidayWorked: 1.0,
      publicHolidayPaidHours: 8,        // for permanent staff; casuals get none
      unpaidBreakMinMinutes: 50         // s.49(2): at least 50 min breaks on an 8 h+ day
    },

    minimumWageHourly: 5.00,            // from 1 Jan 2026; K5.25 in 2027, K5.50 in 2028

    leave: {
      annualWorkingDays: 10,            // 14 consecutive days a year (s.61) = 10 working days
      sickDaysPerYear: 6,               // after 6 months' service (s.65)
      sickMaxAccrued: 18,
      dayRateDivisor: 10,               // a day's leave pay = fortnight pay / 10
      // Which pay a leave day is worked out on (confirmed by the payroll
      // officer, Nov 2026): leave taken during employment includes the
      // regular allowances; leave paid out on termination is base only.
      payBasis: { taken: "baseAndAllowances", termination: "base" }
    },

    lumpSum: {
      // IRC: leave, long service and back pay lump sums are spread over
      // 26 fortnights at the marginal rate. Long service leave and super
      // get a concession by years of service: the lesser of this rate or
      // the marginal rate.
      concessions: [
        { minYears: 15, rate: 0.02 },
        { minYears: 9, rate: 0.08 },
        { minYears: 5, rate: 0.15 }
      ],
      lesserOfMarginal: true
    },

    deductions: {
      maxPctOfWages: 50,                // s.88(4): all deductions
      advanceMaxPctOfNet: 25            // s.87(3): recovering an advance
    },

    // Public holidays in 2026 (secondary source: check the Gazette each year).
    publicHolidays: [
      "2026-01-01", "2026-04-03", "2026-04-04", "2026-04-06", "2026-06-15",
      "2026-07-23", "2026-08-26", "2026-09-16", "2026-12-25", "2026-12-26"
    ]
  };
  if (typeof module !== "undefined") module.exports = PNG_PAYROLL_RULES_2026;
  else root.PNG_PAYROLL_RULES_2026 = PNG_PAYROLL_RULES_2026;
})(typeof window !== "undefined" ? window : globalThis);
