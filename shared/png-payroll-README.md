# PNG payroll model (portable, 2026)

A client-neutral payroll calculator for Papua New Guinea. All people and amounts in the files are made up.

| File | What it is |
|---|---|
| `png-payroll-rules.js` | Every rate and limit for 2026 (tax scale, rebates, super, overtime, leave, minimum wage, public holidays). Copy and edit per year or per client. |
| `png-payroll.js` | The calculator: `splitHours`, `payslip`, `periodTax`, `leavePayout`, `superRequired`. No screen code; works in a browser page or in node. |
| `../tests/png-payroll.test.js` | The tests: `node --test tests/png-payroll.test.js` (also run on every pull request). Includes the IRC worked example, IRC online calculator results (Dec 2026) and results matched to the Self Validation workbook. |

## How it fits an app (RMC, CG HUBS, others)

1. Timesheets give each person's paid hours per day (the app's own rule removes unpaid breaks, e.g. RMC's lunch 12:00-13:00).
2. `splitHours(days, rules)` turns days into ordinary / overtime / Sunday / public holiday hours (RMC's `rmc-pay.js` already does this step).
3. `payslip(employee, { hours }, rules)` gives gross, taxable pay, tax, rebate, super (employee, extra, employer), deductions, net, and warnings (minimum wage, 50% deduction limit, 25% advance limit, net below zero).
4. Leave cashed out or paid on termination: `leavePayout(...)`.

Client differences go in a copy of the rules file (e.g. a 44 h weekly overtime basis for shift workers, Saturday instead of Sunday as the rest day, a different salary-to-fortnight method), never in the code.

See the spec doc for the rules, sources, and the reconciliation with the Self Validation workbook.
