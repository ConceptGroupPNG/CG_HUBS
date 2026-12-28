/* =====================================================================
   CG TIME - Disbursements (Payroll -> Disbursements)
   ---------------------------------------------------------------------
   Where every kina of a pay run goes: nett pay by bank and account, cash
   with the notes and coins to draw, tax to IRC, super to each fund (the
   employee's share and the employer's), deductions paid on to outside
   bodies, and deductions the employer keeps (loan repayments). Plus a
   check that it all adds back to the gross.

   Pure logic: works on the rows Payroll -> Results calculates. Works in
   the browser (window.Disbursements) and in Node (module.exports).
   ===================================================================== */
(function (global) {
  "use strict";
  const r2 = n => Math.round((n + Number.EPSILON) * 100) / 100;
  const up = s => String(s == null ? "" : s).trim().toUpperCase();

  // rows: [{ num, name, pay (fields), result, problems, disbursements: [{method, bank, branch, account, name, amount}] }]
  // codes: { CODE: { description, kind, payeeName, payeeBranch, payeeAccount, payeeReference } }
  // breakdown(amountK): { "K50": n, ... } for cash
  function build(rows, codes, breakdown) {
    const out = { banks: [], cash: [], cashTotal: 0, notes: {}, tax: [], taxTotal: 0, funds: [], payees: [], kept: [], left: [],
      totals: { gross: 0, nonCash: 0, tax: 0, superEmployee: 0, superExtra: 0, superEmployer: 0, sacrifice: 0, external: 0, kept: 0, net: 0, bank: 0, cash: 0 } };
    const T = out.totals, banks = {}, funds = {}, payees = {}, kept = {};
    for (const r of rows || []) {
      const x = r.result;
      if (!x) { out.left.push({ num: r.num, name: r.name, why: (r.problems || []).join(" ") || "Not calculated." }); continue; }
      if (x.net < 0) { out.left.push({ num: r.num, name: r.name, why: `Nett pay is below zero (K${x.net.toFixed(2)}).` }); continue; }
      const pf = r.pay || {};
      T.gross += x.gross; T.tax += x.tax; T.superEmployee += x.superEmployee; T.superExtra += x.superExtra; T.superEmployer += x.superEmployer;
      T.sacrifice += x.sacrifice || 0; T.net += x.net;
      T.nonCash += (x.lines || []).filter(l => l.cash === false).reduce((s, l) => s + l.amount, 0);
      for (const d of r.disbursements || []) {
        if (!(d.amount > 0)) continue;
        if (d.method === "Cash") {
          const b = breakdown ? breakdown(d.amount) : {};
          out.cash.push({ num: r.num, name: r.name, amount: d.amount, notes: b });
          for (const k of Object.keys(b)) out.notes[k] = (out.notes[k] || 0) + b[k];
          T.cash += d.amount;
        } else {
          const bank = d.bank || "(bank not set)";
          (banks[bank] = banks[bank] || []).push({ num: r.num, name: r.name, branch: d.branch || "", account: d.account || "", accountName: d.name || r.name, amount: d.amount });
          T.bank += d.amount;
        }
      }
      if (x.tax > 0) out.tax.push({ num: r.num, name: r.name, taxable: x.taxable, tax: x.tax });
      if (x.superEmployee || x.superExtra || x.superEmployer) {
        const f = pf.SuperFund || "(fund not set)";
        (funds[f] = funds[f] || []).push({ num: r.num, name: r.name, memberNo: pf.SuperMemberNo || "", base: x.superBase,
          employee: r2(x.superEmployee + x.superExtra), employer: x.superEmployer });
      }
      for (const d of x.deductions || []) {
        const c = codes[up(d.code)] || {};
        if (d.kind === "external") { (payees[d.code] = payees[d.code] || []).push({ num: r.num, name: r.name, amount: d.amount }); T.external += d.amount; }
        else { (kept[d.code] = kept[d.code] || []).push({ num: r.num, name: r.name, amount: d.amount }); T.kept += d.amount; }
      }
    }
    const sum = (a, k) => r2(a.reduce((s, x) => s + x[k], 0));
    out.banks = Object.keys(banks).sort().map(b => ({ bank: b, lines: banks[b].sort((p, q) => String(p.num).localeCompare(String(q.num))), total: sum(banks[b], "amount") }));
    out.funds = Object.keys(funds).sort().map(f => ({ fund: f, lines: funds[f], employee: sum(funds[f], "employee"), employer: sum(funds[f], "employer"), total: r2(sum(funds[f], "employee") + sum(funds[f], "employer")) }));
    const codeInfo = code => { const c = codes[up(code)] || {}; return { code, description: c.description || code, payee: c.payeeName || c.description || code, branch: c.payeeBranch || "", account: c.payeeAccount || "", reference: c.payeeReference || "" }; };
    out.payees = Object.keys(payees).sort().map(code => Object.assign(codeInfo(code), { lines: payees[code], total: sum(payees[code], "amount") }));
    out.kept = Object.keys(kept).sort().map(code => Object.assign(codeInfo(code), { lines: kept[code], total: sum(kept[code], "amount") }));
    out.cashTotal = r2(T.cash); out.taxTotal = r2(T.tax);
    for (const k of Object.keys(T)) T[k] = r2(T[k]);
    // Gross = nett + tax + employee super + deductions + salary sacrifice. Pay not in cash is taxed but is not in the gross
    const back = r2(T.net + T.tax + T.superEmployee + T.superExtra + T.external + T.kept + T.sacrifice);
    out.check = { back, diff: r2(back - T.gross), paidOut: r2(T.bank + T.cash), netDiff: r2(T.bank + T.cash - T.net),
      employerCost: r2(T.gross + T.superEmployer), outflow: r2(T.bank + T.cash + T.tax + T.superEmployee + T.superExtra + T.superEmployer + T.external) };
    return out;
  }

  const api = { build };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else global.Disbursements = api;
})(typeof window !== "undefined" ? window : globalThis);
