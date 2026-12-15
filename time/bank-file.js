/* =====================================================================
   CG TIME - Westpac PNG payroll bank file (QuickPay / "EFPAY").

   The direct-entry layout Westpac PNG takes from aPay: the Australian
   ABA ("Cemtex") format widened for PNG - 132 characters a line, 15-digit
   account numbers, 8-digit dates. Worked out from the file aPay made for
   Driftwood PPE 22-11-2026 (Westpac's own spec, when it comes, should be
   checked against this). CG Time reproduces that file byte for byte from
   the same figures.

     0  header      bank WBC, user name, user ID, description, date
     1  credit      one per payment: code 53, amount in toea, account
                    name, reference (Employee# + PPE date, or the payee's
                    reference), the employer's account, remitter, date
     1  debit       one balancing line, code 13, the total out of the
                    employer's account
     7  trailer     net 0, credit total, debit total, number of lines

   The file is then encrypted with Westpac's PGP software as now; CG Time
   only makes the .txt. Nothing here talks to SharePoint. Works in the
   browser (window.BankFile) and in Node for the tests.
   ===================================================================== */
(function (global) {
  "use strict";

  const BRANCH_RE = /^\d{3}-\d{3}$/;
  const pad = (s, n) => String(s == null ? "" : s).slice(0, n).padEnd(n, " ");
  const zero = (v, n) => String(v).padStart(n, "0").slice(-n);
  const digits = s => String(s == null ? "" : s).replace(/\D/g, "");
  const toea = k => Math.round((Number(k) || 0) * 100);
  const ymd = d => String(d || "").slice(0, 10).replace(/-/g, "");          // 2026-11-25 -> 20261125
  const spacedDate = d => { const s = ymd(d); return `${s.slice(0, 4)} ${s.slice(4, 6)} ${s.slice(6, 8)}`; };   // 2026 11 22
  // Bank file text: no accents or symbols the bank may refuse.
  const clean = s => String(s == null ? "" : s).normalize("NFKD").replace(/[̀-ͯ]/g, "").replace(/[^A-Za-z0-9 &'.,\-\/()]/g, " ").replace(/\s+/g, " ").trim();

  // Normalise a branch code typed as 088317, 088 317 or 088-317.
  function branch(s) {
    const d = digits(s);
    return d.length === 6 ? `${d.slice(0, 3)}-${d.slice(3)}` : String(s || "").trim();
  }

  // A reference for an Employee's payment: Employee# then the PPE date.
  function employeeReference(employeeNumber, ppeEnd) { return pad(String(employeeNumber || "").trim(), 8) + spacedDate(ppeEnd); }

  // settings: { userName, userId, description, debitBranch, debitAccount,
  //             debitName, remitter, processDate, ppeEnd }
  // credits:  [{ branch, account, name, amount (K), reference }]
  // Returns { text, problems, lines, totalCredits (K), count }.
  function build(settings, credits) {
    const s = settings || {};
    const problems = [];
    if (!s.userName) problems.push("Westpac user name is missing (Bank File settings).");
    if (!digits(s.userId)) problems.push("Westpac user ID is missing (Bank File settings).");
    if (!BRANCH_RE.test(branch(s.debitBranch)) || !digits(s.debitAccount)) problems.push("The Pay Group's own Westpac account (branch and number) is missing (Bank File settings).");
    if (!/^\d{8}$/.test(ymd(s.processDate))) problems.push("No pay date for the processing date.");
    const remitter = s.remitter || s.userName || "";
    const debitBranch = branch(s.debitBranch), debitAccount = digits(s.debitAccount);
    const trace = pad(debitBranch, 7) + zero(debitAccount, 15) + pad(clean(remitter).toUpperCase(), 16) + ymd(s.processDate);

    const rows = [];
    (credits || []).forEach((c, i) => {
      const amt = toea(c.amount);
      if (amt <= 0) return;                                                       // nothing to pay
      const b = branch(c.branch), a = digits(c.account);
      const who = c.name || c.reference || `line ${i + 1}`;
      if (!BRANCH_RE.test(b)) problems.push(`${who}: branch code "${c.branch || ""}" should look like 088-317.`);
      if (!a || a.length > 15) problems.push(`${who}: account number "${c.account || ""}" should be 1 to 15 digits.`);
      if (amt > 9999999999) problems.push(`${who}: amount is too large for the bank file.`);
      rows.push({ b, a, amt, name: clean(c.name), ref: String(c.reference || ""), payee: !!c.payee });
    });
    // aPay's order: Employees by branch and account, then payees.
    const emp = rows.filter(r => !r.payee).sort((x, y) => (x.b + zero(x.a, 15)).localeCompare(y.b + zero(y.a, 15)));
    const payees = rows.filter(r => r.payee).sort((x, y) => x.ref.localeCompare(y.ref));
    const total = [...emp, ...payees].reduce((t, r) => t + r.amt, 0);

    const header = "0" + " ".repeat(17) + "01" + "WBC" + " ".repeat(7) + pad(clean(s.userName), 26) + zero(digits(s.userId), 6)
      + pad(clean(s.description || s.userName).toUpperCase(), 12) + ymd(s.processDate) + "0".repeat(50);
    const detail = (r, code) => "1" + pad(r.b, 7) + zero(r.a, 15) + " " + code + zero(r.amt, 10) + pad(r.name, 32) + pad(r.ref, 18) + trace;
    const lines = [header];
    for (const r of [...emp, ...payees]) lines.push(detail(r, "53"));
    lines.push(detail({ b: debitBranch, a: debitAccount, amt: total, name: clean(s.debitName || remitter), ref: pad("PAYROLL", 8) + spacedDate(s.ppeEnd) }, "13"));
    const count = lines.length - 1;
    lines.push("7" + "999-999" + " ".repeat(12) + zero(0, 10) + zero(total, 10) + zero(total, 10) + " ".repeat(24) + zero(count, 6) + " ".repeat(52));

    // aPay's file ends the trailer with CR CR LF; kept so the file is the
    // same as the one Westpac already accepts.
    const text = lines.slice(0, -1).map(l => l + "\r\n").join("") + lines[lines.length - 1] + "\r\r\n";
    return { text, problems, lines, totalCredits: total / 100, count };
  }

  // Note-and-coin breakdown for cash pay (PNG currency in use).
  const DENOMINATIONS = [
    { label: "K100", toea: 10000 }, { label: "K50", toea: 5000 }, { label: "K20", toea: 2000 }, { label: "K10", toea: 1000 },
    { label: "K5", toea: 500 }, { label: "K2", toea: 200 }, { label: "K1", toea: 100 }, { label: "50t", toea: 50 },
    { label: "20t", toea: 20 }, { label: "10t", toea: 10 }, { label: "5t", toea: 5 }, { label: "2t", toea: 2 }, { label: "1t", toea: 1 },
  ];
  function cashBreakdown(amountK, useK100) {
    let left = toea(amountK);
    const out = {};
    for (const d of DENOMINATIONS) {
      if (d.label === "K100" && !useK100) continue;
      const n = Math.floor(left / d.toea);
      if (n) { out[d.label] = n; left -= n * d.toea; }
    }
    return out;
  }

  // File name the way the payroll team names them: Bank_file_DRW_PPE_22.11.26.txt
  function fileName(payGroup, ppeEnd, draft) {
    const s = ymd(ppeEnd);
    return `${draft ? "DRAFT_" : ""}Bank_file_${String(payGroup || "").toUpperCase()}_PPE_${s.slice(6, 8)}.${s.slice(4, 6)}.${s.slice(2, 4)}.txt`;
  }

  const api = { build, branch, employeeReference, cashBreakdown, DENOMINATIONS, fileName, BRANCH_RE };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else global.BankFile = api;
})(typeof window !== "undefined" ? window : globalThis);
