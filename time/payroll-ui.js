/* =====================================================================
   CG TIME - Payroll screens: Setup -> Pay Codes, Payroll -> Employee
   Pay and Payroll -> Results. Loaded after the main script in index.html
   and uses its helpers (esc, fetchAllListItems, graphCreateItem, ...).
   The rules live in payroll-setup.js; the pay calculation in
   ../shared/png-payroll.js with a rules file for each year
   (../shared/png-payroll-rules.js for 2026, ...-2027.js for 2027).
   ===================================================================== */

const PAY_RULE_SETS = [window.PNG_PAYROLL_RULES_2026, window.PNG_PAYROLL_RULES_2027];   // oldest first
// The rules for a Pay Period go by its Pay Date, or its last day if that isn't set.
const payDateOf = period => String(period.fields.PayDate || period.fields.PPEEnd || "").slice(0,10);
const payRulesFor = period => PayrollSetup.rulesFor(PAY_RULE_SETS, payDateOf(period));
const LATEST_PAY_RULES = PAY_RULE_SETS[PAY_RULE_SETS.length - 1];
const PAY_ENGINE = window.PNGPayroll;

// ---------- data -----------------------------------------------------
let payCodesItems = null;        // CG_PayCodes items; null = not loaded
let payCodesError = "";          // why they couldn't be loaded
let payCodesReadAt = null, payCodesKept = false;   // kept = the last read got no answer, so these are from before
const payGroupPayData = {};      // PG -> { state: "ok"|"denied"|"missing"|"error", message, pay, items, loans, entries, leave, extrasMissing, readAt, kept }

function fmtK(n){
  const v = Number(n) || 0;
  return (v < 0 ? "-" : "") + Math.abs(v).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}
function payCodeObjects(){ return (payCodesItems || []).map(PayrollSetup.codeFromItem); }
function payCodesByCode(){ return Object.fromEntries(payCodeObjects().map(c => [c.code, c])); }

async function loadPayCodes(force){
  if(payCodesItems && !force) return;
  try{
    payCodesItems = await fetchAllListItems(PayrollSetup.CODES_LIST);
    payCodesError = ""; payCodesReadAt = new Date(); payCodesKept = false;
  }catch(err){
    if(isNoAnswer(err) && payCodesItems) payCodesKept = true;
    else{ payCodesItems = null; payCodesKept = false; payCodesError = isNotThere(err) ? "missing" : err.message; }
  }
  renderPayKeptBar();
}

// A Pay Group's three pay lists. SharePoint decides who can read them:
// a 403 means this person isn't the Pay Group's Pay Master, an approver
// or a payroll admin; a 404 means the set-up script hasn't been run. No
// answer at all (see isNoAnswer) keeps the pay that was read before, marked
// as kept: it can be looked at, but not saved to until it is read again.
async function loadPayGroupPayData(pg, force){
  if(!pg) return null;
  if(payGroupPayData[pg] && payGroupPayData[pg].state === "ok" && !force) return payGroupPayData[pg];
  const L = PayrollSetup.listsFor(pg);
  try{
    // Every list is waited for, so a "not allowed" on one is never missed
    // because another got no answer first.
    const all = async reads => {
      const done = await Promise.allSettled(reads);
      const errs = done.filter(x => x.status === "rejected").map(x => x.reason);
      if(errs.length) throw errs.find(isNotAllowed) || errs.find(isNotThere) || errs[0];
      return done.map(x => x.value);
    };
    const [pay, items, loans] = await all([fetchAllListItems(L.employees), fetchAllListItems(L.items), fetchAllListItems(L.loans)]);
    // Entries and Leave came later (PR D): a Pay Group set up before then
    // works without them until the set-up script is run again.
    let extrasMissing = false;
    const extra = name => fetchAllListItems(name).catch(err => { if(isNotThere(err)){ extrasMissing = true; return []; } throw err; });
    const [entries, leave] = await all([extra(L.entries), extra(L.leave)]);
    payGroupPayData[pg] = { state: "ok", pay, items, loans, entries, leave, extrasMissing, readAt: new Date(), kept: false };
  }catch(err){
    const before = payGroupPayData[pg];
    if(isNoAnswer(err) && before && before.state === "ok") before.kept = true;
    else payGroupPayData[pg] = isNotAllowed(err) ? { state: "denied" }
      : isNotThere(err) ? { state: "missing" } : { state: "error", message: err.message || String(err) };
  }
  renderPayKeptBar();
  return payGroupPayData[pg];
}

// ---------- pay kept from an earlier read ----------------------------
const paySavedAt = {};           // "CS" or "" (pay codes) -> when CG Time last saved to it
const payListOwner = listName => { const m = /^CG_Pay_([A-Z0-9]+)_[A-Za-z]+$/.exec(listName); return m ? m[1] : ""; };
const payListCode = pg => payListOwner(PayrollSetup.listsFor(pg).employees);
const keptPayGroups = () => Object.keys(payGroupPayData).filter(pg => payGroupPayData[pg].kept);
const keptPayFor = owner => keptPayGroups().find(pg => payListCode(pg) === owner);

// Called before every save (graphCreateItem and so on). What is on screen may
// be out of date, so saving over it could undo or double someone's change.
function refuseIfPayKept(listName){
  if(!PayrollSetup.isPayList(listName)) return;
  const owner = payListOwner(listName), pg = owner && keptPayFor(owner);
  if(pg || (!owner && payCodesKept)) throw new Error(`${pg ? pg + "'s pay on this page isn't" : "the pay codes on this page aren't"} the latest. Press Read again at the top of the page first.`);
}
function notePaySaved(listName){ if(PayrollSetup.isPayList(listName)) paySavedAt[payListOwner(listName)] = new Date(); }

function payKeptMessage(){
  const pgs = keptPayGroups();
  if(!pgs.length && !payCodesKept) return "";
  const parts = pgs.map(pg => `${pg}'s pay is shown as it was read at ${readTimeText(payGroupPayData[pg].readAt)}.`);
  if(payCodesKept) parts.push(`${pgs.length ? "The pay" : "Pay"} codes are shown as they were read at ${readTimeText(payCodesReadAt)}.`);
  const unseen = pgs.filter(pg => paySavedAt[payListCode(pg)] > payGroupPayData[pg].readAt);
  if(unseen.length) parts.push(`Your last save to ${unseen.join(", ")} went through but isn't shown yet, so don't enter it again.`);
  if(payCodesKept && paySavedAt[""] > payCodesReadAt) parts.push("Your last pay code change went through but isn't shown yet.");
  const one = pgs.length + (payCodesKept ? 1 : 0) === 1 && !payCodesKept;
  return `Not the latest. ${parts.join(" ")} You can look at ${one ? "it" : "them"}, but nothing can be saved there until ${one ? "it has" : "they have"} been read again. Don't close or reload this page.`;
}
function renderPayKeptBar(extra){
  const bar = document.getElementById("payKeptBanner");
  if(!bar) return;
  const text = payKeptMessage();
  bar.style.display = text ? "flex" : "none";
  document.getElementById("payKeptText").textContent = text + (text && extra ? " " + extra : "");
}
async function readKeptPayAgain(){
  const btn = document.getElementById("payKeptBtn");
  btn.disabled = true; btn.textContent = "Reading…";
  const count = () => keptPayGroups().length + (payCodesKept ? 1 : 0), before = count();
  try{
    await Promise.all([payCodesKept ? loadPayCodes(true) : null, ...keptPayGroups().map(pg => loadPayGroupPayData(pg, true))]);
  }finally{ btn.disabled = false; btn.textContent = "Read again"; }
  renderPayKeptBar(`Still no answer from SharePoint at ${readTimeText(new Date())}.`);
  // Redraw only if something new arrived, so nothing half-typed is lost for nothing.
  if(count() < before && ["payroll", "settings"].includes(currentNavView)) VIEW_RENDERERS[currentNavView]();
}
document.getElementById("payKeptBtn").addEventListener("click", readKeptPayAgain);

function payGroupAccessHtml(pg, d){
  if(!d) return "";
  if(d.state === "denied") return `<div class="panel"><div class="pay-note">&#128274; You don't have access to <b>${esc(pg)}</b>'s pay. Only its Pay Master, its approvers and the CG Time Payroll Admins can open it (Setup &rarr; Pay Groups).</div></div>`;
  if(d.state === "missing") return `<div class="panel"><div class="pay-note warn">&#9888; <b>${esc(pg)}</b>'s pay lists haven't been created yet. Run <b>setup/Setup-Payroll.ps1</b> (it creates them and locks them to the Pay Master, approvers and payroll admins).</div></div>`;
  if(d.state === "error") return `<div class="panel"><div class="pay-note warn">&#9888; Couldn't load ${esc(pg)}'s pay: ${esc(d.message)}</div></div>`;
  return "";
}
function extrasMissingHtml(d){
  return d && d.extrasMissing ? `<div class="pay-note warn" style="margin-bottom:12px;">&#9888; This Pay Group's Entries and Leave lists don't exist yet, so overtime approvals, one-offs and leave can't be saved. Run <b>setup/Setup-Payroll.ps1</b> again to add them.</div>` : "";
}

// ---------- per-Employee context for the calculation -----------------
function payGroupHolidayDates(pg, from, to){
  const code = payGroupCountry(pg);
  return allPublicHolidays.filter(h => holidayMatchesCountry(h, code) && (!from || h.date >= from) && (!to || h.date <= to)).map(h => h.date);
}
function employeeWorkDays(emp){
  const sh = emp.fields.DefaultShift ? findShiftByName(emp.fields.DefaultShift) : null;
  return [...shiftWorkDaySet(sh)];
}
// Hours in an Employee's usual day (their Default Shift, after its
// break), used to pay a day of leave to hourly staff. 8 if no Shift.
function employeeHoursPerDay(emp){
  const sh = emp.fields.DefaultShift ? findShiftByName(emp.fields.DefaultShift) : null;
  if(!sh || !sh.fields.StartTime || !sh.fields.EndTime) return 8;
  try{
    const h = computeHoursForDay(emp, sh.fields.StartTime, sh.fields.EndTime, null, null, null, sh).hoursToPay;
    return h > 0 ? Math.round(h * 100) / 100 : 8;
  }catch(e){ return 8; }
}
function entriesFor(d, num, pKey){
  return byEmpNo(d.entries, num).filter(en => !pKey || String(en.fields.PayPeriodKey) === String(pKey));
}
function periodIsClosed(period, pg){
  try{ return payrollGroupState(period, pg).status === "Closed"; }catch(e){ return false; }
}

function activePayGroupCodes(){
  return allPayGroups.filter(g => g.fields.IsActive !== false && g.fields.Title)
    .map(g => g.fields.Title.toUpperCase()).sort();
}
function payGroupOvertime(pg){
  const g = payGroupItem(pg);
  return g && g.fields.Overtime === "Not paid" ? "Not paid" : "Approved only";
}
function employeesInPayGroup(pg){
  return allEmployees.filter(e => (e.fields.PayGroup||"").toUpperCase() === pg && e.fields.IsActive !== false)
    .sort((a,b) => (a.fields.Title||"").localeCompare(b.fields.Title||""));
}
const byEmpNo = (list, num) => (list || []).filter(x => String(x.fields.Title||"").trim().toUpperCase() === String(num||"").trim().toUpperCase());

/* =====================================================================
   SETTINGS -> PAY CODES
   ===================================================================== */
let editingPayCodeId = null;
const PC_ROW_COLS = ".8fr 1.8fr 1fr .6fr .6fr .6fr .7fr 1fr 1.6fr .7fr .8fr";

async function renderPayCodesTab(){
  const container = document.getElementById("empTabContent");
  if(!payCodesItems){
    container.innerHTML = `<div class="panel"><div class="pay-note">Loading pay codes&hellip;</div></div>`;
    await loadPayCodes();
    if(document.getElementById("empTabContent") !== container) return;
  }
  if(!payCodesItems){
    container.innerHTML = `<div class="panel"><h3><span>&#127991;</span>Pay Codes</h3><div class="pay-note warn">&#9888; ${payCodesError === "missing"
      ? "The CG_PayCodes list doesn't exist yet. Run <b>setup/Setup-Payroll.ps1</b> once: it creates the list and fills it with the aPay codes (SAL, HSE, SLOAN, TAX, ...)."
      : "Couldn't load pay codes: " + esc(payCodesError)}</div></div>`;
    return;
  }
  const yes = b => b ? "&#10003;" : "";
  const codes = payCodeObjects().sort((a,b) => PayrollSetup.CODE_TYPES.indexOf(a.type) - PayrollSetup.CODE_TYPES.indexOf(b.type) || a.code.localeCompare(b.code));
  const rows = codes.map(c => {
    if(c.id === editingPayCodeId) return `
      <div class="admin-row pc-edit-row" style="grid-template-columns:${PC_ROW_COLS};" data-editing-id="${esc(c.id)}">
        <div class="admin-key">${esc(c.code)}</div>
        <div><input type="text" class="pc-desc" value="${esc(c.description)}"></div>
        <div><select class="pc-type">${PayrollSetup.CODE_TYPES.map(t => `<option ${t===c.type?"selected":""}>${t}</option>`).join("")}</select></div>
        <div><input type="checkbox" class="pc-taxable" ${c.taxable?"checked":""}></div>
        <div><input type="checkbox" class="pc-cash" ${c.cash?"checked":""}></div>
        <div><input type="checkbox" class="pc-super" ${c.superable?"checked":""}></div>
        <div><input type="checkbox" class="pc-leave" ${c.inLeavePay?"checked":""}></div>
        <div><select class="pc-kind"><option value="">—</option>${PayrollSetup.DEDUCTION_KINDS.map(k => `<option ${k===c.kind?"selected":""}>${k}</option>`).join("")}</select></div>
        <div style="display:flex;flex-direction:column;gap:3px;"><input type="text" class="pc-payee" value="${esc(c.payeeName)}" placeholder="Payee"><input type="text" class="pc-pbank" value="${esc(c.payeeBank)}" placeholder="Bank"><input type="text" class="pc-pbr" value="${esc(c.payeeBranch)}" placeholder="Branch code 088-950"><input type="text" class="pc-pacct" value="${esc(c.payeeAccount)}" placeholder="Account"><input type="text" class="pc-pref" value="${esc(c.payeeReference)}" placeholder="Reference, e.g. S1-DRWSTAFF"></div>
        <div><input type="checkbox" class="pc-active" ${c.active?"checked":""}> <span style="font-size:11px;">Active</span></div>
        <div style="display:flex;gap:6px;"><button class="admin-submit pc-save" style="padding:5px 10px;font-size:11px;">Save</button><button class="admin-toggle activate pc-cancel" style="padding:5px 10px;">Cancel</button></div>
      </div>`;
    return `
      <div class="admin-row pc-row" style="grid-template-columns:${PC_ROW_COLS};${c.active?"":"opacity:.55;"}" data-edit-id="${esc(c.id)}">
        <div class="admin-key">${esc(c.code)}</div><div>${esc(c.description)}</div><div>${esc(c.type)}</div>
        <div>${yes(c.taxable)}</div><div>${yes(c.cash)}</div><div>${yes(c.superable)}</div><div>${yes(c.inLeavePay)}</div>
        <div>${esc(c.kind || "—")}</div>
        <div style="font-size:11.5px;">${c.kind === "External" ? (c.payeeAccount && c.payeeBranch ? `${esc(c.payeeName)} &middot; ${esc(c.payeeBranch)} ${esc(c.payeeAccount)}${c.payeeReference ? ` &middot; ${esc(c.payeeReference)}` : ""}` : '<span style="color:var(--status-warning);">&#9888; payee branch and account needed</span>') : "—"}</div>
        <div class="res-active ${c.active?"yes":"no"}">${c.active?"Active":"Inactive"}</div><div></div>
      </div>`;
  }).join("");
  container.innerHTML = `
    <div class="panel" style="margin-bottom:16px;">
      <h3><span>&#127991;</span>Pay Codes</h3>
      <div class="panel-sub">Every allowance, deduction and benefit that can appear on a pay, using the same codes as aPay. <b>Taxable</b>: counts for tax. <b>Cash</b>: paid out (HSEB is taxed but not paid). <b>Super</b>: super is worked out on it. <b>Leave pay</b>: still paid when the person is on leave. For Deductions, <b>Kind</b> says where the money goes: Internal (kept by the employer), External (paid on to TISA, Nambawan Super and so on &mdash; needs the payee's bank account for the bank file), Loan (a staff loan, set up on Payroll &rarr; Employee Pay &rarr; Loans) or Sacrifice (before tax). A code that has been used should be made inactive, never deleted. Writes straight to CG_PayCodes. Click a row to edit it.</div>
    </div>
    <div class="res-table-wrap" style="margin-bottom:16px;">
      <div class="admin-row head" style="grid-template-columns:${PC_ROW_COLS};"><div>Code</div><div>Description</div><div>Type</div><div>Taxable</div><div>Cash</div><div>Super</div><div>Leave pay</div><div>Kind</div><div>Payee (External)</div><div>Status</div><div></div></div>
      ${rows || '<div style="padding:16px 18px;font-size:12px;color:var(--ink-muted);">No pay codes yet.</div>'}
    </div>
    <div id="pcMsg" style="font-size:11.5px;margin-bottom:10px;min-height:14px;"></div>
    <div class="panel">
      <h3><span>&#10010;</span>Add a Pay Code</h3>
      <div class="admin-form">
        <div class="filter-field"><label>Code</label><input type="text" id="pcNewCode" placeholder="e.g. AMEAL"></div>
        <div class="filter-field"><label>Description</label><input type="text" id="pcNewDesc" placeholder="e.g. Meal Allowance"></div>
        <div class="filter-field"><label>Type</label><select id="pcNewType">${PayrollSetup.CODE_TYPES.map(t => `<option>${t}</option>`).join("")}</select></div>
        <div class="filter-field"><label>Kind (Deductions)</label><select id="pcNewKind"><option value="">—</option>${PayrollSetup.DEDUCTION_KINDS.map(k => `<option>${k}</option>`).join("")}</select></div>
        <div><button class="admin-submit" id="pcAddBtn">+ Add Pay Code</button></div>
      </div>
      <div class="pay-note" style="margin-top:6px;">New codes start as taxable cash, without super; click the row afterwards to change that.</div>
    </div>`;

  container.querySelectorAll(".pc-row[data-edit-id]").forEach(r => r.addEventListener("click", () => { editingPayCodeId = r.getAttribute("data-edit-id"); renderPayCodesTab(); }));
  const er = container.querySelector(".pc-edit-row");
  if(er){
    er.querySelector(".pc-cancel").addEventListener("click", () => { editingPayCodeId = null; renderPayCodesTab(); });
    er.querySelector(".pc-save").addEventListener("click", () => savePayCode(er.getAttribute("data-editing-id"), er));
  }
  document.getElementById("pcAddBtn").addEventListener("click", addPayCode);
}

async function savePayCode(id, row){
  const q = s => row.querySelector(s);
  const type = q(".pc-type").value;
  const fields = {
    Description: q(".pc-desc").value.trim(), CodeType: type,
    Taxable: q(".pc-taxable").checked, Cash: q(".pc-cash").checked, Superable: q(".pc-super").checked,
    InLeavePay: q(".pc-leave").checked, IsActive: q(".pc-active").checked,
    PayeeName: q(".pc-payee").value.trim(), PayeeBank: q(".pc-pbank").value.trim(), PayeeAccount: q(".pc-pacct").value.trim(),
    PayeeBranch: BankFile.branch(q(".pc-pbr").value), PayeeReference: q(".pc-pref").value.trim().toUpperCase(),
  };
  if(type === "Deduction") fields.DeductionKind = q(".pc-kind").value || "Internal";
  try{
    await graphUpdateItem(PayrollSetup.CODES_LIST, id, fields);
    await loadPayCodes(true);
    editingPayCodeId = null;
    renderPayCodesTab();
  }catch(err){ reportRowMsg(document.getElementById("pcMsg"), /Field 'Payee(Branch|Reference)' is not recognized/i.test(err.message || "") ? "Couldn't save — run setup/Setup-Payroll.ps1 again (it adds the payee branch and reference columns)." : `Couldn't save — ${err.message}`, true); }
}

async function addPayCode(){
  const msg = document.getElementById("pcMsg");
  const code = document.getElementById("pcNewCode").value.trim().toUpperCase();
  const desc = document.getElementById("pcNewDesc").value.trim();
  const type = document.getElementById("pcNewType").value;
  if(!/^[A-Z0-9-]{1,12}$/.test(code)){ reportRowMsg(msg, "Code: 1 to 12 letters, digits or -, e.g. AMEAL.", true); return; }
  if(payCodeObjects().some(c => c.code === code)){ reportRowMsg(msg, `${code} already exists.`, true); return; }
  if(!desc){ reportRowMsg(msg, "Description is required.", true); return; }
  const fields = { Title: code, Description: desc, CodeType: type, Taxable: true, Cash: true, Superable: false, InLeavePay: false, IsActive: true };
  if(type === "Deduction") fields.DeductionKind = document.getElementById("pcNewKind").value || "Internal";
  try{
    await graphCreateItem(PayrollSetup.CODES_LIST, fields);
    await loadPayCodes(true);
    renderPayCodesTab();
  }catch(err){ reportRowMsg(msg, `Couldn't add — ${err.message}`, true); }
}

/* =====================================================================
   PAYROLL -> EMPLOYEE PAY
   ===================================================================== */
let epFilters = { payGroup: "", employeeNumber: "" };
let epSearch = "";

async function renderEmployeePayTab(){
  const container = document.getElementById("empTabContent");
  const pgs = activePayGroupCodes();
  if(!epFilters.payGroup || !pgs.includes(epFilters.payGroup)) epFilters.payGroup = pgs[0] || "";
  container.innerHTML = `
    <div class="filter-bar">
      <button class="print-btn" id="epReload">Reload</button>
      <button class="print-btn" id="epImportOpen">Import from Excel</button>
    </div>
    <div id="epImport"></div>
    <div id="epBody"><div class="panel"><div class="pay-note">Loading&hellip;</div></div></div>`;
  document.getElementById("epReload").addEventListener("click", async () => { await loadPayCodes(true); await loadPayGroupPayData(epFilters.payGroup, true); renderEmployeePayBody(); });
  document.getElementById("epImportOpen").addEventListener("click", () => { payImport = { pg: epFilters.payGroup }; renderPayImport(); });
  if(!epFilters.payGroup) { document.getElementById("epBody").innerHTML = ""; return; }
  await Promise.all([loadPayCodes(), loadPayGroupPayData(epFilters.payGroup)]);
  renderEmployeePayBody();
  if(payImport && payImport.pg === epFilters.payGroup) renderPayImport(); else payImport = null;
}

function renderEmployeePayBody(){
  const body = document.getElementById("epBody");
  if(!body) return;
  const pg = epFilters.payGroup;
  const d = payGroupPayData[pg];
  if(!d || d.state !== "ok"){ body.innerHTML = payGroupAccessHtml(pg, d); return; }
  const emps = employeesInPayGroup(pg);
  const rows = emps.map(e => {
    const num = e.fields.EmployeeNumber;
    const p = byEmpNo(d.pay, num)[0];
    const pf = p ? p.fields : null;
    const paidBy = PayrollApproval.paidBy(e.fields);
    const items = byEmpNo(d.items, num).filter(i => i.fields.IsActive !== false).length;
    const loans = byEmpNo(d.loans, num).filter(l => (l.fields.Status || "Active") === "Active").length;
    const rate = !pf ? "—" : paidBy === "Salary" ? `K${fmtK(pf.AnnualSalary)} a year` : `K${fmtK(pf.HourlyRate)} an hour`;
    return `
      <tr class="ep-row${num === epFilters.employeeNumber ? " selected" : ""}" data-emp="${esc(num)}" data-find="${findText(num, e.fields.Title)}" style="cursor:pointer;">
        <td>${esc(num)}</td><td>${esc(e.fields.Title||"")}</td><td>${esc(paidBy)}</td><td>${rate}</td>
        <td>${pf ? esc(String(pf.Dependants ?? 0)) : "—"}</td><td>${pf ? esc(pf.PayMethod || "Bank") : "—"}</td>
        <td>${items || "—"}</td><td>${loans || "—"}</td>
        <td>${pf ? '<span class="badge pay-approved">Set up</span>' : '<span class="badge pay-pending">Not set up</span>'}</td>
      </tr>`;
  }).join("");
  const sel = emps.find(e => e.fields.EmployeeNumber === epFilters.employeeNumber);
  body.innerHTML = `
    <div class="panel" style="margin-bottom:16px;">
      <h3><span>&#128179;</span>${esc(pg)} &mdash; Employee pay details</h3>
      <div class="panel-sub">Each Employee's rate, tax, super and how they're paid, plus their recurring allowances and deductions and any loans being paid off. Only ${esc(pg)}'s Pay Master, approvers and the payroll admins can see this. Click an Employee to set them up or make changes. Paid By (Hours / Salary) is set on Setup &rarr; Employees.</div>
      <div class="filter-bar" style="margin:10px 0 0;padding:0;box-shadow:none;background:none;">
        <div class="filter-field" style="flex:0 1 320px;"><label>Search</label><input type="search" id="epSearch" placeholder="Employee # or name" value="${esc(epSearch)}" autocomplete="off"></div>
        <span class="pay-note" id="epCount" style="align-self:flex-end;padding-bottom:8px;"></span>
      </div>
      <table style="margin-top:10px;">
        <thead><tr><th>Employee #</th><th>Name</th><th>Paid By</th><th>Rate</th><th>Dependants</th><th>Paid to</th><th>Allow./Ded.</th><th>Loans</th><th>Pay details</th></tr></thead>
        <tbody>${rows || '<tr><td colspan="9">No active Employees in this Pay Group.</td></tr>'}</tbody>
      </table>
    </div>
    <div id="epDetail">${sel ? employeePayDetailHtml(pg, sel, d) : ""}</div>`;
  const epApply = () => {
    const rows = body.querySelectorAll(".ep-row[data-emp]"); let n = 0;
    rows.forEach(tr => { const ok = listSearchMatches(tr, epSearch); tr.style.display = ok ? "" : "none"; if(ok) n++; });
    const c = document.getElementById("epCount"); if(c) c.textContent = epSearch ? `Showing ${n} of ${rows.length}` : `${rows.length} Employee${rows.length === 1 ? "" : "s"}`;
  };
  document.getElementById("epSearch").addEventListener("input", e => { epSearch = e.target.value; epApply(); });
  epApply();
  body.querySelectorAll(".ep-row[data-emp]").forEach(tr => tr.addEventListener("click", () => {
    epFilters.employeeNumber = tr.getAttribute("data-emp");
    renderEmployeePayBody();
    const det = document.getElementById("epDetail"); if(det) det.scrollIntoView({ behavior: "smooth", block: "start" });
  }));
  if(sel) wireEmployeePayDetail(pg, sel, d);
}

function epField(label, inner, hint, wide){
  return `<div class="filter-field"${wide ? ' style="grid-column:span 2;"' : ""}><label>${label}</label>${inner}${hint ? `<div class="pay-note" style="font-size:10.5px;">${hint}</div>` : ""}</div>`;
}
function epInput(id, value, type, extra){ return `<input type="${type||"text"}" id="${id}" value="${esc(value == null ? "" : String(value))}" ${extra||""}>`; }
function epSelect(id, options, value){ return `<select id="${id}">${options.map(o => `<option ${String(o)===String(value)?"selected":""}>${esc(o)}</option>`).join("")}</select>`; }
function epCheck(id, checked, label){ return `<div style="display:flex;align-items:center;gap:8px;font-size:12px;margin:3px 0;"><input type="checkbox" id="${id}" ${checked?"checked":""} style="width:16px;height:16px;min-width:0;padding:0;margin:0;flex:none;"><span style="white-space:nowrap;">${label}</span></div>`; }

function employeePayDetailHtml(pg, emp, d){
  const num = emp.fields.EmployeeNumber;
  const p = byEmpNo(d.pay, num)[0];
  const f = p ? p.fields : { Resident: true, DeclarationLodged: true, SuperMember: true, PayMethod: "Bank", EmploymentStatus: "Permanent", Dependants: 0 };
  const paidBy = PayrollApproval.paidBy(emp.fields);
  const codes = payCodeObjects().filter(c => c.active);
  const itemCodes = codes.filter(c => c.type === "Allowance" || (c.type === "Deduction" && c.kind !== "Loan"));
  const loanCodes = codes.filter(c => c.type === "Deduction" && c.kind === "Loan");
  const byCode = payCodesByCode();
  const items = byEmpNo(d.items, num);
  const loans = byEmpNo(d.loans, num);
  const itemRows = items.map(i => {
    const x = i.fields, c = byCode[String(x.Code||"").toUpperCase()];
    return `<tr style="${x.IsActive === false ? "opacity:.5;" : ""}"><td><b>${esc(x.Code)}</b> ${c ? esc(c.description) : '<span class="pay-note warn">unknown code</span>'}</td><td>${c ? esc(c.type === "Deduction" ? c.kind + " deduction" : c.type) : ""}</td><td class="hrs">${fmtK(x.Amount)}</td><td>${esc(fmtDateDMY(x.StartDate) || "—")}</td><td>${esc(fmtDateDMY(x.EndDate) || "—")}</td><td>${esc(x.Note||"")}</td>
      <td><button class="admin-toggle ${x.IsActive === false ? "activate" : "deactivate"}" data-item-toggle="${esc(i.id)}" data-next="${x.IsActive === false}">${x.IsActive === false ? "Restart" : "Stop"}</button></td></tr>`;
  }).join("");
  const loanRows = loans.map(l => {
    const x = l.fields, c = byCode[String(x.Code||"").toUpperCase()];
    return `<tr><td><b>${esc(x.Code)}</b> ${c ? esc(c.description) : ""}</td><td class="hrs">${fmtK(x.Principal)}</td><td class="hrs">${fmtK(x.Repayment)}</td><td>${esc(fmtDateDMY(x.DateTaken) || "—")}</td><td>${esc(fmtDateDMY(x.FirstDeductionDate) || "—")}</td>
      <td class="hrs">${fmtK(PayrollSetup.loanBalance(x, 0))}</td>
      <td><select data-loan-status="${esc(l.id)}">${Object.values(PayrollSetup.LOAN_STATUS).map(s => `<option ${s===(x.Status||"Active")?"selected":""}>${s}</option>`).join("")}</select></td><td>${esc(x.Note||"")}</td></tr>`;
  }).join("");
  return `
    <div class="panel" style="margin-bottom:16px;">
      <h3><span>&#128100;</span>${esc(emp.fields.Title||"")} <span style="font-weight:400;color:var(--ink-muted);">${esc(num)} &middot; ${esc(pg)} &middot; Paid By ${esc(paidBy)}</span></h3>
      <div class="panel-sub">${p ? "Changes are saved when you click Save." : "Not set up yet: fill this in and click Save."} Dates are kept as dd-mm-yyyy on screen.</div>
      <div class="admin-form" style="margin-top:10px;">
        ${paidBy === "Salary"
          ? epField("Annual salary (K)", epInput("epSalary", f.AnnualSalary, "number", 'step="0.01" min="0"'), "Fortnight = annual / 365 x 14")
          : epField("Hourly rate (K)", epInput("epRate", f.HourlyRate, "number", 'step="0.0001" min="0"'), `Minimum wage ${PAY_RULE_SETS.map(r => `K${r.minimumWageHourly.toFixed(2)} in ${r.effectiveFrom.slice(0,4)}`).join(", ")}`)}
        ${epField("Employment status", epSelect("epStatus", ["Permanent","Casual","Part-Time"], f.EmploymentStatus || "Permanent"))}
        ${paidBy === "Salary" ? "" : epField("Rest day (double time)", epSelect("epRestDay", ["Sunday","Saturday"], f.RestDay || "Sunday"), "Saturday for anyone whose sabbath is Saturday")}
        ${epField("Start date", epInput("epStart", (f.StartDate||"").slice(0,10), "date"), "For long service leave")}
        ${epField("Date of birth", epInput("epDob", (f.DateOfBirth||"").slice(0,10), "date"))}
      </div>
      <div class="admin-form" style="margin-top:12px;">
        ${epField("Tax", epCheck("epResident", f.Resident !== false, "Resident") + epCheck("epDecl", f.DeclarationLodged !== false, "Dependants declaration lodged"), "No declaration: taxed at 42% flat", true)}
        ${epField("Dependants", epSelect("epDeps", [0,1,2,3], Math.max(0, Math.min(3, Number(f.Dependants)||0))), "3 = 3 or more")}
        ${epField("Super", epCheck("epSuperMember", f.SuperMember !== false, "Member (6% employee, 8.4% employer)"), "", true)}
        ${epField("Super fund", epInput("epFund", f.SuperFund, "text", 'placeholder="e.g. Nasfund"'))}
        ${epField("Member no.", epInput("epFundNo", f.SuperMemberNo))}
        ${epField("Extra super %", epInput("epExtraPct", f.SuperExtraPct, "number", 'step="0.01" min="0"'))}
        ${epField("or extra super K", epInput("epExtraFixed", f.SuperExtraFixed, "number", 'step="0.01" min="0"'), "A fixed amount wins over %")}
      </div>
      <div class="admin-form" style="margin-top:12px;">
        ${epField("Paid by", epSelect("epMethod", ["Bank","Cash"], f.PayMethod || "Bank"))}
        ${epField("Main account: bank", epInput("epBank1", f.Bank1, "text", 'placeholder="BSP, WBC, KINA, ANZ"'))}
        ${epField("Branch code", epInput("epBr1", f.Branch1, "text", 'placeholder="088-317"'), "For the bank file")}
        ${epField("Account number", epInput("epAcct1", f.Account1))}
        ${epField("Account name", epInput("epName1", f.AccountName1))}
      </div>
      <div class="admin-form" style="margin-top:8px;">
        ${epField("2nd account: bank", epInput("epBank2", f.Bank2))}${epField("Branch code", epInput("epBr2", f.Branch2, "text", 'placeholder="088-317"'))}${epField("Account number", epInput("epAcct2", f.Account2))}${epField("Fixed amount K", epInput("epAmt2", f.Amount2, "number", 'step="0.01" min="0"'))}
      </div>
      <div class="admin-form" style="margin-top:8px;">
        ${epField("3rd account: bank", epInput("epBank3", f.Bank3))}${epField("Branch code", epInput("epBr3", f.Branch3, "text", 'placeholder="088-317"'))}${epField("Account number", epInput("epAcct3", f.Account3))}${epField("Fixed amount K", epInput("epAmt3", f.Amount3, "number", 'step="0.01" min="0"'))}
      </div>
      <div class="pay-note" style="margin-top:6px;">The 2nd and 3rd accounts get their fixed amounts each pay; whatever is left of the nett goes to the main account.</div>
      <div class="pay-actions"><button class="admin-submit" id="epSave">Save pay details</button></div>
      <div id="epMsg" style="font-size:11.5px;margin-top:8px;min-height:14px;"></div>
    </div>

    <div class="panel" style="margin-bottom:16px;">
      <h3><span>&#10133;</span>Recurring allowances and deductions</h3>
      <div class="panel-sub">Taken every pay between the dates. One-off amounts for a single pay will go on Entries. Stop an item rather than deleting it, so past pays still make sense.</div>
      <table style="margin-top:8px;"><thead><tr><th>Code</th><th>Type</th><th>K per pay</th><th>From</th><th>Until</th><th>Note</th><th></th></tr></thead>
        <tbody>${itemRows || '<tr><td colspan="7">None.</td></tr>'}</tbody></table>
      <div class="admin-form" style="margin-top:10px;">
        ${epField("Code", `<select id="epItemCode">${itemCodes.map(c => `<option value="${esc(c.code)}">${esc(c.code)} — ${esc(c.description)}</option>`).join("")}</select>`)}
        ${epField("K per pay", epInput("epItemAmt", "", "number", 'step="0.01" min="0"'))}
        ${epField("From", epInput("epItemFrom", "", "date"))}${epField("Until (optional)", epInput("epItemTo", "", "date"))}
        ${epField("Note", epInput("epItemNote", ""))}
        <div><button class="admin-submit" id="epItemAdd"${p ? "" : " disabled title='Save the pay details first'"}>+ Add</button></div>
      </div>
      <div id="epItemMsg" style="font-size:11.5px;margin-top:8px;min-height:14px;"></div>
    </div>

    <div class="panel">
      <h3><span>&#128181;</span>Loans</h3>
      <div class="panel-sub">Staff loans repaid from pay. The repayment comes off automatically each pay and the last one is only what's left. For a loan already running when CG Time takes over, enter what is <b>still owed</b> today as the amount. Balances go down as each pay period is closed (once pay runs are stored &mdash; until then the balance shown is the amount entered). Status changes save straight away.</div>
      <table style="margin-top:8px;"><thead><tr><th>Code</th><th>Amount (K)</th><th>Repayment</th><th>Taken</th><th>First deduction</th><th>Balance</th><th>Status</th><th>Note</th></tr></thead>
        <tbody>${loanRows || '<tr><td colspan="8">None.</td></tr>'}</tbody></table>
      <div class="admin-form" style="margin-top:10px;">
        ${epField("Code", `<select id="epLoanCode">${loanCodes.map(c => `<option value="${esc(c.code)}">${esc(c.code)} — ${esc(c.description)}</option>`).join("")}</select>`)}
        ${epField("Amount (or still owed) K", epInput("epLoanAmt", "", "number", 'step="0.01" min="0"'))}
        ${epField("Repayment K per pay", epInput("epLoanRep", "", "number", 'step="0.01" min="0"'))}
        ${epField("Date taken", epInput("epLoanTaken", "", "date"))}
        ${epField("First deduction from", epInput("epLoanFirst", "", "date"))}
        ${epField("Note", epInput("epLoanNote", ""))}
        <div><button class="admin-submit" id="epLoanAdd"${p ? "" : " disabled title='Save the pay details first'"}>+ Add loan</button></div>
      </div>
      <div id="epLoanMsg" style="font-size:11.5px;margin-top:8px;min-height:14px;"></div>
    </div>
    ${leaveSectionHtml(emp, p, d)}`;
}

// ---------- leave balances (Employee Pay) ------------------------------
function leaveSectionHtml(emp, pay, d){
  const num = emp.fields.EmployeeNumber;
  const today = todayStr();
  const hpd = employeeHoursPerDay(emp);
  const entries = byEmpNo(d.entries, num);
  const rows = Object.keys(PayrollSetup.LEAVE_TYPES).map(type => {
    const t = PayrollSetup.LEAVE_TYPES[type];
    const op = byEmpNo(d.leave, num).find(x => x.fields.LeaveType === type) || null;
    const b = PayrollSetup.leaveBalance(type, pay, op, entries, today, hpd);
    const unit = t.unit === "hours" ? "h" : "d";
    return `<tr>
      <td><b>${type}</b> ${esc(t.label)}${t.perYear ? ` <span style="color:var(--ink-muted);font-size:11px;">${t.perYear} days a year</span>` : ` <span style="color:var(--ink-muted);font-size:11px;">banked from public holidays worked</span>`}</td>
      <td><input type="number" step="0.01" class="lv-open" data-type="${type}" value="${op ? esc(String(op.fields.Opening ?? "")) : ""}" style="width:80px;"></td>
      <td><input type="date" class="lv-asat" data-type="${type}" value="${op ? esc((op.fields.AsAt||"").slice(0,10)) : ""}"></td>
      <td class="hrs">${b.known ? b.accrued.toFixed(2) + " " + unit : "—"}</td>
      <td class="hrs">${b.known ? b.taken.toFixed(2) + " " + unit : "—"}</td>
      <td class="hrs"><b>${b.known ? b.balance.toFixed(2) + " " + unit : "—"}</b>${b.known && !op && t.perYear ? '<div style="font-size:10.5px;color:var(--status-warning);font-weight:400;">&#9888; counted from the start date with nothing taken &mdash; enter the aPay balance</div>' : ""}</td>
      <td><button class="admin-toggle activate lv-save" data-type="${type}" data-id="${op ? esc(op.id) : ""}"${pay ? "" : " disabled"}>Save</button></td>
    </tr>`;
  }).join("");
  return `
    <div class="panel" style="margin-top:16px;">
      <h3><span>&#127796;</span>Leave balances <span style="font-weight:400;color:var(--ink-muted);font-size:12px;">as at ${esc(fmtDateDMY(today))}</span></h3>
      <div class="panel-sub">Working days. Leave builds up a little every day from the later of the start date and the opening balance's date, with no maximum. Enter each balance from aPay once, as at a date (e.g. the last closed pay), and CG Time carries on from there; without one it starts from the start date. Leave taken is entered on Entries. Casual staff don't build up leave.${d.extrasMissing ? " <b>Run setup/Setup-Payroll.ps1 again to be able to save these.</b>" : ""}</div>
      <table style="margin-top:8px;"><thead><tr><th>Leave</th><th>Opening balance</th><th>As at</th><th>Built up since</th><th>Taken since</th><th>Balance now</th><th></th></tr></thead>
        <tbody>${rows}</tbody></table>
      <div id="epLeaveMsg" style="font-size:11.5px;margin-top:8px;min-height:14px;"></div>
    </div>`;
}

function wireEmployeePayDetail(pg, emp, d){
  const num = emp.fields.EmployeeNumber;
  const L = PayrollSetup.listsFor(pg);
  const v = id => { const el = document.getElementById(id); return el ? el.value.trim() : ""; };
  const n = id => { const x = v(id); return x === "" ? null : Number(x); };
  const c = id => { const el = document.getElementById(id); return !!(el && el.checked); };
  const reload = async () => { await loadPayGroupPayData(pg, true); renderEmployeePayBody(); };

  document.getElementById("epSave").addEventListener("click", async () => {
    const msg = document.getElementById("epMsg");
    const paidBy = PayrollApproval.paidBy(emp.fields);
    const fields = {
      Title: num, EmploymentStatus: v("epStatus"), StartDate: v("epStart"), DateOfBirth: v("epDob"),
      ...(document.getElementById("epRestDay") ? { RestDay: v("epRestDay") } : {}),
      Resident: c("epResident"), DeclarationLodged: c("epDecl"), Dependants: Number(v("epDeps")) || 0,
      SuperMember: c("epSuperMember"), SuperFund: v("epFund"), SuperMemberNo: v("epFundNo"),
      SuperExtraPct: n("epExtraPct") || 0, SuperExtraFixed: n("epExtraFixed") || 0,
      PayMethod: v("epMethod"), Bank1: v("epBank1"), Account1: v("epAcct1"), AccountName1: v("epName1"),
      Bank2: v("epBank2"), Account2: v("epAcct2"), Amount2: n("epAmt2") || 0,
      Bank3: v("epBank3"), Account3: v("epAcct3"), Amount3: n("epAmt3") || 0,
      Branch1: BankFile.branch(v("epBr1")), Branch2: BankFile.branch(v("epBr2")), Branch3: BankFile.branch(v("epBr3")),
    };
    if(paidBy === "Salary"){ fields.AnnualSalary = n("epSalary"); if(!(fields.AnnualSalary > 0)){ reportRowMsg(msg, "Enter the annual salary.", true); return; } }
    else { fields.HourlyRate = n("epRate"); if(!(fields.HourlyRate > 0)){ reportRowMsg(msg, "Enter the hourly rate.", true); return; } }
    if(fields.PayMethod === "Bank" && !fields.Account1){ reportRowMsg(msg, "Enter the main bank account, or choose Cash.", true); return; }
    for(const k of [1, 2, 3]){
      if((fields[`Account${k}`] || "") && !BankFile.BRANCH_RE.test(fields[`Branch${k}`])){ reportRowMsg(msg, `Enter the branch code for account ${k} as six digits, e.g. 088-317 (the bank file needs it).`, true); return; }
    }
    try{
      const existing = byEmpNo(d.pay, num)[0];
      if(existing) await graphUpdateItem(L.employees, existing.id, fields); else await graphCreateItem(L.employees, fields);
      await reload();
      reportRowMsg(document.getElementById("epMsg"), "Saved.", false);
    }catch(err){
      reportRowMsg(msg, /Field '(RestDay|Branch\d)' is not recognized/i.test(err.message || "") ? "Couldn't save — this Pay Group's lists need updating: run setup/Setup-Payroll.ps1 again (it adds the new columns)." : `Couldn't save — ${err.message}`, true);
    }
  });

  document.getElementById("epItemAdd").addEventListener("click", async () => {
    const msg = document.getElementById("epItemMsg");
    const amt = n("epItemAmt");
    if(!(amt > 0)){ reportRowMsg(msg, "Enter the amount per pay.", true); return; }
    if(!v("epItemFrom")){ reportRowMsg(msg, "Enter the date it starts.", true); return; }
    try{
      await graphCreateItem(L.items, { Title: num, Code: v("epItemCode"), Amount: amt, StartDate: v("epItemFrom"), EndDate: v("epItemTo"), Note: v("epItemNote"), IsActive: true });
      await reload();
    }catch(err){ reportRowMsg(msg, `Couldn't add — ${err.message}`, true); }
  });
  document.querySelectorAll("[data-item-toggle]").forEach(b => b.addEventListener("click", async () => {
    try{ await graphUpdateItem(L.items, b.getAttribute("data-item-toggle"), { IsActive: b.getAttribute("data-next") === "true" }); await reload(); }
    catch(err){ reportRowMsg(document.getElementById("epItemMsg"), `Couldn't change it — ${err.message}`, true); }
  }));

  document.getElementById("epLoanAdd").addEventListener("click", async () => {
    const msg = document.getElementById("epLoanMsg");
    const amt = n("epLoanAmt"), rep = n("epLoanRep");
    if(!v("epLoanCode")){ reportRowMsg(msg, "There are no loan codes on Setup → Pay Codes yet.", true); return; }
    if(!(amt > 0) || !(rep > 0)){ reportRowMsg(msg, "Enter the amount and the repayment per pay.", true); return; }
    try{
      await graphCreateItem(L.loans, { Title: num, Code: v("epLoanCode"), Principal: amt, Repayment: rep, DateTaken: v("epLoanTaken"), FirstDeductionDate: v("epLoanFirst"), Status: "Active", Note: v("epLoanNote") });
      await reload();
    }catch(err){ reportRowMsg(msg, `Couldn't add — ${err.message}`, true); }
  });
  document.querySelectorAll("[data-loan-status]").forEach(s => s.addEventListener("change", async () => {
    try{ await graphUpdateItem(L.loans, s.getAttribute("data-loan-status"), { Status: s.value }); await reload(); }
    catch(err){ reportRowMsg(document.getElementById("epLoanMsg"), `Couldn't change the status — ${err.message}`, true); }
  }));
  document.querySelectorAll(".lv-save[data-type]").forEach(b => b.addEventListener("click", async () => {
    const type = b.getAttribute("data-type"), id = b.getAttribute("data-id");
    const open = document.querySelector(`.lv-open[data-type="${type}"]`).value.trim();
    const asAt = document.querySelector(`.lv-asat[data-type="${type}"]`).value.trim();
    const msg = document.getElementById("epLeaveMsg");
    if(open === "" || !asAt){ reportRowMsg(msg, "Enter both the opening balance and the date it was correct on.", true); return; }
    try{
      const fields = { Title: num, LeaveType: type, Opening: Number(open), AsAt: asAt };
      if(id) await graphUpdateItem(L.leave, id, fields); else await graphCreateItem(L.leave, fields);
      await reload();
    }catch(err){ reportRowMsg(msg, `Couldn't save — ${err.message}`, true); }
  }));
}

/* =====================================================================
   PAYROLL -> EMPLOYEE PAY -> IMPORT FROM EXCEL
   Brings a Pay Group's pay set-up across from aPay in one go: Employees
   (added to CG Time if new), pay details, recurring deductions, loans,
   leave balances and this pay's Entries. The rules are in pay-import.js.
   ===================================================================== */
let payImport = null;   // { pg, fileName, data, busy } while the panel is open

async function readWorkbookSheets(file){
  await ensureXlsxLib();
  const wb = XLSX.read(await file.arrayBuffer(), { type: "array", cellDates: false });
  const sheets = {};
  wb.SheetNames.forEach(n => { sheets[n] = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: "" }); });
  return sheets;
}

function payImportPlan(){
  const pg = payImport.pg, d = payGroupPayData[pg];
  return PayImport.plan(payImport.data, { payGroup: pg, employees: allEmployees, pay: d.pay, items: d.items, loans: d.loans,
    leave: d.leave, entries: d.entries, codes: payCodesByCode(), periods: allPayPeriods, periodKey,
    leaveCodes: PayrollSetup.LEAVE_TAKEN_CODES });
}

function renderPayImport(){
  const host = document.getElementById("epImport");
  if(!host) return;
  if(!payImport){ host.innerHTML = ""; return; }
  const pg = payImport.pg, d = payGroupPayData[pg];
  const intro = `
    <h3><span>&#128229;</span>Import ${esc(pg)}'s pay set-up from Excel <button class="print-btn" id="piClose" style="margin-left:auto;">Close</button></h3>
    <div class="panel-sub">For bringing a Pay Group across from aPay. One workbook, one sheet for each kind of data: <b>Employees</b>, <b>Deductions</b>, <b>Loans</b>, <b>Leave</b>, <b>Entries</b> (and <b>aPay Results</b>, which Payroll &rarr; Results uses to compare). Any sheet can be left out. Nothing is saved until you press Import; Employees who aren't on CG Time yet are added to ${esc(pg)}; blank cells never clear what's already on file, and running the same file again adds nothing twice. Timesheet hours go in through Time &amp; Attendance &rarr; Upload Timesheets.</div>
    <div class="filter-bar" style="margin-top:10px;">
      <input type="file" id="piFile" accept=".xlsx,.xls" style="display:none;">
      <button class="print-btn" id="piChoose">Choose workbook&hellip;</button>
      <button class="print-btn" id="piTemplate">Download blank template</button>
      <span class="pay-note" id="piLoadMsg">${payImport.fileName ? "Loaded: <b>" + esc(payImport.fileName) + "</b>" : "No file chosen"}</span>
    </div>`;
  let body = "";
  if(!d || d.state !== "ok") body = payGroupAccessHtml(pg, d);
  else if(!payCodesItems) body = `<div class="pay-note warn">&#9888; Pay codes couldn't be loaded. Run setup/Setup-Payroll.ps1 first.</div>`;
  else if(payImport.data){
    const p = payImportPlan();
    payImport.plan = p;
    const c = p.counts;
    const line = (label, k, what) => `<tr><td>${label}</td><td class="hrs">${c[k].create}</td><td class="hrs">${c[k].update}</td><td class="hrs">${c[k].same}</td><td style="font-size:11px;color:var(--ink-muted);">${what}</td></tr>`;
    const needsExtras = d.extrasMissing && (c.leave.create + c.leave.update + c.entries.create) > 0;
    const payRows = p.pay.filter(r => r.action !== "same" || r.warnings.length).map(r => `
      <tr><td>${esc(r.employeeNumber)}</td><td>${esc(r.name)}</td><td>${r.action === "create" ? "Set up" : r.action === "update" ? "Change: " + esc(r.changes.join(", ")) : "No change"}</td>
      <td style="font-size:11px;color:var(--status-warning);">${r.warnings.length ? "&#9888; " + esc(r.warnings.join(" · ")) : ""}</td></tr>`).join("");
    body = `
      <div style="display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1fr);gap:16px;margin-top:6px;">
        <div><table>
          <thead><tr><th>What</th><th>New</th><th>Changed</th><th>Already there</th><th></th></tr></thead>
          <tbody>
            <tr><td>Employees added to CG Time</td><td class="hrs">${p.employees.length}</td><td class="hrs">&mdash;</td><td class="hrs">&mdash;</td><td style="font-size:11px;color:var(--ink-muted);">${esc(p.employees.map(e => e.fields.Title).slice(0, 6).join(", "))}${p.employees.length > 6 ? "&hellip;" : ""}</td></tr>
            ${line("Pay details", "pay", "rate, tax, super, bank")}
            ${line("Recurring deductions / allowances", "items", "")}
            ${line("Loans", "loans", "")}
            ${line("Opening leave balances", "leave", "")}
            ${line("Entries for a pay", "entries", "leave taken, one-offs")}
          </tbody></table>
          <div class="pay-note" style="margin-top:6px;">Sheets found: ${esc(payImport.data.found.join(", ") || "none")}${payImport.data.apay.length ? ` &middot; aPay Results: ${payImport.data.apay.length} rows (use them on Payroll &rarr; Results &rarr; Compare with aPay)` : ""}</div>
          ${needsExtras ? `<div class="pay-note warn" style="margin-top:6px;">&#9888; ${esc(pg)}'s Entries and Leave lists don't exist yet: run setup/Setup-Payroll.ps1 again first, or those rows can't be saved.</div>` : ""}
          <div style="margin-top:10px;"><button class="print-btn primary" id="piImport" ${p.writes && !needsExtras && !payImport.busy ? "" : "disabled"}>Import ${p.writes} change${p.writes === 1 ? "" : "s"}</button> <span class="pay-note" id="piMsg" style="${payImport.result ? `color:${payImport.result.error ? "var(--status-warning)" : "var(--status-success, green)"};` : ""}">${payImport.result ? esc(payImport.result.text) : ""}</span></div>
        </div>
        <div>
          ${p.problems.length ? `<div class="pay-note warn" style="font-weight:700;">Left out (${p.problems.length})</div><div style="max-height:180px;overflow:auto;font-size:11px;">${p.problems.map(m => `<div>&bull; ${esc(m)}</div>`).join("")}</div>` : `<div class="pay-note">Nothing left out.</div>`}
          ${p.warnings.length ? `<div class="pay-note warn" style="font-weight:700;margin-top:8px;">Check after importing (${p.warnings.length})</div><div style="max-height:180px;overflow:auto;font-size:11px;">${p.warnings.map(m => `<div>&bull; ${esc(m)}</div>`).join("")}</div>` : ""}
        </div>
      </div>
      ${payRows ? `<details style="margin-top:10px;"><summary class="pay-note" style="cursor:pointer;">Pay details, Employee by Employee</summary><table style="margin-top:6px;"><thead><tr><th>Employee #</th><th>Name</th><th>Import will</th><th>Check</th></tr></thead><tbody>${payRows}</tbody></table></details>` : ""}`;
  }
  host.innerHTML = `<div class="panel" style="margin-bottom:16px;">${intro}${body}</div>`;
  document.getElementById("piClose").addEventListener("click", () => { payImport = null; renderPayImport(); });
  document.getElementById("piChoose").addEventListener("click", () => document.getElementById("piFile").click());
  document.getElementById("piTemplate").addEventListener("click", downloadPayImportTemplate);
  document.getElementById("piFile").addEventListener("change", async e => {
    const file = e.target.files && e.target.files[0];
    if(!file) return;
    const msg = document.getElementById("piLoadMsg");
    msg.textContent = `Reading ${file.name}…`;
    try{
      const sheets = await readWorkbookSheets(file);
      payImport = { pg, fileName: file.name, data: PayImport.readWorkbook(sheets), result: null };
      renderPayImport();
    }catch(err){ msg.textContent = `Couldn't read ${file.name}: ${err.message}`; }
  });
  const btn = document.getElementById("piImport");
  if(btn) btn.addEventListener("click", runPayImport);
}

async function downloadPayImportTemplate(){
  try{
    await ensureXlsxLib();
    const wb = XLSX.utils.book_new();
    Object.entries(PayImport.TEMPLATE).forEach(([name, head]) => XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([head]), name));
    XLSX.writeFile(wb, `CG_Time_Pay_Import_Template.xlsx`);
  }catch(err){ cgAlert(`Couldn't make the template: ${err.message}`); }
}

async function runPayImport(){
  const pg = payImport.pg, p = payImport.plan, L = PayrollSetup.listsFor(pg);
  const msg = document.getElementById("piMsg");
  const c = p.counts;
  // Checked before the first step, so new Employees aren't added on their own.
  try{ refuseIfPayKept(L.employees); refuseIfPayKept(PayrollSetup.CODES_LIST); }
  catch(err){ reportRowMsg(msg, `Couldn't import — ${err.message}`, true); return; }
  const ok = await cgConfirm(
    `Import into ${pg} from ${payImport.fileName}:\n\n` +
    (p.employees.length ? `• add ${p.employees.length} Employee${p.employees.length === 1 ? "" : "s"} to CG Time\n` : "") +
    `• pay details: ${c.pay.create} new, ${c.pay.update} changed\n• recurring deductions / allowances: ${c.items.create} new, ${c.items.update} changed\n` +
    `• loans: ${c.loans.create} new, ${c.loans.update} balance${c.loans.update === 1 ? "" : "s"} corrected\n• leave balances: ${c.leave.create} new, ${c.leave.update} changed\n• entries: ${c.entries.create} new\n\n` +
    (p.problems.length ? `${p.problems.length} row${p.problems.length === 1 ? "" : "s"} with a problem will be left out.\n\n` : "") + `Go ahead?`,
    { title: "Import pay set-up", okLabel: "Import" });
  if(!ok) return;
  payImport.busy = true;
  document.getElementById("piImport").disabled = true;
  const enteredBy = `${currentUserLabel()} (Excel import: ${payImport.fileName})`.slice(0, 250);
  const steps = [];
  p.employees.forEach(e => steps.push([`Adding ${e.fields.Title}`, () => graphCreateItem("CG_Employees", Object.assign({ DefaultBreakMinutes: DEFAULT_BREAK_MINUTES }, e.fields))]));
  const put = (list, label) => x => {
    if(x.action === "create") steps.push([label(x), () => graphCreateItem(list, x.fields)]);
    else if(x.action === "update") steps.push([label(x), () => graphUpdateItem(list, x.id, x.fields)]);
  };
  p.pay.forEach(put(L.employees, x => `Pay details for ${x.employeeNumber}`));
  p.items.forEach(put(L.items, x => `${x.code} for ${x.employeeNumber}`));
  p.loans.forEach(put(L.loans, x => `${x.code} loan for ${x.employeeNumber}`));
  p.leave.forEach(put(L.leave, x => `Leave balance for ${x.employeeNumber}`));
  p.entries.forEach(x => { if(x.action === "create") steps.push([`Entry for ${x.employeeNumber}`, () => graphCreateItem(L.entries, Object.assign({ EnteredBy: enteredBy }, x.fields))]); });
  let done = 0;
  try{
    for(const [label, fn] of steps){
      msg.style.color = "var(--ink-muted)";
      msg.textContent = `${label}… (${done + 1} of ${steps.length})`;
      try{ await fn(); }catch(err){ throw new Error(`${label}: ${err.message}`); }
      done++;
    }
    payImport.result = { text: `Imported ${done} change${done === 1 ? "" : "s"}.` };
  }catch(err){
    payImport.result = { error: true, text: `Stopped after ${done} of ${steps.length} — ${err.message}. What was saved stays saved: fix the problem and import the same file again to finish.` };
  }
  try{ allEmployees = await fetchAllListItems("CG_Employees"); }
  catch(err){ console.warn("CG_Employees couldn't be read again after the import.", err); }
  await loadPayGroupPayData(pg, true);
  payImport.busy = false;
  renderEmployeePayBody();
  renderPayImport();
}

/* =====================================================================
   PAYROLL -> RESULTS (preview: calculated live, nothing saved yet)
   ===================================================================== */
let resFilters = { periodKey: "", payGroup: "", open: "" };
// Employees whose breakdown is open on Results ("*" = all of them).
let resOpen = new Set();
let resSearch = "";
// The aPay figures loaded for "Compare with aPay" (parallel run): { fileName, apay rows }.
let resCompare = null;

async function renderPayrollResultsTab(){
  const container = document.getElementById("empTabContent");
  const periods = periodsNewestFirst();
  if((!resFilters.periodKey || !findPeriodByKey(resFilters.periodKey)) && periods.length) resFilters.periodKey = defaultPeriodKey(periods);
  const pgs = activePayGroupCodes();
  if(!resFilters.payGroup || !pgs.includes(resFilters.payGroup)) resFilters.payGroup = pgs[0] || "";
  container.innerHTML = `
    <div class="filter-bar">
      <button class="print-btn" id="resReload">Recalculate</button>
      <button class="print-btn" id="resCsv">Download (Excel CSV)</button>
      <input type="file" id="resCmpFile" accept=".xlsx,.xls" style="display:none;">
      <button class="print-btn" id="resCmp">${resCompare ? "Compare: " + esc(resCompare.fileName) : "Compare with aPay&hellip;"}</button>
      ${resCompare ? '<button class="print-btn" id="resCmpClear">Stop comparing</button>' : ""}
    </div>
    <div id="resBody"><div class="panel"><div class="pay-note">Calculating&hellip;</div></div></div>`;
  document.getElementById("resReload").addEventListener("click", async () => { await loadPayCodes(true); await loadPayGroupPayData(resFilters.payGroup, true); renderPayrollResultsBody(); });
  document.getElementById("resCsv").addEventListener("click", downloadResultsCsv);
  document.getElementById("resCmp").addEventListener("click", () => document.getElementById("resCmpFile").click());
  document.getElementById("resCmpFile").addEventListener("change", async e => {
    const file = e.target.files && e.target.files[0];
    if(!file) return;
    try{
      const data = PayImport.readWorkbook(await readWorkbookSheets(file));
      if(!data.apay.length){ cgAlert(`${file.name} has no "aPay Results" sheet (Employee#, Gross, Tax, Super, Employer Super, Deductions, Net).`); return; }
      resCompare = { fileName: file.name, apay: data.apay };
      renderPayrollResultsTab();
    }catch(err){ cgAlert(`Couldn't read ${file.name}: ${err.message}`); }
  });
  const cmpClear = document.getElementById("resCmpClear");
  if(cmpClear) cmpClear.addEventListener("click", () => { resCompare = null; renderPayrollResultsTab(); });
  await Promise.all([loadPayCodes(), loadPayGroupPayData(resFilters.payGroup)]);
  renderPayrollResultsBody();
}

// Every Employee in the Pay Group, calculated for the period.
function payrollResultsFor(period, pg){
  const d = payGroupPayData[pg];
  if(!d || d.state !== "ok") return null;
  const summary = payrollSummaryForPeriod(periodKey(period), pg);
  const daysByEmp = {};
  summary.rows.concat(summary.salaried).forEach(r => { daysByEmp[String(r.employee.fields.EmployeeNumber).toUpperCase()] = { days: r.days, hours: r.hours }; });
  const found = payRulesFor(period), rules = found || LATEST_PAY_RULES;
  const ctxBase = { periodStart: (period.fields.PPEStart||"").slice(0,10), periodEnd: (period.fields.PPEEnd||"").slice(0,10),
    overtimePolicy: payGroupOvertime(pg), engine: PAY_ENGINE, rules };
  ctxBase.holidays = payGroupHolidayDates(pg, ctxBase.periodStart, ctxBase.periodEnd);
  // For pay in advance: all the holidays, earlier pays' Entries, and each later
  // fortnight's rules (its Pay Period's pay date, or 14 days on from the last).
  ctxBase.allHolidays = payGroupHolidayDates(pg);
  ctxBase.rulesForFortnight = start => {
    const p = allPayPeriods.find(x => String(x.fields.PPEStart||"").slice(0,10) <= start && start <= String(x.fields.PPEEnd||"").slice(0,10));
    if(p) return payRulesFor(p);
    const days = (Date.parse(start) - Date.parse(ctxBase.periodStart)) / 86400000;
    return PayrollSetup.rulesFor(PAY_RULE_SETS, new Date(Date.parse(payDateOf(period)) + days * 86400000).toISOString().slice(0,10));
  };
  const earlierKeys = new Set(allPayPeriods.filter(p => String(p.fields.PPEEnd||"").slice(0,10) < ctxBase.periodStart).map(p => String(periodKey(p))));
  const codes = payCodesByCode();
  const rows = employeesInPayGroup(pg).map(emp => {
    const num = emp.fields.EmployeeNumber;
    const t = daysByEmp[String(num).toUpperCase()] || { days: [], hours: 0 };
    const paidBy = PayrollApproval.paidBy(emp.fields);
    const pay = byEmpNo(d.pay, num)[0] || null;
    const r = PayrollSetup.calculate(emp, pay, byEmpNo(d.items, num), byEmpNo(d.loans, num), codes, t.days, Object.assign({ paidBy,
      entries: entriesFor(d, num, periodKey(period)), earlierEntries: byEmpNo(d.entries, num).filter(x => earlierKeys.has(String(x.fields.PayPeriodKey))), workDays: employeeWorkDays(emp), hoursPerDay: employeeHoursPerDay(emp) }, ctxBase));
    if(!found){ r.result = null; r.problems = [`There are no tax rules for ${payDateOf(period).slice(0,4) || "this pay date"} yet.`]; }
    const flags = [];
    if(r.result){
      if(pay && pay.fields.PayMethod !== "Cash" && !pay.fields.Account1) flags.push("No bank account");
      if(pay && pay.fields.SuperMember !== false && !pay.fields.SuperFund) flags.push("No super fund");
      if(paidBy === "Hours" && !(t.hours > 0) && !(r.leave || []).length) flags.push("No hours this period");
      if(r.overtime && r.overtime.unpaid > 0) flags.push(`${r.overtime.unpaid.toFixed(2)} h overtime not approved (not paid)`);
    }
    // What the calculation used, kept for the Results breakdown.
    const entries = entriesFor(d, num, periodKey(period));
    const hpd = employeeHoursPerDay(emp);
    const leaveBal = ["REC", "SLFP", "LSL", "TOIL"].map(code => {
      const op = byEmpNo(d.leave, num).find(x => x.fields.LeaveType === code) || null;
      return PayrollSetup.leaveBalance(code, pay, op, byEmpNo(d.entries, num), ctxBase.periodEnd, hpd);
    }).filter(b => b && b.known && (b.opening || b.accrued || b.taken || b.type !== "TOIL"));
    return Object.assign(r, { rules, emp, pay, paidBy, hours: t.hours, days: t.days, entries, items: byEmpNo(d.items, num), leaveBal,
      hoursPerDay: hpd, workDays: employeeWorkDays(emp), holidays: ctxBase.holidays, overtimePolicy: ctxBase.overtimePolicy, flags });
  });
  return { rows, totals: PayrollSetup.totals(rows) };
}

function renderPayrollResultsBody(){
  const body = document.getElementById("resBody");
  if(!body) return;
  const period = findPeriodByKey(resFilters.periodKey);
  const pg = resFilters.payGroup;
  if(!period || !pg){ body.innerHTML = `<div class="panel"><div class="pay-note">Choose a Pay Period and Pay Group.</div></div>`; return; }
  const d = payGroupPayData[pg];
  if(!d || d.state !== "ok"){ body.innerHTML = payGroupAccessHtml(pg, d); return; }
  if(!payCodesItems){ body.innerHTML = `<div class="panel"><div class="pay-note warn">&#9888; Pay codes couldn't be loaded (${esc(payCodesError || "")}). Run setup/Setup-Payroll.ps1 first.</div></div>`; return; }
  const res = payrollResultsFor(period, pg);
  const t = res.totals;
  const tile = (label, value, sub) => `<div class="ts-stat"><div class="ts-stat-label" style="font-size:11px;color:var(--ink-muted);text-transform:uppercase;letter-spacing:.06em;">${label}</div><div style="font-size:20px;font-weight:700;margin-top:4px;">${value}</div>${sub ? `<div style="font-size:11px;color:var(--ink-muted);">${sub}</div>` : ""}</div>`;
  const cmp = resCompare ? PayImport.compare(res.rows.map(r => ({ employeeNumber: r.emp.fields.EmployeeNumber, result: r.result })), resCompare.apay) : null;
  const cmpBy = cmp ? Object.fromEntries(cmp.rows.map(c => [c.employeeNumber, c])) : {};
  const cmpLabels = { gross: "gross", tax: "tax", super: "super", superEmployer: "employer super", deductions: "deductions", net: "nett" };
  const cmpCells = num => {
    if(!cmp) return "";
    const c = cmpBy[String(num).toUpperCase()];
    if(!c || c.status === "cg-only") return `<td class="hrs" style="color:var(--ink-muted);">not in aPay</td><td></td>`;
    if(c.status === "not-calculated") return `<td class="hrs">${fmtK(c.apay.net)}</td><td style="color:var(--status-warning);">&#9888;</td>`;
    const tip = c.off.map(k => `${cmpLabels[k]}: CG ${fmtK(c.cg[k])} / aPay ${fmtK(c.apay[k])}`).join("; ");
    return `<td class="hrs">${fmtK(c.apay.net)}</td><td class="hrs" title="${esc(tip)}" style="${c.status === "match" ? "color:var(--status-success, green);" : "color:var(--status-warning);font-weight:700;"}">${c.status === "match" ? (c.diff.net ? fmtK(c.diff.net) : "&#10003;") : "&#9888; " + esc(c.off.map(k => cmpLabels[k]).join(", "))}</td>`;
  };
  const rowsHtml = res.rows.map(r => {
    const num = r.emp.fields.EmployeeNumber, x = r.result;
    const open = resOpen.has("*") || resOpen.has(num);
    const warn = r.problems.length ? r.problems : (x.warnings || []).concat(r.flags);
    const main = x ? `
      <td class="hrs">${r.paidBy === "Salary" ? "Salary" : r.hours.toFixed(2)}</td><td class="hrs">${r.paidBy === "Salary" ? "" : fmtK(x.hourlyRate)}</td><td class="hrs">${fmtK(x.gross)}</td><td class="hrs">${fmtK(x.taxable)}</td><td class="hrs">${fmtK(x.tax)}</td>
      <td class="hrs">${fmtK(x.superEmployee + x.superExtra)}</td><td class="hrs">${fmtK(x.superEmployer)}</td><td class="hrs">${fmtK(x.otherDeductions + x.sacrifice)}</td><td class="hrs"><b>${fmtK(x.net)}</b></td>`
      : `<td colspan="9" style="color:var(--status-warning);">${esc(r.problems.join(" "))}</td>`;
    return `
      <tr class="payres-row" data-emp="${esc(num)}" data-find="${findText(num, r.emp.fields.Title)}" style="cursor:pointer;">
        <td><span style="display:inline-block;width:12px;color:var(--ink-muted);">${open ? "&#9662;" : "&#9656;"}</span>${esc(num)}</td><td>${esc(r.emp.fields.Title||"")}</td>${main}
        ${cmpCells(num)}<td style="font-size:11px;color:var(--status-warning);">${x && warn.length ? "&#9888; " + esc(warn.join(" · ")) : ""}</td>
      </tr>
      ${open && x ? `<tr class="payres-detail" data-for="${esc(num)}"><td colspan="${cmp ? 14 : 12}" style="background:var(--surface-sunken, rgba(0,0,0,.03));">${resultBreakdownHtml(r, cmpBy[String(num).toUpperCase()])}</td></tr>` : ""}`;
  }).join("");
  body.innerHTML = `
    <div class="panel" style="margin-bottom:16px;">
      <h3><span>&#128202;</span>${esc(pg)} &middot; ${esc(periodLabel(period))} <span class="badge" style="margin-left:8px;">Preview</span></h3>
      <div class="panel-sub">Worked out now from the Hours tab, Entries and each Employee's pay details. Nothing is saved yet and nobody is paid from this screen: during the parallel run, compare these figures with aPay. Overtime for ${esc(pg)}: <b>${esc(payGroupOvertime(pg))}</b>${payGroupOvertime(pg) === "Approved only" ? " &mdash; overtime, rest-day and public-holiday hours are only paid once approved on Entries" : " &mdash; every hour at the ordinary rate"}. Click a row for the full breakdown.</div>
      ${extrasMissingHtml(d)}
      <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(130px,1fr));gap:10px;margin-top:12px;">
        ${tile("Employees", t.employees, t.problems ? `<span style="color:var(--status-warning);">${t.problems} not calculated</span>` : "")}
        ${tile("Gross", "K" + fmtK(t.gross))}
        ${tile("Tax", "K" + fmtK(t.tax))}
        ${tile("Super (employee)", "K" + fmtK(t.superEmployee + t.superExtra))}
        ${tile("Super (employer)", "K" + fmtK(t.superEmployer))}
        ${tile("Deductions", "K" + fmtK(t.deductions + t.sacrifice))}
        ${tile("Nett", "K" + fmtK(t.net), t.warnings ? `${t.warnings} with warnings` : "")}
      </div>
    </div>
    ${cmp ? compareSummaryHtml(cmp) : ""}
    <div class="panel">
      <div class="filter-bar" style="margin:0 0 8px 0;padding:0;box-shadow:none;background:none;">
        <button class="print-btn" id="resExpand">${resOpen.has("*") ? "Collapse all" : "Show every breakdown"}</button>
        <button class="print-btn" id="resPrint">Print breakdowns</button>
        <input type="search" id="resSearch" placeholder="Search Employee # or name" value="${esc(resSearch)}" autocomplete="off" style="flex:0 1 240px;">
        <span class="pay-note">Click a row for everything used to work out that Employee's pay: days and hours, each earning, the tax workings, super, deductions and loans, leave and where the nett goes.</span>
      </div>
      <table>
        <thead><tr><th>Employee #</th><th>Name</th><th>Hours</th><th>Rate</th><th>Gross</th><th>Taxable</th><th>Tax</th><th>Super</th><th>Employer super</th><th>Deductions</th><th>Nett</th>${cmp ? "<th>aPay nett</th><th>vs aPay</th>" : ""}<th>Check</th></tr></thead>
        <tbody>${rowsHtml || `<tr><td colspan="${cmp ? 14 : 12}">No active Employees in this Pay Group.</td></tr>`}</tbody>
        <tfoot><tr style="font-weight:700;"><td colspan="2">Total</td><td class="hrs">${res.rows.filter(r => r.paidBy !== "Salary").reduce((s, r) => s + (r.hours || 0), 0).toFixed(2)}</td><td></td><td class="hrs">${fmtK(t.gross)}</td><td class="hrs">${fmtK(res.rows.reduce((s, r) => s + (r.result ? r.result.taxable : 0), 0))}</td><td class="hrs">${fmtK(t.tax)}</td><td class="hrs">${fmtK(t.superEmployee + t.superExtra)}</td><td class="hrs">${fmtK(t.superEmployer)}</td><td class="hrs">${fmtK(t.deductions + t.sacrifice)}</td><td class="hrs">${fmtK(t.net)}</td>${cmp ? `<td class="hrs">${fmtK(cmp.totals.net.apay)}</td><td class="hrs">${fmtK(cmp.totals.net.cg - cmp.totals.net.apay)}</td>` : ""}<td></td></tr></tfoot>
      </table>
    </div>`;
  body.querySelectorAll(".payres-row[data-emp]").forEach(tr => tr.addEventListener("click", () => {
    const num = tr.getAttribute("data-emp");
    if(resOpen.has("*")){ resOpen = new Set(res.rows.map(r => r.emp.fields.EmployeeNumber)); }
    if(resOpen.has(num)) resOpen.delete(num); else resOpen.add(num);
    renderPayrollResultsBody();
  }));
  const resApply = () => {
    body.querySelectorAll(".payres-row[data-emp]").forEach(tr => {
      const ok = listSearchMatches(tr, resSearch);
      tr.style.display = ok ? "" : "none";
      const det = body.querySelector(`.payres-detail[data-for="${CSS.escape(tr.getAttribute("data-emp"))}"]`);
      if(det) det.style.display = ok ? "" : "none";
    });
  };
  document.getElementById("resSearch").addEventListener("input", e => { resSearch = e.target.value; resApply(); });
  resApply();
  document.getElementById("resExpand").addEventListener("click", () => { resOpen = resOpen.has("*") ? new Set() : new Set(["*"]); renderPayrollResultsBody(); });
  document.getElementById("resPrint").addEventListener("click", () => openDocInNewTab(resultsBreakdownDocHtml(period, pg, res, cmpBy)));
}

// Every Employee's breakdown on one printable page, for checking on paper.
function resultsBreakdownDocHtml(period, pg, res, cmpBy){
  const t = res.totals;
  const css = Array.from(document.querySelectorAll("style")).map(s => s.textContent).join("\n");
  const people = res.rows.map(r => {
    const x = r.result, num = r.emp.fields.EmployeeNumber;
    return `<section class="pb"><h2>${esc(num)} &middot; ${esc(r.emp.fields.Title || "")}${x ? ` <span class="sum">Gross K${fmtK(x.gross)} &middot; Tax K${fmtK(x.tax)} &middot; Nett K${fmtK(x.net)}</span>` : ""}</h2>
      ${x ? resultBreakdownHtml(r, cmpBy[String(num).toUpperCase()]) : `<div class="pay-note warn">${esc(r.problems.join(" "))}</div>`}</section>`;
  }).join("");
  return `<!DOCTYPE html><html><head><meta charset="utf-8"><title>${esc(pg)} ${esc(periodLabel(period))} - pay breakdowns</title>
    <style>${css}
      body{background:#fff!important;padding:18px;font-size:12px;} .pb{page-break-inside:avoid;border-top:2px solid #444;margin-top:14px;padding-top:6px;}
      h1{font-size:18px;margin:0;} h2{font-size:14px;margin:4px 0;} .sum{font-weight:400;color:#555;font-size:12px;margin-left:10px;}
      @media print{ .pb{page-break-before:always;} .pb:first-of-type{page-break-before:auto;} }
    </style></head><body>
    <h1>${esc(pg)} &middot; ${esc(periodLabel(period))} &middot; PPE ${esc(fmtDateDMY(period.fields.PPEEnd))} &mdash; pay breakdowns (preview)</h1>
    <div class="pay-note">${res.rows.length} Employees &middot; Gross K${fmtK(t.gross)} &middot; Tax K${fmtK(t.tax)} &middot; Super K${fmtK(t.superEmployee + t.superExtra)} + employer K${fmtK(t.superEmployer)} &middot; Deductions K${fmtK(t.deductions + t.sacrifice)} &middot; Nett K${fmtK(t.net)} &middot; printed ${esc(fmtDateDMY(todayStr()))}</div>
    ${people}</body></html>`;
}

// Parallel run: CG Time's figures beside what aPay paid.
function compareSummaryHtml(cmp){
  const names = { gross: "Gross", tax: "Tax", super: "Super (employee)", superEmployer: "Super (employer)", deductions: "Deductions", net: "Nett" };
  const rows = Object.keys(names).map(k => {
    const t = cmp.totals[k], dif = Math.round((t.cg - t.apay) * 100) / 100;
    return `<tr><td>${names[k]}</td><td class="hrs">${fmtK(t.cg)}</td><td class="hrs">${fmtK(t.apay)}</td><td class="hrs" style="${Math.abs(dif) > 0.5 ? "color:var(--status-warning);font-weight:700;" : ""}">${fmtK(dif)}</td></tr>`;
  }).join("");
  return `
    <div class="panel" style="margin-bottom:16px;">
      <h3><span>&#9878;</span>Compared with aPay <span class="badge" style="margin-left:8px;">${esc(resCompare.fileName)}</span></h3>
      <div class="panel-sub"><b>${cmp.match}</b> Employee${cmp.match === 1 ? "" : "s"} match aPay (within ${Math.round(cmp.tolerance * 100)} toea on every figure)${cmp.differ ? `, <b style="color:var(--status-warning);">${cmp.differ}</b> differ &mdash; hover over &#9888; in the table for which figures` : ""}.
        ${cmp.cgOnly ? ` ${cmp.cgOnly} calculated here aren't in the aPay figures.` : ""}${cmp.apayOnly.length ? ` In aPay but not calculated here: ${esc(cmp.apayOnly.join(", "))}.` : ""}
        Differences of a toea or two are rounding: aPay rounds each day's pay and some half-toea amounts differently.</div>
      <table style="margin-top:8px;max-width:520px;"><thead><tr><th></th><th>CG Time</th><th>aPay</th><th>Difference</th></tr></thead><tbody>${rows}</tbody></table>
    </div>`;
}

// Everything the calculation used for one Employee, laid out so a payroll
// officer can check each figure by hand: the pay details, every day's
// hours, each earning, the tax workings, super, each deduction (loans
// with their balances), leave, where the nett goes and aPay's figures.
const WEEKDAY = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];
const nz = v => Number(v) || 0;
function resultBreakdownHtml(r, cmpRow){
  const x = r.result, pf = (r.pay && r.pay.fields) || {}, ef = r.emp.fields;
  const yes = v => v === false ? "No" : "Yes";
  const sec = (title, inner, wide) => `<div class="pay-bd-sec"${wide ? ' style="grid-column:1 / -1;"' : ""}><div class="pay-bd-h">${title}</div>${inner}</div>`;
  const kv = rows => `<table class="pay-bd-kv"><tbody>${rows.filter(Boolean).map(([k, v]) => `<tr><td>${k}</td><td>${v}</td></tr>`).join("")}</tbody></table>`;
  const rules = r.rules, P = rules.periodsPerYear;

  // 1. Pay details used
  const salaried = r.paidBy === "Salary";
  const perPeriod = salaried ? (rules.salaryPerPeriod === "periods" ? `K${fmtK(nz(pf.AnnualSalary))} ÷ ${P}` : `K${fmtK(nz(pf.AnnualSalary))} ÷ 365 × ${rules.periodDays} days`) : "";
  const restDay = String(pf.RestDay || "Sunday");
  const details = kv([
    ["Paid by", salaried ? "Salary" : "Hours"],
    salaried ? ["Annual salary", `K${fmtK(nz(pf.AnnualSalary))} &nbsp;<span class="pay-note">(this pay: ${perPeriod})</span>`] : ["Hourly rate", `K${fmtK(x.hourlyRate || nz(pf.HourlyRate))}`],
    salaried && x.hourlyRate ? ["Hourly rate (for leave, overtime)", `K${fmtK(x.hourlyRate)} <span class="pay-note">(salary ÷ ${rules.salaryHoursPerYear} h)</span>`] : null,
    ["Employment status", esc(pf.EmploymentStatus || "Permanent")],
    ["Start date", pf.StartDate ? esc(fmtDateDMY(pf.StartDate)) : '<span class="pay-note warn">not set</span>'],
    ["Tax", `Resident: ${yes(pf.Resident)} &middot; Declaration lodged: ${yes(pf.DeclarationLodged)} &middot; Dependants: ${nz(pf.Dependants)}`],
    ["Super", pf.SuperMember === false ? "Not a member" : `${esc(pf.SuperFund || "fund not set")}${pf.SuperMemberNo ? " #" + esc(pf.SuperMemberNo) : ""}${nz(pf.SuperExtraPct) ? ` &middot; extra ${nz(pf.SuperExtraPct)}%` : ""}${nz(pf.SuperExtraFixed) ? ` &middot; extra K${fmtK(nz(pf.SuperExtraFixed))}` : ""}`],
    ["Overtime rule", `${esc(r.overtimePolicy)}${r.overtimePolicy === "Not paid" ? " (every hour at the ordinary rate)" : " (paid only when approved on Entries)"}`],
    ["Rest day", esc(restDay)],
    ["Working days / leave day", `${esc((r.workDays || []).map(d => WEEKDAY[d]).join(", ") || "—")} &middot; ${r.hoursPerDay} h a day of leave${ef.DefaultShift ? ` (shift ${esc(ef.DefaultShift)})` : " (no shift: 8 h)"}`],
    ["Paid to", esc(pf.PayMethod === "Cash" ? "Cash" : "Bank")],
  ]);

  // 2. Hours, day by day
  const restIdx = restDay === "Saturday" ? 6 : 0, hol = new Set(r.holidays || []), ordMax = rules.hours.ordinaryPerDay;
  let tot = { hours: 0, ord: 0, ot: 0, rest: 0, ph: 0 };
  const dayRows = (r.days || []).slice().sort((a, b) => a.date < b.date ? -1 : 1).map(dd => {
    const wd = new Date(dd.date + "T00:00:00Z").getUTCDay();
    let kind = "Ordinary", ord = dd.hours, ot = 0;
    if(r.overtimePolicy !== "Not paid"){
      if(hol.has(dd.date)){ kind = "Public holiday"; ord = 0; tot.ph += dd.hours; }
      else if(wd === restIdx){ kind = "Rest day"; ord = 0; tot.rest += dd.hours; }
      else { ord = Math.min(dd.hours, ordMax); ot = dd.hours - ord; if(ot > 0) kind = `Ordinary + ${ot.toFixed(2)} h overtime`; }
    } else if(hol.has(dd.date)) kind = "Public holiday (paid as ordinary)";
    else if(wd === restIdx) kind = "Rest day (paid as ordinary)";
    tot.hours += dd.hours; tot.ord += ord; tot.ot += ot;
    return `<tr><td>${WEEKDAY[wd]} ${esc(fmtDateDMY(dd.date))}</td><td>${esc(dd.timeIn || "")}</td><td>${esc(dd.timeOut || "")}</td>
      <td class="hrs">${dd.totalHours != null ? Number(dd.totalHours).toFixed(2) : ""}</td><td class="hrs">${dd.breakHours != null ? Math.round(dd.breakHours * 60) + " min" : ""}</td>
      <td class="hrs"><b>${dd.hours.toFixed(2)}</b></td><td style="font-size:11px;">${esc(kind)}${dd.hours > rules.hours.maxPerDay ? ' <span style="color:var(--status-warning);">&#9888; over ' + rules.hours.maxPerDay + ' h</span>' : ""}</td></tr>`;
  }).join("");
  const hoursHtml = salaried && !(r.days || []).length ? `<div class="pay-note">Salaried: paid the salary, not by the hour.${(r.days||[]).length ? "" : " No days recorded."}</div>`
    : (r.days || []).length ? `<table class="pay-bd-t"><thead><tr><th>Day</th><th>In</th><th>Out</th><th>Total</th><th>Break</th><th>To pay</th><th>Counted as</th></tr></thead><tbody>${dayRows}</tbody>
        <tfoot><tr style="font-weight:700;"><td>${(r.days||[]).length} days</td><td></td><td></td><td></td><td></td><td class="hrs">${tot.hours.toFixed(2)}</td><td style="font-size:11px;font-weight:400;">${r.overtimePolicy !== "Not paid" ? `ordinary ${tot.ord.toFixed(2)} &middot; overtime ${tot.ot.toFixed(2)} &middot; rest day ${tot.rest.toFixed(2)} &middot; public holiday ${tot.ph.toFixed(2)}` : "all at the ordinary rate"}</td></tr></tfoot></table>
        ${salaried ? '<div class="pay-note">Salaried: these hours are shown for attendance only; the salary is paid.</div>' : ""}
        ${r.overtime && r.overtime.unpaid > 0 ? `<div class="pay-note warn">&#9888; ${r.overtime.unpaid.toFixed(2)} h of overtime / rest-day / public-holiday hours not approved on Entries, so not paid.</div>` : ""}`
    : `<div class="pay-note warn">No hours recorded in this Pay Period.</div>`;

  // 3. Earnings
  const flag = (b, t) => b === false ? `<span class="pay-note">no</span>` : t;
  const earn = x.lines.map(l => `<tr><td>${esc(l.code)}</td><td>${esc(l.label)}</td><td class="hrs">${l.qty != null ? Number(l.qty).toFixed(2) + " h" : ""}</td><td class="hrs">${l.rate != null ? fmtK(l.rate) : ""}</td>
    <td class="hrs">${fmtK(l.amount)}</td><td style="text-align:center;">${flag(l.taxable, "&#10003;")}</td><td style="text-align:center;">${flag(l.superable, "&#10003;")}</td><td style="text-align:center;">${flag(l.cash, "&#10003;")}</td></tr>`).join("");
  const earnings = `<table class="pay-bd-t"><thead><tr><th>Code</th><th>What</th><th>Qty</th><th>Rate</th><th>Amount</th><th>Taxed</th><th>Super</th><th>Cash</th></tr></thead><tbody>${earn}</tbody>
    <tfoot><tr style="font-weight:700;"><td></td><td>Gross</td><td></td><td></td><td class="hrs">${fmtK(x.gross)}</td><td colspan="3"></td></tr></tfoot></table>
    ${x.lines.some(l => l.cash === false) ? `<div class="pay-note">Not paid in cash (e.g. a housing benefit) is taxed but not added to the nett.</div>` : ""}`;

  // 4. Tax workings
  const w = PAY_ENGINE.taxWorkings(x.taxableNow, { resident: pf.Resident !== false, declaration: pf.DeclarationLodged !== false, dependants: Math.max(0, Math.min(3, Math.round(nz(pf.Dependants)))) }, rules);
  const pct = v => (v * 100).toFixed(v * 100 % 1 ? 1 : 0) + "%";
  const adv = x.advance, was = x.advancePaid;
  const taxRows = (adv.amount || was.amount ? [
    ["Taxable pay in this pay", `K${fmtK(x.taxable)}`],
    adv.amount ? ["Less pay in advance, taxed below", `− K${fmtK(adv.amount)}`] : null,
    was.amount ? ["Plus what was already paid in advance for this fortnight", `K${fmtK(was.amount)}`] : null,
  ] : []).concat([
    ["Taxable pay this fortnight", `K${fmtK(x.taxableNow)}${x.sacrifice ? ` <span class="pay-note">(gross K${fmtK(x.gross)} less K${fmtK(x.sacrifice)} salary sacrifice)</span>` : ""}`],
    w.perPeriod ? null : ["× " + w.periods + " = yearly taxable pay", `K${fmtK(w.annualTaxable)}`],
    w.perPeriod ? null : [`Less the K${fmtK(rules.tax.annualDeduction)} yearly deduction`, w.deduction ? `K${fmtK(w.income)}` : `K${fmtK(w.income)} <span class="pay-note">(no deduction: ${esc(w.scale)})</span>`],
  ]).concat(w.bands.map(b => [`&nbsp;&nbsp;${pct(b.rate)} on K${fmtK(b.from)} – ${b.to == null ? "and over" : "K" + fmtK(b.to)}`, `K${fmtK(b.amount)} × ${pct(b.rate)} = K${fmtK(b.tax)}`]))
    .concat(w.perPeriod ? [] : [["Yearly tax before rebate", `K${fmtK(w.grossTax)}`]])
    .concat(w.perPeriod && w.rebateRule ? [[`Dependant credit (${w.rebateRule.dependants}${w.rebateRule.dependants >= 3 ? "+" : ""}: ${pct(w.rebateRule.pct)} of the yearly tax of K${fmtK(w.grossTax)}, max K${fmtK(w.rebateRule.max)}, ÷ ${w.periods})`, `− K${fmtK(w.rebate / w.periods)}`]] : [])
    .concat(!w.perPeriod && w.rebateRule ? [[`Dependant rebate (${w.rebateRule.dependants}${w.rebateRule.dependants >= 3 ? "+" : ""}: ${pct(w.rebateRule.pct)}, min K${fmtK(w.rebateRule.min)}, max K${fmtK(w.rebateRule.max)})`, `− K${fmtK(w.rebate)}`]] : [])
    .concat(w.perPeriod ? [] : [["Yearly tax", `K${fmtK(w.annualTax)}`]])
    .concat([[w.perPeriod ? "Tax this fortnight" : `÷ ${w.periods} = tax this fortnight`, `<b>K${fmtK(w.periodTax)}</b>${Math.abs(Math.max(0, w.periodTax - was.tax) + adv.tax - x.tax) > 0.005 ? ` <span class="pay-note warn">(charged K${fmtK(x.tax)})</span>` : ""}`]])
    .concat(was.amount ? [["Less the tax taken when it was paid in advance", `− K${fmtK(was.tax)}`]] : [])
    .concat(adv.parts.map(p => [`Paid in advance for ${esc(fmtDateDMY(p.start))} – ${esc(fmtDateDMY(p.end))}`, `K${fmtK(p.amount)}${p.share < 1 ? ` (${pct(p.share)} of the fortnight)` : ""}: tax K${fmtK(p.tax)}`]))
    .concat(adv.amount || was.amount ? [["Tax in this pay", `<b>K${fmtK(x.tax)}</b>`]] : []);
  const taxHtml = kv(taxRows);

  // 5. Super
  const se = rules.super || {};
  const superHtml = pf.SuperMember === false ? `<div class="pay-note">Not a super member: no super taken or paid.</div>` : kv([
    ["Pay that counts for super", `K${fmtK(x.superBase)} <span class="pay-note">(earnings ticked for super above)</span>`],
    ["Employee", `K${fmtK(x.superBase)} × ${pct((se.employeePct != null ? se.employeePct : 6) / 100)} = <b>K${fmtK(x.superEmployee)}</b>`],
    x.superExtra ? ["Extra (voluntary)", `K${fmtK(x.superExtra)}`] : null,
    ["Employer (paid on top)", `K${fmtK(x.superBase)} × ${pct((se.employerPct != null ? se.employerPct : 8.4) / 100)} = <b>K${fmtK(x.superEmployer)}</b>`],
    ["Total to the fund", `K${fmtK(x.superEmployee + x.superExtra + x.superEmployer)}`],
  ]);

  // 6. Deductions
  const codes = payCodesByCode();
  const dedRows = [];
  if(x.sacrifice) dedRows.push(["Salary sacrifice", "before tax", "", x.sacrifice]);
  dedRows.push(["TAX", "Salary &amp; wages tax", "to IRC", x.tax]);
  if(x.superEmployee) dedRows.push(["Super", "Employee super", esc(pf.SuperFund || "fund"), x.superEmployee]);
  if(x.superExtra) dedRows.push(["Super", "Extra super", esc(pf.SuperFund || "fund"), x.superExtra]);
  (x.deductions || []).forEach(dd => {
    const c = codes[dd.code] || {};
    const loan = (r.loanLines || []).find(l => l.code === dd.code && Math.abs(l.amount - dd.amount) < 0.005);
    const item = (r.items || []).find(i => String(i.fields.Code).toUpperCase() === dd.code);
    const how = loan ? `loan: owed K${fmtK(loan.balanceBefore)} → K${fmtK(loan.balanceAfter)}${loan.balanceAfter <= 0 ? " (paid off)" : ""}`
      : dd.kind === "external" ? `paid on to ${esc(c.payeeName || c.description || dd.code)}` : item ? "every pay" : "this pay only";
    dedRows.push([esc(dd.code), esc(c.description || ""), how, dd.amount]);
  });
  const dedTotal = dedRows.reduce((s, d) => s + d[3], 0);
  const dedHtml = `<table class="pay-bd-t"><thead><tr><th>Code</th><th>What</th><th></th><th>Amount</th></tr></thead><tbody>${dedRows.map(d => `<tr><td>${d[0]}</td><td>${d[1]}</td><td style="font-size:11px;">${d[2]}</td><td class="hrs">${fmtK(d[3])}</td></tr>`).join("")}</tbody>
    <tfoot><tr style="font-weight:700;"><td></td><td>Total taken</td><td></td><td class="hrs">${fmtK(dedTotal)}</td></tr></tfoot></table>
    ${kv([["Gross", `K${fmtK(x.gross)}`], ["Less deductions", `− K${fmtK(dedTotal)}`], ["Nett", `<b>K${fmtK(x.net)}</b>`]])}`;

  // 7. This pay's entries and leave
  const entHtml = (r.entries || []).length ? `<table class="pay-bd-t"><thead><tr><th>Type</th><th>Code</th><th>Hours</th><th>Days</th><th>Amount</th><th>Dates</th><th>Note</th></tr></thead><tbody>${r.entries.map(en => { const f = en.fields;
      return `<tr><td>${esc(f.EntryType)}</td><td>${esc(f.Code)}</td><td class="hrs">${f.Hours ? Number(f.Hours).toFixed(2) : ""}</td><td class="hrs">${f.Days ? Number(f.Days).toFixed(2) : ""}</td><td class="hrs">${f.Amount ? fmtK(f.Amount) : ""}</td>
      <td style="font-size:11px;">${f.FromDate ? esc(fmtDateDMY(f.FromDate)) : ""}${f.ToDate && String(f.ToDate).slice(0,10) !== String(f.FromDate).slice(0,10) ? " – " + esc(fmtDateDMY(f.ToDate)) : ""}</td><td style="font-size:11px;">${esc(f.Note || "")}</td></tr>`; }).join("")}</tbody></table>`
    : `<div class="pay-note">No entries this pay.</div>`;
  const lvHtml = (r.leaveBal || []).length ? `<table class="pay-bd-t"><thead><tr><th>Leave</th><th>Opening</th><th>From</th><th>Accrued</th><th>Taken</th><th>Balance at PPE</th></tr></thead><tbody>${r.leaveBal.map(b =>
      `<tr><td>${esc(b.type)}</td><td class="hrs">${b.opening.toFixed(2)}</td><td style="font-size:11px;">${esc(fmtDateDMY(b.from))}</td><td class="hrs">${b.accrued.toFixed(2)}</td><td class="hrs">${b.taken.toFixed(2)}</td><td class="hrs"><b>${b.balance.toFixed(2)}</b> ${esc(b.unit || "")}</td></tr>`).join("")}</tbody></table>
      ${(r.leaveBal || []).some(b => b.casual) ? '<div class="pay-note">Casual: no leave accrues.</div>' : ""}`
    : `<div class="pay-note">No leave balances yet (needs a start date or an opening balance on Employee Pay).</div>`;

  // 8. Where the nett goes
  const disb = PayrollSetup.disbursements(r.pay, x.net);
  const disbHtml = disb.length ? `<table class="pay-bd-t"><tbody>${disb.map(z => z.method === "Cash" ? `<tr><td>Cash</td><td></td><td class="hrs">${fmtK(z.amount)}</td></tr>`
      : `<tr><td>${esc(z.bank || "?")} ${esc(z.branch || "")}</td><td>${esc(z.account || "(no account)")} ${esc(z.name || "")}</td><td class="hrs">${fmtK(z.amount)}</td></tr>`).join("")}</tbody></table>` : `<div class="pay-note">—</div>`;

  // 9. aPay, figure by figure
  let cmpHtml = "";
  if(cmpRow && cmpRow.cg){
    const nm = { gross: "Gross", tax: "Tax", super: "Super (employee)", superEmployer: "Super (employer)", deductions: "Deductions", net: "Nett" };
    cmpHtml = sec("Compared with aPay", `<table class="pay-bd-t"><thead><tr><th></th><th>CG Time</th><th>aPay</th><th>Difference</th></tr></thead><tbody>${Object.keys(nm).filter(k => cmpRow.apay[k] !== "" && cmpRow.apay[k] != null).map(k =>
      `<tr><td>${nm[k]}</td><td class="hrs">${fmtK(cmpRow.cg[k])}</td><td class="hrs">${fmtK(cmpRow.apay[k])}</td><td class="hrs" style="${cmpRow.off.includes(k) ? "color:var(--status-warning);font-weight:700;" : ""}">${fmtK(cmpRow.diff[k])}</td></tr>`).join("")}</tbody></table>
      ${cmpRow.apay.hours !== "" && cmpRow.apay.hours != null && !salaried ? `<div class="pay-note">Hours: CG Time ${r.hours.toFixed(2)}, aPay ${Number(cmpRow.apay.hours).toFixed(2)}</div>` : ""}`);
  }

  // Overtime not approved is shown under Hours, so it isn't repeated here.
  const warns = [...new Set((r.problems || []).concat(x.warnings || [], r.flags || [], r.notes || []))].filter(m => !/not approved/.test(m));
  return `
    <div class="pay-bd">
      ${warns.length ? `<div class="pay-note warn" style="grid-column:1 / -1;">&#9888; ${warns.map(esc).join("<br>&#9888; ")}</div>` : ""}
      ${sec("Pay details used", details)}
      ${sec("Earnings", earnings)}
      ${sec(`Hours, day by day${salaried ? "" : ` (${r.hours.toFixed(2)} h)`}`, hoursHtml, true)}
      ${sec("Tax workings", taxHtml)}
      ${sec("Super", superHtml)}
      ${sec("Deductions and nett", dedHtml)}
      ${sec("Paid to", disbHtml)}
      ${sec("Entries this pay", entHtml)}
      ${sec("Leave", lvHtml)}
      ${cmpHtml}
    </div>`;
}

function downloadResultsCsv(){
  const period = findPeriodByKey(resFilters.periodKey);
  const pg = resFilters.payGroup;
  const res = period && pg ? payrollResultsFor(period, pg) : null;
  if(!res){ cgAlert("Choose a Pay Period and a Pay Group you have access to first."); return; }
  const head = ["Employee#","Name","Paid By","Hours","Gross","Taxable","Tax","Super employee","Extra super","Super employer","Sacrifice","Deductions","Nett","Problems / warnings"];
  const lines = [head.join(",")];
  res.rows.forEach(r => {
    const x = r.result;
    const cells = [r.emp.fields.EmployeeNumber, r.emp.fields.Title, r.paidBy, r.paidBy === "Salary" ? "" : r.hours.toFixed(2)]
      .concat(x ? [x.gross, x.taxable, x.tax, x.superEmployee, x.superExtra, x.superEmployer, x.sacrifice, x.otherDeductions, x.net].map(v => v.toFixed(2)) : ["","","","","","","","",""])
      .concat([(r.problems.length ? r.problems : (x ? x.warnings : []).concat(r.flags)).join("; ")]);
    lines.push(cells.map(csvEscape).join(","));
  });
  const blob = new Blob([lines.join("\r\n")], { type: "text/csv;charset=utf-8;" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = `CG_Time_Pay_Results_${pg}_Pay${period.fields.PayNumber}-${CG.payPeriod.year(period)}_${todayStr()}.csv`;
  document.body.appendChild(a); a.click(); document.body.removeChild(a); URL.revokeObjectURL(a.href);
}

/* =====================================================================
   PAYROLL -> ENTRIES (this pay's overtime approvals, one-offs, leave)
   ===================================================================== */
let entFilters = { periodKey: "", payGroup: "" };

async function renderPayrollEntriesTab(){
  const container = document.getElementById("empTabContent");
  const periods = periodsNewestFirst();
  if((!entFilters.periodKey || !findPeriodByKey(entFilters.periodKey)) && periods.length) entFilters.periodKey = defaultPeriodKey(periods);
  const pgs = activePayGroupCodes();
  if(!entFilters.payGroup || !pgs.includes(entFilters.payGroup)) entFilters.payGroup = pgs[0] || "";
  container.innerHTML = `
    <div class="filter-bar">
      <button class="print-btn" id="entReload">Reload</button>
    </div>
    <div id="entBody"><div class="panel"><div class="pay-note">Loading&hellip;</div></div></div>`;
  document.getElementById("entReload").addEventListener("click", async () => { await loadPayCodes(true); await loadPayGroupPayData(entFilters.payGroup, true); renderPayrollEntriesBody(); });
  await Promise.all([loadPayCodes(), loadPayGroupPayData(entFilters.payGroup)]);
  renderPayrollEntriesBody();
}

function renderPayrollEntriesBody(){
  const body = document.getElementById("entBody");
  if(!body) return;
  const period = findPeriodByKey(entFilters.periodKey);
  const pg = entFilters.payGroup;
  if(!period || !pg){ body.innerHTML = `<div class="panel"><div class="pay-note">Choose a Pay Period and Pay Group.</div></div>`; return; }
  const d = payGroupPayData[pg];
  if(!d || d.state !== "ok"){ body.innerHTML = payGroupAccessHtml(pg, d); return; }
  const pKey = periodKey(period);
  const start = (period.fields.PPEStart||"").slice(0,10), end = (period.fields.PPEEnd||"").slice(0,10);
  const closed = periodIsClosed(period, pg);
  const canEdit = !closed && !d.extrasMissing;
  const emps = employeesInPayGroup(pg);
  const empName = num => { const e = emps.find(x => x.fields.EmployeeNumber === num); return e ? e.fields.Title : num; };
  const policy = payGroupOvertime(pg);
  const holidays = payGroupHolidayDates(pg, start, end);
  const summary = payrollSummaryForPeriod(pKey, pg);
  const dis = canEdit ? "" : " disabled";

  // A. Overtime to approve
  let otHtml;
  if(policy === "Not paid"){
    otHtml = `<div class="pay-note">Overtime for ${esc(pg)} is <b>Not paid</b>: every hour is paid at the ordinary rate, so there is nothing to approve (Setup &rarr; Pay Groups).</div>`;
  } else {
    const rows = summary.rows.map(r => {
      const emp = r.employee, num = emp.fields.EmployeeNumber;
      const pay = byEmpNo(d.pay, num)[0];
      const restDay = pay && pay.fields.RestDay === "Saturday" ? 6 : 0;
      const h = PayrollSetup.hoursFor(r.days, policy, PAY_ENGINE, payRulesFor(period) || LATEST_PAY_RULES, { restDay, holidays });
      if(!(h.pending.OT + h.pending.REST + h.pending.PH > 0)) return "";
      const ent = entriesFor(d, num, pKey).filter(x => x.fields.EntryType === "Overtime");
      const got = code => { const x = ent.find(y => String(y.fields.Code).toUpperCase() === code); return x ? Number(x.fields.Hours) || 0 : 0; };
      const phEnt = ent.find(y => String(y.fields.Code).toUpperCase() === "PH");
      const cell = (code, pend) => pend > 0
        ? `<td class="hrs">${pend.toFixed(2)}</td><td><input type="number" step="0.25" min="0" max="${pend}" class="ot-in" data-code="${code}" value="${got(code) || ""}" placeholder="0" style="width:70px;"${dis}></td>`
        : `<td class="hrs" style="color:var(--ink-muted);">—</td><td></td>`;
      return `<tr data-emp="${esc(num)}">
        <td>${esc(num)}</td><td>${esc(emp.fields.Title||"")}${restDay === 6 ? ' <span style="font-size:11px;color:var(--ink-muted);">(rest day Sat)</span>' : ""}</td>
        ${cell("OT", h.pending.OT)}${cell("REST", h.pending.REST)}${cell("PH", h.pending.PH)}
        <td>${h.pending.PH > 0 ? `<select class="ot-treat"${dis}><option ${!phEnt || phEnt.fields.Treatment !== "TOIL" ? "selected" : ""}>Pay</option><option ${phEnt && phEnt.fields.Treatment === "TOIL" ? "selected" : ""}>TOIL</option></select>` : ""}</td>
        <td><button class="admin-toggle activate ot-all"${dis} title="Fill in every pending hour">All</button> <button class="admin-submit ot-save" style="padding:5px 10px;font-size:11px;"${dis}>Save</button></td>
      </tr>`;
    }).join("");
    otHtml = rows ? `
      <table><thead><tr><th>Employee #</th><th>Name</th><th>Over 8 h</th><th>Approve h</th><th>Rest day</th><th>Approve h</th><th>Public holiday</th><th>Approve h</th><th>PH as</th><th></th></tr></thead><tbody>${rows}</tbody></table>
      <div class="pay-note" style="margin-top:6px;">Over 8 h: paid x1.5. Rest day: x2. Public holiday: <b>Pay</b> = OT100 (usual day plus the hours worked) or <b>TOIL</b> = the hours banked as time off in lieu (usual day still paid). Hours not approved are not paid.</div>`
      : `<div class="pay-note">No overtime, rest-day or public-holiday hours in ${esc(pg)} this period.</div>`;
  }

  // B. One-off allowances and deductions
  const codes = payCodeObjects().filter(c => c.active && c.code !== PayrollSetup.MATERNITY.code && (c.type === "Allowance" || c.type === "Deduction" || c.code === "SAL"));
  const oneOffs = (d.entries || []).filter(x => String(x.fields.PayPeriodKey) === String(pKey) && (x.fields.EntryType === "Allowance" || x.fields.EntryType === "Deduction"));
  const byCode = payCodesByCode();
  const oneOffRows = oneOffs.map(x => `<tr><td>${esc(x.fields.Title)}</td><td>${esc(empName(x.fields.Title))}</td><td><b>${esc(x.fields.Code)}</b> ${esc((byCode[String(x.fields.Code).toUpperCase()]||{}).description || "")}</td><td>${esc(x.fields.EntryType)}</td><td class="hrs">${x.fields.Amount ? fmtK(x.fields.Amount) : x.fields.Hours ? `${Number(x.fields.Hours).toFixed(2)} h` : "0.00"}</td><td>${esc(x.fields.Note||"")}${x.fields.FromDate && String(x.fields.Code).toUpperCase() === "SAL" ? ` (for ${esc(fmtDateDMY(x.fields.FromDate))}${x.fields.ToDate && String(x.fields.ToDate).slice(0,10) !== String(x.fields.FromDate).slice(0,10) ? " – " + esc(fmtDateDMY(x.fields.ToDate)) : ""})` : ""}</td><td><button class="admin-toggle deactivate ent-del" data-id="${esc(x.id)}"${dis}>Remove</button></td></tr>`).join("");
  const empOptions = emps.map(e => `<option value="${esc(e.fields.EmployeeNumber)}">${esc(e.fields.EmployeeNumber)} — ${esc(e.fields.Title||"")}</option>`).join("");

  // C. Leave taken
  const leaveEnt = (d.entries || []).filter(x => String(x.fields.PayPeriodKey) === String(pKey) && x.fields.EntryType === "Leave");
  const leaveLabel = { REC: "Recreation leave", SLFP: "Sick leave", LSL: "Long service leave", TOIL: "Time off in lieu", MATL: "Maternity leave", LWOP: "Leave without pay" };
  const leaveRows = leaveEnt.map(x => `<tr><td>${esc(x.fields.Title)}</td><td>${esc(empName(x.fields.Title))}</td><td><b>${esc(x.fields.Code)}</b> ${esc(leaveLabel[x.fields.Code]||"")}</td><td>${esc(fmtDateDMY(x.fields.FromDate))}</td><td>${esc(fmtDateDMY(x.fields.ToDate))}</td><td class="hrs">${Number(x.fields.Days||0).toFixed(2)}</td><td>${esc(x.fields.Note||"")}</td><td><button class="admin-toggle deactivate ent-del" data-id="${esc(x.id)}"${dis}>Remove</button></td></tr>`).join("");

  body.innerHTML = `
    ${extrasMissingHtml(d)}
    ${closed ? `<div class="pay-note" style="margin-bottom:12px;">&#128274; ${esc(pg)}'s ${esc(periodLabel(period))} is closed, so its entries can't be changed. Corrections go in the next pay.</div>` : ""}
    <div class="panel" style="margin-bottom:16px;">
      <h3><span>&#9200;</span>Overtime to approve &middot; ${esc(pg)} &middot; ${esc(periodLabel(period))}</h3>
      <div class="panel-sub">From the Hours tab. Only approved hours are paid as overtime.</div>
      <div style="margin-top:8px;">${otHtml}</div>
      <div id="entOtMsg" style="font-size:11.5px;margin-top:8px;min-height:14px;"></div>
    </div>
    <div class="panel" style="margin-bottom:16px;">
      <h3><span>&#10133;</span>One-off allowances and deductions</h3>
      <div class="panel-sub">For this pay only. Regular amounts go on Employee Pay instead. For pay in advance, use SAL with the first and last day it covers, and include the public holidays between them in the hours: the next pay won't pay those again.</div>
      <table style="margin-top:8px;"><thead><tr><th>Employee #</th><th>Name</th><th>Code</th><th>Type</th><th>K</th><th>Note</th><th></th></tr></thead><tbody>${oneOffRows || '<tr><td colspan="7">None.</td></tr>'}</tbody></table>
      <div class="ent-add">
        <div class="ent-add-h">Add an allowance or deduction</div>
        <div class="ent-add-row">
        ${epField("Employee", `<select id="entOneEmp">${empOptions}</select>`)}
        ${epField("Code", `<select id="entOneCode">${codes.map(c => `<option value="${esc(c.code)}">${esc(c.code)} — ${esc(c.type === "Salary" ? "Hours from another pay" : c.description)}</option>`).join("")}</select>`)}
        ${epField("Amount (K)", epInput("entOneAmt", "", "number", 'step="0.01" min="0"'))}
        ${epField("First day", epInput("entOneDay", "", "date"))}
        ${epField("Last day", epInput("entOneLast", "", "date"))}
        ${epField("Note", epInput("entOneNote", ""))}
        <button class="admin-submit" id="entOneAdd"${dis}>+ Add</button>
        </div>
        <div class="pay-note" id="entOneHint" hidden>Hours from an earlier pay, or paid in advance. Enter the hours and the days they are for. Leave Last day blank if it is only one day.</div>
      </div>
      <div id="entOneMsg" style="font-size:11.5px;margin-top:8px;min-height:14px;"></div>
    </div>
    <div class="panel">
      <h3><span>&#127796;</span>Leave taken</h3>
      <div class="panel-sub">Paid in this pay. Days are working days (the Employee's Shift work days, leaving out public holidays) and are worked out from the dates; change them for a half day. Leave can run past the end of the period, e.g. leave paid in advance. <b>Maternity leave</b> is ${PayrollSetup.MATERNITY.days} paid working days, Monday to Friday. To pay it fortnightly, enter each pay's days in that pay. To pay it in advance, enter all the days in one pay.</div>
      <table style="margin-top:8px;"><thead><tr><th>Employee #</th><th>Name</th><th>Leave</th><th>From</th><th>To</th><th>Days</th><th>Note</th><th></th></tr></thead><tbody>${leaveRows || '<tr><td colspan="8">None.</td></tr>'}</tbody></table>
      <div class="ent-add">
        <div class="ent-add-h">Add leave</div>
        <div class="ent-add-row">
        ${epField("Employee", `<select id="entLvEmp">${empOptions}</select>`)}
        ${epField("Leave", `<select id="entLvCode">${PayrollSetup.LEAVE_TAKEN_CODES.map(c => `<option value="${c}">${c} — ${esc(leaveLabel[c])}</option>`).join("")}</select>`)}
        ${epField("From", epInput("entLvFrom", "", "date"))}
        ${epField("To", epInput("entLvTo", "", "date"))}
        ${epField("Days", epInput("entLvDays", "", "number", 'step="0.5" min="0"'))}
        ${epField("Note", epInput("entLvNote", ""))}
        <button class="admin-submit" id="entLvAdd"${dis}>+ Add leave</button>
        </div>
        <div id="entLvBal" class="pay-note"></div>
      </div>
      <div id="entLvMsg" style="font-size:11.5px;margin-top:8px;min-height:14px;"></div>
    </div>`;
  wirePayrollEntries(pg, period, d, holidays);
}

function wirePayrollEntries(pg, period, d, holidays){
  const L = PayrollSetup.listsFor(pg);
  const pKey = periodKey(period);
  const start = (period.fields.PPEStart||"").slice(0,10), end = (period.fields.PPEEnd||"").slice(0,10);
  const reload = async () => { await loadPayGroupPayData(pg, true); renderPayrollEntriesBody(); };
  const base = num => ({ Title: num, PayPeriodKey: String(pKey), EnteredBy: currentUserLabel() });

  document.querySelectorAll("#entBody tr[data-emp] .ot-all").forEach(btn => btn.addEventListener("click", () => {
    btn.closest("tr").querySelectorAll(".ot-in").forEach(inp => { inp.value = inp.getAttribute("max"); });
  }));
  document.querySelectorAll("#entBody tr[data-emp] .ot-save").forEach(btn => btn.addEventListener("click", async () => {
    const tr = btn.closest("tr"), num = tr.getAttribute("data-emp");
    const msg = document.getElementById("entOtMsg");
    const existing = entriesFor(d, num, pKey).filter(x => x.fields.EntryType === "Overtime");
    const treat = tr.querySelector(".ot-treat");
    try{
      for(const inp of tr.querySelectorAll(".ot-in")){
        const code = inp.getAttribute("data-code");
        const hrs = Math.min(Number(inp.value) || 0, Number(inp.getAttribute("max")) || 0);
        const ex = existing.find(x => String(x.fields.Code).toUpperCase() === code);
        const fields = Object.assign(base(num), { EntryType: "Overtime", Code: code, Hours: hrs, FromDate: start, ToDate: end,
          Treatment: code === "PH" && treat ? treat.value : "Pay" });
        if(ex && hrs > 0) await graphUpdateItem(L.entries, ex.id, fields);
        else if(ex) await graphDeleteItem(L.entries, ex.id);
        else if(hrs > 0) await graphCreateItem(L.entries, fields);
      }
      await reload();
      reportRowMsg(document.getElementById("entOtMsg"), `Overtime for ${num} saved.`, false);
    }catch(err){ reportRowMsg(msg, `Couldn't save — ${err.message}`, true); }
  }));

  // SAL is entered as hours for given days; every other code is an amount in Kina.
  const oneCode = document.getElementById("entOneCode");
  const showOneFields = () => {
    const c = payCodesByCode()[oneCode.value], sal = !!c && c.type === "Salary";
    document.getElementById("entOneAmt").closest(".filter-field").querySelector("label").textContent = sal ? "Hours" : "Amount (K)";
    ["entOneDay", "entOneLast"].forEach(id => { document.getElementById(id).closest(".filter-field").hidden = !sal; });
    document.getElementById("entOneHint").hidden = !sal;
  };
  if(oneCode){
    // An amount typed as Kina must not carry over as hours, or the other way round.
    let was = oneCode.value;
    const isSal = v => (payCodesByCode()[v] || {}).type === "Salary";
    oneCode.addEventListener("change", () => {
      if(isSal(was) !== isSal(oneCode.value)) document.getElementById("entOneAmt").value = "";
      was = oneCode.value; showOneFields();
    });
    showOneFields();
  }
  const oneAdd = document.getElementById("entOneAdd");
  if(oneAdd) oneAdd.addEventListener("click", async () => {
    const msg = document.getElementById("entOneMsg");
    const num = document.getElementById("entOneEmp").value, code = document.getElementById("entOneCode").value;
    const amt = Number(document.getElementById("entOneAmt").value);
    const c = payCodesByCode()[code];
    if(!num || !c){ reportRowMsg(msg, "Choose an Employee and a pay code.", true); return; }
    if(!(amt > 0)){ reportRowMsg(msg, c.type === "Salary" ? "Enter the hours." : "Enter the amount.", true); return; }
    const dayWorked = document.getElementById("entOneDay").value;
    const lastDay = document.getElementById("entOneLast").value || dayWorked;
    if(c.type === "Salary" && !dayWorked){ reportRowMsg(msg, "Enter the first day the hours are for.", true); return; }
    if(c.type === "Salary" && lastDay < dayWorked){ reportRowMsg(msg, "The last day is before the first day.", true); return; }
    try{
      await graphCreateItem(L.entries, Object.assign(base(num), c.type === "Salary"
        ? { EntryType: "Allowance", Code: code, Hours: amt, FromDate: dayWorked, ToDate: lastDay, Note: document.getElementById("entOneNote").value.trim() }
        : { EntryType: c.type === "Allowance" ? "Allowance" : "Deduction", Code: code, Amount: amt,
        FromDate: start, ToDate: end, Note: document.getElementById("entOneNote").value.trim() }));
      await reload();
    }catch(err){ reportRowMsg(msg, `Couldn't add — ${err.message}`, true); }
  });

  // Leave: work out working days from the dates; show the balance.
  const lvEmp = document.getElementById("entLvEmp"), lvCode = document.getElementById("entLvCode");
  const lvFrom = document.getElementById("entLvFrom"), lvTo = document.getElementById("entLvTo"), lvDays = document.getElementById("entLvDays");
  const empOf = num => allEmployees.find(e => e.fields.EmployeeNumber === num);
  const daysInDates = emp => PayrollSetup.workingDays(lvFrom.value, lvTo.value, lvCode.value === "MATL" ? PayrollSetup.MATERNITY.workDays : employeeWorkDays(emp),
    payGroupHolidayDates(pg, lvFrom.value, lvTo.value));
  // Days typed by hand, such as a half day, are kept until something else changes.
  const recalc = typed => {
    const emp = empOf(lvEmp.value);
    if(!typed && emp && lvFrom.value && lvTo.value) lvDays.value = daysInDates(emp);
    const code = lvCode.value, bal = document.getElementById("entLvBal");
    if(!emp || code === "LWOP"){ bal.textContent = ""; return; }
    if(code === "MATL"){
      const from = lvFrom.value || start, m = PayrollSetup.maternityLeave(byEmpNo(d.entries, emp.fields.EmployeeNumber), from), days = PayrollSetup.MATERNITY.days;
      const last = lvFrom.value && m.left > 0 ? PayrollSetup.maternityEnd(from, m.left, payGroupHolidayDates(pg, from)) : "";
      const parts = [`Maternity leave: <b>${m.used} of ${days} days used, ${m.left} left</b>.`];
      if(last) parts.push(`From ${esc(fmtDateDMY(from))}, the last paid day is ${esc(fmtDateDMY(last))}.`);
      if(m.oneOffs.length) parts.push(`<span style="color:var(--status-warning);">&#9888; ${m.oneOffs.length} MATL one-off allowance${m.oneOffs.length === 1 ? "" : "s"} near these dates, not counted in the days used. Take those days off what is left.</span>`);
      if(lvTo.value > end) parts.push(PayrollApproval.paidBy(emp.fields) === "Salary"
        ? "Paid by salary, so the salary carries on each pay and nothing is paid in advance."
        : `Days after ${esc(fmtDateDMY(end))} are paid in advance, in this pay.`);
      bal.innerHTML = parts.join(" ");
      return;
    }
    const pay = byEmpNo(d.pay, emp.fields.EmployeeNumber)[0];
    const op = byEmpNo(d.leave, emp.fields.EmployeeNumber).find(x => x.fields.LeaveType === code) || null;
    const b = PayrollSetup.leaveBalance(code, pay, op, byEmpNo(d.entries, emp.fields.EmployeeNumber), end, employeeHoursPerDay(emp));
    if(!b || !b.known){ bal.textContent = `${code} balance unknown: set a start date or opening balance on Employee Pay.`; return; }
    const unit = code === "TOIL" ? "h" : "days";
    const want = Number(lvDays.value) || 0;
    const wantIn = code === "TOIL" ? want * employeeHoursPerDay(emp) : want;
    bal.innerHTML = `${esc(code)} balance at ${esc(fmtDateDMY(end))}: <b>${b.balance.toFixed(2)} ${unit}</b>${wantIn > b.balance + 0.001 ? ' <span style="color:var(--status-warning);">&#9888; more than the balance</span>' : ""}`;
  };
  [lvEmp, lvCode, lvFrom, lvTo, lvDays].forEach(el => el && el.addEventListener("change", () => recalc(el === lvDays)));
  recalc();
  const lvAdd = document.getElementById("entLvAdd");
  if(lvAdd) lvAdd.addEventListener("click", async () => {
    const msg = document.getElementById("entLvMsg");
    const days = Number(lvDays.value);
    if(!lvEmp.value || !lvFrom.value || !lvTo.value){ reportRowMsg(msg, "Choose the Employee and the dates.", true); return; }
    if(lvTo.value < lvFrom.value){ reportRowMsg(msg, "The To date is before the From date.", true); return; }
    const most = daysInDates(empOf(lvEmp.value));
    if(!(most > 0)){ reportRowMsg(msg, "There are no working days in those dates. Check the dates.", true); return; }
    if(!(days > 0)){ reportRowMsg(msg, "Enter the days.", true); return; }
    if(days > most){ reportRowMsg(msg, `Those dates have only ${most} working day${most === 1 ? "" : "s"}. Correct the dates or the days.`, true); return; }
    if(lvCode.value === "MATL"){
      const m = PayrollSetup.maternityLeave(byEmpNo(d.entries, lvEmp.value), lvFrom.value);
      const same = m.spans.find(s => s.from <= lvTo.value && lvFrom.value <= s.to);
      if(same){ reportRowMsg(msg, `Maternity leave is already entered for ${fmtDateDMY(same.from)} – ${fmtDateDMY(same.to)}.`, true); return; }
      if(days > m.left){ reportRowMsg(msg, `Only ${m.left} of the ${PayrollSetup.MATERNITY.days} paid days are left. Enter the rest as REC or LWOP.`, true); return; }
    }
    try{
      await graphCreateItem(L.entries, Object.assign(base(lvEmp.value), { EntryType: "Leave", Code: lvCode.value, Days: days,
        FromDate: lvFrom.value, ToDate: lvTo.value, Note: document.getElementById("entLvNote").value.trim() }));
      await reload();
    }catch(err){ reportRowMsg(msg, `Couldn't add — ${err.message}`, true); }
  });

  document.querySelectorAll("#entBody .ent-del[data-id]").forEach(btn => btn.addEventListener("click", async () => {
    if(!(await cgConfirm("Remove this entry from the pay?"))) return;
    try{ await graphDeleteItem(L.entries, btn.getAttribute("data-id")); await reload(); }
    catch(err){ cgAlert(`Couldn't remove it — ${err.message}`); }
  }));
}

/* =====================================================================
   PAYROLL -> BANK FILE (Westpac QuickPay .txt, lodgement form, cash list)
   ===================================================================== */
let bfFilters = { periodKey: "", payGroup: "" };
const BF_SETTINGS = [
  { key: "BankUserName", label: "Westpac user name", hint: "e.g. Driftwood EFPAY" },
  { key: "BankUserId", label: "Westpac user ID", hint: "e.g. 000500" },
  { key: "BankDescription", label: "File description", hint: "up to 12 letters, e.g. DRIFTWOOD" },
  { key: "DebitBranch", label: "Pay from: branch code", hint: "e.g. 038-008" },
  { key: "DebitAccount", label: "Pay from: account number", hint: "" },
  { key: "DebitAccountName", label: "Pay from: account name", hint: "e.g. Driftwood Ltd" },
  { key: "RemitterName", label: "Remitter (shown to staff)", hint: "e.g. DRIFTWOOD LTD" },
];

async function renderPayrollBankFileTab(){
  const container = document.getElementById("empTabContent");
  const periods = periodsNewestFirst();
  if((!bfFilters.periodKey || !findPeriodByKey(bfFilters.periodKey)) && periods.length) bfFilters.periodKey = defaultPeriodKey(periods);
  const pgs = activePayGroupCodes();
  if(!bfFilters.payGroup || !pgs.includes(bfFilters.payGroup)) bfFilters.payGroup = pgs[0] || "";
  container.innerHTML = `
    <div class="filter-bar">
      <button class="print-btn" id="bfReload">Recalculate</button>
    </div>
    <div id="bfBody"><div class="panel"><div class="pay-note">Calculating&hellip;</div></div></div>`;
  document.getElementById("bfReload").addEventListener("click", async () => { await loadPayCodes(true); await loadPayGroupPayData(bfFilters.payGroup, true); renderPayrollBankFileBody(); });
  await Promise.all([loadPayCodes(), loadPayGroupPayData(bfFilters.payGroup)]);
  renderPayrollBankFileBody();
}

// Everything that goes to the bank (and the cash list) for a Pay Group.
function bankFileFor(period, pg){
  const res = payrollResultsFor(period, pg);
  if(!res) return null;
  const g = payGroupItem(pg), gf = (g && g.fields) || {};
  const ppeEnd = (period.fields.PPEEnd||"").slice(0,10);
  const settings = { userName: gf.BankUserName, userId: gf.BankUserId, description: gf.BankDescription || pg,
    debitBranch: gf.DebitBranch, debitAccount: gf.DebitAccount, debitName: gf.DebitAccountName || gf.Label || pg,
    remitter: gf.RemitterName || gf.DebitAccountName || gf.Label || pg, processDate: (period.fields.PayDate||"").slice(0,10), ppeEnd };
  const credits = [], cash = [], left = [];
  const payees = {};
  const codes = payCodesByCode();
  res.rows.forEach(r => {
    const num = r.emp.fields.EmployeeNumber, name = r.emp.fields.Title || num;
    if(!r.result){ left.push({ num, name, why: r.problems.join(" ") }); return; }
    if(r.result.net < 0){ left.push({ num, name, why: "Nett pay is below zero." }); return; }
    PayrollSetup.disbursements(r.pay, r.result.net).forEach(dd => {
      if(dd.method === "Cash"){ if(dd.amount > 0) cash.push({ num, name, amount: dd.amount }); return; }
      if(dd.amount > 0) credits.push({ branch: dd.branch, account: dd.account, name: dd.name || name, amount: dd.amount,
        reference: BankFile.employeeReference(num, ppeEnd), num });
    });
    (r.result.deductions || []).filter(x => x.kind === "external").forEach(x => { payees[x.code] = (payees[x.code] || 0) + x.amount; });
  });
  Object.keys(payees).sort().forEach(code => {
    const c = codes[code] || {};
    credits.push({ branch: c.payeeBranch, account: c.payeeAccount, name: c.payeeName || c.description || code,
      amount: Math.round(payees[code] * 100) / 100, reference: c.payeeReference || `${code}-${pg}STAFF`, payee: true, code });
  });
  const out = BankFile.build(settings, credits);
  const cashTotal = Math.round(cash.reduce((t, x) => t + x.amount, 0) * 100) / 100;
  return { res, settings, credits, cash, cashTotal, left, out, ppeEnd };
}

function renderPayrollBankFileBody(){
  const body = document.getElementById("bfBody");
  if(!body) return;
  const period = findPeriodByKey(bfFilters.periodKey);
  const pg = bfFilters.payGroup;
  if(!period || !pg){ body.innerHTML = `<div class="panel"><div class="pay-note">Choose a Pay Period and Pay Group.</div></div>`; return; }
  const d = payGroupPayData[pg];
  if(!d || d.state !== "ok"){ body.innerHTML = payGroupAccessHtml(pg, d); return; }
  if(!payCodesItems){ body.innerHTML = `<div class="panel"><div class="pay-note warn">&#9888; Pay codes couldn't be loaded. Run setup/Setup-Payroll.ps1 first.</div></div>`; return; }
  const bf = bankFileFor(period, pg);
  const g = payGroupItem(pg), gf = (g && g.fields) || {};
  let status = "";
  try{ status = payrollGroupState(period, pg).status; }catch(e){}
  const approved = status === "Approved" || status === "Closed";
  const problems = bf.out.problems.concat(bf.left.map(x => `${x.num} ${x.name} is not in the file: ${x.why}`));
  const fileRows = bf.out.lines.filter(l => l[0] === "1").map(l => `<tr${l.slice(24,26) === "13" ? ' style="font-weight:700;"' : ""}>
      <td>${esc(l.slice(1,8))}</td><td>${esc(l.slice(8,23).replace(/^0+/, ""))}</td><td>${esc(l.slice(36,68).trim())}</td><td>${esc(l.slice(68,86).trim())}</td>
      <td>${l.slice(24,26) === "13" ? "Debit (total)" : "Credit"}</td><td class="hrs">${fmtK(Number(l.slice(26,36)) / 100)}</td></tr>`).join("");
  const empBank = bf.credits.filter(c => !c.payee).reduce((t, c) => t + c.amount, 0);
  const payeeBank = bf.credits.filter(c => c.payee).reduce((t, c) => t + c.amount, 0);
  const settingsHtml = BF_SETTINGS.map(s => epField(s.label, `<input type="text" class="bf-set" data-key="${s.key}" value="${esc(gf[s.key] || "")}" placeholder="${esc(s.hint)}">`)).join("");
  body.innerHTML = `
    ${extrasMissingHtml(d)}
    <div class="panel" style="margin-bottom:16px;">
      <h3><span>&#127974;</span>${esc(pg)} &middot; ${esc(periodLabel(period))} &middot; Westpac QuickPay ${approved ? '<span class="badge pay-approved" style="margin-left:8px;">Hours approved</span>' : '<span class="badge pay-pending" style="margin-left:8px;">Draft</span>'}</h3>
      <div class="panel-sub">The bank file for everyone paid by bank, plus the payees of External deductions (TISA, Nambawan S&amp;L and so on), and one line taking the total out of ${esc(pg)}'s account. It is the same layout aPay makes. Download the .txt, then encrypt it with the Westpac PGP software and send it as now. ${approved ? "" : "Until the Pay Group's hours are approved the file is named DRAFT_&hellip; &mdash; don't send a draft."}</div>
      <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:10px;margin-top:12px;">
        <div class="ts-stat"><div class="pay-note">To staff accounts</div><div style="font-size:19px;font-weight:700;">K${fmtK(empBank)}</div></div>
        <div class="ts-stat"><div class="pay-note">To payees</div><div style="font-size:19px;font-weight:700;">K${fmtK(payeeBank)}</div></div>
        <div class="ts-stat"><div class="pay-note">Bank file total (${bf.out.count - 1} payments)</div><div style="font-size:19px;font-weight:700;">K${fmtK(bf.out.totalCredits)}</div></div>
        <div class="ts-stat"><div class="pay-note">Cash (${bf.cash.length})</div><div style="font-size:19px;font-weight:700;">K${fmtK(bf.cashTotal)}</div></div>
      </div>
      ${problems.length ? `<div class="pay-note warn" style="margin-top:12px;">&#9888; Fix these before downloading:<br>${problems.map(esc).join("<br>")}</div>` : ""}
      <div class="pay-actions" style="margin-top:12px;">
        <button class="admin-submit" id="bfDownload"${problems.length ? " disabled" : ""}>Download ${esc(BankFile.fileName(pg, bf.ppeEnd, !approved))}</button>
        <button class="print-btn" id="bfLodge"${problems.length ? " disabled" : ""}>Print lodgement form</button>
        <button class="print-btn" id="bfCash"${bf.cash.length ? "" : " disabled"}>Print cash list</button>
      </div>
    </div>
    <div class="panel" style="margin-bottom:16px;">
      <h3><span>&#128203;</span>What's in the file</h3>
      <table style="margin-top:8px;"><thead><tr><th>Branch</th><th>Account</th><th>Name</th><th>Reference</th><th></th><th>K</th></tr></thead><tbody>${fileRows || '<tr><td colspan="6">Nothing to pay by bank.</td></tr>'}</tbody></table>
    </div>
    <div class="panel">
      <h3><span>&#9881;</span>${esc(pg)}'s Westpac details</h3>
      <div class="panel-sub">From Westpac (the same as on aPay's file). Saved on the Pay Group; changes save when you click Save.</div>
      <div class="admin-form" style="margin-top:10px;">${settingsHtml}</div>
      <div class="pay-actions"><button class="admin-submit" id="bfSaveSettings">Save</button></div>
      <div id="bfMsg" style="font-size:11.5px;margin-top:8px;min-height:14px;"></div>
    </div>`;

  document.getElementById("bfSaveSettings").addEventListener("click", async () => {
    const fields = {};
    document.querySelectorAll(".bf-set[data-key]").forEach(i => { fields[i.getAttribute("data-key")] = i.value.trim(); });
    fields.DebitBranch = BankFile.branch(fields.DebitBranch);
    try{
      await graphUpdateItem("CG_PayGroups", g.id, fields);
      allPayGroups = await fetchAllListItems("CG_PayGroups");
      renderPayrollBankFileBody();
      reportRowMsg(document.getElementById("bfMsg"), "Saved.", false);
    }catch(err){
      reportRowMsg(document.getElementById("bfMsg"), /is not recognized/i.test(err.message || "") ? "Couldn't save — run setup/Setup-Payroll.ps1 again (it adds the Westpac columns to CG_PayGroups)." : `Couldn't save — ${err.message}`, true);
    }
  });
  const dl = document.getElementById("bfDownload");
  if(dl) dl.addEventListener("click", () => {
    // Latin-1 bytes exactly as built (CRLF lines), no BOM.
    const bytes = Uint8Array.from(bf.out.text, ch => ch.charCodeAt(0) & 0xff);
    const a = document.createElement("a");
    a.href = URL.createObjectURL(new Blob([bytes], { type: "text/plain" }));
    a.download = BankFile.fileName(pg, bf.ppeEnd, !approved);
    document.body.appendChild(a); a.click(); document.body.removeChild(a); URL.revokeObjectURL(a.href);
  });
  const lodge = document.getElementById("bfLodge");
  if(lodge) lodge.addEventListener("click", () => openDocInNewTab(lodgementFormHtml(pg, period, bf, approved)));
  const cashBtn = document.getElementById("bfCash");
  if(cashBtn) cashBtn.addEventListener("click", () => openDocInNewTab(cashListHtml(pg, period, bf)));
}

const PRINT_CSS = `body{font-family:Segoe UI,Arial,sans-serif;color:#222;margin:28px;font-size:13px}h1{font-size:20px;margin:0 0 4px}
  .sub{color:#666;margin-bottom:18px}table{border-collapse:collapse;width:100%;margin-top:10px}td,th{border:1px solid #bbb;padding:6px 8px;text-align:left}
  th{background:#f2f2f2}.r{text-align:right}.sig{display:flex;gap:40px;margin-top:48px}.sig div{flex:1;border-top:1px solid #333;padding-top:6px}
  .draft{color:#b00;font-weight:700}@media print{button{display:none}}`;

function lodgementFormHtml(pg, period, bf, approved){
  const s = bf.settings;
  const row = (a, b) => `<tr><th style="width:40%">${a}</th><td>${b}</td></tr>`;
  return `<!DOCTYPE html><html><head><meta charset="utf-8"><title>QuickPay lodgement ${esc(pg)}</title><style>${PRINT_CSS}</style></head><body>
    <h1>Westpac QuickPay &mdash; Payroll lodgement</h1>
    <div class="sub">${esc(pg)} &middot; ${esc(periodLabel(period))}${approved ? "" : ' &middot; <span class="draft">DRAFT &mdash; hours not approved</span>'}</div>
    <table>
      ${row("Customer", esc(s.userName || ""))}
      ${row("User ID", esc(s.userId || ""))}
      ${row("Debit account", `${esc(BankFile.branch(s.debitBranch))} ${esc(s.debitAccount || "")} &middot; ${esc(s.debitName || "")}`)}
      ${row("File", esc(BankFile.fileName(pg, bf.ppeEnd, !approved)) + " (encrypted with Westpac PGP before sending)")}
      ${row("Processing date", esc(fmtDateDMY(s.processDate)))}
      ${row("Number of payments", String(bf.out.count - 1))}
      ${row("Total value", "K" + fmtK(bf.out.totalCredits))}
      ${row("Prepared by", esc(currentUserLabel()) + " on " + esc(fmtDateDMY(todayStr())))}
    </table>
    <div class="sig"><div>Authorised signatory</div><div>Authorised signatory</div></div>
    <p><button onclick="window.print()">Print</button></p></body></html>`;
}

function cashListHtml(pg, period, bf){
  const denoms = BankFile.DENOMINATIONS.filter(x => x.label !== "K100");
  const totals = {};
  const rows = bf.cash.map(c => {
    const b = BankFile.cashBreakdown(c.amount);
    denoms.forEach(dn => { totals[dn.label] = (totals[dn.label] || 0) + (b[dn.label] || 0); });
    return `<tr><td>${esc(c.num)}</td><td>${esc(c.name)}</td><td class="r">${fmtK(c.amount)}</td>${denoms.map(dn => `<td class="r">${b[dn.label] || ""}</td>`).join("")}<td style="width:90px"></td></tr>`;
  }).join("");
  return `<!DOCTYPE html><html><head><meta charset="utf-8"><title>Cash pay ${esc(pg)}</title><style>${PRINT_CSS}</style></head><body>
    <h1>Cash pay &mdash; ${esc(pg)}</h1>
    <div class="sub">${esc(periodLabel(period))} &middot; ${bf.cash.length} employee${bf.cash.length === 1 ? "" : "s"} &middot; K${fmtK(bf.cashTotal)}</div>
    <table><thead><tr><th>Employee #</th><th>Name</th><th class="r">K</th>${denoms.map(dn => `<th class="r">${dn.label}</th>`).join("")}<th>Signature</th></tr></thead>
      <tbody>${rows}</tbody>
      <tfoot><tr><th colspan="2">Total</th><th class="r">${fmtK(bf.cashTotal)}</th>${denoms.map(dn => `<th class="r">${totals[dn.label] || ""}</th>`).join("")}<th></th></tr></tfoot></table>
    <p><button onclick="window.print()">Print</button></p></body></html>`;
}

/* =====================================================================
   PAYROLL -> DISBURSEMENTS
   Where the pay run's money goes, for checking before anything is paid
   and for the records: nett by bank and account, cash (with the notes
   and coins to draw), tax to IRC, super to each fund, deductions paid on
   to outside bodies, deductions kept, and a check that it all adds up.
   The sums are in disbursements.js.
   ===================================================================== */
async function renderPayrollDisbursementsTab(){
  const container = document.getElementById("empTabContent");
  container.innerHTML = `
    <div class="filter-bar">
      <button class="print-btn" id="dsReload">Recalculate</button>
      <button class="print-btn" id="dsPrint">Print</button>
      <button class="print-btn" id="dsCsv">Download (Excel CSV)</button>
      <label class="pay-note" style="display:flex;align-items:center;gap:6px;"><input type="checkbox" id="dsK100" ${dsUseK100 ? "checked" : ""}> Use K100 notes for cash</label>
    </div>
    <div id="dsBody"><div class="panel"><div class="pay-note">Calculating&hellip;</div></div></div>`;
  const pg = payrollSel.payGroup;
  document.getElementById("dsReload").addEventListener("click", async () => { await loadPayCodes(true); await loadPayGroupPayData(pg, true); renderPayrollDisbursementsBody(); });
  document.getElementById("dsK100").addEventListener("change", e => { dsUseK100 = e.target.checked; renderPayrollDisbursementsBody(); });
  document.getElementById("dsPrint").addEventListener("click", () => { const r = disbursementsFor(); if(r) openDocInNewTab(disbursementsDocHtml(r)); });
  document.getElementById("dsCsv").addEventListener("click", downloadDisbursementsCsv);
  if(pg) await Promise.all([loadPayCodes(), loadPayGroupPayData(pg)]);
  renderPayrollDisbursementsBody();
}
let dsUseK100 = false;

function disbursementsFor(){
  const period = findPeriodByKey(payrollSel.periodKey), pg = payrollSel.payGroup;
  if(!period || !pg) return null;
  const res = payrollResultsFor(period, pg);
  if(!res) return null;
  const rows = res.rows.map(r => ({ num: r.emp.fields.EmployeeNumber, name: r.emp.fields.Title || r.emp.fields.EmployeeNumber,
    pay: (r.pay && r.pay.fields) || {}, result: r.result, problems: r.problems,
    disbursements: r.result && r.result.net >= 0 ? PayrollSetup.disbursements(r.pay, r.result.net) : [] }));
  const d = Disbursements.build(rows, payCodesByCode(), a => BankFile.cashBreakdown(a, dsUseK100));
  return { d, period, pg, g: payGroupItem(pg) };
}

function disbursementsSectionsHtml(r){
  const { d, period, pg } = r, T = d.totals;
  const tr = cells => `<tr>${cells.map(([v, cls]) => `<td${cls ? ` class="${cls}"` : ""}>${v}</td>`).join("")}</tr>`;
  const money = v => [fmtK(v), "hrs"];
  const head = cols => `<thead><tr>${cols.map(c => `<th>${c}</th>`).join("")}</tr></thead>`;
  const tot = (label, span, v, extra) => `<tfoot><tr style="font-weight:700;"><td colspan="${span}">${label}</td><td class="hrs">${fmtK(v)}</td>${extra || ""}</tr></tfoot>`;
  const ok = (diff) => Math.abs(diff) < 0.005 ? `<span style="color:var(--status-success, green);">&#10003; balances</span>` : `<span style="color:var(--status-warning);font-weight:700;">&#9888; out by K${fmtK(diff)}</span>`;

  const summary = `
    <div class="panel" style="margin-bottom:16px;">
      <h3><span>&#128176;</span>${esc(pg)} &middot; ${esc(periodLabel(period))} &middot; PPE ${esc(fmtDateDMY(period.fields.PPEEnd))} &middot; pay date ${esc(fmtDateDMY(period.fields.PayDate))} <span class="badge" style="margin-left:8px;">Preview</span></h3>
      <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(340px,1fr));gap:18px;margin-top:8px;">
        <table><tbody>
          ${tr([["Gross pay"], money(T.gross)])}
          ${T.sacrifice ? tr([["less salary sacrifice"], money(-T.sacrifice)]) : ""}
          ${tr([["less tax"], money(-T.tax)])}
          ${tr([["less employee super"], money(-(T.superEmployee + T.superExtra))])}
          ${tr([["less deductions paid on"], money(-T.external)])}
          ${tr([["less deductions kept (loans etc.)"], money(-T.kept)])}
          <tr style="font-weight:700;"><td>Nett pay</td><td class="hrs">${fmtK(T.net)}</td></tr>
          <tr><td class="pay-note">Gross check</td><td class="hrs">${ok(d.check.diff)}</td></tr>
          ${T.nonCash ? tr([[`<span class="pay-note">Pay not in cash, taxed but not in the gross (e.g. housing benefit)</span>`], money(T.nonCash)]) : ""}
        </tbody></table>
        <table><tbody>
          ${tr([["Nett to banks"], money(T.bank)])}
          ${tr([["Nett in cash"], money(T.cash)])}
          <tr><td class="pay-note">Nett check</td><td class="hrs">${ok(d.check.netDiff)}</td></tr>
          ${tr([["Tax to IRC (SWT)"], money(T.tax)])}
          ${tr([["Super to funds (employee + employer)"], money(T.superEmployee + T.superExtra + T.superEmployer)])}
          ${tr([["Deductions paid on to others"], money(T.external)])}
          <tr style="font-weight:700;"><td>Total going out</td><td class="hrs">${fmtK(d.check.outflow)}</td></tr>
          ${tr([[`<span class="pay-note">Employer cost (gross in cash + employer super)</span>`], money(d.check.employerCost)])}
        </tbody></table>
      </div>
      ${d.left.length ? `<div class="pay-note warn" style="margin-top:8px;">&#9888; Not in these figures (not calculated): ${d.left.map(l => `${esc(l.num)} ${esc(l.name)} &mdash; ${esc(l.why)}`).join("; ")}</div>` : ""}
    </div>`;

  const banks = d.banks.map(b => `
    <h4 style="margin:12px 0 4px;">${esc(b.bank)} <span class="pay-note">${b.lines.length} payment${b.lines.length === 1 ? "" : "s"}</span></h4>
    <table>${head(["Employee #", "Name", "Branch", "Account", "Account name", "Amount"])}
      <tbody>${b.lines.map(l => tr([[esc(l.num)], [esc(l.name)], [esc(l.branch) || '<span class="pay-note warn">none</span>'], [esc(l.account) || '<span class="pay-note warn">none</span>'], [esc(l.accountName)], money(l.amount)])).join("")}</tbody>
      ${tot(`${esc(b.bank)} total`, 5, b.total)}</table>`).join("");

  const denoms = BankFile.DENOMINATIONS.map(x => x.label).filter(k => d.notes[k]);
  const cash = d.cash.length ? `
    <table>${head(["Employee #", "Name", "Amount"].concat(denoms))}
      <tbody>${d.cash.map(c => tr([[esc(c.num)], [esc(c.name)], money(c.amount)].concat(denoms.map(k => [c.notes[k] || "", "hrs"])))).join("")}</tbody>
      <tfoot><tr style="font-weight:700;"><td colspan="2">Total cash to draw</td><td class="hrs">${fmtK(d.cashTotal)}</td>${denoms.map(k => `<td class="hrs">${d.notes[k]}</td>`).join("")}</tr></tfoot></table>` : `<div class="pay-note">Nobody is paid in cash.</div>`;

  const funds = d.funds.length ? d.funds.map(f => `
    <h4 style="margin:12px 0 4px;">${esc(f.fund)}</h4>
    <table>${head(["Employee #", "Name", "Member #", "Super pay", "Employee", "Employer", "Total"])}
      <tbody>${f.lines.map(l => tr([[esc(l.num)], [esc(l.name)], [esc(l.memberNo) || '<span class="pay-note warn">none</span>'], money(l.base), money(l.employee), money(l.employer), money(l.employee + l.employer)])).join("")}</tbody>
      <tfoot><tr style="font-weight:700;"><td colspan="4">${esc(f.fund)} total</td><td class="hrs">${fmtK(f.employee)}</td><td class="hrs">${fmtK(f.employer)}</td><td class="hrs">${fmtK(f.total)}</td></tr></tfoot></table>`).join("") : `<div class="pay-note">No super this pay.</div>`;

  const payees = d.payees.length ? d.payees.map(p => `
    <h4 style="margin:12px 0 4px;">${esc(p.code)} &middot; ${esc(p.payee)} <span class="pay-note">${p.branch || p.account ? `${esc(p.branch)} ${esc(p.account)}${p.reference ? " &middot; ref " + esc(p.reference) : ""}` : '<span class="warn">no bank details on Setup &rarr; Pay Codes</span>'}</span></h4>
    <table>${head(["Employee #", "Name", "Amount"])}<tbody>${p.lines.map(l => tr([[esc(l.num)], [esc(l.name)], money(l.amount)])).join("")}</tbody>${tot(`${esc(p.code)} total`, 2, p.total)}</table>`).join("") : `<div class="pay-note">No deductions paid on to others this pay.</div>`;

  const kept = d.kept.length ? `<table>${head(["Code", "What", "Employees", "Total"])}<tbody>${d.kept.map(k => tr([[esc(k.code)], [esc(k.description)], [k.lines.map(l => `${esc(l.num)} ${fmtK(l.amount)}`).join(", "), ""], money(k.total)])).join("")}</tbody>${tot("Total kept", 3, T.kept)}</table>` : `<div class="pay-note">None.</div>`;

  const tax = d.tax.length ? `<table>${head(["Employee #", "Name", "Taxable pay", "Tax"])}<tbody>${d.tax.map(t => tr([[esc(t.num)], [esc(t.name)], money(t.taxable), money(t.tax)])).join("")}</tbody>${tot(`Total to IRC (${d.tax.length} Employee${d.tax.length === 1 ? "" : "s"} taxed)`, 3, d.taxTotal)}</table>` : `<div class="pay-note">No tax this pay.</div>`;

  const panel = (icon, title, inner) => `<div class="panel" style="margin-bottom:16px;"><h3><span>${icon}</span>${title}</h3>${inner}</div>`;
  return summary
    + panel("&#127974;", `Bank payments &middot; K${fmtK(T.bank)}`, banks || `<div class="pay-note">No bank payments.</div>`)
    + panel("&#128181;", `Cash &middot; K${fmtK(d.cashTotal)}`, cash)
    + panel("&#127970;", `Tax to IRC &middot; K${fmtK(d.taxTotal)}`, tax)
    + panel("&#128200;", `Super to funds &middot; K${fmtK(T.superEmployee + T.superExtra + T.superEmployer)}`, funds)
    + panel("&#128228;", `Deductions paid on to others &middot; K${fmtK(T.external)}`, payees)
    + panel("&#128273;", `Deductions kept by ${esc((r.g && r.g.fields.Label) || r.pg)} (loan repayments etc.) &middot; K${fmtK(T.kept)}`, kept);
}

function renderPayrollDisbursementsBody(){
  const body = document.getElementById("dsBody");
  if(!body) return;
  const period = findPeriodByKey(payrollSel.periodKey), pg = payrollSel.payGroup;
  if(!period || !pg){ body.innerHTML = `<div class="panel"><div class="pay-note">Choose a Pay Group and Pay Period at the top.</div></div>`; return; }
  const dd = payGroupPayData[pg];
  if(!dd || dd.state !== "ok"){ body.innerHTML = payGroupAccessHtml(pg, dd); return; }
  if(!payCodesItems){ body.innerHTML = `<div class="panel"><div class="pay-note warn">&#9888; Pay codes couldn't be loaded. Run setup/Setup-Payroll.ps1 first.</div></div>`; return; }
  const r = disbursementsFor();
  body.innerHTML = r ? disbursementsSectionsHtml(r) : `<div class="panel"><div class="pay-note">Nothing to show.</div></div>`;
}

function disbursementsDocHtml(r){
  const css = Array.from(document.querySelectorAll("style")).map(s => s.textContent).join("\n");
  return `<!DOCTYPE html><html><head><meta charset="utf-8"><title>${esc(r.pg)} ${esc(periodLabel(r.period))} - disbursements</title>
    <style>${css} body{background:#fff!important;padding:18px;font-size:12px;} .panel{box-shadow:none!important;border:1px solid #ccc;page-break-inside:avoid;} h1{font-size:18px;margin:0 0 8px;}</style></head><body>
    <h1>Disbursement report &mdash; ${esc((r.g && r.g.fields.Label) || r.pg)} (${esc(r.pg)})</h1>
    ${disbursementsSectionsHtml(r)}
    <div class="pay-note">Printed ${esc(fmtDateDMY(todayStr()))} from CG Time.</div></body></html>`;
}

function downloadDisbursementsCsv(){
  const r = disbursementsFor();
  if(!r){ cgAlert("Choose a Pay Group and Pay Period you have access to first."); return; }
  const d = r.d, lines = [["Section", "Group", "Employee#", "Name", "Branch", "Account", "Reference / member #", "Amount", "Employer amount"].join(",")];
  const add = cells => lines.push(cells.map(v => csvEscape(v == null ? "" : v)).join(","));
  d.banks.forEach(b => b.lines.forEach(l => add(["Bank", b.bank, l.num, l.name, l.branch, l.account, l.accountName, l.amount.toFixed(2), ""])));
  d.cash.forEach(c => add(["Cash", "", c.num, c.name, "", "", Object.entries(c.notes).map(([k, n]) => `${n} x ${k}`).join(" "), c.amount.toFixed(2), ""]));
  d.tax.forEach(t => add(["Tax", "IRC", t.num, t.name, "", "", "", t.tax.toFixed(2), ""]));
  d.funds.forEach(f => f.lines.forEach(l => add(["Super", f.fund, l.num, l.name, "", "", l.memberNo, l.employee.toFixed(2), l.employer.toFixed(2)])));
  d.payees.forEach(p => p.lines.forEach(l => add(["Paid on", `${p.code} ${p.payee}`, l.num, l.name, p.branch, p.account, p.reference, l.amount.toFixed(2), ""])));
  d.kept.forEach(k => k.lines.forEach(l => add(["Kept", `${k.code} ${k.description}`, l.num, l.name, "", "", "", l.amount.toFixed(2), ""])));
  const blob = new Blob([lines.join("\r\n")], { type: "text/csv;charset=utf-8;" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = `CG_Time_Disbursements_${r.pg}_Pay${r.period.fields.PayNumber}-${CG.payPeriod.year(r.period)}_${todayStr()}.csv`;
  document.body.appendChild(a); a.click(); document.body.removeChild(a); URL.revokeObjectURL(a.href);
}
