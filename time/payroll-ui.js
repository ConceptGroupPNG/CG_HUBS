/* =====================================================================
   CG TIME - Payroll screens: Settings -> Pay Codes, Payroll -> Employee
   Pay and Payroll -> Results. Loaded after the main script in index.html
   and uses its helpers (esc, fetchAllListItems, graphCreateItem, ...).
   The rules live in payroll-setup.js; the pay calculation in
   ../shared/png-payroll.js with ../shared/png-payroll-rules.js.
   ===================================================================== */

const PAY_RULES = window.PNG_PAYROLL_RULES_2026;
const PAY_ENGINE = window.PNGPayroll;

// ---------- data -----------------------------------------------------
let payCodesItems = null;        // CG_PayCodes items; null = not loaded
let payCodesError = "";          // why they couldn't be loaded
const payGroupPayData = {};      // PG -> { state: "ok"|"denied"|"missing"|"error", message, pay, items, loans }

function fmtK(n){
  const v = Number(n) || 0;
  return (v < 0 ? "-" : "") + Math.abs(v).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}
function payCodeObjects(){ return (payCodesItems || []).map(PayrollSetup.codeFromItem); }
function payCodesByCode(){ return Object.fromEntries(payCodeObjects().map(c => [c.code, c])); }

async function loadPayCodes(force){
  if(payCodesItems && !force) return;
  try{ payCodesItems = await fetchAllListItems(PayrollSetup.CODES_LIST); payCodesError = ""; }
  catch(err){ payCodesItems = null; payCodesError = /error 404|itemNotFound/i.test(err.message) ? "missing" : err.message; }
}

// A Pay Group's three pay lists. SharePoint decides who can read them:
// a 403 means this person isn't the Pay Group's Pay Master, an approver
// or a payroll admin; a 404 means the set-up script hasn't been run.
async function loadPayGroupPayData(pg, force){
  if(!pg) return null;
  if(payGroupPayData[pg] && payGroupPayData[pg].state === "ok" && !force) return payGroupPayData[pg];
  const L = PayrollSetup.listsFor(pg);
  try{
    const [pay, items, loans] = await Promise.all([fetchAllListItems(L.employees), fetchAllListItems(L.items), fetchAllListItems(L.loans)]);
    payGroupPayData[pg] = { state: "ok", pay, items, loans };
  }catch(err){
    const m = err.message || String(err);
    payGroupPayData[pg] = /error 403|accessDenied/i.test(m) ? { state: "denied" }
      : /error 404|itemNotFound/i.test(m) ? { state: "missing" } : { state: "error", message: m };
  }
  return payGroupPayData[pg];
}

function payGroupAccessHtml(pg, d){
  if(!d) return "";
  if(d.state === "denied") return `<div class="panel"><div class="pay-note">&#128274; You don't have access to <b>${esc(pg)}</b>'s pay. Only its Pay Master, its approvers and the CG Time Payroll Admins can open it (Settings &rarr; Pay Groups).</div></div>`;
  if(d.state === "missing") return `<div class="panel"><div class="pay-note warn">&#9888; <b>${esc(pg)}</b>'s pay lists haven't been created yet. Run <b>setup/Setup-Payroll.ps1</b> (it creates them and locks them to the Pay Master, approvers and payroll admins).</div></div>`;
  if(d.state === "error") return `<div class="panel"><div class="pay-note warn">&#9888; Couldn't load ${esc(pg)}'s pay: ${esc(d.message)}</div></div>`;
  return "";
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
        <div style="display:flex;flex-direction:column;gap:3px;"><input type="text" class="pc-payee" value="${esc(c.payeeName)}" placeholder="Payee"><input type="text" class="pc-pbank" value="${esc(c.payeeBank)}" placeholder="Bank"><input type="text" class="pc-pacct" value="${esc(c.payeeAccount)}" placeholder="Account"></div>
        <div><input type="checkbox" class="pc-active" ${c.active?"checked":""}> <span style="font-size:11px;">Active</span></div>
        <div style="display:flex;gap:6px;"><button class="admin-submit pc-save" style="padding:5px 10px;font-size:11px;">Save</button><button class="admin-toggle activate pc-cancel" style="padding:5px 10px;">Cancel</button></div>
      </div>`;
    return `
      <div class="admin-row pc-row" style="grid-template-columns:${PC_ROW_COLS};${c.active?"":"opacity:.55;"}" data-edit-id="${esc(c.id)}">
        <div class="admin-key">${esc(c.code)}</div><div>${esc(c.description)}</div><div>${esc(c.type)}</div>
        <div>${yes(c.taxable)}</div><div>${yes(c.cash)}</div><div>${yes(c.superable)}</div><div>${yes(c.inLeavePay)}</div>
        <div>${esc(c.kind || "—")}</div>
        <div style="font-size:11.5px;">${c.kind === "External" ? (c.payeeAccount ? `${esc(c.payeeName)} &middot; ${esc(c.payeeBank)} ${esc(c.payeeAccount)}` : '<span style="color:var(--status-warning);">&#9888; payee account needed</span>') : "—"}</div>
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
  };
  if(type === "Deduction") fields.DeductionKind = q(".pc-kind").value || "Internal";
  try{
    await graphUpdateItem(PayrollSetup.CODES_LIST, id, fields);
    await loadPayCodes(true);
    editingPayCodeId = null;
    renderPayCodesTab();
  }catch(err){ reportRowMsg(document.getElementById("pcMsg"), `Couldn't save — ${err.message}`, true); }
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

async function renderEmployeePayTab(){
  const container = document.getElementById("empTabContent");
  const pgs = activePayGroupCodes();
  if(!epFilters.payGroup || !pgs.includes(epFilters.payGroup)) epFilters.payGroup = pgs[0] || "";
  container.innerHTML = `
    <div class="filter-bar">
      <div class="filter-field"><label>Pay Group</label><select id="epPg">${pgs.map(c => `<option ${c===epFilters.payGroup?"selected":""}>${esc(c)}</option>`).join("") || "<option value=''>No Pay Groups</option>"}</select></div>
      <button class="print-btn" id="epReload">Reload</button>
    </div>
    <div id="epBody"><div class="panel"><div class="pay-note">Loading&hellip;</div></div></div>`;
  document.getElementById("epPg").addEventListener("change", e => { epFilters = { payGroup: e.target.value, employeeNumber: "" }; renderEmployeePayTab(); });
  document.getElementById("epReload").addEventListener("click", async () => { await loadPayCodes(true); await loadPayGroupPayData(epFilters.payGroup, true); renderEmployeePayBody(); });
  if(!epFilters.payGroup) { document.getElementById("epBody").innerHTML = ""; return; }
  await Promise.all([loadPayCodes(), loadPayGroupPayData(epFilters.payGroup)]);
  renderEmployeePayBody();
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
      <tr class="ep-row${num === epFilters.employeeNumber ? " selected" : ""}" data-emp="${esc(num)}" style="cursor:pointer;">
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
      <div class="panel-sub">Each Employee's rate, tax, super and how they're paid, plus their recurring allowances and deductions and any loans being paid off. Only ${esc(pg)}'s Pay Master, approvers and the payroll admins can see this. Click an Employee to set them up or make changes. Paid By (Hours / Salary) is set on Employees.</div>
      <table style="margin-top:10px;">
        <thead><tr><th>Employee #</th><th>Name</th><th>Paid By</th><th>Rate</th><th>Dependants</th><th>Paid to</th><th>Allow./Ded.</th><th>Loans</th><th>Pay details</th></tr></thead>
        <tbody>${rows || '<tr><td colspan="9">No active Employees in this Pay Group.</td></tr>'}</tbody>
      </table>
    </div>
    <div id="epDetail">${sel ? employeePayDetailHtml(pg, sel, d) : ""}</div>`;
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
          : epField("Hourly rate (K)", epInput("epRate", f.HourlyRate, "number", 'step="0.0001" min="0"'), `Minimum wage K${PAY_RULES.minimumWageHourly.toFixed(2)}`)}
        ${epField("Employment status", epSelect("epStatus", ["Permanent","Casual","Part-Time"], f.EmploymentStatus || "Permanent"))}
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
        ${epField("Account number", epInput("epAcct1", f.Account1))}
        ${epField("Account name", epInput("epName1", f.AccountName1))}
      </div>
      <div class="admin-form" style="margin-top:8px;">
        ${epField("2nd account: bank", epInput("epBank2", f.Bank2))}${epField("Account number", epInput("epAcct2", f.Account2))}${epField("Fixed amount K", epInput("epAmt2", f.Amount2, "number", 'step="0.01" min="0"'))}
        ${epField("3rd account: bank", epInput("epBank3", f.Bank3))}${epField("Account number", epInput("epAcct3", f.Account3))}${epField("Fixed amount K", epInput("epAmt3", f.Amount3, "number", 'step="0.01" min="0"'))}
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
      Resident: c("epResident"), DeclarationLodged: c("epDecl"), Dependants: Number(v("epDeps")) || 0,
      SuperMember: c("epSuperMember"), SuperFund: v("epFund"), SuperMemberNo: v("epFundNo"),
      SuperExtraPct: n("epExtraPct") || 0, SuperExtraFixed: n("epExtraFixed") || 0,
      PayMethod: v("epMethod"), Bank1: v("epBank1"), Account1: v("epAcct1"), AccountName1: v("epName1"),
      Bank2: v("epBank2"), Account2: v("epAcct2"), Amount2: n("epAmt2") || 0,
      Bank3: v("epBank3"), Account3: v("epAcct3"), Amount3: n("epAmt3") || 0,
    };
    if(paidBy === "Salary"){ fields.AnnualSalary = n("epSalary"); if(!(fields.AnnualSalary > 0)){ reportRowMsg(msg, "Enter the annual salary.", true); return; } }
    else { fields.HourlyRate = n("epRate"); if(!(fields.HourlyRate > 0)){ reportRowMsg(msg, "Enter the hourly rate.", true); return; } }
    if(fields.PayMethod === "Bank" && !fields.Account1){ reportRowMsg(msg, "Enter the main bank account, or choose Cash.", true); return; }
    try{
      const existing = byEmpNo(d.pay, num)[0];
      if(existing) await graphUpdateItem(L.employees, existing.id, fields); else await graphCreateItem(L.employees, fields);
      await reload();
      reportRowMsg(document.getElementById("epMsg"), "Saved.", false);
    }catch(err){ reportRowMsg(msg, `Couldn't save — ${err.message}`, true); }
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
    if(!v("epLoanCode")){ reportRowMsg(msg, "There are no loan codes on Settings → Pay Codes yet.", true); return; }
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
}

/* =====================================================================
   PAYROLL -> RESULTS (preview: calculated live, nothing saved yet)
   ===================================================================== */
let resFilters = { periodKey: "", payGroup: "", open: "" };

async function renderPayrollResultsTab(){
  const container = document.getElementById("empTabContent");
  const periods = periodsNewestFirst();
  if((!resFilters.periodKey || !findPeriodByKey(resFilters.periodKey)) && periods.length) resFilters.periodKey = defaultPeriodKey(periods);
  const pgs = activePayGroupCodes();
  if(!resFilters.payGroup || !pgs.includes(resFilters.payGroup)) resFilters.payGroup = pgs[0] || "";
  container.innerHTML = `
    <div class="filter-bar">
      <div class="filter-field"><label>Pay Period</label><select id="resPeriod">${periodOptionsHtml(periods)}</select></div>
      <div class="filter-field"><label>Pay Group</label><select id="resPg">${pgs.map(c => `<option ${c===resFilters.payGroup?"selected":""}>${esc(c)}</option>`).join("")}</select></div>
      <button class="print-btn" id="resReload">Recalculate</button>
      <button class="print-btn" id="resCsv">Download (Excel CSV)</button>
    </div>
    <div id="resBody"><div class="panel"><div class="pay-note">Calculating&hellip;</div></div></div>`;
  document.getElementById("resPeriod").value = resFilters.periodKey;
  document.getElementById("resPeriod").addEventListener("change", e => { resFilters.periodKey = e.target.value; resFilters.open = ""; renderPayrollResultsBody(); });
  document.getElementById("resPg").addEventListener("change", async e => { resFilters.payGroup = e.target.value; resFilters.open = ""; await loadPayGroupPayData(resFilters.payGroup); renderPayrollResultsBody(); });
  document.getElementById("resReload").addEventListener("click", async () => { await loadPayCodes(true); await loadPayGroupPayData(resFilters.payGroup, true); renderPayrollResultsBody(); });
  document.getElementById("resCsv").addEventListener("click", downloadResultsCsv);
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
  const ctxBase = { periodStart: (period.fields.PPEStart||"").slice(0,10), periodEnd: (period.fields.PPEEnd||"").slice(0,10),
    overtimePolicy: payGroupOvertime(pg), engine: PAY_ENGINE, rules: PAY_RULES };
  const codes = payCodesByCode();
  const rows = employeesInPayGroup(pg).map(emp => {
    const num = emp.fields.EmployeeNumber;
    const t = daysByEmp[String(num).toUpperCase()] || { days: [], hours: 0 };
    const paidBy = PayrollApproval.paidBy(emp.fields);
    const pay = byEmpNo(d.pay, num)[0] || null;
    const r = PayrollSetup.calculate(emp, pay, byEmpNo(d.items, num), byEmpNo(d.loans, num), codes, t.days, Object.assign({ paidBy }, ctxBase));
    const flags = [];
    if(r.result){
      if(pay && pay.fields.PayMethod !== "Cash" && !pay.fields.Account1) flags.push("No bank account");
      if(pay && pay.fields.SuperMember !== false && !pay.fields.SuperFund) flags.push("No super fund");
      if(paidBy === "Hours" && !(t.hours > 0)) flags.push("No hours this period");
    }
    return Object.assign(r, { emp, pay, paidBy, hours: t.hours, flags });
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
  const rowsHtml = res.rows.map(r => {
    const num = r.emp.fields.EmployeeNumber, x = r.result;
    const open = resFilters.open === num;
    const warn = r.problems.length ? r.problems : (x.warnings || []).concat(r.flags);
    const main = x ? `
      <td class="hrs">${r.paidBy === "Salary" ? "Salary" : r.hours.toFixed(2)}</td><td class="hrs">${fmtK(x.gross)}</td><td class="hrs">${fmtK(x.tax)}</td>
      <td class="hrs">${fmtK(x.superEmployee + x.superExtra)}</td><td class="hrs">${fmtK(x.otherDeductions + x.sacrifice)}</td><td class="hrs"><b>${fmtK(x.net)}</b></td>`
      : `<td colspan="6" style="color:var(--status-warning);">${esc(r.problems.join(" "))}</td>`;
    return `
      <tr class="payres-row" data-emp="${esc(num)}" style="cursor:pointer;">
        <td>${esc(num)}</td><td>${esc(r.emp.fields.Title||"")}</td>${main}
        <td style="font-size:11px;color:var(--status-warning);">${x && warn.length ? "&#9888; " + esc(warn.join(" · ")) : ""}</td>
      </tr>
      ${open && x ? `<tr><td colspan="9" style="background:var(--surface-sunken, rgba(0,0,0,.03));">${resultBreakdownHtml(r)}</td></tr>` : ""}`;
  }).join("");
  body.innerHTML = `
    <div class="panel" style="margin-bottom:16px;">
      <h3><span>&#128202;</span>${esc(pg)} &middot; ${esc(periodLabel(period))} <span class="badge" style="margin-left:8px;">Preview</span></h3>
      <div class="panel-sub">Worked out now from the Hours tab and each Employee's pay details. Nothing is saved yet and nobody is paid from this screen: during the parallel run, compare these figures with aPay. Overtime for ${esc(pg)}: <b>${esc(payGroupOvertime(pg))}</b> (Settings &rarr; Pay Groups). Click a row for the full breakdown.</div>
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
    <div class="panel">
      <table>
        <thead><tr><th>Employee #</th><th>Name</th><th>Hours</th><th>Gross</th><th>Tax</th><th>Super</th><th>Deductions</th><th>Nett</th><th>Check</th></tr></thead>
        <tbody>${rowsHtml || '<tr><td colspan="9">No active Employees in this Pay Group.</td></tr>'}</tbody>
        <tfoot><tr style="font-weight:700;"><td colspan="3">Total</td><td class="hrs">${fmtK(t.gross)}</td><td class="hrs">${fmtK(t.tax)}</td><td class="hrs">${fmtK(t.superEmployee + t.superExtra)}</td><td class="hrs">${fmtK(t.deductions + t.sacrifice)}</td><td class="hrs">${fmtK(t.net)}</td><td></td></tr></tfoot>
      </table>
    </div>`;
  body.querySelectorAll(".payres-row[data-emp]").forEach(tr => tr.addEventListener("click", () => {
    const num = tr.getAttribute("data-emp");
    resFilters.open = resFilters.open === num ? "" : num;
    renderPayrollResultsBody();
  }));
}

function resultBreakdownHtml(r){
  const x = r.result;
  const lines = x.lines.map(l => `<tr><td>${esc(l.code)}</td><td>${esc(l.label)}${l.cash === false ? " (not paid in cash)" : ""}${l.taxable === false ? " (not taxed)" : ""}</td><td class="hrs">${l.qty != null ? l.qty.toFixed(2) + " h" : ""}</td><td class="hrs">${l.rate != null ? fmtK(l.rate) : ""}</td><td class="hrs">${fmtK(l.amount)}</td></tr>`).join("");
  const ded = [];
  if(x.sacrifice) ded.push(["Salary sacrifice (before tax)", x.sacrifice]);
  ded.push([`Tax${x.rebate ? ` (after K${fmtK(x.rebate)} dependant rebate)` : ""}`, x.tax]);
  if(x.superEmployee) ded.push(["Super 6%", x.superEmployee]);
  if(x.superExtra) ded.push(["Extra super", x.superExtra]);
  (x.deductions || []).forEach(dd => {
    const loan = (r.loanLines || []).find(l => l.code === dd.code && l.amount === dd.amount);
    ded.push([`${dd.code}${loan ? ` loan (balance K${fmtK(loan.balanceBefore)} → K${fmtK(loan.balanceAfter)})` : dd.kind === "external" ? " (paid on)" : ""}`, dd.amount]);
  });
  const disb = PayrollSetup.disbursements(r.pay, x.net).filter(z => z.amount > 0 || z.method === "Cash")
    .map(z => z.method === "Cash" ? `Cash K${fmtK(z.amount)}` : `${esc(z.bank || "?")} ${esc(z.account || "(no account)")} K${fmtK(z.amount)}`).join(" &middot; ");
  return `
    <div style="display:grid;grid-template-columns:1.3fr 1fr;gap:18px;padding:6px 4px;">
      <div><div class="pay-note" style="font-weight:700;margin-bottom:4px;">Earnings</div>
        <table><tbody>${lines}<tr style="font-weight:700;"><td></td><td>Gross</td><td></td><td></td><td class="hrs">${fmtK(x.gross)}</td></tr></tbody></table></div>
      <div><div class="pay-note" style="font-weight:700;margin-bottom:4px;">Deductions</div>
        <table><tbody>${ded.map(([a,b]) => `<tr><td>${esc(a)}</td><td class="hrs">${fmtK(b)}</td></tr>`).join("")}<tr style="font-weight:700;"><td>Nett</td><td class="hrs">${fmtK(x.net)}</td></tr></tbody></table>
        <div class="pay-note" style="margin-top:6px;">Employer super 8.4%: K${fmtK(x.superEmployer)} &middot; Taxable pay K${fmtK(x.taxable)}</div>
        <div class="pay-note" style="margin-top:4px;">Paid to: ${disb || "—"}</div>
        ${(r.notes || []).length ? `<div class="pay-note warn" style="margin-top:4px;">${r.notes.map(esc).join("<br>")}</div>` : ""}
      </div>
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
