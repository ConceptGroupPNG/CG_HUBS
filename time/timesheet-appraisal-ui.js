/* =====================================================================
   CG TIME - "Appraise timesheets" on Payroll -> Hours
   ---------------------------------------------------------------------
   For one Pay Group and Pay Period: runs the checks in
   timesheet-appraisal.js here in the browser, then asks Claude (Amazon
   Bedrock, through the cg-time-appraisal service in AWS - see
   aws/cg-time-appraisal/README.md) for a short written appraisal, and
   keeps both in the CG_PayAppraisals list on the CG_Time site.

   Only the Pay Group's payroll approvers can run it. Anyone who can see
   Payroll -> Hours can read the last appraisal.

   Uses globals from index.html (esc, payrollGroupState, graphCreateItem,
   fetchAllListItems, currentUserLabel, currentUserEmail, ...).
   ===================================================================== */

const APPRAISAL_LIST = "CG_PayAppraisals";
let allPayAppraisals = null;          // null = not loaded / list not there yet
let payAppraisalRun = null;           // { key, state: "checking"|"asking"|"done"|"error", result, ai, error, saved }

async function loadPayAppraisals(){
  try{ allPayAppraisals = await fetchAllListItems(APPRAISAL_LIST); }
  catch(err){
    if(isNoAnswer(err) && allPayAppraisals) return;   // no answer: keep what was read before
    console.warn(`${APPRAISAL_LIST} not available yet.`, err); allPayAppraisals = null;
  }
}

function appraisalApiUrl(){ const a = CG.app("time"); return (a && a.appraisalApi) || ""; }
function appraisalKey(period, code){ return `${periodKey(period)}|${String(code||"").toUpperCase()}`; }

function latestAppraisal(period, code){
  if(!allPayAppraisals) return null;
  const k = appraisalKey(period, code);
  return allPayAppraisals.filter(a => a.fields.Title === k)
    .sort((a, b) => String(b.fields.RunOn||"").localeCompare(String(a.fields.RunOn||"")))[0] || null;
}

// Everything the checks need, from what Payroll -> Hours already worked out.
function appraisalInput(period, s){
  const start = (period.fields.PPEStart||"").slice(0,10), end = (period.fields.PPEEnd||"").slice(0,10);
  const person = r => ({ employeeNumber: r.employee.fields.EmployeeNumber || "", name: r.employee.fields.Title || "", days: r.days });
  const withDays = s.rows.filter(r => r.days.length);
  const noDays = s.rows.filter(r => !r.days.length && r.employee.fields.IsActive !== false).map(person);

  // Last pay's hours, for "big change" - the Pay Period before this one.
  const older = periodsNewestFirst().filter(p => (p.fields.PPEEnd||"").slice(0,10) < start);
  const previous = {};
  if(older.length){
    payrollSummaryForPeriod(periodKey(older[0]), s.code).rows.forEach(r => { if(r.hours > 0) previous[r.employee.fields.EmployeeNumber] = r.hours; });
  }

  // Public holidays for this Pay Group's country, inside the period.
  const holidays = [];
  const anyone = (s.rows[0] || s.salaried[0] || {}).employee;
  if(anyone){
    for(let d = new Date(start + "T00:00:00Z"); d.toISOString().slice(0,10) <= end; d.setUTCDate(d.getUTCDate() + 1)){
      const ds = d.toISOString().slice(0,10);
      if(employeeHolidayOn(anyone, ds)) holidays.push(ds);
    }
  }
  return {
    payGroup: s.code, periodStart: start, periodEnd: end,
    overtimePolicy: s.pgItem && s.pgItem.fields.Overtime === "Not paid" ? "Not paid" : "Approved only",
    rows: withDays.map(person), salaried: s.salaried.filter(r => r.days.length).map(person), noDays, previous, holidays,
  };
}

const SEV_LABEL = { high: "High", medium: "Medium", low: "Low", info: "Info" };
function sevBadge(sev){ return `<span class="badge appr-${sev}">${SEV_LABEL[sev] || esc(sev)}</span>`; }

function appraisalFindingsHtml(findings, open){
  if(!findings.length) return `<div class="pay-note" style="margin-top:8px;">&#10003; The checks found nothing unusual.</div>`;
  const rows = findings.map(f => `<tr><td>${sevBadge(f.severity)}</td><td>${esc(f.employeeNumber)}</td><td>${esc(f.name)}</td><td>${esc(f.detail)}</td></tr>`).join("");
  return `<details style="margin-top:10px;"${open ? " open" : ""}><summary style="cursor:pointer;font-weight:600;">What the checks found (${findings.length})</summary>
    <table style="margin-top:8px;"><thead><tr><th></th><th>Employee #</th><th>Name</th><th>Found</th></tr></thead><tbody>${rows}</tbody></table></details>`;
}

function appraisalAiHtml(ai){
  if(!ai) return "";
  const items = (ai.items || []).map(i => `<tr><td>${sevBadge(i.priority)}</td><td>${esc(i.who)}</td><td>${esc(i.issue)}</td><td>${esc(i.action)}</td></tr>`).join("");
  return `<div class="appr-ai">
      <div style="font-weight:600;margin-bottom:4px;">&#10024; Claude's appraisal</div>
      <div>${esc(ai.overview || "")}</div>
      ${items ? `<table style="margin-top:8px;"><thead><tr><th></th><th>Who</th><th>Issue</th><th>What to do</th></tr></thead><tbody>${items}</tbody></table>` : ""}
      ${ai.fine ? `<div class="pay-note" style="margin-top:6px;">${esc(ai.fine)}</div>` : ""}
    </div>`;
}

function parseJson(s){ try{ return s ? JSON.parse(s) : null; }catch(e){ return null; } }

// The appraisal section of the Pay Group panel on Payroll -> Hours.
function appraisalPanelHtml(period, s){
  if(!s.rows.length && !s.salaried.length) return "";
  const k = appraisalKey(period, s.code);
  const run = payAppraisalRun && payAppraisalRun.key === k ? payAppraisalRun : null;
  const saved = latestAppraisal(period, s.code);
  const busy = run && (run.state === "checking" || run.state === "asking");
  const btn = s.isApprover && s.status !== "Closed"
    ? `<button class="admin-toggle activate" id="payAppraiseBtn" style="padding:8px 14px;"${busy ? " disabled" : ""}>&#128269; ${saved || run ? "Appraise again" : "Appraise timesheets"}</button>` : "";
  let body = "";
  if(run){
    if(run.state === "asking") body += `<div class="pay-note" style="margin-top:8px;">Asking Claude for a written appraisal&hellip; (usually 10&ndash;20 seconds)</div>`;
    if(run.state === "error") body += `<div class="pay-note warn" style="margin-top:8px;">&#9888; ${esc(run.error)}</div>`;
    if(run.note) body += `<div class="pay-note" style="margin-top:8px;">${esc(run.note)}</div>`;
    body += appraisalAiHtml(run.ai);
    if(run.result) body += appraisalFindingsHtml(run.result.findings, !run.ai);
  }else if(saved){
    const f = saved.fields;
    const changed = f.Fingerprint && f.Fingerprint !== s.fingerprint;
    body += `<div class="pay-note" style="margin-top:6px;">Last appraised by ${esc(f.RunBy||"—")} on ${esc(PayrollApproval.displayStamp(f.RunOn))} (${esc(Number(f.Hours||0).toFixed(2))} hours).</div>`;
    if(changed) body += `<div class="pay-note warn" style="margin-top:4px;">&#9888; The timesheets have changed since this appraisal${s.isApprover ? " &mdash; appraise again before approving" : ""}.</div>`;
    body += appraisalAiHtml(parseJson(f.Appraisal));
    body += appraisalFindingsHtml(parseJson(f.Findings) || [], false);
  }else if(!s.isApprover){
    return "";
  }else{
    body += `<div class="pay-note" style="margin-top:6px;">Looks through ${esc(s.code)}'s timesheets for anything to question before approving: very long days, back-to-back shifts, split shifts, missed clock-outs, public holidays worked, long runs without a day off, staff with no days, and big changes from the last pay. Claude then writes a short appraisal of what to check first.</div>`;
  }
  return `
    <div class="panel" style="margin-bottom:16px;" id="payAppraisalPanel">
      <h3><span>&#128269;</span>Timesheet appraisal</h3>
      ${btn ? `<div class="pay-actions">${btn}</div>` : ""}
      ${body}
    </div>`;
}

function rerenderAppraisal(period, code){
  const el = document.getElementById("payAppraisalPanel");
  const s = payrollGroupState(period, code);
  if(el) el.outerHTML = appraisalPanelHtml(period, s);
  wireAppraisal(period, code);
}

function wireAppraisal(period, code){
  const b = document.getElementById("payAppraiseBtn");
  if(b) b.addEventListener("click", () => runAppraisal(period, code));
}

async function askClaudeForAppraisal(result){
  const url = appraisalApiUrl();
  const token = await CG.auth.idToken();
  const res = await fetch(url, {
    method: "POST",
    headers: { "Authorization": `Bearer ${token}`, "Content-Type": "application/json" },
    body: JSON.stringify({ text: TimesheetAppraisal.promptText(result), instructions: TimesheetAppraisal.INSTRUCTIONS, schema: TimesheetAppraisal.SCHEMA }),
  });
  const data = await res.json().catch(() => ({}));
  if(res.status === 401 || res.status === 403) throw new Error("The appraisal service didn't accept your sign-in. Sign out and in again; if it keeps happening, check the stack's ClientId.");
  if(res.status === 503 || res.status === 504) throw new Error("Claude took too long to answer. Try again in a minute.");
  if(!res.ok || !data.fields) throw new Error(`The appraisal service said: ${data.error || data.message || res.status}`);
  return data;
}

async function runAppraisal(period, code){
  const s = payrollGroupState(period, code);
  if(!s.isApprover){ cgAlert(`Only ${code}'s approvers can appraise its timesheets.`); return; }
  const key = appraisalKey(period, code);
  const result = TimesheetAppraisal.check(appraisalInput(period, s));
  payAppraisalRun = { key, state: "asking", result };
  if(!appraisalApiUrl()){
    payAppraisalRun.state = "done";
    payAppraisalRun.note = "Claude's written appraisal isn't switched on yet (appraisalApi in shared/cg-config.js), so only the checks are shown.";
  }
  rerenderAppraisal(period, code);

  let ai = null, model = "";
  const nothingLoaded = result.findings.some(f => f.code === "no-timesheets");
  if(nothingLoaded){
    payAppraisalRun = { key, state: "done", result, note: "No timesheets are loaded yet, so Claude wasn't asked. Upload them, then appraise again." };
    rerenderAppraisal(period, code);
    return;
  }
  if(appraisalApiUrl()){
    try{
      const data = await askClaudeForAppraisal(result);
      ai = data.fields; model = data.model || "";
      payAppraisalRun = { key, state: "done", result, ai };
    }catch(err){
      console.error(err);
      payAppraisalRun = { key, state: "error", result, error: `${err.message || err} The checks below were still done.` };
    }
  }

  // Keep it, so the approver (and anyone after) can see what was looked at.
  if(allPayAppraisals){
    try{
      const c = result.summary.counts;
      await graphCreateItem(APPRAISAL_LIST, {
        Title: key, PayPeriodKey: periodKey(period), PayGroup: code,
        RunBy: currentUserLabel(), RunByEmail: currentUserEmail(), RunOn: PayrollApproval.stamp(),
        Hours: Math.round(s.grandTotal * 100) / 100, Fingerprint: s.fingerprint,
        High: c.high || 0, Medium: c.medium || 0, Low: c.low || 0,
        Findings: JSON.stringify(result.findings), Appraisal: ai ? JSON.stringify(ai) : "", Model: model,
      });
      await loadPayAppraisals();
    }catch(err){
      console.error(err);
      payAppraisalRun.note = `Couldn't keep this appraisal in ${APPRAISAL_LIST}: ${err.message || err}`;
    }
  }else{
    payAppraisalRun.note = (payAppraisalRun.note ? payAppraisalRun.note + " " : "") + `It isn't kept: the ${APPRAISAL_LIST} list isn't there yet (run setup/Setup-PayAppraisals.ps1 once).`;
  }
  rerenderAppraisal(period, code);
}

if(typeof window !== "undefined"){
  window.loadPayAppraisals = loadPayAppraisals;
  window.appraisalPanelHtml = appraisalPanelHtml;
  window.wireAppraisal = wireAppraisal;
}
