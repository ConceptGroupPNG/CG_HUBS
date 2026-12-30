// Tests for what CG Time does when SharePoint doesn't answer: nothing that was
// read before may be emptied, and kept pay can't be saved over.
// Runs the whole of CG Time's own code (time/index.html and payroll-ui.js)
// against a stand-in page and a stand-in SharePoint.
// Made-up people and figures only (this repo is public).
const { test } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs"), path = require("node:path"), vm = require("node:vm");
const T = path.join(__dirname, "../time");
const html = fs.readFileSync(path.join(T, "index.html"), "utf8").replace(/\r\n/g, "\n");

const OFFLINE = () => new TypeError("Failed to fetch");
const http = status => () => Object.assign(new Error("HTTP " + status), { status, body: "{}" });
const row = (id, fields) => ({ id: String(id), fields });
const DAY = n => `2026-12-${String(n).padStart(2, "0")}`;

function element() {
  const el = { style: {}, dataset: {}, childNodes: [{}, {}], value: "", textContent: "", innerHTML: "", on: {},
    classList: { add() {}, remove() {}, toggle() {}, contains: () => false },
    addEventListener(type, f) { this.on[type] = f; }, setAttribute() {}, removeAttribute() {}, getAttribute: () => null,
    querySelector: () => element(), querySelectorAll: () => [], appendChild() {}, remove() {}, focus() {}, closest: () => element(), insertAdjacentHTML() {} };
  return el;
}

async function openCgTime() {
  const lists = {
    CG_Hubs: [], CSA_ActiveEntities: [], CSA_TimeEntries: [], CG_Resources: [], CG_ExceptionsQueue: [], CG_ResourceHubAssignments: [],
    CG_ClockLocations: [], CG_EmployeeLocationAssignments: [], CG_PayAppraisals: [],
    CG_PayGroups: [row(1, { Title: "TST", IsActive: true })],
    CG_PayPeriods: [row(1, { Title: "Pay 1", PayNumber: 1, PPEStart: DAY(7), PPEEnd: DAY(20), PayDate: DAY(23) })],
    CG_Shifts: [row(1, { Title: "Day", StartTime: "08:00", EndTime: "16:00", WorkDays: "Mon,Tue,Wed,Thu,Fri", IsActive: true })],
    CG_Employees: [row(1, { Title: "Test Person", EmployeeNumber: "TST001", PayGroup: "TST", PaidBy: "Hours", DefaultShift: "Day", DefaultBreakMinutes: 0, IsActive: true })],
    CG_EmployeeTimeRecords: [7, 8, 9].map(d => row(d, { Title: `TST001 ${DAY(d)}`, EmployeeNumber: "TST001", WorkDate: DAY(d) + "T00:00:00Z", PayNumber: 1, TimeIn: "08:00", TimeOut: "16:00", ShiftName: "Day" })),
    CG_PayrollApprovals: [],
    PSP_Public_Holidays: [row(1, { Title: "Papua New Guinea", Abbreviation: "PNG", Holiday: "Made-up Day", PH_Date: DAY(10) + "T00:00:00" })],
    CG_PayCodes: [row(1, { Title: "SAL", CodeType: "Salary", Taxable: true, Cash: true, IsActive: true })],
    CG_Pay_TST_Employees: [row(1, { Title: "TST001", HourlyRate: 10, Resident: true, DeclarationLodged: true, PayMethod: "Cash", StartDate: "2020-01-01" })],
    CG_Pay_TST_Items: [], CG_Pay_TST_Loans: [], CG_Pay_TST_Entries: [], CG_Pay_TST_Leave: [],
  };
  const els = {}, writes = [];
  const sp = { lists, writes, fail: () => null };
  const doc = { getElementById: id => els[id] || (els[id] = element()), querySelector: () => element(), querySelectorAll: () => [],
    createElement: element, addEventListener() {}, body: element(), head: element(), documentElement: element(), activeElement: null };
  const ctx = vm.createContext({
    document: doc, console: { log() {}, warn() {}, error() {}, info() {} }, setTimeout, clearTimeout, setInterval: () => 0, clearInterval() {},
    location: { hostname: "test", href: "https://test/", search: "", hash: "", pathname: "/" }, navigator: { userAgent: "test" },
    localStorage: { getItem: () => null, setItem() {}, removeItem() {} }, sessionStorage: { getItem: () => null, setItem() {}, removeItem() {} },
    addEventListener() {}, matchMedia: () => ({ matches: false, addEventListener() {} }), URL, URLSearchParams, Blob,
  });
  ctx.window = ctx; ctx.self = ctx; ctx.parent = ctx; ctx.top = ctx;
  const run = code => vm.runInContext(code, ctx);
  // Every file the page loads before its own script, except Microsoft's sign-in library.
  const before = html.slice(0, html.indexOf("<script>\n", html.indexOf('src="disbursements.js"') + 60));
  for (const [, src] of before.matchAll(/<script src="([^"]+)"/g))
    if (!/msal/.test(src)) vm.runInContext(fs.readFileSync(path.join(T, src), "utf8"), ctx, { filename: src });
  const scripts = [...html.matchAll(/<script>\n([\s\S]*?)<\/script>/g)].map(m => m[1]);
  ctx.CG.auth = Object.assign({}, ctx.CG.auth, { account: () => ({ name: "Test User", username: "test@example.com" }), token: async () => "t", startKeepAlive() {}, init: async () => null, signIn: async () => {} });
  ctx.CG.graph = async (method, url, body) => {
    const m = /\/lists\/([^/]+)\/items(?:\/(\d+))?/.exec(url), name = m && m[1];
    const failed = sp.fail(name || "site", method);
    if (failed) throw failed();
    if (!m) return { id: "site" };
    if (method === "GET") { if (!lists[name]) throw http(404)(); return { value: structuredClone(lists[name]) }; }
    writes.push({ method, name, id: m[2] });
    if (method === "POST") lists[name].push(row(900 + writes.length, body.fields));
    if (method === "PATCH") Object.assign(lists[name].find(x => x.id === m[2]).fields, body);
    return {};
  };
  // The page's own sign-in start-up is left out; startApp() is called below instead.
  scripts.forEach(s => vm.runInContext(s.replace(/^initAuth\(\);?.*$/m, ""), ctx, { filename: "index.html" }));
  run(fs.readFileSync(path.join(T, "payroll-ui.js"), "utf8"));
  const shown = id => els[id] && els[id].style.display !== "none" && els[id].style.display !== undefined ? els[id].textContent : "";
  return Object.assign(sp, {
    run, ctx,
    start: () => run("startApp()"), refresh: () => run("refreshNow()"),
    recalc: () => run(`(async () => { await loadPayCodes(true); await loadPayGroupPayData("TST", true); })()`),
    readAgain: () => els.payKeptBtn.on.click(),
    pay: () => JSON.parse(run(`JSON.stringify((payrollResultsFor(allPayPeriods[0], "TST") || { rows: [] }).rows.map(r => ({ who: r.emp.fields.EmployeeNumber, net: r.result.net })))`)),
    red: () => shown("dataBanner"), notice: () => shown("noticeBanner"), bar: () => (els.payKeptText && els.payKeptBanner.style.display === "flex" ? els.payKeptText.textContent : ""),
  });
}

async function opened() { const a = await openCgTime(); await a.start(); await a.recalc(); return a; }
const only = (name, error) => n => (n === name ? error : null);
const all = error => () => error;
const START = [{ who: "TST001", net: 291.4 }];   // 23 hours + a paid holiday at K10, less 6% super
const NEW_RATE = a => { a.lists.CG_Pay_TST_Employees[0].fields.HourlyRate = 20; };
const holidays = a => a.run("allPublicHolidays.length");
const hours = a => a.run("allEmployeeTimeRecords.length");

test("everything answers: the pay shows and there are no bars", async () => {
  const a = await opened();
  assert.deepEqual(a.pay(), START);
  assert.deepEqual([a.red(), a.notice(), a.bar()], ["", "", ""]);
});

for (const [what, error] of [["no internet", OFFLINE], ...[401, 429, 500, 502, 503, 504].map(s => [String(s), http(s)])])
  test(`Recalculate, ${what}: same people and nett pays, the bar shows, and a save is refused`, async () => {
    const a = await opened();
    a.fail = all(error);
    await a.recalc();
    assert.deepEqual(a.pay(), START);
    assert.match(a.bar(), /^Not the latest\. TST's pay is shown as it was read at \d\d:\d\d\..*codes.*Don't close or reload this page\.$/);
    a.fail = () => null;   // the internet is back, but the pay hasn't been read again
    for (const save of [`graphCreateItem("CG_Pay_TST_Entries", {})`, `graphUpdateItem("CG_Pay_TST_Employees", "1", {})`, `graphDeleteItem("CG_Pay_TST_Loans", "1")`, `graphUpdateItem("CG_PayCodes", "1", {})`])
      await assert.rejects(a.run(save), /Press Read again/);
    assert.deepEqual(a.writes, []);
    await a.run(`graphCreateItem("CG_Pay_OTH_Entries", {})`).catch(e => assert.doesNotMatch(e.message, /Read again/));   // another Pay Group isn't held up
  });

test("the bank file still has its figures while the pay is kept", async () => {
  const a = await opened(), file = () => a.run(`JSON.stringify(bankFileFor(allPayPeriods[0], "TST").cashTotal)`), was = file();
  a.fail = all(OFFLINE);
  await a.recalc();
  assert.equal(file(), was);
});

test("Read again: with no answer the pay stays, and once there is one the bar goes and new figures show", async () => {
  const a = await opened();
  a.fail = all(OFFLINE);
  await a.recalc();
  await a.readAgain();
  assert.deepEqual(a.pay(), START);
  assert.match(a.bar(), /Still no answer/);
  a.fail = () => null; NEW_RATE(a);
  await a.readAgain();
  assert.equal(a.bar(), "");
  assert.deepEqual(a.pay(), [{ who: "TST001", net: 582.8 }]);
  await a.run(`graphUpdateItem("CG_Pay_TST_Employees", "1", { HourlyRate: 10 })`);
  assert.equal(a.writes.length, 1);
});

test("a save that went through but couldn't be read back says so, so it isn't entered twice", async () => {
  const a = await opened();
  await new Promise(r => setTimeout(r, 5));
  await a.run(`graphCreateItem("CG_Pay_TST_Entries", { Title: "TST001" })`);
  a.fail = all(OFFLINE);
  await a.recalc();
  assert.match(a.bar(), /last save to TST went through/);
});

test("403 on the pay lists: the pay is hidden, even if another pay list got no answer, or it was being kept", async () => {
  for (const fail of [all(http(403)), n => (n === "CG_Pay_TST_Loans" ? http(403) : n === "CG_Pay_TST_Employees" ? OFFLINE : null)]) {
    const a = await opened();
    a.fail = all(OFFLINE); await a.recalc();
    a.fail = fail; await a.recalc();
    assert.equal(a.run("payGroupPayData.TST.state"), "denied");
    assert.deepEqual(a.pay(), []);
    assert.doesNotMatch(a.bar(), /TST/);
  }
});

test("404 on the pay lists still says they are missing", async () => {
  const a = await opened();
  a.fail = only("CG_Pay_TST_Employees", http(404)); await a.recalc();
  assert.equal(a.run("payGroupPayData.TST.state"), "missing");
});

for (const name of ["CG_EmployeeTimeRecords", "PSP_Public_Holidays", "CG_PayrollApprovals", "CG_Employees", "CSA_TimeEntries"])
  for (const [what, error] of [["no answer", OFFLINE], ["503", http(503)]])
    test(`Refresh with only ${name} failing (${what}): nothing changes and the page says so`, async () => {
      const a = await opened();
      a.lists.CG_Shifts.push(row(2, { Title: "Night" }));   // must not arrive on its own
      a.fail = only(name, error);
      await a.refresh();
      assert.deepEqual([hours(a), holidays(a), a.run("allShifts.length"), a.run("allEmployees.length")], [3, 1, 1, 1]);
      assert.deepEqual(a.pay(), START);
      assert.match(a.red(), /^Couldn't refresh\. Everything is still shown as it was read at \d\d:\d\d/);
      a.fail = () => null;
      await a.refresh();
      assert.equal(a.red(), "");
      assert.equal(a.run("allShifts.length"), 2);
    });

test("a closed Pay Period stays locked when the approvals list gets no answer", async () => {
  const a = await openCgTime();
  a.lists.CG_PayrollApprovals.push(row(1, { Title: "x", PayPeriodKey: "", PayGroup: "TST", Status: "Closed", Employees: "TST001" }));
  await a.start();
  a.lists.CG_PayrollApprovals[0].fields.PayPeriodKey = a.run("periodKey(allPayPeriods[0])");
  a.lists.CG_PayrollApprovals[0].fields.Title = a.run(`PayrollApproval.recordTitle(periodKey(allPayPeriods[0]), "TST")`);
  await a.refresh();
  const save = `saveOneTimeRecord("TST001", "${DAY(8)}", 1, "08:00", "12:00", "", "", "", "Day", "Test")`;
  await assert.rejects(a.run(save), /closed Pay Period/);
  a.fail = only("CG_PayrollApprovals", OFFLINE);
  await a.refresh();
  a.fail = () => null;
  await assert.rejects(a.run(save), /closed Pay Period/);
  assert.deepEqual(a.writes, []);
});

test("saving a day already on file updates it, not adds it twice, after time records got no answer", async () => {
  const a = await opened();
  a.fail = only("CG_EmployeeTimeRecords", OFFLINE);
  await a.refresh();
  a.fail = () => null;
  await a.run(`saveOneTimeRecord("TST001", "${DAY(8)}", 1, "08:00", "12:00", "", "", "", "Day", "Test")`);
  assert.deepEqual(a.writes, [{ method: "PATCH", name: "CG_EmployeeTimeRecords", id: "8" }]);
});

test("404 on CG_Shifts: CG Time still opens, with no bars", async () => {
  const a = await openCgTime();
  a.fail = only("CG_Shifts", http(404));
  await a.start();
  assert.deepEqual([hours(a), a.run("allShifts.length"), a.red(), a.notice()], [3, 0, "", ""]);
});

test("403 on CG_Shifts: CG Time still opens and names the list", async () => {
  const a = await openCgTime();
  a.fail = only("CG_Shifts", http(403));
  await a.start();
  assert.deepEqual([hours(a), a.red()], [3, ""]);
  assert.match(a.notice(), /can't read CG_Shifts/);
});

test("public holidays never read: CG Time opens, and says holiday pay may be missing", async () => {
  const a = await openCgTime();
  a.fail = only("PSP_Public_Holidays", OFFLINE);
  await a.start();
  assert.deepEqual([hours(a), holidays(a), a.red()], [3, 0, ""]);
  assert.match(a.notice(), /public holiday pay may be missing/);
  a.fail = () => null;
  await a.refresh();
  assert.deepEqual([holidays(a), a.notice()], [1, ""]);
});
