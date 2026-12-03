// Tests for the CG Training HUB Course Planner date rules and tentative-run
// hiding (training/index.html) - run with:  node --test tests/*.test.js
// The functions are taken straight out of the page, so the tests check the real code.
const { test } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const path = require("path");
const vm = require("vm");

const HTML = fs.readFileSync(path.join(__dirname, "../training/index.html"), "utf8");

// Pulls "function name(...) { ... }" (or "async function") out of the page.
function grab(name) {
  const m = new RegExp(`(async\\s+)?function ${name}\\(`).exec(HTML);
  if (!m) throw new Error(`function ${name} not found in training/index.html`);
  let depth = 0;
  const bodyStart = m.index + /\)\s*\{/.exec(HTML.slice(m.index)).index;   // skip "{}" default params
  for (let k = HTML.indexOf("{", bodyStart); k < HTML.length; k++) {
    if (HTML[k] === "{") depth++;
    if (HTML[k] === "}" && --depth === 0) return HTML.slice(m.index, k + 1);
  }
  throw new Error(`function ${name} not closed`);
}

function load(graphItems = []) {
  const pad = n => String(n).padStart(2, "0");
  const ctx = vm.createContext({
    CG: { date: { ymd: d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}` } },
    listIds: { runs: "L1" }, siteId: "S1",
    graph: async () => ({ value: graphItems.map((f, i) => ({ id: String(i + 1), fields: f })) }),
    console
  });
  vm.runInContext(["parseLocalDate", "plannerWorkingStart", "plannerEndDate", "plannerTrainingDays",
    "runCourseName", "plannerRunsByDay", "isTentativeRun", "getItems"].map(grab).join("\n"), ctx);
  return ctx;
}

test("a course dropped on a weekend starts the Monday after", () => {
  const P = load();
  assert.equal(P.plannerWorkingStart("2026-12-05"), "2026-12-07");   // Sat -> Mon
  assert.equal(P.plannerWorkingStart("2026-12-06"), "2026-12-07");   // Sun -> Mon
  assert.equal(P.plannerWorkingStart("2026-12-03"), "2026-12-03");   // Thu stays
});

test("end date counts training days and skips weekends", () => {
  const P = load();
  assert.equal(P.plannerEndDate("2026-12-03", 1), "2026-12-03");
  assert.equal(P.plannerEndDate("2026-12-03", 3), "2026-12-07");     // Thu, Fri, Mon
  assert.equal(P.plannerEndDate("2026-12-07", 5), "2026-12-11");     // Mon - Fri
  assert.equal(P.plannerEndDate("2026-12-30", 2), "2026-12-31");     // stays in local dates over month end
  assert.equal(P.plannerTrainingDays({ StartDate: "2026-12-03", EndDate: "2026-12-07" }), 3);
});

test("calendar days of a run skip the weekend pause and number the training days", () => {
  const P = load();
  const byDay = P.plannerRunsByDay([{ StartDate: "2026-12-03", EndDate: "2026-12-07", Status: "Tentative" }], 2026, 11);
  assert.deepEqual(Object.keys(byDay), ["3", "4", "7"]);
  assert.equal(byDay[7][0].dayNumber, 3);
  assert.equal(byDay[7][0].totalDays, 3);
});

test("the course name comes from the run title without its date", () => {
  const P = load();
  assert.equal(P.runCourseName({ Title: "Alesco Advance 2026-12-01" }), "Alesco Advance");
  assert.equal(P.runCourseName({ Title: "Job Evaluation D" }), "Job Evaluation D");
});

test("Tentative runs are hidden from every screen except the Course Planner", async () => {
  const P = load([
    { Title: "A 2026-12-01", Status: "Scheduled" },
    { Title: "B 2026-12-02", Status: "Tentative" },
    { Title: "C 2026-12-03", Status: " tentative " },
    { Title: "D 2026-12-04" }
  ]);
  const normal = await P.getItems("runs", "$top=500");
  assert.deepEqual(Array.from(normal, r => r.Title), ["A 2026-12-01", "D 2026-12-04"]);
  const planner = await P.getItems("runs", "$top=500", { includeTentative: true });
  assert.equal(planner.length, 4);
});
