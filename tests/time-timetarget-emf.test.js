// Tests for reading TimeTarget timecards from EMF pages (time/timetarget-emf.js). Made-up people only.
const { test } = require("node:test");
const assert = require("node:assert/strict");
const E = require("../time/timetarget-emf.js");
const T = require("../time/timesheet-import.js");

// A minimal EMF page: header, one text record per item, end-of-file.
function emf(items) {
  const recs = [];
  const head = Buffer.alloc(88); head.writeUInt32LE(1, 0); head.writeUInt32LE(88, 4); head.writeUInt32LE(0x464D4520, 40); recs.push(head);
  items.forEach(([x, y, text]) => {
    const n = text.length, size = 76 + Math.ceil(2 * n / 4) * 4;
    const b = Buffer.alloc(size); b.writeUInt32LE(84, 0); b.writeUInt32LE(size, 4);
    b.writeInt32LE(x, 36); b.writeInt32LE(y, 40); b.writeUInt32LE(n, 44); b.writeUInt32LE(76, 48);
    b.write(text, 76, "utf16le"); recs.push(b);
  });
  const eof = Buffer.alloc(20); eof.writeUInt32LE(14, 0); eof.writeUInt32LE(20, 4); recs.push(eof);
  return Buffer.concat(recs);
}
const HEAD = [[40, "Date"], [122, "Department"], [222, "Location"], [318, "Role"], [418, "Shift Type"], [569, "Start"], [613, "End"], [658, "Total"], [702, "- Breaks"], [756, "= Payroll"]];
const head = y => HEAD.map(([x, t]) => [x, y, t]);
const shift = (y, day, st, en, tot, br, pay) => [[39, y, day], [122, y, "Kitchen"], [222, y, "(XX) Test"], [318, y, "Cook"], [418, y, "Normal"], [569, y, st], [613, y, en], [658, y, tot], [702, y, br], [754, y, pay]];
const title = (y, no, name) => [[397, y, `Staff Timecard Report for ${no}, ${name} for the period 07 Dec 2026 to 20 Dec 2026`]];

test("reads cards across pages, joins split shifts and checks totals", () => {
  const page1 = emf([].concat(title(43, "XX001", "Ana Tester"), head(113),
    shift(131, "Mon 07/12/2026", "08:00", "16:30", "08:30", "00:30", "08:00"),
    shift(147, "Tue 08/12/2026", "06:00", "14:30", "08:30", "00:30", "08:00"),
    shift(163, "Tue 08/12/2026", "18:00", "22:00", "04:00", "00:00", "04:00")));
  const page2 = emf([].concat([[40, 39, "Total Hours for Location :"], [40, 83, "Total Time:"], [140, 83, "20:00"]],
    title(112, "XX002", "Ben Sample"), head(180),
    shift(200, "Wed 09/12/2026", "06:00", "18:00", "12:00", "00:30", "11:30"),
    shift(216, "Wed 09/12/2026", "18:00", "06:00", "12:00", "00:30", "11:30"),
    [[40, 260, "Total Time:"], [140, 260, "23:00"]]));
  const files = E.sortFiles(["r0010.emf", "r0002.emf", "r0001.emf"]);
  assert.deepEqual(files, ["r0001.emf", "r0002.emf", "r0010.emf"]);
  const { cards, problems } = E.cardsFromPages([E.readPage(page1), E.readPage(page2)]);
  assert.deepEqual(problems, []);
  assert.equal(cards.length, 2);
  assert.equal(cards[0].shifts.length, 3, "card carried over onto page 2 keeps its total");
  const d = E.days(cards[0]);
  assert.deepEqual(d.map(x => [x.date, x.timeIn, x.timeOut, x.breakMinutes, x.payMinutes]),
    [["2026-12-07", "08:00", "16:30", 30, 480], ["2026-12-08", "06:00", "22:00", 240, 720]]);
  const day24 = E.days(cards[1])[0];
  assert.deepEqual([day24.timeIn, day24.timeOut, day24.breakMinutes, day24.payMinutes, day24.capped], ["06:00", "05:59", 59, 1380, true]);

  const parsed = T.parseSheet(E.toSheet(cards, { exclude: ["xx002"] }));
  assert.deepEqual(parsed.problems, []);
  assert.equal(parsed.rows.length, 2);
  assert.deepEqual([parsed.rows[1].date, parsed.rows[1].timeIn, parsed.rows[1].timeOut, parsed.rows[1].breakHours, parsed.rows[1].sheetHoursToPay], ["2026-12-08", "06:00", "22:00", 4, 12]);
});

test("a card that doesn't add up is reported", () => {
  const page = emf([].concat(title(43, "XX003", "Cal Cash"), head(113),
    shift(131, "Mon 07/12/2026", "08:00", "16:30", "08:30", "00:30", "08:00"),
    [[40, 160, "Total Time:"], [140, 160, "09:00"]]));
  const { problems } = E.cardsFromPages([E.readPage(page)]);
  assert.match(problems[0], /XX003 Cal Cash: The shifts add up to 8:00, but the card's Total Time is 09:00/);
  assert.throws(() => E.readPage(Buffer.from("not an emf at all, just some text here..........................................................")), /isn't an EMF/);
});
