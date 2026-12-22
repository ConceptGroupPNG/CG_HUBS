/* =====================================================================
   CG TIME - TimeTarget timecards from EMF pages (Upload Timesheets)
   ---------------------------------------------------------------------
   TimeTarget (Idealpos) prints its "Staff Timecard Report" through
   QuickReport. Exported as EMF ("…0001.emf", "…0002.emf", one file per
   page), each page keeps its words and numbers as real text, so the
   timecards can be read exactly - no OCR, unlike the PDF (pictures).

   This reads the text out of each page, rebuilds the cards (a card can
   run over onto the next page), checks every shift adds up and every
   card matches its printed "Total Time", and turns them into the same
   rows as an Excel timesheet, so the usual Upload Timesheets plan and
   Import do the rest.

   A day with more than one shift (a split shift) becomes one day from
   the first start to the last finish, with the gaps counted as break:
   CG Time keeps one record per Employee per day.

   Works in the browser (window.TimeTargetEmf) and in Node.
   ===================================================================== */
(function (global) {
  "use strict";

  const EMR_EXTTEXTOUTW = 84;

  // Every piece of text on one EMF page: [{ x, y, text }].
  function readPage(buffer) {
    const bytes = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
    const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    if (bytes.length < 88 || dv.getUint32(0, true) !== 1 || dv.getUint32(40, true) !== 0x464D4520) {
      throw new Error("This isn't an EMF file.");
    }
    const out = [];
    let i = 0;
    while (i + 8 <= bytes.length) {
      const type = dv.getUint32(i, true), size = dv.getUint32(i + 4, true);
      if (size < 8 || i + size > bytes.length) break;
      if (type === EMR_EXTTEXTOUTW && size >= 76) {
        const x = dv.getInt32(i + 36, true), y = dv.getInt32(i + 40, true);
        const n = dv.getUint32(i + 44, true), off = dv.getUint32(i + 48, true);
        let text = "";
        for (let k = 0; k < n && i + off + 2 * k + 1 < i + size; k++) text += String.fromCharCode(dv.getUint16(i + off + 2 * k, true));
        text = text.trim();
        if (text) out.push({ x, y, text });
      }
      i += size;
    }
    return out;
  }

  // Lines of a page, top to bottom, each cell left to right.
  function lines(items) {
    const byY = new Map();
    items.forEach(it => { if (!byY.has(it.y)) byY.set(it.y, []); byY.get(it.y).push(it); });
    return Array.from(byY.keys()).sort((a, b) => a - b).map(y => byY.get(y).sort((a, b) => a.x - b.x));
  }

  const HEAD = { "Date": "date", "Department": "dept", "Location": "location", "Role": "role", "Shift Type": "type",
    "Start": "start", "End": "end", "Total": "total", "- Breaks": "breaks", "= Payroll": "payroll" };
  const mins = s => { const m = /^(\d+):(\d\d)$/.exec(String(s || "").trim()); return m ? Number(m[1]) * 60 + Number(m[2]) : NaN; };
  const hhmm = m => `${String(Math.floor(m / 60) % 24).padStart(2, "0")}:${String(m % 60).padStart(2, "0")}`;
  const hrs = m => `${Math.floor(m / 60)}:${String(m % 60).padStart(2, "0")}`;

  // pages: arrays of text items, in page order. Returns { cards, problems }.
  function cardsFromPages(pages) {
    const cards = [], problems = [];
    let card = null, cols = null;
    pages.forEach((items, p) => {
      lines(items).forEach(cells => {
        const joined = cells.map(c => c.text).join(" ");
        const head = /Staff Timecard Report for (\S+), (.+?) for the period (.+?) to (.+)$/.exec(joined);
        if (head) {
          card = { employeeNumber: head[1], name: head[2].trim(), from: head[3], to: head[4], shifts: [], printedTotal: "", page: p + 1 };
          cards.push(card);
          return;
        }
        if (cells[0].text === "Date" && cells.some(c => c.text === "Start")) {
          cols = cells.map(c => ({ x: c.x, key: HEAD[c.text] })).filter(c => c.key);
          return;
        }
        if (!card) return;
        if (cells[0].text === "Total Time:" && cells[1]) { card.printedTotal = cells[1].text; return; }
        const d = /^\w{3} (\d\d)\/(\d\d)\/(\d{4})$/.exec(cells[0].text);
        if (d && cols) {
          const shift = { date: `${d[3]}-${d[2]}-${d[1]}` };
          cells.slice(1).forEach(c => {
            // The column whose heading starts at or just before this text.
            const col = cols.filter(h => h.x <= c.x + 6).pop();
            if (col && col.key !== "date") shift[col.key] = c.text;
          });
          card.shifts.push(shift);
        }
      });
    });
    cards.forEach(c => {
      c.problems = [];
      let sum = 0;
      c.shifts.forEach(s => {
        const st = mins(s.start), en = mins(s.end), tot = mins(s.total), br = mins(s.breaks), pay = mins(s.payroll);
        if ([st, en, tot, br, pay].some(isNaN)) { c.problems.push(`${s.date}: a time couldn't be read.`); return; }
        if (((en - st) % 1440 + 1440) % 1440 !== tot % 1440) c.problems.push(`${s.date}: ${s.start}–${s.end} isn't the ${s.total} shown.`);
        if (tot - br !== pay) c.problems.push(`${s.date}: ${s.total} less ${s.breaks} isn't the ${s.payroll} shown.`);
        sum += pay;
      });
      c.payrollMinutes = sum;
      if (!c.printedTotal) c.problems.push("No Total Time found for this card.");
      else if (mins(c.printedTotal) !== sum) c.problems.push(`The shifts add up to ${hrs(sum)}, but the card's Total Time is ${c.printedTotal}.`);
      if (c.problems.length) problems.push(`${c.employeeNumber} ${c.name}: ${c.problems.join(" ")}`);
    });
    if (!cards.length) problems.push("No TimeTarget timecards were found in these files - is this the Staff Timecard Report?");
    return { cards, problems };
  }

  // One day per Employee: split shifts joined, gaps counted as break.
  function days(card) {
    const byDate = new Map();
    card.shifts.forEach(s => { if (!byDate.has(s.date)) byDate.set(s.date, []); byDate.get(s.date).push(s); });
    return Array.from(byDate.keys()).sort().map(date => {
      const list = byDate.get(date).slice().sort((a, b) => mins(a.start) - mins(b.start));
      // Minutes from the first start; a shift starting "earlier" on the
      // clock than the first one is after midnight.
      const first = mins(list[0].start);
      let end = 0;
      list.forEach(s => {
        const st = (mins(s.start) - first + 1440) % 1440;
        const len = (mins(s.end) - mins(s.start) + 1440) % 1440;
        end = Math.max(end, st + len);
      });
      const start = first; end += first;
      let span = end - start;
      const pay = list.reduce((t, s) => t + mins(s.payroll), 0);
      // CG Time can't hold a day of 24 hours or more (Time Out = Time In
      // reads as 0): end it a minute early and take that minute off the
      // break, so the hours paid are unchanged.
      const capped = span >= 1440;
      if (capped) { span = 1439; end = start + 1439; }
      return { date, timeIn: list[0].start, timeOut: hhmm(end % 1440), spanMinutes: span, breakMinutes: span - pay, payMinutes: pay,
        role: list[0].role || "", dept: list[0].dept || "", capped,
        shifts: list.map(s => `${s.start}-${s.end} less ${s.breaks}`).join("; ") };
    });
  }

  const HEADERS = ["Employee#", "Job#", "Name", "Date", "Time In", "Time Out", "Total Hours", "Break Start", "Break End", "Break Hours", "Hours to pay", "TimeTarget shifts", "Role"];

  // Rows for TimesheetImport.parseSheet. Dates as text (YYYY-MM-DD).
  function toSheet(cards, opts) {
    const skip = new Set(((opts && opts.exclude) || []).map(s => String(s).toUpperCase()));
    const r4 = n => Math.round(n * 10000) / 10000;
    const aoa = [HEADERS];
    cards.forEach(c => {
      if (skip.has(c.employeeNumber.toUpperCase())) return;
      days(c).forEach(d => aoa.push([c.employeeNumber, "", c.name, d.date, d.timeIn, d.timeOut, r4(d.spanMinutes / 60), "", "",
        r4(d.breakMinutes / 60), r4(d.payMinutes / 60), d.shifts, d.role]));
    });
    return aoa;
  }

  // Natural order for "…0002.emf" / "…0010.emf" page files.
  function sortFiles(names) {
    return names.slice().sort((a, b) => String(a).localeCompare(String(b), undefined, { numeric: true, sensitivity: "base" }));
  }

  const api = { readPage, cardsFromPages, days, toSheet, sortFiles, HEADERS, minutes: mins };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else global.TimeTargetEmf = api;
})(typeof window !== "undefined" ? window : globalThis);
