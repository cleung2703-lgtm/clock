/* Builds the weekly Sydney Fireworks timesheet workbook (ExcelJS).
   Sheets: Roster check, Shifts, Pay. Live Excel formulas, with cached results so previews show numbers.

   input = {
     weekLabel: "Mon 30 Nov – Sun 6 Dec 2026",
     shifts: [{ worker, date, venue, sos, sosAt, on, off, rate }],   // date/sosAt/on/off: Date objects holding
     check:  [{ date, sos, venue, staff, on, off, status, late }],    //  Sydney wall-clock time in their UTC fields
     workers: ["Billy", ...],
     rates: { "Billy": 150, ... }                                     // $ per job (null = not set)
   } */
(function (root) {
  var HEADER_FILL = { type: "pattern", pattern: "solid", fgColor: { argb: "FF3F3F3F" } };
  var TOTAL_FILL = { type: "pattern", pattern: "solid", fgColor: { argb: "FFDDEBF7" } };
  var LATE_FILL = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFCE4D6" } };
  var MISS_FILL = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF8CBAD" } };
  var THIN = { style: "thin", color: { argb: "FFBFBFBF" } };
  var BORDER = { top: THIN, left: THIN, bottom: THIN, right: THIN };
  var MONEY = '"$"#,##0.00';
  var TIME = "h:mm AM/PM";
  var DATE = "ddd d mmm";
  function serial(d) { return d.getTime() / 86400000 + 25569; }
  function r2(n) { return Math.round(n * 100) / 100; }
  function isNum(v) { return typeof v === "number" && isFinite(v); }

  function header(ws, rowNum, labels) {
    var row = ws.getRow(rowNum);
    labels.forEach(function (t, i) {
      var c = row.getCell(i + 1);
      c.value = t;
      c.font = { bold: true, size: 11, color: { argb: "FFFFFFFF" } };
      c.fill = HEADER_FILL;
      c.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
      c.border = BORDER;
    });
    row.height = 30;
  }
  function title(ws, text, note) {
    ws.getCell("A1").value = text; ws.getCell("A1").font = { bold: true, size: 14 };
    if (note) { ws.getCell("A2").value = note; ws.getCell("A2").font = { size: 10, color: { argb: "FF595959" } }; }
  }
  function borderRow(row, n) { for (var c = 1; c <= n; c++) row.getCell(c).border = BORDER; }

  function build(ExcelJS, input) {
    var wb = new ExcelJS.Workbook();
    wb.creator = "Sydney Fireworks clock on + off";
    wb.created = new Date();
    var wk = input.weekLabel || "";

    // ---------------- Roster check ----------------
    var rc = wb.addWorksheet("Roster check", { views: [{ state: "frozen", ySplit: 4 }] });
    rc.columns = [{ width: 13 }, { width: 10 }, { width: 44 }, { width: 18 }, { width: 13 }, { width: 13 }, { width: 18 }, { width: 11 }, { width: 70 }];
    title(rc, "Roster check — " + wk, "Every job on the staff allocation, with the clock-on and clock-off times. Late = clocked on after the SOS (on site) time.");
    header(rc, 4, ["Date", "SOS", "Venue", "Staff", "Clock on", "Clock off", "Status", "Mins late", "Job notes"]);
    (input.check || []).forEach(function (r, i) {
      var row = rc.getRow(5 + i);
      row.getCell(1).value = r.date; row.getCell(1).numFmt = DATE;
      row.getCell(2).value = r.sos;
      row.getCell(3).value = r.venue;
      row.getCell(4).value = r.staff;
      if (r.on) { row.getCell(5).value = r.on; row.getCell(5).numFmt = TIME; }
      if (r.off) { row.getCell(6).value = r.off; row.getCell(6).numFmt = TIME; }
      row.getCell(7).value = r.status;
      if (r.late != null) row.getCell(8).value = r.late;
      if (r.status === "Late") row.getCell(7).fill = LATE_FILL;
      if (r.status === "Not clocked on") row.getCell(7).fill = MISS_FILL;
      if (r.notes) { row.getCell(9).value = r.notes; row.getCell(9).alignment = { wrapText: true, vertical: "top" }; }
      borderRow(row, 9);
    });

    // ---------------- Shifts ----------------
    var shifts = input.shifts || [];
    var ws = wb.addWorksheet("Shifts", { views: [{ state: "frozen", ySplit: 4 }] });
    ws.columns = [{ width: 18 }, { width: 13 }, { width: 40 }, { width: 11 }, { width: 13 }, { width: 13 }, { width: 10 }, { width: 11 }, { width: 13 }, { width: 12 }, { width: 40 }];
    title(ws, "Fireworks Timesheet — " + wk, "Clock on/off times from the time clock. Each finished shift is one job; pay = the worker's rate per job. Edit a time and the totals update.");
    header(ws, 4, ["Worker", "Date", "Venue", "SOS", "Clock on", "Clock off", "Hours", "Mins late", "Rate ($/job)", "Pay", "Gear missing / broken"]);
    var first = 5, n = Math.max(shifts.length, 1);
    var tHrs = 0, tPay = 0;
    for (var i = 0; i < n; i++) {
      var s = shifts[i], rn = first + i, row = ws.getRow(rn);
      if (s) {
        row.getCell(1).value = s.worker;
        row.getCell(2).value = s.date; row.getCell(2).numFmt = DATE;
        row.getCell(3).value = s.venue;
        if (s.sosAt) { row.getCell(4).value = s.sosAt; row.getCell(4).numFmt = TIME; } else row.getCell(4).value = s.sos || "";
        row.getCell(5).value = s.on; row.getCell(5).numFmt = TIME;
        if (s.off) { row.getCell(6).value = s.off; row.getCell(6).numFmt = TIME; }
        var hrs = s.off ? r2((serial(s.off) - serial(s.on)) * 24) : "";
        var late = s.sosAt ? Math.max(0, Math.round((serial(s.on) - serial(s.sosAt)) * 1440)) : "";
        var pay = s.off && isNum(s.rate) ? s.rate : 0;
        if (hrs !== "") tHrs += hrs; tPay += pay;
        row.getCell(7).value = { formula: 'IF(F' + rn + '="","",ROUND((F' + rn + '-E' + rn + ')*24,2))', result: hrs };
        row.getCell(8).value = { formula: 'IF(ISNUMBER(D' + rn + '),MAX(0,ROUND((E' + rn + '-D' + rn + ')*1440,0)),"")', result: late };
        if (isNum(s.rate)) row.getCell(9).value = s.rate;
        row.getCell(9).numFmt = MONEY;
        row.getCell(10).value = { formula: 'IF(OR(F' + rn + '="",I' + rn + '=""),0,I' + rn + ')', result: pay };
        row.getCell(10).numFmt = MONEY;
        row.getCell(7).numFmt = "0.00";
        if (late !== "" && late > 0) row.getCell(8).fill = LATE_FILL;
        if (s.gear) { row.getCell(11).value = s.gear; row.getCell(11).fill = MISS_FILL; row.getCell(11).alignment = { wrapText: true, vertical: "top" }; }
      }
      borderRow(row, 11);
    }
    var last = first + n - 1, tr = last + 1, trow = ws.getRow(tr);
    trow.getCell(1).value = "Total";
    trow.getCell(7).value = { formula: "SUM(G" + first + ":G" + last + ")", result: r2(tHrs) }; trow.getCell(7).numFmt = "0.00";
    trow.getCell(10).value = { formula: "SUM(J" + first + ":J" + last + ")", result: r2(tPay) }; trow.getCell(10).numFmt = MONEY;
    for (var c = 1; c <= 11; c++) { trow.getCell(c).font = { bold: true }; trow.getCell(c).fill = TOTAL_FILL; trow.getCell(c).border = BORDER; }

    // ---------------- Pay ----------------
    var ps = wb.addWorksheet("Pay", { views: [{ state: "frozen", ySplit: 4 }] });
    ps.columns = [{ width: 20 }, { width: 10 }, { width: 10 }, { width: 11 }, { width: 14 }, { width: 14 }];
    title(ps, "Pay — " + wk, "Jobs = finished shifts this week. Wages = jobs × rate per job.");
    header(ps, 4, ["Worker", "Jobs", "Hours", "Times late", "Rate ($/job)", "Wages"]);
    var names = (input.workers || []).slice().sort(function (a, b) { return a.localeCompare(b); });
    var rng = function (col) { return "Shifts!$" + col + "$" + first + ":$" + col + "$" + last; };
    var tJ = 0, tH = 0, tW = 0;
    names.forEach(function (nm, i) {
      var rn = 5 + i, row = ps.getRow(rn);
      var mine = shifts.filter(function (s) { return s.worker === nm; });
      var jobs = mine.filter(function (s) { return s.off; }).length;
      var hrs = r2(mine.reduce(function (a, s) { return a + (s.off ? r2((serial(s.off) - serial(s.on)) * 24) : 0); }, 0));
      var lates = mine.filter(function (s) { return s.sosAt && serial(s.on) - serial(s.sosAt) > 0.5 / 1440; }).length;
      var rate = input.rates ? input.rates[nm] : null;
      var wages = isNum(rate) ? jobs * rate : 0;
      tJ += jobs; tH += hrs; tW += wages;
      row.getCell(1).value = nm;
      row.getCell(2).value = { formula: 'COUNTIFS(' + rng("A") + ',A' + rn + ',' + rng("F") + ',"<>")', result: jobs };
      row.getCell(3).value = { formula: 'SUMIF(' + rng("A") + ',A' + rn + ',' + rng("G") + ')', result: hrs }; row.getCell(3).numFmt = "0.00";
      row.getCell(4).value = { formula: 'COUNTIFS(' + rng("A") + ',A' + rn + ',' + rng("H") + ',">0")', result: lates };
      if (isNum(rate)) row.getCell(5).value = rate;
      row.getCell(5).numFmt = MONEY;
      row.getCell(6).value = { formula: 'IF(E' + rn + '="",0,B' + rn + '*E' + rn + ')', result: wages }; row.getCell(6).numFmt = MONEY;
      borderRow(row, 6);
    });
    var pl = 4 + Math.max(names.length, 1), pt = ps.getRow(pl + 1);
    pt.getCell(1).value = "Total";
    pt.getCell(2).value = { formula: "SUM(B5:B" + pl + ")", result: tJ };
    pt.getCell(3).value = { formula: "SUM(C5:C" + pl + ")", result: r2(tH) }; pt.getCell(3).numFmt = "0.00";
    pt.getCell(4).value = { formula: "SUM(D5:D" + pl + ")", result: names.reduce(function (a, nm) { return a + shifts.filter(function (s) { return s.worker === nm && s.sosAt && serial(s.on) - serial(s.sosAt) > 0.5 / 1440; }).length; }, 0) };
    pt.getCell(6).value = { formula: "SUM(F5:F" + pl + ")", result: r2(tW) }; pt.getCell(6).numFmt = MONEY;
    for (var k = 1; k <= 6; k++) { pt.getCell(k).font = { bold: true }; pt.getCell(k).fill = TOTAL_FILL; pt.getCell(k).border = BORDER; }

    wb.views = [{ activeTab: 0 }];
    return wb;
  }

  if (typeof module !== "undefined" && module.exports) module.exports = build;
  else root.buildFireworksWorkbook = build;
})(typeof window !== "undefined" ? window : this);
