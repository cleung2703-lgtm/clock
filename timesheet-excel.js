/* Builds the weekly timesheet workbook in the same layout as Warehouse_Timesheet.xlsx.
   Sheets: Shifts, Hours per worker, Workers. Live Excel formulas, with cached results so
   previews (and phones) show numbers before Excel recalculates.

   input = {
     title: "Warehouse Timesheet",
     weekLabel: "Mon 23 Nov – Sun 29 Nov 2026",
     workers: ["Abdul", ...],                       // names for the Workers sheet / summary
     shifts: [{ worker, date, on, off }]           // date/on/off: Date objects holding Sydney
   }                                                //  wall-clock time in their UTC fields; off may be null
*/
(function (root) {
  var HEADER_FILL = { type: "pattern", pattern: "solid", fgColor: { argb: "FF3F3F3F" } };
  var TOTAL_FILL = { type: "pattern", pattern: "solid", fgColor: { argb: "FFDDEBF7" } };
  var THIN = { style: "thin", color: { argb: "FFBFBFBF" } };
  var BORDER = { top: THIN, left: THIN, bottom: THIN, right: THIN };

  function r2(n) { return Math.round(n * 100) / 100; }
  function serial(d) { return d.getTime() / 86400000 + 25569; } // Excel serial (1900 system)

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

  function build(ExcelJS, input) {
    var wb = new ExcelJS.Workbook();
    wb.creator = "Clock on + off";
    wb.created = new Date();

    var workers = input.workers.slice();
    input.shifts.forEach(function (s) { if (workers.indexOf(s.worker) < 0) workers.push(s.worker); });
    workers.sort(function (a, b) { return a.localeCompare(b); });

    var shifts = input.shifts.slice().sort(function (a, b) {
      return a.worker.localeCompare(b.worker) || a.on - b.on;
    });

    // ---------------- Shifts ----------------
    var ws = wb.addWorksheet("Shifts", { views: [{ state: "frozen", ySplit: 4 }] });
    ws.columns = [
      { width: 20 }, { width: 14 }, { width: 18 }, { width: 18 }, { width: 13 }, { width: 15 }, { width: 13 }, { width: 14 }
    ];
    var types = input.shiftTypes || [];
    ws.getCell("A1").value = (input.title || "Warehouse Timesheet") + (input.weekLabel ? " — " + input.weekLabel : "");
    ws.getCell("A1").font = { bold: true, size: 14 };
    ws.getCell("A2").value = "Clock on/off times come from the iPad time clock (Manager → Download Excel). Shifts over 8 hours have a 30 minute unpaid break taken off automatically.";
    ws.getCell("A2").font = { size: 10, color: { argb: "FF595959" } };
    header(ws, 4, ["Worker", "Date", "Clock on", "Clock off", "Shift hours", "Unpaid break (hrs)", "Paid hours"].concat(types.length ? ["Shift type"] : []));

    var first = 5;
    var rows = Math.max(shifts.length, 1);
    for (var i = 0; i < rows; i++) {
      var s = shifts[i];
      var n = first + i;
      var row = ws.getRow(n);
      var hrs = null, brk = null, paid = null;
      if (s) {
        row.getCell(1).value = s.worker;
        row.getCell(2).value = s.date;
        row.getCell(3).value = s.on;
        if (s.off) row.getCell(4).value = s.off;
        if (s.off) {
          hrs = r2((serial(s.off) - serial(s.on)) * 24);
          brk = hrs > 8 ? 0.5 : 0;
          paid = r2(hrs - brk);
        }
      }
      row.getCell(5).value = { formula: 'IF(OR(C' + n + '="",D' + n + '=""),"",ROUND((D' + n + '-C' + n + ')*24,2))', result: hrs === null ? "" : hrs };
      row.getCell(6).value = { formula: 'IF(E' + n + '="","",IF(E' + n + '>8,0.5,0))', result: brk === null ? "" : brk };
      row.getCell(7).value = { formula: 'IF(E' + n + '="","",E' + n + '-F' + n + ')', result: paid === null ? "" : paid };

      if (types.length) {
        row.getCell(8).value = s && s.area ? s.area : null;
        row.getCell(8).border = BORDER;
        row.getCell(8).font = { size: 10 };
      }
      for (var c = 1; c <= 7; c++) {
        var cell = row.getCell(c);
        cell.border = BORDER;
        cell.font = { size: 10, bold: c === 1 || c === 7 };
      }
      row.getCell(2).numFmt = "ddd d mmm";
      row.getCell(3).numFmt = "d/mm h:mm AM/PM";
      row.getCell(4).numFmt = "d/mm h:mm AM/PM";
      [5, 6, 7].forEach(function (c) { row.getCell(c).numFmt = "0.00"; row.getCell(c).alignment = { horizontal: "right" }; });
      if (s && !s.off) {
        row.getCell(4).value = null;
        row.getCell(4).note = "Still clocked on when this was downloaded";
      }
    }
    var last = first + rows - 1;
    var tot = ws.getRow(last + 1);
    tot.getCell(4).value = "Total";
    tot.getCell(4).font = { bold: true, size: 11 };
    var sums = { E: 0, F: 0, G: 0 };
    shifts.forEach(function (s) {
      if (!s.off) return;
      var h = r2((serial(s.off) - serial(s.on)) * 24), b = h > 8 ? 0.5 : 0;
      sums.E += h; sums.F += b; sums.G += h - b;
    });
    ["E", "F", "G"].forEach(function (col, k) {
      var cell = tot.getCell(5 + k);
      cell.value = { formula: "SUM(" + col + first + ":" + col + last + ")", result: r2(sums[col]) };
      cell.font = { bold: true, size: 11 };
      cell.fill = TOTAL_FILL;
      cell.border = BORDER;
      cell.numFmt = "0.00";
    });
    ws.pageSetup = { orientation: "landscape", fitToPage: true, fitToWidth: 1, fitToHeight: 0 };
    ws.dataValidations.add("A" + first + ":A" + last, {
      type: "list", allowBlank: true, formulae: ["'Workers'!$A$2:$A$" + (workers.length + 1)]
    });

    // ---------------- Hours per worker ----------------
    var hp = wb.addWorksheet("Hours per worker", { views: [{ state: "frozen", ySplit: 4 }] });
    hp.columns = [{ width: 20 }, { width: 10 }, { width: 13 }, { width: 16 }, { width: 13 }].concat(types.map(function () { return { width: 16 }; }));
    hp.getCell("A1").value = "Hours per worker" + (input.weekLabel ? " — " + input.weekLabel : "");
    hp.getCell("A1").font = { bold: true, size: 14 };
    header(hp, 4, ["Worker", "Shifts", "Shift hours", "Unpaid breaks (hrs)", "Paid hours"].concat(types.map(function (t) { return t + " paid hrs"; })));
    var hFirst = 5;
    workers.forEach(function (name, idx) {
      var n = hFirst + idx;
      var row = hp.getRow(n);
      var mine = shifts.filter(function (s) { return s.worker === name && s.off; });
      var cnt = 0, h = 0, b = 0;
      mine.forEach(function (s) {
        var x = r2((serial(s.off) - serial(s.on)) * 24);
        if (x > 0) cnt++;
        h += x; b += x > 8 ? 0.5 : 0;
      });
      row.getCell(1).value = { formula: "Workers!A" + (idx + 2), result: name };
      row.getCell(2).value = { formula: 'COUNTIFS(Shifts!$A:$A,A' + n + ',Shifts!$E:$E,">0")', result: cnt };
      row.getCell(3).value = { formula: "SUMIFS(Shifts!$E:$E,Shifts!$A:$A,A" + n + ")", result: r2(h) };
      row.getCell(4).value = { formula: "SUMIFS(Shifts!$F:$F,Shifts!$A:$A,A" + n + ")", result: r2(b) };
      row.getCell(5).value = { formula: "SUMIFS(Shifts!$G:$G,Shifts!$A:$A,A" + n + ")", result: r2(h - b) };
      types.forEach(function (t, ti) {
        var tp = 0;
        mine.forEach(function (s) { if (s.area === t) { var x = r2((serial(s.off) - serial(s.on)) * 24); tp += x - (x > 8 ? 0.5 : 0); } });
        var cell = row.getCell(6 + ti);
        cell.value = { formula: 'SUMIFS(Shifts!$G:$G,Shifts!$A:$A,A' + n + ',Shifts!$H:$H,"' + t.replace(/"/g, '""') + '")', result: r2(tp) };
        cell.border = BORDER; cell.font = { size: 10 }; cell.numFmt = "0.00"; cell.alignment = { horizontal: "right" };
      });
      for (var c = 1; c <= 5; c++) {
        var cell = row.getCell(c);
        cell.border = BORDER;
        cell.font = { size: 10, bold: c === 1 || c === 5 };
        if (c > 1) { cell.alignment = { horizontal: "right" }; cell.numFmt = c === 2 ? "0" : "0.00"; }
      }
    });
    var hLast = hFirst + workers.length - 1;
    var ht = hp.getRow(hLast + 1);
    ht.getCell(1).value = "Total";
    ht.getCell(1).font = { bold: true, size: 11 };
    var hTot = [0, 0, 0, 0];
    shifts.forEach(function (s) {
      if (!s.off) return;
      var x = r2((serial(s.off) - serial(s.on)) * 24), b = x > 8 ? 0.5 : 0;
      if (x > 0) hTot[0]++;
      hTot[1] += x; hTot[2] += b; hTot[3] += x - b;
    });
    types.forEach(function (t, ti) {
      var col = String.fromCharCode(70 + ti), tt = 0;
      shifts.forEach(function (s) { if (s.off && s.area === t) { var x = r2((serial(s.off) - serial(s.on)) * 24); tt += x - (x > 8 ? 0.5 : 0); } });
      var cell = ht.getCell(6 + ti);
      cell.value = { formula: "SUM(" + col + hFirst + ":" + col + hLast + ")", result: r2(tt) };
      cell.font = { bold: true, size: 11 }; cell.fill = TOTAL_FILL; cell.border = BORDER; cell.numFmt = "0.00";
    });
    ["B", "C", "D", "E"].forEach(function (col, k) {
      var cell = ht.getCell(2 + k);
      cell.value = { formula: "SUM(" + col + hFirst + ":" + col + hLast + ")", result: r2(hTot[k]) };
      cell.font = { bold: true, size: 11 };
      cell.fill = TOTAL_FILL;
      cell.border = BORDER;
      cell.numFmt = k === 0 ? "0" : "0.00";
    });

    hp.pageSetup = { orientation: "portrait", fitToPage: true, fitToWidth: 1, fitToHeight: 0 };

    // ---------------- Workers ----------------
    var wk = wb.addWorksheet("Workers");
    wk.columns = [{ width: 22 }];
    var h1 = wk.getCell("A1");
    h1.value = "Worker";
    h1.font = { bold: true, size: 11, color: { argb: "FFFFFFFF" } };
    h1.fill = HEADER_FILL;
    workers.forEach(function (name, idx) { wk.getCell("A" + (idx + 2)).value = name; });

    // Ask Excel to recalculate everything on open
    wb.calcProperties = { fullCalcOnLoad: true };
    return wb;
  }

  if (typeof module !== "undefined" && module.exports) module.exports = build;
  else root.buildTimesheetWorkbook = build;
})(this);
