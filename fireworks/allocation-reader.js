/* Reads the Sydney Fireworks "Staff Allocation" workbook.
   Every tab with a header row containing Day, SOS, Venue and Staff is a week roster:
     row 1  title, e.g. "Sydney Fireworks - Staff Allocation - Mon 30 Nov to Sun 6 Dec 2026"
     row 4  headers: Day | SOS (On Site) | Venue | Job | Staff | Confirmed | ...
     rows   one job per row; the Day cell is merged down over that day's jobs
   Reading stops at the "DRY ICE ORDER" / "WAGES" blocks under the roster.
   Other tabs (Availability, Arrival Rules, Staff Guide, Lists...) are ignored.

   readAllocation(XLSX, arrayBuffer) ->
     { weeks: [{ weekStart:"2026-11-30", sheet, title, jobs:[{ date, sos, sosMin, venue, job, staff, row }], unassigned }],
       skipped: [sheet names that aren't rosters] }
   XLSX is SheetJS (window.XLSX in the browser, require("xlsx") in Node). */
(function (root) {
  "use strict";
  var MONTHS = { jan:1, feb:2, mar:3, apr:4, may:5, jun:6, jul:7, aug:8, sep:9, oct:10, nov:11, dec:12 };
  var NOT_PEOPLE = /^(machine only|tbc|tba|-|n\/?a|none|no crew( needed)?|\?+)$/i;

  function txt(v) {
    if (v == null) return "";
    if (v instanceof Date) return v.toISOString();
    return String(v).replace(/\s+/g, " ").trim();
  }
  function pad2(n) { return (n < 10 ? "0" : "") + n; }
  function ymd(y, m, d) { return y + "-" + pad2(m) + "-" + pad2(d); }
  function mondayOf(k) {
    var p = k.split("-").map(Number); var t = Date.UTC(p[0], p[1] - 1, p[2]);
    var dow = new Date(t).getUTCDay(); var m = new Date(t - ((dow + 6) % 7) * 86400000);
    return ymd(m.getUTCFullYear(), m.getUTCMonth() + 1, m.getUTCDate());
  }

  /* "5:30pm", "5pm", "17:30", "5.30pm", Excel time fraction 0.729 -> minutes after midnight; null if not a time */
  function parseTime(v) {
    if (typeof v === "number" && isFinite(v)) {
      var f = v % 1; if (f < 0) f += 1;
      var mins = Math.round(f * 1440);
      return mins >= 0 && mins < 1440 ? mins : null;
    }
    if (v instanceof Date) return v.getUTCHours() * 60 + v.getUTCMinutes();
    var s = txt(v).toLowerCase().replace(/\s+/g, "");
    var m = s.match(/^(\d{1,2})(?:[:.](\d{2}))?(am|pm)?$/);
    if (!m) return null;
    var h = +m[1], mi = m[2] ? +m[2] : 0;
    if (mi > 59) return null;
    if (m[3]) { if (h < 1 || h > 12) return null; h = h % 12 + (m[3] === "pm" ? 12 : 0); }
    else if (!m[2] || h > 23) return null; // a bare "5" isn't clear enough
    return h * 60 + mi;
  }
  function timeLabel(mins) {
    var h = Math.floor(mins / 60), mi = mins % 60, h12 = h % 12 || 12;
    return h12 + (mi ? ":" + pad2(mi) : "") + (h < 12 ? "am" : "pm");
  }

  /* "Friday 4th Dec" + title years -> "2026-12-04" */
  function parseDay(v, ctx) {
    if (v instanceof Date) return ymd(v.getUTCFullYear(), v.getUTCMonth() + 1, v.getUTCDate());
    var s = txt(v).toLowerCase();
    var m = s.match(/(\d{1,2})(?:st|nd|rd|th)?\s+([a-z]{3})[a-z]*/);
    if (!m || !MONTHS[m[2]]) return null;
    var d = +m[1], mo = MONTHS[m[2]];
    var y = ctx.year;
    if (ctx.wraps) y = mo === 12 ? ctx.year - 1 : ctx.year; // "Mon 28 Dec to Sun 3 Jan 2027"
    return ymd(y, mo, d);
  }

  function findHeader(rows) {
    for (var r = 0; r < Math.min(rows.length, 15); r++) {
      var cols = {};
      (rows[r] || []).forEach(function (v, c) {
        var t = txt(v).toLowerCase();
        if (!t) return;
        if (t === "day" || t === "date") cols.day = c;
        else if (/^sos\b|on site/.test(t)) cols.sos = c;
        else if (t === "venue") cols.venue = c;
        else if (/^staff\b/.test(t)) cols.staff = c;
        else if (t === "job" || t === "jobs" || t === "package") cols.job = c;
        else if (/^venue \(helper\)/.test(t)) cols.venueGroup = c;
      });
      if (cols.day != null && cols.sos != null && cols.venue != null && cols.staff != null) { cols.row = r; return cols; }
    }
    return null;
  }

  function splitStaff(s) {
    return s.split(/\s*(?:,|&|\+|\/|\band\b|\n)\s*/i).map(function (x) { return x.trim(); })
      .filter(function (x) { return x && !NOT_PEOPLE.test(x); });
  }

  function readSheet(XLSX, ws, name) {
    var rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: true });
    var H = findHeader(rows);
    if (!H) return null;
    var title = "";
    for (var t = 0; t < H.row; t++) { var tt = txt((rows[t] || [])[0]); if (tt) { title = tt; break; } }
    var years = (title.match(/\b20\d\d\b/g) || []).map(Number);
    var year = years.length ? years[years.length - 1] : new Date().getFullYear();
    var ctx = { year: year, wraps: /\bdec/i.test(title) && /\bjan/i.test(title) && years.length < 2 };
    if (ctx.wraps === false && years.length >= 2) ctx.year = years[years.length - 1];

    var jobs = [], unassigned = 0, day = null;
    for (var r = H.row + 1; r < rows.length; r++) {
      var row = rows[r] || [];
      var a = txt(row[H.day]);
      if (/^(dry ice order|wages|pay summary|week total)/i.test(a)) break;
      if (a) { var d = parseDay(row[H.day], ctx); if (d) day = d; }
      var venue = txt(row[H.venue]);
      if (!venue || !day || /^no jobs? booked/i.test(venue)) continue;
      var sosRaw = row[H.sos];
      var sosMin = parseTime(sosRaw);
      var sos = sosMin != null ? timeLabel(sosMin) : (txt(sosRaw) || "TBC");
      var job = H.job != null ? txt(row[H.job]) : "";
      var group = H.venueGroup != null ? txt(row[H.venueGroup]) : "";
      var staffCell = txt(row[H.staff]);
      var people = staffCell ? splitStaff(staffCell) : [];
      if (!people.length) {
        unassigned++;
        jobs.push({ date: day, sos: sos, sosMin: sosMin, venue: venue, job: job, group: group, staff: "", note: staffCell, row: r + 1 });
        continue;
      }
      people.forEach(function (p) {
        jobs.push({ date: day, sos: sos, sosMin: sosMin, venue: venue, job: job, group: group, staff: p, row: r + 1 });
      });
    }
    var rates = readRates(rows);
    if (!jobs.length) return { sheet: name, title: title, weeks: [], rates: rates };
    var byWeek = {};
    jobs.forEach(function (j) { var w = mondayOf(j.date); (byWeek[w] = byWeek[w] || []).push(j); });
    return {
      sheet: name, title: title, rates: rates,
      newest: Object.keys(byWeek).sort().pop(),
      weeks: Object.keys(byWeek).map(function (w) {
        var list = byWeek[w];
        return { weekStart: w, sheet: name, title: title, jobs: list,
          unassigned: list.filter(function (j) { return !j.staff; }).length };
      })
    };
  }

  /* Pay rates per person from the tab's PAY SUMMARY table (Staff | Jobs | Pay rate ...).
     Falls back to the blue name rows of the WAGES block (name in Day column, rate in "Pay rate"). */
  function readRates(rows) {
    var out = {}, r, c;
    for (r = 0; r < rows.length; r++) {
      if (!/^pay summary/i.test(txt((rows[r] || [])[0]))) continue;
      for (var h = r + 1; h < Math.min(rows.length, r + 4); h++) {
        var hr = (rows[h] || []).map(function (v) { return txt(v).toLowerCase(); });
        var ns = hr.indexOf("staff"), rc = -1;
        for (c = 0; c < hr.length; c++) if (/^pay rate/.test(hr[c])) { rc = c; break; }
        if (ns < 0 || rc < 0) continue;
        for (var k = h + 1; k < rows.length; k++) {
          var nm = txt((rows[k] || [])[ns]);
          if (!nm || /^total/i.test(nm)) break;
          var v = Number((rows[k] || [])[rc]);
          if (isFinite(v) && v > 0) out[nm] = v;
        }
        return out;
      }
    }
    for (r = 0; r < rows.length; r++) {
      if (!/^wages\b/i.test(txt((rows[r] || [])[0]))) continue;
      var hdr = -1, cols = null;
      for (var j = r + 1; j < Math.min(rows.length, r + 5); j++) {
        var lr = (rows[j] || []).map(function (v) { return txt(v).toLowerCase(); });
        var pc = -1; for (c = 0; c < lr.length; c++) if (/^pay rate/.test(lr[c])) pc = c;
        if (pc >= 0) { hdr = j; cols = pc; break; }
      }
      if (hdr < 0) return out;
      for (var q = hdr + 1; q < rows.length; q++) {
        var a = txt((rows[q] || [])[0]);
        if (/^(week total|pay summary)/i.test(a)) break;
        var rate = Number((rows[q] || [])[cols]);
        if (a && !txt((rows[q] || [])[1]) && isFinite(rate) && rate > 0 && !/^(mon|tue|wed|thu|fri|sat|sun)\b/i.test(a)) out[a] = rate;
      }
      return out;
    }
    return out;
  }

  function readAllocation(XLSX, data) {
    var wb = XLSX.read(data, { type: "array", cellDates: true });
    var weeks = {}, skipped = [], rateTabs = [];
    wb.SheetNames.forEach(function (name) {
      var res = readSheet(XLSX, wb.Sheets[name], name);
      if (!res) { skipped.push(name); return; }
      if (res.rates && Object.keys(res.rates).length) rateTabs.push({ newest: res.newest || "", rates: res.rates });
      res.weeks.forEach(function (w) {
        // the same week on two tabs: keep the tab with more jobs
        if (!weeks[w.weekStart] || weeks[w.weekStart].jobs.length < w.jobs.length) weeks[w.weekStart] = w;
      });
    });
    var list = Object.keys(weeks).sort().reverse().map(function (k) { return weeks[k]; });
    // newest tab's rate wins; older tabs fill in anyone missing
    var rates = {};
    rateTabs.sort(function (a, b) { return a.newest < b.newest ? 1 : -1; }).forEach(function (t) {
      Object.keys(t.rates).forEach(function (n) { if (rates[n] == null) rates[n] = t.rates[n]; });
    });
    return { weeks: list, skipped: skipped, rates: rates };
  }

  /* Which physical venue a job is at, so two rooms at one venue count as one trip:
     "Curzon S.V" and "Curzon G.B" -> "curzon"; "Highline Sky" and "Highline E.B" -> "highline";
     "Doltone S.W L.M" -> "doltone s.w" (Doltone, Le Montage, The ..., Pier One etc. keep two words). */
  var TWO_WORD = /^(doltone|le|the|pier|bella|camden|four|luna|manly|springfield|sergeants|victoria|conca|hillsong|waldara|brighton)$/i;
  function venueKey(v) {
    var s = txt(v).replace(/^\((day job|delivery)\)\s*/i, "").replace(/^tbc\s*-\s*/i, "");
    s = s.split(" / ")[0].replace(/\([^)]*\)/g, " ").replace(/\s+/g, " ").trim();
    if (/^outdoor show/i.test(s)) return s.toLowerCase();
    var w = s.split(" ");
    return w.slice(0, TWO_WORD.test(w[0]) ? 2 : 1).join(" ").toLowerCase();
  }

  var api = { readAllocation: readAllocation, parseTime: parseTime, timeLabel: timeLabel, venueKey: venueKey };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.AllocationReader = api;
})(typeof window !== "undefined" ? window : this);
