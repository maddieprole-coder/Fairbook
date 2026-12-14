/*
 * Combine: stacks the Client tab of every site workbook into one sheet.
 * Each site block keeps its title row, header row, employee rows and total row.
 * Every row gets fresh formulas for its new position, and every total row adds up its own block.
 *
 * Output columns (A to BC):
 *   A-F   Cost Centre, Emp No, First Name, Surname, Site, Site details
 *   4 weeks of 7 days, each followed by BASIC WK n HOURS (=SUM of the days), RATE £, TOTAL £ (=hours × rate)
 *   HOL PAY HOURS, HOL PAY RATE £, HOL PAY TOTAL £ (=rate × hours), MEMO AMOUNT £, Statutory Redundancy Pay,
 *   BASIC WK 1–4 HOURS, BASIC WK 1–4 TOTAL £, BASIC INC HOL WK 1–4 HOURS, BASIC + HOL + MEMO WK 1–4 TOTAL £
 */
(function (root) {
  'use strict';

  var ID = ['Cost Centre', 'Emp No', 'First Name', 'Surname', 'Site', 'Site details e.g. Supervisor, cover, room cleans, window cleaner'];
  var ID_RE = [/cost\s*cent/i, /emp(loyee)?\.?\s*(no|num|#)/i, /first\s*name|forename/i, /surname|last\s*name/i, /^site$|^site\s*(name)?$/i, /site\s*details|job|role|position/i];
  var TAIL = ['HOL PAY HOURS', 'HOL PAY RATE £', 'HOL PAY TOTAL £', 'MEMO AMOUNT £', 'Statutory Redundancy Pay', 'BASIC WK 1–4 HOURS', 'BASIC WK 1–4 TOTAL £', 'BASIC INC HOL WK 1–4 HOURS', 'BASIC + HOL + MEMO WK 1–4 TOTAL £'];

  function colName(c) { var s = ''; c++; while (c > 0) { var m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; }

  // output column numbers
  var OUT = (function () {
    var o = { days: [], wkHours: [], wkRate: [], wkTotal: [] }, c = 6;
    for (var w = 0; w < 4; w++) {
      var d = []; for (var i = 0; i < 7; i++) d.push(c++);
      o.days.push(d); o.wkHours.push(c++); o.wkRate.push(c++); o.wkTotal.push(c++);
    }
    o.holHours = c++; o.holRate = c++; o.holPay = c++; o.memo = c++; o.red = c++;
    o.allHours = c++; o.allPay = c++; o.incHolHours = c++; o.grand = c++;
    o.last = c - 1;
    return o;
  })();
  var RATE_COLS = OUT.wkRate.concat([OUT.holRate]);
  var MONEY_COLS = OUT.wkRate.concat(OUT.wkTotal, [OUT.holRate, OUT.holPay, OUT.memo, OUT.red, OUT.allPay, OUT.grand]);

  function clean(s) { return String(s == null ? '' : s).replace(/[\r\n]+/g, ' ').replace(/\s+/g, ' ').trim(); }
  function cellText(c) {
    if (!c) return '';
    if (c.w != null && c.t !== 'n') return clean(c.w);
    if (c.v instanceof Date) return clean(c.w || c.v.toDateString());
    return clean(c.w != null ? c.w : c.v);
  }
  function blankCell(c) { return !c || c.v == null || (typeof c.v === 'string' && !c.v.trim()); }

  // Works out where each column is in one workbook's header row.
  function mapHeader(XLSX, ws, hr, lastCol) {
    var h = []; for (var c = 0; c <= lastCol; c++) h[c] = cellText(ws[XLSX.utils.encode_cell({ r: hr, c: c })]);
    // the row above can hold the top half of a two-row header
    var up = []; for (c = 0; c <= lastCol; c++) up[c] = hr > 0 ? cellText(ws[XLSX.utils.encode_cell({ r: hr - 1, c: c })]) : '';
    var full = h.map(function (x, i) { return /wk|hol|memo|basic/i.test(x) || !up[i] ? x : (up[i] + ' ' + x); });
    var m = { id: [], weeks: [], hol: {}, header: h };
    ID_RE.forEach(function (re, i) {
      var f = -1; for (var k = 0; k < Math.min(full.length, 10); k++) if (re.test(full[k]) && m.id.indexOf(k) < 0) { f = k; break; }
      m.id[i] = f >= 0 ? f : (i < full.length ? i : -1);
    });
    var wk = {};
    full.forEach(function (x, i) {
      var t = x.replace(/\s+/g, ' ');
      var g = t.match(/w(ee)?k\s*(\d)(?!\s*[-–—]\s*\d)/i);
      if (g && !/hol|inc/i.test(t)) {
        var n = +g[2]; wk[n] = wk[n] || {};
        if (/hour|hrs/i.test(t)) wk[n].hours = i; else if (/rate/i.test(t)) wk[n].rate = i; else if (/total|£|pay/i.test(t)) wk[n].total = i;
        return;
      }
      if (/hol/i.test(t) && !/inc|basic|memo/i.test(t)) {
        if (/hour|hrs/i.test(t)) m.hol.hours = i; else if (/rate/i.test(t)) m.hol.rate = i; else if (/total|pay|£/i.test(t)) m.hol.pay = i;
      } else if (/memo/i.test(t) && !/basic/i.test(t)) m.hol.memo = i;
      else if (/redundan/i.test(t)) m.hol.red = i;
      else if (/inc\s*hol/i.test(t) && /hour|hrs/i.test(t)) m.hol.incHolHours = i;
      else if (/hol/i.test(t) && /memo/i.test(t)) m.hol.grand = i;
      else if (/w(ee)?k\s*1\s*[-–—]\s*4/i.test(t) && /hour|hrs/i.test(t)) m.hol.allHours = i;
      else if (/w(ee)?k\s*1\s*[-–—]\s*4/i.test(t) && /total|£|pay/i.test(t)) m.hol.allPay = i;
    });
    Object.keys(wk).sort().forEach(function (n) {
      var w = wk[n]; if (w.hours == null) return;
      // the 7 columns before the weekly hours are the days
      var days = []; for (var d = Math.max(0, w.hours - 7); d < w.hours; d++) days.push(d);
      m.weeks.push({ n: +n, days: days, hours: w.hours, rate: w.rate, total: w.total });
    });
    return m;
  }

  function isHeaderRow(XLSX, ws, r, lastCol) {
    var a = 0, hits = 0;
    for (var c = 0; c <= Math.min(lastCol, 12); c++) {
      var t = cellText(ws[XLSX.utils.encode_cell({ r: r, c: c })]);
      if (!t) continue; a++;
      if (/cost\s*cent|emp(loyee)?\.?\s*no|first\s*name|surname/i.test(t)) hits++;
    }
    return hits >= 2 && a >= 3;
  }

  // Rows that hold cells, ignoring cells far below the table (a stray formula on row 1,048,502 and the like).
  function usedRows(XLSX, ws) {
    var rows = {};
    Object.keys(ws).forEach(function (k) { if (k.charAt(0) === '!') return; var r = XLSX.utils.decode_cell(k).r; if (!blankCell(ws[k]) || ws[k].f) rows[r] = 1; });
    var list = Object.keys(rows).map(Number).sort(function (a, b) { return a - b; });
    for (var i = 1; i < list.length; i++) if (list[i] - list[i - 1] > 1000) { list = list.slice(0, i); break; }
    return list;
  }

  function findClientSheet(wb) {
    var names = wb.SheetNames;
    return names.filter(function (n) { return /client/i.test(n); })[0] || names.filter(function (n) { return !/summary|checker|maddie|payroll/i.test(n); })[0] || names[0];
  }

  // Reads one workbook's Client tab into blocks: { title, header, rows: [cells], total: label|null }
  function readBook(XLSX, wb, sheetName) {
    sheetName = sheetName || findClientSheet(wb);
    var ws = wb.Sheets[sheetName], out = { sheet: sheetName, blocks: [], notes: [] };
    if (!ws || !ws['!ref']) { out.notes.push('No ' + (sheetName || 'Client') + ' tab found.'); return out; }
    var rng = XLSX.utils.decode_range(ws['!ref']), lastCol = Math.min(rng.e.c, 120);
    var used = usedRows(XLSX, ws);
    if (!used.length) return out;
    var lastRow = used[used.length - 1];
    var heads = [];
    for (var r = rng.s.r; r <= lastRow; r++) if (isHeaderRow(XLSX, ws, r, lastCol)) heads.push(r);
    if (!heads.length) { out.notes.push('No header row with Cost Centre / Emp No / First Name / Surname found on ' + sheetName + '.'); return out; }
    var map = null;
    var get = function (r, c) { return c == null || c < 0 ? null : ws[XLSX.utils.encode_cell({ r: r, c: c })]; };
    var rowBlank = function (r) { for (var c = 0; c <= lastCol; c++) if (!blankCell(get(r, c))) return false; return true; };
    var onlyLabel = function (r) { // a title or other label row: text in the first columns only, no hours
      if (rowBlank(r)) return false;
      for (var c = 6; c <= lastCol; c++) if (!blankCell(get(r, c))) return false;
      return true;
    };
    heads.forEach(function (hr, i) {
      var m = mapHeader(XLSX, ws, hr, lastCol);
      if (m.weeks.length < 4 && map) m = map; // keep the first good map for odd headers
      if (!map && m.weeks.length >= 4) map = m;
      var prevEnd = i ? heads[i - 1] : rng.s.r - 1;
      // title: the nearest label row above the header (up to 2 rows up)
      var title = null, titleRow = null;
      for (var u = hr - 1; u > prevEnd && u >= hr - 2; u--) {
        if (rowBlank(u)) continue;
        var tx = ''; for (var c0 = 0; c0 < 6 && !tx; c0++) tx = cellText(get(u, c0));
        if (onlyLabel(u) && !/\btotal\b/i.test(tx)) { title = tx; titleRow = u; }
        break;
      }
      var end = i + 1 < heads.length ? heads[i + 1] - 1 : lastRow;
      var b = { title: title, titleRow: titleRow, headerRow: hr, map: m, rows: [], total: null, totalRow: null, skipped: [] };
      for (var r2 = hr + 1; r2 <= end; r2++) {
        var a = cellText(get(r2, m.id[0])) || cellText(get(r2, 0));
        var emp = cellText(get(r2, m.id[1]));
        if (b.total == null && /\btotal\b/i.test(a) && !emp) { b.total = a; b.totalRow = r2; continue; }
        if (rowBlank(r2)) continue;
        if (b.total != null) {
          // after the total: the next block's title, or something left out
          var next = heads[i + 1];
          if (next != null && r2 >= next - 2 && onlyLabel(r2)) continue;
          if (emp || cellText(get(r2, m.id[2]))) b.skipped.push(r2 + 1);
          continue;
        }
        if (heads[i + 1] != null && r2 >= heads[i + 1] - 2 && onlyLabel(r2)) continue; // next block's title (no total row)
        b.rows.push(r2);
      }
      if (b.skipped.length) out.notes.push((b.title || 'A block') + ': row' + (b.skipped.length > 1 ? 's ' : ' ') + b.skipped.join(', ') + ' come after the total and were left out.');
      out.blocks.push(b);
    });
    out.ws = ws;
    // the day labels (Sat 14th November …), from the first good header
    var good = out.blocks.filter(function (b) { return b.map.weeks.length >= 4; })[0];
    out.dayLabels = good ? good.map.weeks.slice(0, 4).map(function (w) { return w.days.map(function (c) { return dayLabel(get(good.headerRow, c)); }); }) : null;
    return out;
  }
  function dayLabel(c) {
    if (!c) return '';
    if (c.v instanceof Date) {
      var d = c.v, n = d.getDate(), th = (n % 10 === 1 && n !== 11) ? 'st' : (n % 10 === 2 && n !== 12) ? 'nd' : (n % 10 === 3 && n !== 13) ? 'rd' : 'th';
      return ['Sun', 'Mon', 'Tues', 'Wed', 'Thurs', 'Fri', 'Sat'][d.getDay()] + ' ' + n + th + ' ' + ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'][d.getMonth()];
    }
    return cellText(c);
  }

  // ---------- styles (copied from the layout of the combined payroll sheet) ----------
  var HOURS_FMT = '0.00', MONEY_FMT = '"£"#,##0.00';
  var grey = { style: 'thin', color: { rgb: '7F7F7F' } };
  var BOX = { top: grey, bottom: grey, left: grey, right: grey };
  var ROW_H = { title: 26, head: 36, data: 14.25, total: 26 };
  function solid(rgb) { return { patternType: 'solid', fgColor: { rgb: rgb }, bgColor: { rgb: rgb } }; }
  // the look of one cell: kind is title | head | data | total, oc the output column
  function styleFor(kind, oc) {
    var money = MONEY_COLS.indexOf(oc) >= 0 && oc !== OUT.allPay, rate = RATE_COLS.indexOf(oc) >= 0;
    var s = { border: BOX };
    if (kind === 'title' || (kind === 'total' && oc < 6)) {
      s.font = { name: 'Calibri', sz: 20, bold: true, color: { rgb: '000000' } };
      s.fill = solid('C5E0B3'); s.alignment = { vertical: 'center' };
      // the name runs across the first cells, so no lines between them
      s.border = { top: grey, bottom: grey, left: oc === 0 ? grey : undefined, right: (kind === 'title' ? oc === OUT.last : oc === 5) ? grey : undefined };
      return s;
    }
    if (kind === 'total') {
      s.font = { name: 'Calibri', sz: 11, bold: true, color: { rgb: '000000' } };
      s.fill = solid('C5E0B3'); s.numFmt = HOURS_FMT; s.alignment = { horizontal: 'right', vertical: 'center' };
      return s;
    }
    if (kind === 'head') {
      var red = rate || oc === OUT.holPay || oc === OUT.memo;
      s.font = { name: 'Arial', sz: oc < 6 ? 11 : 9, bold: true, color: { rgb: red ? 'FF0000' : '000000' } };
      s.fill = solid(rate ? 'DBE5F1' : oc === OUT.red ? 'FFFF00' : (OUT.wkTotal.indexOf(oc) >= 0 || oc === OUT.grand) ? 'E2EFD9' : 'CCCCFF');
      s.alignment = { horizontal: 'center', vertical: 'center', wrapText: true };
      return s;
    }
    s.font = { name: 'Calibri', sz: 11, color: { rgb: '000000' } };
    var fill = oc === 0 ? 'D9E2F3' : DAY_COLS[oc] ? 'FFFFCC' : rate ? 'DBE5F1' : (OUT.wkTotal.indexOf(oc) >= 0 || oc === OUT.holPay || oc === OUT.grand) ? 'E2EFD9' : (oc === OUT.holHours || oc === OUT.memo || oc === OUT.red) ? 'FBE4D5' : null;
    if (fill) s.fill = solid(fill);
    if (oc === 0 || oc >= 6) s.alignment = { horizontal: 'right' };
    if (oc >= 6) s.numFmt = money ? MONEY_FMT : HOURS_FMT;
    return s;
  }

  // Which output column each source column goes to, for one block.
  function colMapOf(m) {
    var cm = {}, used = {};
    var set = function (src, out) { if (src != null && src >= 0 && !(src in cm) && !used[out]) { cm[src] = out; used[out] = 1; } };
    for (var i = 0; i < 6; i++) set(m.id[i], i);
    for (var w = 0; w < 4; w++) {
      var W = m.weeks[w];
      W.days.forEach(function (dc, k) { set(dc, OUT.days[w][k]); });
      set(W.hours, OUT.wkHours[w]); set(W.rate, OUT.wkRate[w]); set(W.total, OUT.wkTotal[w]);
    }
    var H = m.hol;
    set(H.hours, OUT.holHours); set(H.rate, OUT.holRate); set(H.pay, OUT.holPay); set(H.memo, OUT.memo); set(H.red, OUT.red);
    set(H.allHours, OUT.allHours); set(H.allPay, OUT.allPay); set(H.incHolHours, OUT.incHolHours); set(H.grand, OUT.grand);
    return cm;
  }

  function colNum(s) { var n = 0; for (var i = 0; i < s.length; i++) n = n * 26 + s.charCodeAt(i) - 64; return n - 1; }

  // Moves a formula to the cell's new place. Returns null when the moved formula might not give the same
  // answer (it uses another tab, a broken #REF!, a cell that is not copied, or a position function);
  // the cell then keeps its figure instead.
  // ctx: rowMap {srcRow: outRow}, rowOk(srcRow) -> true when that row is copied cell for cell with the same columns,
  //      colMap {srcCol: outCol}, outColSrc {outCol: srcCol}, outRowSrc {outRow: srcRow}, filled(r, c) -> source cell holds something
  var REF_RE = /(^|[^A-Za-z0-9_.$!:'"])(\$?)([A-Z]{1,3})(\$?)([0-9]+)(?::(\$?)([A-Z]{1,3})(\$?)([0-9]+))?(?![A-Za-z0-9_(!:])/g;
  function translate(f, ctx) {
    if (!f || /#REF!|#NAME\?/i.test(f)) return null;
    var parts = String(f).split(/("(?:[^"]|"")*")/), bad = false;
    var out = parts.map(function (p, i) {
      if (i % 2 || bad) return p; // inside "quotes"
      if (/[!\[\]{}]/.test(p) || /\b(INDIRECT|OFFSET|ROW|ROWS|COLUMN|COLUMNS|CELL|INFO|INDEX|MATCH|LOOKUP|VLOOKUP|HLOOKUP|XLOOKUP)\s*\(/i.test(p)) { bad = true; return p; }
      var q = p.replace(REF_RE, function (all, pre, d1, c1, d2, r1, d3, c2, d4, r2) {
        var a = { c: colNum(c1), r: +r1 - 1 }, b = c2 ? { c: colNum(c2), r: +r2 - 1 } : null, m;
        m = b ? mapRange(a, b, ctx) : mapCell(a, ctx);
        if (!m) { bad = true; return all; }
        var ref = d1 + colName(m[0].c) + d2 + (m[0].r + 1);
        if (b) ref += ':' + d3 + colName(m[1].c) + d4 + (m[1].r + 1);
        return pre + '\u0001' + ref + '\u0002';
      });
      // anything left that looks like a name or a whole-column range is not safe to move
      var rest = q.replace(/\u0001[^\u0002]*\u0002/g, '');
      if (/[A-Za-z_][A-Za-z0-9_.]*(?!\s*\()/.test(rest.replace(/[A-Za-z_][A-Za-z0-9_.]*\s*\(/g, '(').replace(/\b(TRUE|FALSE)\b/gi, ''))) bad = true;
      if (/:/.test(rest)) bad = true;
      return q.replace(/[\u0001\u0002]/g, '');
    }).join('');
    return bad ? null : out;
  }
  function mapCell(a, ctx) {
    if (!ctx.rowOk(a.r) || !(a.c in ctx.colMap)) return null;
    return [{ r: ctx.rowMap[a.r], c: ctx.colMap[a.c] }];
  }
  function mapRange(a, b, ctx) {
    var r1 = Math.min(a.r, b.r), r2 = Math.max(a.r, b.r), c1 = Math.min(a.c, b.c), c2 = Math.max(a.c, b.c);
    if ((r2 - r1 + 1) * (c2 - c1 + 1) > 200000) return null;
    var rows = [], cols = [], r, c;
    for (r = r1; r <= r2; r++) {
      if (r in ctx.rowMap) { if (!ctx.rowOk(r)) return null; rows.push(ctx.rowMap[r]); continue; }
      for (c = c1; c <= c2; c++) if (ctx.filled(r, c)) return null; // a cell with something in it would be lost
    }
    for (c = c1; c <= c2; c++) {
      if (c in ctx.colMap) { cols.push(ctx.colMap[c]); continue; }
      for (r = r1; r <= r2; r++) if (ctx.filled(r, c)) return null;
    }
    if (!rows.length || !cols.length) return null;
    var lo = Math.min.apply(null, rows), hi = Math.max.apply(null, rows), cl = Math.min.apply(null, cols), ch = Math.max.apply(null, cols);
    // the new range must hold only cells that came from inside the old one (or cells left empty)
    for (r = lo; r <= hi; r++) { var sr = ctx.outRowSrc[r]; if (sr == null || sr < r1 || sr > r2) return null; }
    for (c = cl; c <= ch; c++) { var sc = ctx.outColSrc[c]; if (sc != null && (sc < c1 || sc > c2)) return null; }
    return [{ r: lo, c: cl }, { r: hi, c: ch }];
  }

  // Works out a simple formula (numbers, cell references, + - * /, brackets and SUM) from the cells of the new sheet.
  // Returns { v: number } or { err: true }, or null when the formula uses anything else.
  function evaluate(f, ws, XLSX) {
    var s = String(f).replace(/\$/g, ''), i = 0;
    var val = function (r, c) { var x = ws[XLSX.utils.encode_cell({ r: r, c: c })]; return x ? x : null; };
    function ws_() { while (i < s.length && /\s/.test(s[i])) i++; }
    function ref() {
      var m = /^([A-Z]{1,3})([0-9]+)(?::([A-Z]{1,3})([0-9]+))?/.exec(s.slice(i));
      if (!m) return null; i += m[0].length;
      return { a: { c: colNum(m[1]), r: +m[2] - 1 }, b: m[3] ? { c: colNum(m[3]), r: +m[4] - 1 } : null };
    }
    function scalar(x) { // a cell used in + - * /
      if (!x || x.v == null || x.t === 'z' || (x.t === 's' && x.v === '')) return 0;
      if (x.t === 'e') throw { err: 1 };
      if (x.t === 'n') return x.v;
      if (x.t === 'b') return x.v ? 1 : 0;
      var n = Number(String(x.v).trim()); if (String(x.v).trim() !== '' && !isNaN(n)) return n; // Excel turns "3" into 3
      throw { err: 1 }; // text such as H: #VALUE!
    }
    function prim() {
      ws_();
      if (s[i] === '(') { i++; var v = expr(); ws_(); if (s[i] !== ')') throw { bad: 1 }; i++; return v; }
      if (s[i] === '-') { i++; return -prim(); }
      if (s[i] === '+') { i++; return prim(); }
      var n = /^[0-9]+(\.[0-9]+)?(E[+-]?[0-9]+)?/i.exec(s.slice(i));
      if (n && !/^[0-9]+[A-Z]/i.test(s.slice(i))) { i += n[0].length; return +n[0]; }
      if (/^SUM\s*\(/i.test(s.slice(i))) {
        i = s.indexOf('(', i) + 1; var t = 0;
        for (;;) {
          ws_(); var save = i, rr = ref(); ws_();
          if (rr && (s[i] === ',' || s[i] === ')')) {
            var a = rr.a, b = rr.b || rr.a;
            for (var r = Math.min(a.r, b.r); r <= Math.max(a.r, b.r); r++) for (var c = Math.min(a.c, b.c); c <= Math.max(a.c, b.c); c++) {
              var x = val(r, c); if (!x) continue; if (x.t === 'e') throw { err: 1 }; if (x.t === 'n') t += x.v; // SUM skips text
            }
          } else { i = save; t += expr(); ws_(); }
          if (s[i] === ',') { i++; continue; }
          if (s[i] === ')') { i++; break; }
          throw { bad: 1 };
        }
        return t;
      }
      var rf = ref();
      if (rf && !rf.b) return scalar(val(rf.a.r, rf.a.c));
      throw { bad: 1 };
    }
    function term() { var v = prim(); for (;;) { ws_(); var o = s[i]; if (o !== '*' && o !== '/') return v; i++; var w = prim(); if (o === '/' && w === 0) throw { err: 1 }; v = o === '*' ? v * w : v / w; } }
    function expr() { var v = term(); for (;;) { ws_(); var o = s[i]; if (o !== '+' && o !== '-') return v; i++; var w = term(); v = o === '+' ? v + w : v - w; } }
    try { var v = expr(); ws_(); if (i < s.length) return null; return { v: v }; }
    catch (e) { if (e && e.err) return { err: true }; return null; }
  }
  function sameFigure(cell, res) {
    if (!res) return false;
    if (cell.t === 'e') return !!res.err;
    if (res.err || cell.t !== 'n') return false;
    return Math.abs(cell.v - res.v) <= 1e-9 * Math.max(1, Math.abs(cell.v));
  }

  var DAY_COLS = {}; OUT.days.forEach(function (w) { w.forEach(function (c) { DAY_COLS[c] = 1; }); });
  var HOURS_COLS = OUT.wkHours.concat([OUT.holHours, OUT.allHours, OUT.incHolHours]);

  // Builds the combined workbook. books: [{ name, wb, sheet? }].
  // Returns { wb, blocks, rows, notes, periods, stats }. Every figure is copied exactly as it is in the source.
  function build(XLSX, books, opts) {
    opts = opts || {};
    var rowH = {}, ws = {}, R = 0, notes = [], blockList = [], periodLabels = {}, stats = { cells: 0, formulas: 0, verified: 0, kept: 0, keptCells: [] };
    var put = function (r, c, cell) { ws[XLSX.utils.encode_cell({ r: r, c: c })] = cell; };
    books.forEach(function (bk) {
      var info = readBook(XLSX, bk.wb, bk.sheet);
      info.notes.forEach(function (n) { notes.push(bk.name + ': ' + n); });
      if (info.dayLabels) {
        var key = info.dayLabels[0][0] + ' – ' + info.dayLabels[3][6];
        (periodLabels[key] = periodLabels[key] || []).push(bk.name);
      }
      var src = info.ws;
      if (!src) return;
      var g = function (r, c) { return c == null || c < 0 ? null : src[XLSX.utils.encode_cell({ r: r, c: c })]; };
      // 1. plan where every row goes
      var rowMap = {}, rowBlock = {}, outRowSrc = {}, blocks = [];
      info.blocks.forEach(function (b) {
        if (b.map.weeks.length < 4) { notes.push(bk.name + ': ' + (b.title || 'a block') + ' was left out, its header does not have 4 weeks.'); return; }
        b.cm = colMapOf(b.map); b.cmKey = JSON.stringify(b.cm);
        b.outTitle = R++; if (b.titleRow != null) { rowMap[b.titleRow] = b.outTitle; outRowSrc[b.outTitle] = b.titleRow; }
        b.outHeader = R++; rowMap[b.headerRow] = b.outHeader; outRowSrc[b.outHeader] = b.headerRow;
        b.rows.concat(b.totalRow != null ? [b.totalRow] : []).forEach(function (sr) { rowMap[sr] = R; rowBlock[sr] = b; outRowSrc[R] = sr; R++; });
        blocks.push(b);
      });
      var moved = [];
      // 2. copy the cells
      blocks.forEach(function (b) {
        var title = b.title || cellText(g(b.rows[0], b.map.id[4])) || bk.name.replace(/\.[^.]+$/, '');
        var rec = { file: bk.name, title: title, people: 0, rows: b.rows.length, pay: null, hours: null };
        put(b.outTitle, 0, { t: 's', v: title, s: styleFor('title', 0) });
        for (var c = 1; c <= OUT.last; c++) put(b.outTitle, c, { t: 'z', s: styleFor('title', c) });
        rowH[b.outTitle] = ROW_H.title; rowH[b.outHeader] = ROW_H.head;
        var hdr = ID.slice();
        for (var w = 0; w < 4; w++) {
          b.map.weeks[w].days.forEach(function (dc, i) { hdr[OUT.days[w][i]] = dayLabel(g(b.headerRow, dc)) || ['Sat', 'Sun', 'Mon', 'Tues', 'Wed', 'Thurs', 'Fri'][i]; });
          hdr[OUT.wkHours[w]] = 'BASIC WK ' + (w + 1) + ' HOURS'; hdr[OUT.wkRate[w]] = 'BASIC WK ' + (w + 1) + ' RATE £'; hdr[OUT.wkTotal[w]] = 'BASIC WK ' + (w + 1) + ' TOTAL £';
        }
        TAIL.forEach(function (t, i) { hdr[OUT.holHours + i] = t; });
        hdr.forEach(function (t, c2) { put(b.outHeader, c2, { t: 's', v: t, s: styleFor('head', c2) }); });
        var outColSrc = {}; Object.keys(b.cm).forEach(function (sc) { outColSrc[b.cm[sc]] = +sc; });
        var ctx = {
          rowMap: rowMap, colMap: b.cm, outColSrc: outColSrc, outRowSrc: outRowSrc,
          rowOk: function (r) { return rowBlock[r] && rowBlock[r].cmKey === b.cmKey; },
          filled: function (r, c) { var x = g(r, c); return !!(x && (x.f || !blankCell(x))); }
        };
        b.rows.concat(b.totalRow != null ? [b.totalRow] : []).forEach(function (sr) {
          var isTotal = sr === b.totalRow, orow = rowMap[sr];
          rowH[orow] = isTotal ? ROW_H.total : ROW_H.data;
          if (!isTotal && (cellText(g(sr, b.map.id[1])) || cellText(g(sr, b.map.id[2])) || cellText(g(sr, b.map.id[3])))) rec.people++;
          for (var oc = 0; oc <= OUT.last; oc++) {
            var look = styleFor(isTotal ? 'total' : 'data', oc), fmt = look.numFmt;
            var sc = outColSrc[oc], x = sc == null ? null : g(sr, sc);
            if (!x || (x.v == null && !x.f)) { put(orow, oc, { t: 'z', s: look }); continue; }
            var cell = { t: x.t, v: x.v };
            if (x.v instanceof Date) cell.t = 'd';
            if (x.t === 'e') cell.w = x.w;
            // shown with the combined sheet's formats (the value itself is untouched); dates keep a date format
            var z = cell.t === 'd' ? (x.z && x.z !== 'General' ? x.z : 'dd/mm/yyyy') : fmt;
            cell.s = z && z !== fmt ? Object.assign({}, look, { numFmt: z }) : look;
            if (z) cell.z = z;
            stats.cells++;
            if (x.f) {
              var tf = x.F ? null : translate(x.f, ctx);
              if (tf) { cell.f = tf; stats.formulas++; moved.push({ cell: cell, src: XLSX.utils.encode_cell({ r: sr, c: sc }), orig: x.f, to: XLSX.utils.encode_cell({ r: orow, c: oc }) }); }
              else { stats.kept++; if (stats.keptCells.length < 200) stats.keptCells.push({ file: bk.name, sheet: info.sheet, cell: XLSX.utils.encode_cell({ r: sr, c: sc }), formula: x.f, to: XLSX.utils.encode_cell({ r: orow, c: oc }) }); }
            }
            put(orow, oc, cell);
          }
        });
        // headline figures for the list, read straight from the copied cells
        var gc = b.cm && outColSrc[OUT.grand], hc = outColSrc[OUT.incHolHours];
        var pick = function (scol) {
          if (scol == null) return null;
          if (b.totalRow != null) { var t = g(b.totalRow, scol); return t && t.t === 'n' ? t.v : null; }
          return b.rows.reduce(function (s, r) { var t = g(r, scol); return s + (t && t.t === 'n' ? t.v : 0); }, 0);
        };
        rec.pay = pick(gc); rec.hours = pick(hc);
        blockList.push(rec);
      });
      // 3. every moved formula must give exactly the figure the site workbook shows; if not (or if it cannot be
      // worked out here), the cell keeps the figure and the formula is left out
      moved.forEach(function (m) {
        if (sameFigure(m.cell, evaluate(m.cell.f, ws, XLSX))) { stats.verified++; return; }
        delete m.cell.f; stats.formulas--; stats.kept++;
        if (stats.keptCells.length < 200) stats.keptCells.push({ file: bk.name, sheet: info.sheet, cell: m.src, formula: m.orig, to: m.to, differs: true });
      });
    });
    if (stats.kept) notes.push(stats.kept + ' formula' + (stats.kept === 1 ? '' : 's') + ' could not be moved without risk of a different answer (a broken #REF!, another tab, a cell not copied, or a figure that does not match its own formula), so ' + (stats.kept === 1 ? 'that cell keeps its' : 'those cells keep their') + ' figure from the site workbook.');
    ws['!ref'] = 'A1:' + colName(OUT.last) + Math.max(1, R);
    var cols = []; for (var c5 = 0; c5 <= OUT.last; c5++) cols.push({ wch: 7.63 });
    ws['!cols'] = cols;
    ws['!rows'] = []; for (var r5 = 0; r5 < R; r5++) ws['!rows'].push({ hpt: rowH[r5] || ROW_H.data });
    var wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, opts.sheetName || 'Sheet1');
    var periods = Object.keys(periodLabels).map(function (k) { return { label: k, files: periodLabels[k] }; });
    if (periods.length > 1) notes.unshift('The workbooks are for different periods: ' + periods.map(function (p) { return p.label + ' (' + p.files.length + ' file' + (p.files.length === 1 ? '' : 's') + ')'; }).join('; ') + '.');
    return { wb: wb, ws: ws, blocks: blockList, rows: R, notes: notes, periods: periods, stats: stats };
  }

  var api = { build: build, translate: translate, evaluate: evaluate, readBook: readBook, findClientSheet: findClientSheet, OUT: OUT, colName: colName };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.Combine = api;
})(typeof window !== 'undefined' ? window : this);
