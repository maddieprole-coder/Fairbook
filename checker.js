/*
 * Payroll Check engine.
 * Pure logic: takes a SheetJS workbook and returns issues, layout, totals and holiday dates.
 * Runs in the browser (window.PayrollChecker) and in Node (module.exports).
 *
 * Built around the monthly timesheet layout:
 *   Cost Centre | Emp No | First Name | Surname | Site | Site details |
 *   7 day columns | BASIC WK n HOURS | BASIC WK n RATE £ | BASIC WK n TOTAL £   (x 4 weeks)
 *   HOL PAY HOURS | HOL PAY RATE £ | HOL PAY TOTAL £ | MEMO AMOUNT £ | Statutory Redundancy Pay |
 *   4 monthly totals (hours, basic £, hours inc holiday, basic + hol + memo £)
 * with one block per site (site name row, header row, employees, "<Site> Total" row),
 * and a Summary tab built per cost centre (SUMIF) or per employee.
 * Nothing is hard-coded to a row or column: everything is found from the headers.
 */
(function (root) {
  'use strict';

  var DEFAULT_CONFIG = {
    dataStartRow: 0,            // 0 = find the header row automatically
    clientSheet: 'Client',      // exact name, else first tab whose name contains it
    summarySheet: 'Summary',
    allowedCodes: 'H, S, SSP, A, ML, PL, L',
    sickCodes: 'S, SSP',        // codes that count as sick days
    tolerance: 0.005,           // to the penny
    maxDailyHours: 24,
    sickRunDays: 4,             // S on this many days in a row = SSP / fit note review
    sickNoteDays: 5,            // a sickness spell longer than this many calendar days needs a sick note
    sspWeekly: 123.25,          // SSP weekly rate (GOV.UK, from 6 April 2026); SSP is this or 80% of average weekly earnings, whichever is lower
    reportRowMm: 3.9,           // printed payroll report: row height in mm (Sage 50 Payroll Payment Summary, Arial 8 pt)
    reportSkip: '',             // employee numbers left off the payroll report (paid separately)
    monthlyCount: 4,            // end-of-row monthly total columns
    overrideEmpNo: '',          // column letters, blank = automatic
    overrideName: '',
    overrideRate: '',
    overrideMonthly: ''         // e.g. "AZ,BA,BB,BC"
  };

  var CATEGORIES = [
    { id: 'formulas', label: 'Intact formulas', desc: 'No typed numbers over formulas, no #REF!, every row uses the same formula as the rest of its column' },
    { id: 'weekly', label: 'Weekly hours & pay', desc: 'Daily hours add to weekly totals; weekly hours × rate = weekly pay' },
    { id: 'monthly', label: 'Monthly totals', desc: 'The four end-of-row columns add up from the weeks, holiday and memo' },
    { id: 'sitetotals', label: 'Site totals', desc: 'Each site total row equals the sum of the rows above it' },
    { id: 'summary', label: 'Summary reconciliation', desc: 'Every figure on the Summary tab matches the Client tab to the penny' },
    { id: 'holiday', label: 'Holiday & rate', desc: 'H days have holiday hours, a rate above £0.00 and match the working pattern' },
    { id: 'input', label: 'Clean input data', desc: 'Employee numbers, names, codes, spaces and date headers are correct' },
    { id: 'hr', label: 'HR review items', desc: 'S or SSP (4+ days), A, ML, PL, L, Memo and Redundancy flagged for review' }
  ];

  var DAY_RE = /\b(mon|monday|tue|tues|tuesday|wed|weds|wednesday|thu|thur|thurs|thursday|fri|friday|sat|saturday|sun|sunday)\b/i;
  var WEEKDAY_INDEX = { sun: 0, mon: 1, tue: 2, wed: 3, thu: 4, fri: 5, sat: 6 };
  var MONTHS = { jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5, jul: 6, aug: 7, sep: 8, oct: 9, nov: 10, dec: 11 };
  var HR_CODES = { A: 'Absence (A)', ML: 'Maternity leave (ML)', PL: 'Paternity leave (PL)', L: 'Leaver (L): check final pay, holiday owed and P45' };

  function round2(n) { return Math.round((n + Number.EPSILON) * 100) / 100; }
  function money(n) { n = n || 0; return (n < -0.004 ? '-£' : '£') + Math.abs(n).toLocaleString('en-GB', { minimumFractionDigits: 2, maximumFractionDigits: 2 }); }
  function hrs(n) { return (Math.round((n || 0) * 100) / 100).toLocaleString('en-GB', { maximumFractionDigits: 2 }); }
  function colLetterToIndex(s) {
    s = String(s || '').trim().toUpperCase();
    if (!/^[A-Z]{1,3}$/.test(s)) return -1;
    var n = 0;
    for (var i = 0; i < s.length; i++) n = n * 26 + (s.charCodeAt(i) - 64);
    return n - 1;
  }
  function parseCodes(s) { return String(s || '').split(/[,\s]+/).map(function (x) { return x.trim(); }).filter(Boolean); }
  function fmtDay(d) { return d ? d.toLocaleDateString('en-GB', { weekday: 'short', day: 'numeric', month: 'short', year: 'numeric', timeZone: 'UTC' }) : ''; }
  function utc(y, m, d) { return new Date(Date.UTC(y, m, d)); }

  // what a header describes
  function classify(h) {
    h = String(h || '').toLowerCase().replace(/\s+/g, ' ');
    var hol = /\bhol/.test(h), hoursW = /hour|hrs|\bhr\b/.test(h), money_ = /£|pay|total|gross|amount|wage|earn/.test(h);
    if (/rate/.test(h)) return hol ? 'holrate' : 'rate';
    if (/\+/.test(h) && !hoursW) return 'gross';
    if (/redund/.test(h)) return 'red';
    if (/memo/.test(h)) return 'memo';
    if (hoursW && /\b(inc|incl|including)\b\.?\s*hol/.test(h)) return 'hrsinc';
    if (hoursW) return hol ? 'holhrs' : 'hrs';
    if (/gross|net pay|total pay|\+/.test(h)) return 'gross';
    if (hol && money_) return 'holpay';
    if (money_) return 'pay';
    if (/\btot/.test(h)) return 'hrs';
    return 'other';
  }
  var KIND_LABEL = { hrs: 'hours', rate: 'rate', pay: 'pay £', holhrs: 'holiday hours', holrate: 'holiday rate', holpay: 'holiday pay £', hrsinc: 'hours incl. holiday', gross: 'total pay £', memo: 'memo £', red: 'redundancy £', other: 'other' };
  function isHoursKind(k) { return k === 'hrs' || k === 'holhrs' || k === 'hrsinc'; }

  function runChecks(XLSX, wb, userCfg, meta) {
    var cfg = Object.assign({}, DEFAULT_CONFIG, userCfg || {});
    meta = meta || {};
    var tol = Number(cfg.tolerance) || 0.005;
    var U = XLSX.utils;
    var issues = [], notes = [];

    function A(r, c) { return U.encode_cell({ r: r, c: c }); }
    function colName(c) { return U.encode_col(c); }
    function hasF(cell) { return !!(cell && cell.f); }
    function isErr(cell) { return !!(cell && cell.t === 'e'); }
    function isBlank(cell) { return !cell || cell.t === 'z' || cell.v === undefined || cell.v === null || (cell.t === 's' && cell.v === ''); }
    function isNum(cell) { return !!(cell && cell.t === 'n' && typeof cell.v === 'number' && isFinite(cell.v)); }
    function num(cell) { return isNum(cell) ? cell.v : 0; }
    function txt(cell) {
      if (!cell || cell.v === undefined || cell.v === null) return '';
      if (cell.v instanceof Date) return cell.w || cell.v.toISOString().slice(0, 10);
      return String(cell.t === 's' ? cell.v : (cell.w !== undefined ? cell.w : cell.v));
    }
    function pennies(x) { return Math.round(Math.round(x * 1e6) / 1e4); }
    function close(a, b) { return Math.abs(pennies(a) - pennies(b)) <= Math.round(tol * 100 - 0.5); }
    function closeAny(v, list) { for (var i = 0; i < list.length; i++) if (close(v, list[i])) return true; return false; }
    function add(sev, cat, sheet, r, c, who, msg, detail) {
      issues.push({ sev: sev, cat: cat, sheet: sheet || '', cell: (r != null && c != null) ? A(r, c) : (r != null ? 'Row ' + (r + 1) : ''), r: r, c: c, who: who || '', msg: msg, detail: detail || '' });
    }
    // formula with every reference made relative to its own cell, so dragged formulas compare equal
    function relForm(f, r, c) {
      return String(f).replace(/(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(!])/g, function (m, cd, col, rd, row) {
        var ci = colLetterToIndex(col); if (ci < 0) return m;
        return (cd ? 'C' + col : 'C[' + (ci - c) + ']') + (rd ? 'R' + row : 'R[' + (parseInt(row, 10) - 1 - r) + ']');
      }).replace(/\s+/g, '').toUpperCase();
    }

    function findSheet(want) {
      var names = wb.SheetNames, lw = String(want || '').toLowerCase().trim();
      for (var i = 0; i < names.length; i++) if (names[i].toLowerCase().trim() === lw) return names[i];
      for (var j = 0; j < names.length; j++) if (names[j].toLowerCase().indexOf(lw) >= 0) return names[j];
      return null;
    }
    // a stray cell far below the table (e.g. =SUM(B1:B1048501) at the bottom of the sheet) stretches the sheet to a
    // million rows; leave such cells out of the sheet's range so the checks stay fast, and report them
    var farCells = [];
    wb.SheetNames.forEach(function (name) {
      var sh = wb.Sheets[name]; if (!sh || !sh['!ref']) return;
      var full = U.decode_range(sh['!ref']); if (full.e.r < 2000) return;
      var keys = Object.keys(sh).filter(function (k) { return k[0] !== '!'; }), rows = {};
      keys.forEach(function (k) { var cr = U.decode_cell(k); (rows[cr.r] = rows[cr.r] || []).push(k); });
      var rs = Object.keys(rows).map(Number).sort(function (x, y) { return x - y; });
      for (var i = 1; i < rs.length; i++) {
        if (rs[i] - rs[i - 1] > 1000) {
          var far = rs.slice(i); if (far.length > 20) break;
          far.forEach(function (r) { rows[r].forEach(function (k) { farCells.push({ sheet: name, addr: k, cell: sh[k] }); }); });
          full.e.r = rs[i - 1]; sh['!ref'] = U.encode_range(full);
          break;
        }
      }
    });
    var clientName = findSheet(cfg.clientSheet), summaryName = findSheet(cfg.summarySheet);
    var result = { config: cfg, sheets: wb.SheetNames.slice(), clientName: clientName, summaryName: summaryName, issues: issues, notes: notes,
      layout: null, employees: [], sites: [], totals: null, categories: CATEGORIES, period: null, holidays: [], summaryMap: [] };
    if (!clientName) {
      add('error', 'input', '', null, null, '', 'No "' + cfg.clientSheet + '" tab found in this workbook', 'Tabs found: ' + wb.SheetNames.join(', ') + '. Change the tab name in Settings if yours is called something else.');
      return finish(result);
    }
    farCells.forEach(function (x) {
      var cr = U.decode_cell(x.addr), what = x.cell && x.cell.f ? 'formula =' + x.cell.f : 'value ' + JSON.stringify(x.cell ? x.cell.v : '');
      add('review', 'input', x.sheet, cr.r, cr.c, '', 'Stray cell far below the table: ' + x.addr + ' holds ' + what,
        'It is not part of the payroll, but it makes the sheet about ' + (cr.r + 1).toLocaleString('en-GB') + ' rows long, which makes the file slow. Delete it (Ctrl+End in Excel jumps to it).');
    });
    var ws = wb.Sheets[clientName];
    if (!ws || !ws['!ref']) { add('error', 'input', clientName, null, null, '', 'The ' + clientName + ' tab is empty'); return finish(result); }
    function cellAt(r, c) { return ws[A(r, c)]; }
    var rng = U.decode_range(ws['!ref']);
    var lastCol = rng.e.c;
    // trim trailing empty columns (formatting can stretch the range far to the right)
    (function () {
      for (var c = rng.e.c; c > 0; c--) { for (var r = rng.s.r; r <= rng.e.r; r++) { if (!isBlank(cellAt(r, c))) { lastCol = c; return; } } }
    })();

    var mergeOrigin = {};
    (ws['!merges'] || []).forEach(function (m) {
      for (var r = m.s.r; r <= m.e.r; r++) for (var c = m.s.c; c <= m.e.c; c++) if (r !== m.s.r || c !== m.s.c) mergeOrigin[A(r, c)] = A(m.s.r, m.s.c);
    });
    function hdrCell(r, c) { var cl = cellAt(r, c); if (!isBlank(cl)) return cl; var o = mergeOrigin[A(r, c)]; return o ? ws[o] : cl; }

    function dayLike(r, c) {
      var cl = cellAt(r, c);
      if (!cl) return false;
      if (cl.v instanceof Date) return true;
      var t = txt(cl).trim();
      return !!(t && t.length <= 24 && DAY_RE.test(t) && !/total|hours|rate/i.test(t));
    }
    function dayCount(r) { var n = 0; for (var c = 0; c <= lastCol; c++) if (dayLike(r, c)) n++; return n; }
    function nonBlankCount(r) { var n = 0; for (var c = 0; c <= lastCol; c++) { var cl = cellAt(r, c); if (!isBlank(cl) && txt(cl).trim() !== '') n++; } return n; }

    // ---------- header rows ----------
    var hdrRows = [], dataStart;
    if (parseInt(cfg.dataStartRow, 10) > 0) {
      dataStart = parseInt(cfg.dataStartRow, 10) - 1;
      for (var hr0 = rng.s.r; hr0 < dataStart; hr0++) if (nonBlankCount(hr0) >= 2) hdrRows.push(hr0);
    } else {
      var top = -1;
      for (var r0 = rng.s.r; r0 <= Math.min(rng.e.r, rng.s.r + 40); r0++) if (dayCount(r0) >= 3) { top = r0; break; }
      if (top < 0) {
        add('error', 'input', clientName, null, null, '', 'Could not find the header row with the day columns (Sat, Sun, Mon … or dates)',
          'Set "First employee row" in Settings if the headers are unusual.');
        return finish(result);
      }
      var bottom = top;
      while (bottom + 1 <= rng.e.r && dayCount(bottom + 1) >= 3) bottom++;
      for (var up = top - 1; up >= rng.s.r && up >= top - 2; up--) { if (nonBlankCount(up) >= 2) hdrRows.unshift(up); else break; }
      for (var hh = top; hh <= bottom; hh++) hdrRows.push(hh);
      dataStart = bottom + 1;
    }
    var mainHdr = hdrRows[hdrRows.length - 1];

    var cols = [];
    for (var c0 = 0; c0 <= lastCol; c0++) {
      var parts = [], bottomTxt = '', isDay = false;
      hdrRows.forEach(function (r) {
        var t = txt(hdrCell(r, c0)).replace(/\s+/g, ' ').trim();
        if (t && parts.indexOf(t) < 0) parts.push(t);
        var ot = txt(cellAt(r, c0)).replace(/\s+/g, ' ').trim();
        if (ot) bottomTxt = ot;
        if (dayLike(r, c0)) isDay = true;
      });
      if (!bottomTxt && parts.length) bottomTxt = parts[parts.length - 1];
      cols.push({ c: c0, letter: colName(c0), header: parts.join(' › '), bottom: bottomTxt, isDay: isDay, role: '', kind: classify(bottomTxt) });
    }
    // numeric day-of-month headers (1..31) in a run
    hdrRows.forEach(function (r) {
      for (var c2 = 0; c2 <= lastCol; c2++) {
        var cl = cellAt(r, c2);
        if (!isNum(cl) || cl.v !== Math.floor(cl.v) || cl.v < 1 || cl.v > 31) continue;
        var L = cellAt(r, c2 - 1), R = cellAt(r, c2 + 1);
        if ((isNum(L) && L.v + 1 === cl.v) || (isNum(R) && cl.v + 1 === R.v)) cols[c2].isDay = true;
      }
    });

    // ---------- weeks ----------
    var weeks = [], cur = null;
    for (var c3 = 0; c3 <= lastCol; c3++) {
      if (cols[c3].isDay) { if (!cur) { cur = { days: [], summary: {}, summaryCols: [] }; weeks.push(cur); } cur.days.push(c3); }
      else cur = null;
    }
    if (!weeks.length) { add('error', 'input', clientName, null, null, '', 'No day columns found in the header row'); return finish(result); }
    var firstDay = weeks[0].days[0];
    for (var w = 0; w < weeks.length; w++) {
      var start = weeks[w].days[weeks[w].days.length - 1] + 1, end;
      if (w + 1 < weeks.length) end = weeks[w + 1].days[0] - 1;
      else {
        var width = w > 0 ? (weeks[w - 1].days[weeks[w - 1].days.length - 1] + 1 <= weeks[w].days[0] - 1 ? weeks[w].days[0] - (weeks[w - 1].days[weeks[w - 1].days.length - 1] + 1) : 0) : 0;
        if (width) end = Math.min(lastCol, start + width - 1);
        else { end = start - 1; while (end + 1 <= lastCol && end - start < 2 && /^(hrs|pay|rate)$/.test(cols[end + 1].kind)) end++; }
      }
      for (var sc = start; sc <= end; sc++) {
        var k = cols[sc].kind;
        if (k === 'gross') k = 'pay';
        if (!/^(hrs|pay|rate)$/.test(k) || weeks[w].summary[k] != null) continue;
        weeks[w].summary[k] = sc; weeks[w].summaryCols.push(sc);
        cols[sc].kind = k; cols[sc].week = w; cols[sc].role = 'Week ' + (w + 1) + ' ' + KIND_LABEL[k];
      }
      weeks[w].days.forEach(function (dc) { cols[dc].role = 'Week ' + (w + 1) + ' day'; cols[dc].week = w; });
    }
    var afterWeeks = Math.max.apply(null, weeks.map(function (wk) { return Math.max(wk.days[wk.days.length - 1], wk.summaryCols.length ? Math.max.apply(null, wk.summaryCols) : 0); })) + 1;
    var dayCols = []; weeks.forEach(function (wk) { dayCols = dayCols.concat(wk.days); });
    var weekSummaryCols = []; weeks.forEach(function (wk) { weekSummaryCols = weekSummaryCols.concat(wk.summaryCols); });

    // ---------- identity columns ----------
    function findCol(re, from, to, exclude) {
      for (var i = from; i <= to; i++) { if (exclude && exclude.indexOf(i) >= 0) continue; if (re.test(cols[i].bottom)) return i; }
      return -1;
    }
    var leftEnd = Math.max(0, firstDay - 1);
    var costCol = findCol(/cost\s*cent/i, 0, leftEnd);
    var empCol = colLetterToIndex(cfg.overrideEmpNo);
    if (empCol < 0) empCol = findCol(/(emp|employee|staff|payroll|works|ee)\.?\s*(no|num|number|#|id|ref|code)\b|^(no|id|ref)\.?$|employee\s*number/i, 0, leftEnd);
    var firstCol = findCol(/first\s*name|forename|given/i, 0, leftEnd);
    var surCol = findCol(/surname|last\s*name|family/i, 0, leftEnd);
    var nameCol = colLetterToIndex(cfg.overrideName);
    if (nameCol < 0 && firstCol < 0) nameCol = findCol(/name|^employee$|^staff$/i, 0, leftEnd, [empCol]);
    var siteCol = findCol(/^(site|location|branch|contract)$/i, 0, leftEnd);
    var rateCol = colLetterToIndex(cfg.overrideRate);
    if (rateCol < 0) { for (var rc = 0; rc <= lastCol; rc++) if (cols[rc].kind === 'rate') { rateCol = rc; break; } }
    var roleCol = findCol(/site details|role|position|job/i, 0, leftEnd);
    [[costCol, 'Cost centre'], [empCol, 'Employee number'], [firstCol, 'First name'], [surCol, 'Surname'], [nameCol, 'Name'], [siteCol, 'Site'], [roleCol, 'Role / site details']].forEach(function (x) { if (x[0] >= 0) cols[x[0]].role = x[1]; });
    if (rateCol >= 0 && !cols[rateCol].role) cols[rateCol].role = 'Hourly rate';
    if (empCol < 0) add('error', 'input', clientName, null, null, '', 'Could not find the Emp No column', 'Set it in Settings › Column overrides.');
    if (rateCol < 0) add('error', 'holiday', clientName, null, null, '', 'Could not find a rate column', 'Set it in Settings › Column overrides.');

    // ---------- rows ----------
    var allowedSet = {}; var allowed = parseCodes(cfg.allowedCodes); allowed.forEach(function (x) { allowedSet[x] = true; });
    var sickSet = {}; parseCodes(cfg.sickCodes == null ? 'S, SSP' : cfg.sickCodes).forEach(function (x) { sickSet[x] = true; allowedSet[x] = true; });
    Object.keys(HR_CODES).forEach(function (x) { allowedSet[x] = true; });
    function idText(r) {
      var e = empCol >= 0 ? txt(cellAt(r, empCol)).trim() : '';
      var n = nameCol >= 0 ? txt(cellAt(r, nameCol)).trim() : [firstCol, surCol].filter(function (x) { return x >= 0; }).map(function (x) { return txt(cellAt(r, x)).trim(); }).filter(Boolean).join(' ');
      return { empNo: e, name: n };
    }
    function rowLabel(r) { var t = []; for (var i = 0; i < Math.max(firstDay, 1); i++) { var s = txt(cellAt(r, i)).trim(); if (s) t.push(s); } return t.join(' '); }
    var rows = [], blocks = [], block = { header: mainHdr, site: null, start: dataStart };
    blocks.push(block);
    for (var r = dataStart; r <= rng.e.r; r++) {
      var label = rowLabel(r), id = idText(r);
      var hasDay = dayCols.some(function (dc) { var cl = cellAt(r, dc); return !isBlank(cl); });
      var nb = nonBlankCount(r);
      var kind;
      if (dayCount(r) >= 3) {
        kind = 'header';
        block = { header: r, site: null, start: r + 1 }; blocks.push(block);
        // a site name sitting just above this header belongs to the new block
        var prev = rows[rows.length - 1];
        if (prev && prev.kind === 'site') { block.site = prev.label; prev.block = block; }
      } else if (/\btotals?\b/i.test(label)) kind = 'total';
      else if (nb === 1 && label && !hasDay && !/^\d+$/.test(label)) kind = 'site';
      else if (id.empNo || id.name || hasDay) kind = 'employee';
      else if (nb === 0) kind = 'blank';
      else kind = 'template';
      var row = { r: r, kind: kind, label: label, block: block, empNo: id.empNo, name: id.name };
      if (kind === 'site') {
        // site label for the block that follows (or the current block if it has no rows yet)
        if (!block.site && !rows.some(function (x) { return x.block === block && (x.kind === 'employee' || x.kind === 'template'); })) block.site = label;
      }
      if (kind === 'total' && !block.site) block.site = label.replace(/\b(site|grand)?\s*totals?\b/ig, '').trim() || null;
      rows.push(row);
    }
    // site label rows above the very first header
    if (!blocks[0].site) {
      for (var sr0 = mainHdr - 1; sr0 >= Math.max(rng.s.r, mainHdr - 3); sr0--) { if (nonBlankCount(sr0) === 1) { blocks[0].site = rowLabel(sr0) || txt(cellAt(sr0, 0)); break; } }
    }
    var empRows = rows.filter(function (x) { return x.kind === 'employee'; });
    var tplRows = rows.filter(function (x) { return x.kind === 'template'; });
    var totalRows = rows.filter(function (x) { return x.kind === 'total'; });
    var bodyRows = rows.filter(function (x) { return x.kind === 'employee' || x.kind === 'template'; });
    function siteOf(row) { return row.block.site || (siteCol >= 0 ? txt(cellAt(row.r, siteCol)).trim() : '') || '(All staff)'; }

    // ---------- monthly + holiday columns ----------
    var memoCol = -1, redCol = -1;
    for (var mc0 = afterWeeks; mc0 <= lastCol; mc0++) { if (cols[mc0].kind === 'memo' && memoCol < 0) memoCol = mc0; if (cols[mc0].kind === 'red' && redCol < 0) redCol = mc0; }
    // the redundancy header may only be on some blocks' header rows
    if (redCol < 0) blocks.forEach(function (b) { for (var c = afterWeeks; c <= lastCol && redCol < 0; c++) if (classify(txt(cellAt(b.header, c))) === 'red') redCol = c; });
    if (memoCol >= 0) cols[memoCol].role = 'Memo';
    if (redCol >= 0) { cols[redCol].role = 'Redundancy'; cols[redCol].kind = 'red'; }
    function numericCol(ci) {
      var n = 0, t = 0;
      bodyRows.forEach(function (er) { var cl = cellAt(er.r, ci); if (isNum(cl) || hasF(cl)) n++; else if (!isBlank(cl)) t++; });
      return n > 0 && n >= t;
    }
    var monthly = [];
    var ov = String(cfg.overrideMonthly || '').split(/[,\s]+/).map(colLetterToIndex).filter(function (x) { return x >= 0; });
    var mCount = parseInt(cfg.monthlyCount, 10) || 4;
    if (ov.length) monthly = ov;
    else for (var mc = lastCol; mc >= afterWeeks && monthly.length < mCount; mc--) {
      if ([memoCol, redCol, empCol, nameCol, rateCol, siteCol].indexOf(mc) >= 0 || /rate|memo|red/.test(cols[mc].kind)) continue;
      // a column with no heading is a stray scrap past the table, not a monthly total
      if (!String(cols[mc].bottom || '').trim()) continue;
      if (numericCol(mc)) monthly.unshift(mc);
    }
    monthly.forEach(function (m, i) { cols[m].monthly = true; cols[m].role = 'Monthly total ' + (i + 1) + ' (' + KIND_LABEL[cols[m].kind] + ')'; });
    if (monthly.length < mCount) add('error', 'monthly', clientName, null, null, '', 'Found only ' + monthly.length + ' of ' + mCount + ' monthly total columns at the end of the row', 'Set them in Settings › Monthly total columns.');
    var holHrsCol = -1, holRateCol = -1, holPayCol = -1;
    for (var hc = afterWeeks; hc <= lastCol; hc++) {
      if (monthly.indexOf(hc) >= 0) continue;
      if (cols[hc].kind === 'holhrs' && holHrsCol < 0) { holHrsCol = hc; cols[hc].role = 'Holiday hours'; }
      if (cols[hc].kind === 'holrate' && holRateCol < 0) { holRateCol = hc; cols[hc].role = 'Holiday rate'; }
      if (cols[hc].kind === 'holpay' && holPayCol < 0) { holPayCol = hc; cols[hc].role = 'Holiday pay'; }
    }
    var mBy = {}; monthly.forEach(function (m) { if (mBy[cols[m].kind] == null) mBy[cols[m].kind] = m; });

    // ---------- date headers ----------
    var blockDates = new Map();
    validateDateHeaders();
    function parseDayLabel(cl) {
      if (!cl) return null;
      if (cl.v instanceof Date) { var d0 = cl.v; return { date: utc(d0.getFullYear(), d0.getMonth(), d0.getDate()) }; }
      var t = txt(cl).trim(), wd = t.match(DAY_RE), dm = t.match(/(\d{1,2})(?:st|nd|rd|th)?[\s\/\-.]*([A-Za-z]{3,})/);
      if (!dm || !MONTHS.hasOwnProperty(dm[2].slice(0, 3).toLowerCase())) return wd ? { weekday: WEEKDAY_INDEX[wd[1].slice(0, 3).toLowerCase()] } : null;
      return { day: parseInt(dm[1], 10), month: MONTHS[dm[2].slice(0, 3).toLowerCase()], weekday: wd ? WEEKDAY_INDEX[wd[1].slice(0, 3).toLowerCase()] : null, text: t };
    }
    function validateDateHeaders() {
      var headers = blocks.map(function (b) { return b.header; }).filter(function (v, i, a) { return a.indexOf(v) === i; });
      var parsed = headers.map(function (hr) {
        var cand = hr === mainHdr ? hdrRows.slice().reverse() : [hr];
        return { hr: hr, days: dayCols.map(function (dc) {
          var first = null;
          for (var k = 0; k < cand.length; k++) { var p0 = parseDayLabel(cellAt(cand[k], dc)); if (p0 && (p0.date || p0.day)) return { c: dc, p: p0, r: cand[k] }; if (!first && p0) first = { c: dc, p: p0, r: cand[k] }; }
          return first || { c: dc, p: null, r: hr };
        }) };
      });
      // year: the one where the most weekday names agree with the dates
      var now = meta.modified ? new Date(meta.modified) : new Date(), best = now.getFullYear(), bestScore = -1;
      for (var y = now.getFullYear() + 1; y >= now.getFullYear() - 6; y--) {
        var score = 0;
        parsed.forEach(function (ph) { ph.days.forEach(function (d) { if (d.p && d.p.day && d.p.weekday != null && utc(y, d.p.month, d.p.day).getUTCDay() === d.p.weekday && utc(y, d.p.month, d.p.day).getUTCDate() === d.p.day) score++; }); });
        if (score > bestScore) { bestScore = score; best = y; }
      }
      var periods = [];
      parsed.forEach(function (ph) {
        var site = (blocks.filter(function (b) { return b.header === ph.hr; })[0] || {}).site || '';
        var where = site ? ' (' + site + ')' : '';
        var dates = {}, bad = 0, firstBreak = null, prevDate = null, prevC = null, probs = [], roll = 0, prevMonth = null;
        ph.days.forEach(function (d) {
          if (!d.p) return;
          var dt = d.p.date;
          if (!dt && d.p.day) {
            // a period that runs from December into January: once the months go back to January, the rest are next year
            if (prevMonth != null && d.p.month < prevMonth - 6) roll++;
            prevMonth = d.p.month;
            var yr = best + roll;
            dt = utc(yr, d.p.month, d.p.day);
            if (dt.getUTCDate() !== d.p.day) { bad++; probs.push({ d: d, msg: '"' + d.p.text + '" is not a real date' }); dt = null; }
            else if (d.p.weekday != null && dt.getUTCDay() !== d.p.weekday) { bad++; probs.push({ d: d, msg: '"' + d.p.text + '": ' + d.p.day + ' ' + dt.toLocaleDateString('en-GB', { month: 'short', timeZone: 'UTC' }) + ' ' + dt.getUTCFullYear() + ' is a ' + dt.toLocaleDateString('en-GB', { weekday: 'long', timeZone: 'UTC' }) }); }
          }
          if (dt) {
            if (prevDate && !firstBreak && Math.round((dt - prevDate) / 86400000) !== 1) firstBreak = { c: d.c, r: d.r, from: prevDate, to: dt };
            dates[d.c] = dt; prevDate = dt; prevC = d.c;
          } else prevDate = null;
        });
        if (probs.length > 2) {
          add('error', 'input', clientName, probs[0].d.r, probs[0].d.c, 'Date header' + where, (site || 'Row ' + (ph.hr + 1)) + ': ' + probs.length + ' day headers are wrong — they look left over from another period', probs.slice(0, 3).map(function (x) { return x.msg; }).join('; ') + (probs.length > 3 ? '; …' : '') + '. Copy the day headers from a site that is correct.');
          firstBreak = null;
        } else probs.forEach(function (x) { add('error', 'input', clientName, x.d.r, x.d.c, 'Date header' + where, 'Header ' + x.msg, 'The day name and the date disagree. Update the labels for this period.'); });
        if (firstBreak) { bad++; add('error', 'input', clientName, firstBreak.r, firstBreak.c, 'Date header' + where, 'Day headers jump from ' + fmtDay(firstBreak.from) + ' to ' + fmtDay(firstBreak.to), 'The days should run on one after another. Check this site\'s headers are for the current period.'); }
        var ds = Object.keys(dates).map(function (k) { return dates[k]; }).sort(function (a, b) { return a - b; });
        blockDates.set(ph.hr, dates);
        periods.push({ hr: ph.hr, site: site, from: ds[0], to: ds[ds.length - 1], bad: bad, n: ds.length });
      });
      // the period: from the file name if it says so, else the block with clean headers
      var fileP = null, fm = String(meta.fileName || '').match(/(\d{1,2})\s*([A-Za-z]{3})[a-z]*[\s_\-–]+(\d{1,2})\s*([A-Za-z]{3})/);
      if (fm && MONTHS.hasOwnProperty(fm[2].toLowerCase()) && MONTHS.hasOwnProperty(fm[4].toLowerCase())) {
        var m1 = MONTHS[fm[2].toLowerCase()], m2 = MONTHS[fm[4].toLowerCase()];
        fileP = { from: utc(best, m1, +fm[1]), to: utc(best + (m2 < m1 ? 1 : 0), m2, +fm[3]) };
      }
      var good = periods.filter(function (p) { return !p.bad && p.from; });
      var period = fileP || (good[0] ? { from: good[0].from, to: good[0].to } : (periods[0] && periods[0].from ? { from: periods[0].from, to: periods[0].to } : null));
      if (period) {
        result.dateRange = period;
        result.period = period.from.getUTCFullYear() + '-' + String(period.from.getUTCMonth() + 1).padStart(2, '0');
        periods.forEach(function (p) {
          if (!p.from) return;
          var off = Math.abs(p.from - period.from) > 86400000 || Math.abs(p.to - period.to) > 86400000;
          if (off && !p.bad) add('error', 'input', clientName, p.hr, dayCols[0], 'Date header' + (p.site ? ' (' + p.site + ')' : ''), (p.site || 'This block') + '\'s day headers run ' + fmtDay(p.from) + ' – ' + fmtDay(p.to) + ' but the period is ' + fmtDay(period.from) + ' – ' + fmtDay(period.to), 'Copy the day headers from a site that is correct.');
          else if (off) notes.push((p.site || 'Row ' + (p.hr + 1)) + ': day headers do not match the period ' + fmtDay(period.from) + ' – ' + fmtDay(period.to) + '.');
        });
      }
    }
    function datesFor(row) { return blockDates.get(row.block.header) || blockDates.get(mainHdr) || {}; }

    // ---------- formula consistency per column ----------
    var formulaCols = weekSummaryCols.concat(monthly, [holHrsCol, holRateCol, holPayCol].filter(function (x) { return x >= 0; }));
    var expectF = {}, colPattern = {};
    formulaCols.forEach(function (fc) {
      var f = 0, s = 0, pats = {};
      empRows.forEach(function (er) {
        var cl = cellAt(er.r, fc);
        if (hasF(cl)) { f++; var p = relForm(cl.f, er.r, fc); (pats[p] = pats[p] || []).push(er.r); }
        else if (!isBlank(cl)) s++;
      });
      if (f > 0 && f >= s) expectF[fc] = true;
      var top = null; Object.keys(pats).forEach(function (p) { if (!top || pats[p].length > pats[top].length) top = p; });
      if (top && pats[top].length >= 2 && pats[top].length >= 0.6 * f && Object.keys(pats).length > 1) colPattern[fc] = { pat: top, example: pats[top][0] };
    });

    // ---------- per employee ----------
    var siteMap = {}, empByNo = {};
    function nk(s) { return String(s || '').toLowerCase().replace(/\s+/g, ''); }
    // same name apart from spacing, case or a small typo (e.g. "Martinez" / "Aprtinez")
    function similarName(x, y) {
      x = nk(x).replace(/[^a-z]/g, ''); y = nk(y).replace(/[^a-z]/g, '');
      if (x === y) return true;
      if (!x || !y) return false;
      var prev = [], cur, i, j;
      for (j = 0; j <= y.length; j++) prev[j] = j;
      for (i = 1; i <= x.length; i++) {
        cur = [i];
        for (j = 1; j <= y.length; j++) cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (x[i - 1] === y[j - 1] ? 0 : 1));
        prev = cur;
      }
      return prev[y.length] <= Math.max(2, Math.round(Math.max(x.length, y.length) * 0.2));
    }
    empRows.forEach(function (er) {
      var r = er.r, empNo = er.empNo, name = er.name;
      var who = name ? (empNo ? name + ' (' + empNo + ')' : name) : (empNo || 'Row ' + (r + 1));
      var emp = { r: r, empNo: empNo, name: name, who: who, site: siteOf(er), costCentre: costCol >= 0 ? txt(cellAt(r, costCol)).trim() : '', rate: 0, hours: 0, holHours: 0, pay: 0, holPay: 0, memo: 0, red: 0, gross: 0, monthly: {}, dayLog: [], hDays: 0, sDays: 0, hDates: [] };
      emp.first = firstCol >= 0 ? txt(cellAt(r, firstCol)).replace(/\s+/g, ' ').trim() : '';
      emp.surname = surCol >= 0 ? txt(cellAt(r, surCol)).replace(/\s+/g, ' ').trim() : '';
      emp.role = roleCol >= 0 ? txt(cellAt(r, roleCol)).replace(/\s+/g, ' ').trim() : '';
      emp.siteText = siteCol >= 0 ? txt(cellAt(r, siteCol)).replace(/\s+/g, ' ').trim() : '';
      var dates = datesFor(er);

      // identity
      if (empCol >= 0) {
        var ec = cellAt(r, empCol);
        if (!empNo) add('error', 'input', clientName, r, empCol, who, 'Missing employee number — this person will not be paid', 'Add their payroll number before running payroll.');
        else if (ec && ec.t === 's' && ec.v !== ec.v.trim()) add('error', 'input', clientName, r, empCol, who, 'Employee number has a stray space: "' + ec.v + '"', 'Retype it without spaces so payroll can match it.');
      }
      if (!name && (nameCol >= 0 || firstCol >= 0)) add('error', 'input', clientName, r, nameCol >= 0 ? nameCol : firstCol, who, 'Missing employee name', '');
      // spaces before or after a name are ignored (they do not affect pay)

      // rate
      var rateCell = rateCol >= 0 ? cellAt(r, rateCol) : null;
      var rate = num(rateCell); emp.rate = rate;
      if (rateCell && rateCell.t === 's' && rateCell.v.trim()) add('error', 'holiday', clientName, r, rateCol, who, 'Rate is text ("' + rateCell.v + '"), not a number', 'Retype it as a number.');

      // whole-row formula problems
      for (var ec2 = 0; ec2 <= lastCol; ec2++) {
        var cl2 = cellAt(r, ec2);
        if (hasF(cl2) && /#REF!/i.test(cl2.f)) add('error', 'formulas', clientName, r, ec2, who, 'Broken formula in ' + (String(cols[ec2].bottom || '').trim() || 'column ' + colName(ec2) + ' (no heading — looks like a stray cell outside the table)') + ': =' + cl2.f, String(cols[ec2].bottom || '').trim() ? 'A column it used was deleted. Copy the formula from a working row.' : 'Delete it if it is not needed, so it cannot be picked up by mistake.');
        else if (isErr(cl2)) add('error', 'formulas', clientName, r, ec2, who, 'Shows ' + (cl2.w || '#ERR') + ' in ' + (cols[ec2].bottom || colName(ec2)) + (hasF(cl2) ? ' (=' + cl2.f + ')' : ''), 'Usually a knock-on from a broken cell it uses. Fix that cell and this clears.');
      }

      // daily cells
      var seq = [], worked = [];
      weeks.forEach(function (wk, wi) {
        var dayHours = 0, hCount = 0;
        wk.days.forEach(function (dc) {
          var cl = cellAt(r, dc), item = { c: dc, code: null, date: dates[dc] || null };
          seq.push(item);
          if (isBlank(cl) || isErr(cl)) return;
          if (isNum(cl)) {
            var v = cl.v;
            if (v < 0) add('error', 'input', clientName, r, dc, who, 'Negative hours (' + v + ')', '');
            else if (v > (Number(cfg.maxDailyHours) || 24)) add('error', 'input', clientName, r, dc, who, hrs(v) + ' hours in one day', 'Check for a typo.');
            dayHours += v; if (v > 0) { worked.push(v); emp.dayLog.push({ date: item.date, c: dc, v: v }); }
            return;
          }
          if (cl.t === 's') {
            var raw = cl.v, t = raw.trim();
            if (t === '') add('error', 'input', clientName, r, dc, who, 'Cell contains only spaces', 'Clear the cell (select it, press Delete). It looks empty but is not.');
            else if (t !== raw) add('error', 'input', clientName, r, dc, who, 'Stray space in "' + raw + '"', 'Retype it as "' + t + '". Codes and hours with spaces are missed by the formulas.');
            if (t && /^-?\d+(\.\d+)?$/.test(t)) add('error', 'input', clientName, r, dc, who, 'Hours "' + t + '" are stored as text and will not be added up', 'Retype the number.');
            else if (t && !allowedSet[t]) {
              if (allowedSet[t.toUpperCase()]) add('error', 'input', clientName, r, dc, who, 'Lowercase code "' + t + '"', 'Use "' + t.toUpperCase() + '".');
              else add('error', 'input', clientName, r, dc, who, 'Invalid code "' + t + '" in a timesheet cell', 'Allowed: hours, blank, or ' + allowed.join(', ') + '.');
            }
            item.code = t.toUpperCase();
            if (item.code === 'H') hCount++;
            return;
          }
          add('error', 'input', clientName, r, dc, who, 'Unexpected value in a timesheet cell (' + txt(cl) + ')', '');
        });
        var hcol = wk.summary.hrs, pcol = wk.summary.pay, rcol = wk.summary.rate;
        var wHours = hcol != null ? num(cellAt(r, hcol)) : dayHours;
        var wRate = rcol != null ? num(cellAt(r, rcol)) : rate;
        if (hcol != null && !isErr(cellAt(r, hcol)) && !close(wHours, dayHours))
          add('error', 'weekly', clientName, r, hcol, who, 'Week ' + (wi + 1) + ' hours ' + hrs(wHours) + ' ≠ daily hours added up ' + hrs(dayHours), 'The SUM may not cover all seven days, or a number was typed over it.');
        if (rcol != null && (wHours > 0) && !(wRate > 0)) add('error', 'holiday', clientName, r, rcol, who, 'Week ' + (wi + 1) + ' rate is ' + money(wRate) + ' but ' + hrs(wHours) + ' hours are worked', 'Enter the hourly rate.');
        if (rcol != null && rate > 0 && wRate > 0 && !close(wRate, rate)) add('review', 'hr', clientName, r, rcol, who, 'Week ' + (wi + 1) + ' rate ' + money(wRate) + ' differs from week 1 rate ' + money(rate), 'Fine if there was a pay rise mid-period; otherwise correct it.');
        if (pcol != null) {
          var wPay = num(cellAt(r, pcol));
          if (!isErr(cellAt(r, pcol)) && !closeAny(wPay, [wHours * wRate, dayHours * wRate]))
            add('error', 'weekly', clientName, r, pcol, who, 'Week ' + (wi + 1) + ' pay ' + money(wPay) + ' ≠ ' + hrs(wHours) + ' hrs × ' + money(wRate) + ' = ' + money(round2(wHours * wRate)), 'Difference ' + money(round2(wPay - wHours * wRate)) + '.');
          emp.pay += wPay;
        } else emp.pay += wHours * wRate;
        wk.cur = { hours: wHours, hCount: hCount };
        emp.hours += wHours;
      });

      // formulas: typed over, missing, or different from the rest of the column
      formulaCols.forEach(function (fc) {
        var cl = cellAt(r, fc);
        if (expectF[fc] && !hasF(cl)) {
          if (isBlank(cl)) add('error', 'formulas', clientName, r, fc, who, 'Formula missing in ' + (cols[fc].bottom || colName(fc)), 'Rows above and below have a formula here. Copy it down.');
          else add('error', 'formulas', clientName, r, fc, who, 'Typed value ' + txt(cl) + ' over the formula in ' + (cols[fc].bottom || colName(fc)), 'Someone typed a number over the formula. Copy the formula back from the row above.');
          return;
        }
        var cp = colPattern[fc];
        if (cp && hasF(cl) && !/#REF!/i.test(cl.f) && relForm(cl.f, r, fc) !== cp.pat) {
          var ex = cellAt(cp.example, fc);
          add('error', 'formulas', clientName, r, fc, who, 'Formula in ' + (cols[fc].bottom || colName(fc)) + ' differs from the rest of the column: =' + cl.f, 'Most rows use =' + ex.f + ' (row ' + (cp.example + 1) + '). Copy the correct formula across.');
        }
      });

      // holiday
      var hDays = seq.filter(function (s) { return s.code === 'H'; });
      emp.hDays = hDays.length;
      emp.hDates = hDays.map(function (s) { return { date: s.date, cell: A(r, s.c) }; });
      emp.holHours = holHrsCol >= 0 ? num(cellAt(r, holHrsCol)) : (mBy.holhrs != null ? num(cellAt(r, mBy.holhrs)) : 0);
      var holRate = holRateCol >= 0 ? num(cellAt(r, holRateCol)) : rate;
      var holCell = holHrsCol >= 0 ? holHrsCol : (mBy.holhrs != null ? mBy.holhrs : dayCols[0]);
      if (holPayCol >= 0) {
        emp.holPay = num(cellAt(r, holPayCol));
        if (!close(emp.holPay, emp.holHours * holRate)) add('error', 'holiday', clientName, r, holPayCol, who, 'Holiday pay ' + money(emp.holPay) + ' ≠ ' + hrs(emp.holHours) + ' hrs × ' + money(holRate) + ' = ' + money(round2(emp.holHours * holRate)), '');
      } else emp.holPay = mBy.holpay != null ? num(cellAt(r, mBy.holpay)) : emp.holHours * holRate;
      if (hDays.length) {
        if (!(emp.holHours > 0)) add('error', 'holiday', clientName, r, holCell, who, hDays.length + ' day(s) marked H but no holiday hours entered', 'H on ' + hDays.map(function (s) { return s.date ? fmtDay(s.date) : A(r, s.c); }).join(', ') + '. Enter the holiday hours so they are paid.');
        if (!(holRate > 0)) add('error', 'holiday', clientName, r, holRateCol >= 0 ? holRateCol : rateCol, who, 'Holiday rate is ' + money(holRate) + ' but ' + hDays.length + ' day(s) are marked H', 'Holiday must be paid at a rate above £0.00.');
        if (emp.holHours > 0) {
          if (worked.length) {
            var freq = {}, mode = null, modeN = 0, total = 0;
            worked.forEach(function (v) { total += v; var key = round2(v); freq[key] = (freq[key] || 0) + 1; if (freq[key] > modeN || (freq[key] === modeN && key > mode)) { mode = key; modeN = freq[key]; } });
            var avg = total / worked.length;
            var expMode = hDays.length * mode, expAvg = round2(hDays.length * avg);
            if (!close(emp.holHours, expMode) && !close(emp.holHours, expAvg))
              add('error', 'holiday', clientName, r, holCell, who, 'Holiday hours ' + hrs(emp.holHours) + ' do not match the working pattern: ' + hDays.length + ' H day(s) × ' + hrs(mode) + ' hrs = ' + hrs(expMode) + (Math.abs(expAvg - expMode) > 0.01 ? ' (or ' + hrs(expAvg) + ' using the average day)' : ''), 'Normal day taken from the hours worked this period.');
          } else {
            add('review', 'hr', clientName, r, holCell, who, 'Holiday only this period (' + hDays.length + ' H day(s), ' + hrs(emp.holHours) + ' hrs) — check last period for the working pattern', 'No worked days this period to compare against.');
          }
        }
      } else if (emp.holHours > 0) add('error', 'holiday', clientName, r, holCell, who, hrs(emp.holHours) + ' holiday hours entered but no day is marked H', 'Mark the holiday dates with H (they are needed to match the holiday forms), or remove the hours.');

      // memo / redundancy amounts
      if (memoCol >= 0) {
        var mcl = cellAt(r, memoCol);
        if (isNum(mcl)) { emp.memo = mcl.v; if (Math.abs(mcl.v) > 0.004) add('review', 'hr', clientName, r, memoCol, who, 'Memo amount ' + money(mcl.v) + ' entered', 'Check the memo is approved and goes on the right payslip.'); }
        else if (txt(mcl).trim()) add('review', 'hr', clientName, r, memoCol, who, 'Memo: "' + txt(mcl).trim() + '"', 'Read the memo and act on it before payroll.');
      }
      if (redCol >= 0) {
        var rcl = cellAt(r, redCol);
        if (isNum(rcl)) emp.red = rcl.v;
        if ((isNum(rcl) && Math.abs(rcl.v) > 0.004) || (!isNum(rcl) && txt(rcl).trim())) add('review', 'hr', clientName, r, redCol, who, 'Redundancy pay entered: ' + (isNum(rcl) ? money(rcl.v) : txt(rcl).trim()), 'Check the redundancy calculation and leaver details.');
      }

      // monthly totals
      monthly.forEach(function (m) {
        var cl = cellAt(r, m), v = num(cl), k = cols[m].kind, exp = null, alts = [], label = '';
        emp.monthly[m] = v;
        if (isErr(cl) || (hasF(cl) && /#REF!/i.test(cl.f))) return;
        if (k === 'hrs') { exp = emp.hours; label = 'weeks 1–' + weeks.length + ' hours added up'; }
        else if (k === 'hrsinc') { exp = emp.hours + emp.holHours; label = 'worked hours ' + hrs(emp.hours) + ' + holiday hours ' + hrs(emp.holHours); }
        else if (k === 'holhrs') { if (holHrsCol >= 0) { exp = emp.holHours; label = 'the holiday hours'; } }
        else if (k === 'pay') { exp = emp.pay; label = 'weekly pay added up'; }
        else if (k === 'holpay') { exp = emp.holPay; alts = [emp.holHours * holRate]; label = 'holiday pay'; }
        else if (k === 'gross') {
          var basic = mBy.pay != null ? num(cellAt(r, mBy.pay)) : emp.pay;
          exp = basic + emp.holPay + emp.memo + emp.red;
          label = 'basic ' + money(basic) + ' + holiday ' + money(emp.holPay) + (memoCol >= 0 ? ' + memo ' + money(emp.memo) : '') + (redCol >= 0 ? ' + redundancy ' + money(emp.red) : '');
        }
        if (exp != null && !close(v, exp) && !closeAny(v, alts)) {
          var isH = isHoursKind(k);
          add('error', 'monthly', clientName, r, m, who, (cols[m].bottom || 'Monthly total') + ' is ' + (isH ? hrs(v) : money(v)) + ' but ' + label + ' = ' + (isH ? hrs(exp) : money(round2(exp))), 'Difference ' + (isH ? hrs(v - exp) : money(round2(v - exp))) + '.');
        }
      });
      if (mBy.hrs != null) emp.hours = emp.monthly[mBy.hrs];
      if (mBy.pay != null) emp.pay = emp.monthly[mBy.pay];
      emp.gross = mBy.gross != null ? emp.monthly[mBy.gross] : emp.pay + emp.holPay + emp.memo + emp.red;

      if ((emp.hours > 0 || worked.length) && !(rate > 0) && rateCol >= 0) add('error', 'holiday', clientName, r, rateCol, who, 'Rate is ' + money(rate) + ' but hours are recorded', 'Enter the hourly rate above £0.00.');

      // HR codes and sickness
      var seen = {};
      seq.forEach(function (s) { if (s.code && HR_CODES[s.code]) (seen[s.code] = seen[s.code] || []).push(s); });
      Object.keys(seen).forEach(function (code) {
        add('review', 'hr', clientName, r, seen[code][0].c, who, HR_CODES[code] + ' on ' + seen[code].length + ' day(s)', seen[code].map(function (s) { return s.date ? fmtDay(s.date) : A(r, s.c); }).join(', '));
      });
      var run = [];
      function flush() {
        if (run.length >= (parseInt(cfg.sickRunDays, 10) || 4)) add('review', 'hr', clientName, r, run[0].c, who, run.length + ' sick days in a row (' + run.map(function (x) { return x.code; }).filter(function (x, i, a) { return a.indexOf(x) === i; }).join('/') + ') — check SSP and fit note',
          (run[0].date ? fmtDay(run[0].date) + ' to ' + fmtDay(run[run.length - 1].date) : A(r, run[0].c) + ' to ' + A(r, run[run.length - 1].c)) + '. Check SSP; a sick note is needed for more than ' + (parseInt(cfg.sickNoteDays, 10) || 5) + ' calendar days.');
        run = [];
      }
      seq.forEach(function (s) { if (sickSet[s.code]) run.push(s); else if (s.code || s.c === undefined || !isBlank(cellAt(r, s.c))) flush(); });
      flush();
      emp.sDays = seq.filter(function (s) { return sickSet[s.code]; }).length;
      emp.sDates = seq.filter(function (s) { return sickSet[s.code]; }).map(function (s) { return { date: s.date || null, code: s.code, cell: A(r, s.c) }; });
      emp.mlDays = seq.filter(function (s) { return s.code === 'ML'; }).length;
      emp.plDays = seq.filter(function (s) { return s.code === 'PL'; }).length;
      emp.aDays = seq.filter(function (s) { return s.code === 'A'; }).length;
      emp.leaver = seq.some(function (s) { return s.code === 'L'; });

      result.employees.push(emp);
      if (empNo) (empByNo[empNo] = empByNo[empNo] || []).push(emp);
      var sk = emp.site;
      if (!siteMap[sk]) siteMap[sk] = { site: sk, headcount: 0, hours: 0, holHours: 0, gross: 0, pay: 0, holPay: 0, memo: 0 };
      siteMap[sk].headcount++; siteMap[sk].hours += emp.hours; siteMap[sk].holHours += emp.holHours; siteMap[sk].gross += emp.gross; siteMap[sk].pay += emp.pay; siteMap[sk].holPay += emp.holPay; siteMap[sk].memo += emp.memo;
      if (emp.hDays) result.holidays.push({ who: who, empNo: empNo, name: name, site: sk, r: r, holHours: emp.holHours, dates: emp.hDates });
    });

    // same employee number on more than one row: normal when someone works at several sites or in two roles,
    // as long as the name is the same and they are not booked for more than a day's hours on the same date
    var maxDay = Number(cfg.maxDailyHours) || 24;
    Object.keys(empByNo).forEach(function (no) {
      var list = empByNo[no]; if (list.length < 2) return;
      // each row is compared with the first row for this number on its own: an exact match is fine, a close
      // match is a misspelling of the same person, anything else is a different person on the same number
      var base = list[0], people = [base];
      list.slice(1).forEach(function (e) {
        if (e.name === base.name) { people.push(e); return; }
        if (similarName(e.name, base.name)) {
          people.push(e);
          add('error', 'input', clientName, e.r, surCol >= 0 ? surCol : (nameCol >= 0 ? nameCol : empCol), e.who, 'Name spelled differently for the same employee number: "' + base.name + '" (row ' + (base.r + 1) + ') vs "' + e.name + '"', 'Use the exact spelling held in the payroll system on every row.');
        } else add('error', 'input', clientName, e.r, empCol, e.who, 'Employee number ' + no + ' is also used on row ' + (base.r + 1) + ' for "' + base.name + '"', 'Each person needs their own number, or the wrong person gets paid.');
      });
      list = people; if (list.length < 2) return;
      // on the same site a repeat needs a different job title or pay rate, otherwise it looks like a duplicate row
      var seenSite = {};
      list.forEach(function (e) {
        var key = e.site + '|' + String(e.role || '').toLowerCase().replace(/[^a-z0-9]/g, '') + '|' + pennies(e.rate);
        var first = seenSite[key];
        if (!first) { seenSite[key] = e; return; }
        add('error', 'input', clientName, e.r, roleCol >= 0 ? roleCol : empCol, e.who,
          'Same person twice on ' + e.site + ' with the same job title' + (e.role ? ' "' + e.role + '"' : '') + ' and rate ' + money(e.rate) + ' (rows ' + (first.r + 1) + ' and ' + (e.r + 1) + ')',
          'A repeat on the same site is fine only with a different job title or pay rate. If this is a second role, give it its own job title; if not, remove the duplicate row so they are not paid twice.');
      });
      var byDay = {};
      list.forEach(function (e) {
        e.dayLog.forEach(function (d) {
          var k = d.date ? new Date(d.date).toISOString().slice(0, 10) : 'col' + d.c;
          (byDay[k] = byDay[k] || []).push({ e: e, c: d.c, v: d.v, date: d.date });
        });
      });
      Object.keys(byDay).forEach(function (k) {
        var items = byDay[k]; if (items.length < 2) return;
        var tot = items.reduce(function (a, x) { return a + x.v; }, 0);
        if (tot <= maxDay) return;
        var last = items[items.length - 1];
        add('error', 'input', clientName, last.e.r, last.c, last.e.who,
          hrs(tot) + ' hours on ' + (last.date ? new Date(last.date).toLocaleDateString('en-GB', { weekday: 'short', day: 'numeric', month: 'short' }) : 'the same day') + ' across their rows (' + items.map(function (x) { return A(x.e.r, x.c) + ' ' + hrs(x.v) + ' at ' + x.e.site; }).join(', ') + ')',
          'More than ' + maxDay + ' hours in one day across sites: hours were probably entered twice.');
      });
    });

    // rows with no employee but with hours or pay
    var payCols = weekSummaryCols.filter(function (c) { return cols[c].kind !== 'rate'; }).concat(monthly, [holHrsCol, holPayCol, memoCol, redCol].filter(function (x) { return x >= 0; }), dayCols);
    payCols.forEach(function (pc) {
      var broken = {}, stray = [];
      tplRows.forEach(function (tr) {
        var cl = cellAt(tr.r, pc);
        if (hasF(cl) && /#REF!/i.test(cl.f)) { var s0 = siteOf(tr); (broken[s0] = broken[s0] || []).push(tr.r); }
        else if (isNum(cl) && Math.abs(cl.v) > 0.004) stray.push({ r: tr.r, v: cl.v, site: siteOf(tr) });
      });
      Object.keys(broken).forEach(function (site) {
        var rs = broken[site], f0 = cellAt(rs[0], pc).f;
        add('error', 'formulas', clientName, rs[0], pc, 'Empty rows (' + site + ')', 'Broken formula in ' + (cols[pc].bottom || colName(pc)) + ' on ' + rs.length + ' unused row' + (rs.length > 1 ? 's' : '') + ' (' + A(rs[0], pc) + (rs.length > 1 ? ':' + A(rs[rs.length - 1], pc) : '') + '): =' + f0,
          'The first new starter added here will get a broken total. Copy a working formula down these rows.');
      });
      stray.forEach(function (x) { add('error', 'sitetotals', clientName, x.r, pc, 'Empty row (' + x.site + ')', (isHoursKind(cols[pc].kind) ? hrs(x.v) + ' hrs' : money(x.v)) + ' in ' + (cols[pc].bottom || colName(pc)) + ' on a row with no employee', 'It is added into the site total. Clear it or add the employee details.'); });
    });

    // ---------- total rows ----------
    var totalCols = dayCols.concat(payCols.filter(function (c) { return dayCols.indexOf(c) < 0; }));
    var totF = {}; totalCols.forEach(function (tc) { totF[tc] = totalRows.some(function (t) { return hasF(cellAt(t.r, tc)); }); });
    var prevBoundary = -1;
    totalRows.forEach(function (tr) {
      var inBlock = bodyRows.filter(function (x) { return x.r < tr.r && x.r > prevBoundary && x.block === tr.block; });
      var all = bodyRows.filter(function (x) { return x.r < tr.r; });
      var label = tr.label || 'Total row';
      totalCols.forEach(function (tc) {
        var cl = cellAt(tr.r, tc), bSum = 0, aSum = 0;
        inBlock.forEach(function (x) { bSum += num(cellAt(x.r, tc)); });
        all.forEach(function (x) { aSum += num(cellAt(x.r, tc)); });
        var fmt = function (v) { return isHoursKind(cols[tc].kind) || cols[tc].isDay ? hrs(v) + ' hrs' : money(v); };
        if (isBlank(cl) && !hasF(cl)) {
          if (Math.abs(bSum) > 0.004 && inBlock.length && totF[tc]) add('error', 'sitetotals', clientName, tr.r, tc, label, 'Total missing for ' + (cols[tc].bottom || colName(tc)) + ' (rows add up to ' + fmt(bSum) + ')', 'Add a SUM for this column.');
          return;
        }
        if (!hasF(cl) && totF[tc]) add('error', 'formulas', clientName, tr.r, tc, label, 'Typed value ' + txt(cl) + ' over the total formula in ' + (cols[tc].bottom || colName(tc)), 'Put the SUM back so the total updates.');
        if (hasF(cl) && /#REF!/i.test(cl.f)) add('error', 'formulas', clientName, tr.r, tc, label, 'Broken total formula: =' + cl.f, '');
        if (hasF(cl)) {
          var m = String(cl.f).match(/^SUM\(\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)\)$/i);
          if (m && inBlock.length) {
            var lo = parseInt(m[2], 10) - 1, hi = parseInt(m[4], 10) - 1;
            var missed = inBlock.filter(function (x) { return x.r < lo || x.r > hi; });
            if (missed.length) add('error', 'sitetotals', clientName, tr.r, tc, label, 'Total =' + cl.f + ' misses row' + (missed.length > 1 ? 's ' : ' ') + missed.map(function (x) { return x.r + 1; }).join(', '), 'Widen the SUM to cover every row of this site.');
          }
        }
        if (isErr(cl)) { add('error', 'formulas', clientName, tr.r, tc, label, 'Total shows ' + (cl.w || '#ERR') + ' in ' + (cols[tc].bottom || colName(tc)), 'Usually caused by a broken formula in the rows above. Fix those and this clears.'); return; }
        var v = num(cl);
        if (!(inBlock.length && close(v, bSum)) && !close(v, aSum))
          add('error', 'sitetotals', clientName, tr.r, tc, label, (cols[tc].bottom || colName(tc)) + ' total ' + fmt(v) + ' ≠ rows above added up ' + fmt(inBlock.length ? bSum : aSum), 'The SUM may miss rows, or a value was typed over it.');
      });
      prevBoundary = tr.r;
    });
    if (!totalRows.length) notes.push('No site total rows found on the ' + clientName + ' tab (rows containing the word "Total").');

    // ---------- broken cells anywhere else on the rows (stray columns, notes past the table) ----------
    var reported = {}; issues.forEach(function (i) { if (i.sheet === clientName && i.r != null) reported[i.r + ',' + i.c] = 1; });
    var whoByRow = {}; result.employees.forEach(function (e) { whoByRow[e.r] = e.who; });
    var kindByRow = {}; rows.forEach(function (x) { kindByRow[x.r] = x.kind; });
    for (var sr = dataStart; sr <= rng.e.r; sr++) {
      for (var sc = rng.s.c; sc <= rng.e.c; sc++) {
        var scl = cellAt(sr, sc); if (!scl || reported[sr + ',' + sc]) continue;
        // unused template rows are already reported per column, in groups
        if (kindByRow[sr] !== 'employee' && kindByRow[sr] !== 'total' && cols[sc] && String(cols[sc].bottom || '').trim()) continue;
        var brokenF = hasF(scl) && /#REF!/i.test(scl.f);
        if (!brokenF && !isErr(scl)) continue;
        var hdrTxt = cols[sc] && String(cols[sc].bottom || '').trim();
        add('error', 'formulas', clientName, sr, sc, whoByRow[sr] || '', (brokenF ? 'Broken formula' : 'Error value ' + (scl.w || '#ERR')) + ' in ' + (hdrTxt ? hdrTxt : 'column ' + colName(sc) + ' (no heading — looks like a stray cell outside the table)') + (hasF(scl) ? ': =' + scl.f : ''),
          hdrTxt ? 'Re-copy the formula from a working row.' : 'Delete it if it is not needed, so it cannot be picked up by mistake.');
      }
    }

    // ---------- Summary ----------
    reconcileSummary();

    function reconcileSummary() {
      if (!summaryName) { add('error', 'summary', '', null, null, '', 'No "' + cfg.summarySheet + '" tab found', 'Tabs found: ' + wb.SheetNames.join(', ') + '.'); return; }
      var sws = wb.Sheets[summaryName];
      if (!sws || !sws['!ref']) { add('error', 'summary', summaryName, null, null, '', 'The Summary tab is empty'); return; }
      var sr = U.decode_range(sws['!ref']);
      function sc(r, c) { return sws[A(r, c)]; }
      var sMerge = {};
      (sws['!merges'] || []).forEach(function (m) { for (var r = m.s.r; r <= m.e.r; r++) for (var c = m.s.c; c <= m.e.c; c++) if (r !== m.s.r || c !== m.s.c) sMerge[A(r, c)] = A(m.s.r, m.s.c); });
      function sh(r, c) { var cl = sc(r, c); if (!isBlank(cl)) return cl; var o = sMerge[A(r, c)]; return o ? sws[o] : cl; }
      var best = -1, bestHits = 0;
      for (var r = sr.s.r; r <= Math.min(sr.e.r, sr.s.r + 20); r++) {
        var hits = 0;
        for (var c = sr.s.c; c <= sr.e.c; c++) { var t = txt(sc(r, c)).toLowerCase(); if (t && t.length < 40 && /name|emp|cost|hour|hrs|pay|hol|gross|total|rate|memo|site|client/.test(t)) hits++; }
        if (hits > bestHits) { bestHits = hits; best = r; }
      }
      if (best < 0 || bestHits < 2) { add('error', 'summary', summaryName, null, null, '', 'Could not find the header row on the Summary tab'); return; }
      var heads = [];
      for (var c1 = sr.s.c; c1 <= sr.e.c; c1++) {
        var group = best > sr.s.r ? txt(sh(best - 1, c1)).trim() : '';
        heads.push({ c: c1, group: group, h: txt(sc(best, c1)).replace(/\s+/g, ' ').trim() });
      }
      var sCost = -1, sEmp = -1, sName = -1;
      heads.forEach(function (x) {
        if (sCost < 0 && /cost\s*cent/i.test(x.h)) sCost = x.c;
        if (sEmp < 0 && /(emp|employee|staff|payroll)\.?\s*(no|num|number|#|id)|^(no|id)\.?$/i.test(x.h)) sEmp = x.c;
        if (sName < 0 && /name|surname/i.test(x.h)) sName = x.c;
      });
      var mode = sCost >= 0 && costCol >= 0 && sEmp < 0 ? 'cost centre' : (sEmp >= 0 || sName >= 0 ? 'employee' : 'totals');
      result.summaryMode = mode;

      // which Client column each Summary column reports
      function clientColFor(x) {
        var h = x.h.toLowerCase(), g = x.group.toLowerCase();
        if (!h || /budget|difference|variance|diff\b/.test(h)) return null;
        var wm = g.match(/week\s*(\d+)/) || h.match(/w(?:ee)?k\s*(\d+)/);
        var isHours = /hour|hrs/.test(h), isPay = /pay|£|amount|total/.test(h);
        if (/memo/.test(h)) return memoCol >= 0 ? memoCol : null;
        if (/redund/.test(h)) return redCol >= 0 ? redCol : null;
        if (/hol/.test(h)) return isHours ? (holHrsCol >= 0 ? holHrsCol : mBy.holhrs) : (holPayCol >= 0 ? holPayCol : (mBy.holpay != null ? mBy.holpay : null));
        if (wm) { var wk = weeks[parseInt(wm[1], 10) - 1]; if (!wk) return null; return isHours ? wk.summary.hrs : (isPay ? wk.summary.pay : null); }
        if (/total|month/.test(g) || /total|month/.test(h) || mode === 'employee') {
          if (isHours) return /inc/.test(h) ? mBy.hrsinc : (mBy.hrs != null ? mBy.hrs : null);
          if (/gross|\+/.test(h) || (isPay && /total/.test(g))) return mBy.gross != null ? mBy.gross : mBy.pay;
          if (isPay) return mBy.pay != null ? mBy.pay : mBy.gross;
        }
        // same header text as a Client monthly column
        var norm = function (s) { return String(s || '').toLowerCase().replace(/[^a-z]/g, ''); };
        for (var i = 0; i < monthly.length; i++) if (norm(cols[monthly[i]].bottom) === norm(x.h)) return monthly[i];
        return null;
      }
      var map = [];
      heads.forEach(function (x) {
        if ([sCost, sEmp, sName].indexOf(x.c) >= 0) return;
        var cc = clientColFor(x);
        if (cc != null && cc >= 0) map.push({ s: x.c, c: cc, label: (x.group ? x.group + ' › ' : '') + x.h });
      });
      result.summaryMap = map.map(function (m) { return { summary: colName(m.s), summaryHeader: m.label, client: colName(m.c), clientHeader: cols[m.c].bottom }; });
      if (!map.length) { add('error', 'summary', summaryName, best, null, '', 'None of the Summary columns could be matched to Client columns', 'Headers like "Week 1 › Actual Hours" or "Total › Actual Pay £" are expected.'); return; }

      // Summary rows
      var sRows = [], sTotals = [];
      for (var r3 = best + 1; r3 <= sr.e.r; r3++) {
        var lab = []; for (var c8 = sr.s.c; c8 <= sr.e.c; c8++) { var cl8 = sc(r3, c8); if (cl8 && cl8.t === 's' && cl8.v.trim()) lab.push(cl8.v.trim()); }
        lab = lab.join(' ');
        var key = mode === 'cost centre' ? txt(sc(r3, sCost)).trim() : (sEmp >= 0 ? txt(sc(r3, sEmp)).trim() : '');
        var nm = sName >= 0 ? txt(sc(r3, sName)).trim() : '';
        var anyNum = map.some(function (m) { return isNum(sc(r3, m.s)); });
        if (!anyNum && !key && !nm) continue;
        if (/\btotals?\b/i.test(lab) || (!key && !nm && anyNum)) { sTotals.push({ r: r3, label: lab || 'Summary total' }); continue; }
        sRows.push({ r: r3, key: key, name: nm });
      }
      // #REF! anywhere on the Summary
      for (var rr = sr.s.r; rr <= sr.e.r; rr++) for (var cc2 = sr.s.c; cc2 <= sr.e.c; cc2++) {
        var x2 = sc(rr, cc2);
        if (x2 && x2.f && /#REF!/i.test(x2.f)) add('error', 'formulas', summaryName, rr, cc2, '', 'Broken formula: =' + x2.f, '');
        else if (isErr(x2)) add('error', 'formulas', summaryName, rr, cc2, '', 'Formula error ' + (x2.w || ''), '');
      }
      // figures on the Summary must come from formulas
      map.forEach(function (m) {
        sRows.forEach(function (x) { var cl = sc(x.r, m.s); if (!isBlank(cl) && !hasF(cl)) add('error', 'formulas', summaryName, x.r, m.s, x.name || x.key, 'Typed value ' + txt(cl) + ' in ' + m.label + ' instead of a formula', 'Summary figures should pull from the Client tab.'); });
        sTotals.forEach(function (x) { var cl = sc(x.r, m.s); if (!isBlank(cl) && !hasF(cl)) add('error', 'formulas', summaryName, x.r, m.s, x.label, 'Typed value ' + txt(cl) + ' over the total formula in ' + m.label, 'Put the SUM/SUBTOTAL back.'); });
      });
      function fmtC(cc, v) { return isHoursKind(cols[cc].kind) ? hrs(v) + ' hrs' : money(v); }

      if (mode === 'cost centre') {
        var groups = {};
        bodyRows.forEach(function (x) {
          var k = txt(cellAt(x.r, costCol)).trim(); if (!k) return;
          var g = groups[k] = groups[k] || { key: k, rows: [], site: siteOf(x) };
          g.rows.push(x.r);
        });
        var seenKeys = {};
        sRows.forEach(function (x) {
          var g = groups[x.key];
          seenKeys[x.key] = true;
          if (!g) { add('error', 'summary', summaryName, x.r, sCost, x.key, 'Cost centre "' + x.key + '" is on the Summary but not on the ' + clientName + ' tab', 'Check the cost centre code.'); return; }
          map.forEach(function (m) {
            var cv = 0; g.rows.forEach(function (rr2) { cv += num(cellAt(rr2, m.c)); });
            var sv = num(sc(x.r, m.s));
            if (!close(sv, cv)) add('error', 'summary', summaryName, x.r, m.s, g.site + ' (' + x.key + ')', m.label + ': Summary ' + fmtC(m.c, sv) + ' ≠ ' + clientName + ' column ' + colName(m.c) + ' (' + cols[m.c].bottom + ') ' + fmtC(m.c, cv), 'Difference ' + fmtC(m.c, sv - cv) + '. Check the SUMIF points at the right column.');
          });
        });
        Object.keys(groups).forEach(function (k) {
          if (seenKeys[k]) return;
          var g = groups[k], hasMoney = false, people = 0;
          g.rows.forEach(function (rr3) {
            if (rows.some(function (x) { return x.r === rr3 && x.kind === 'employee'; })) people++;
            map.forEach(function (m) { if (Math.abs(num(cellAt(rr3, m.c))) > 0.004) hasMoney = true; });
          });
          add(hasMoney || people ? 'error' : 'review', 'summary', clientName, g.rows[0], costCol, g.site + ' (' + k + ')',
            g.site + ' (cost centre ' + k + ') has no row on the Summary tab' + (hasMoney ? ' — its hours/pay are left out of the Summary' : (people ? ' — ' + people + ' employee(s) are left out' : '')),
            'Add a Summary row for cost centre ' + k + ', or correct the cost centre on the ' + clientName + ' tab.');
        });
      } else if (mode === 'employee') {
        var byId = {}, byName = {};
        result.employees.forEach(function (e) { if (e.empNo) byId[e.empNo.toLowerCase()] = e; if (e.name) byName[nk(e.name)] = e; });
        var hit = {};
        sRows.forEach(function (x) {
          var e = (x.key && byId[x.key.toLowerCase()]) || (x.name && byName[nk(x.name)]);
          var who = x.name ? x.name + (x.key ? ' (' + x.key + ')' : '') : x.key;
          if (!e) { add('error', 'summary', summaryName, x.r, sEmp >= 0 ? sEmp : sName, who, who + ' is on the Summary but not on the ' + clientName + ' tab', ''); return; }
          hit[e.r] = true;
          map.forEach(function (m) {
            var sv = num(sc(x.r, m.s)), cv = num(cellAt(e.r, m.c));
            if (!close(sv, cv)) add('error', 'summary', summaryName, x.r, m.s, e.who, m.label + ' ' + fmtC(m.c, sv) + ' on Summary ≠ ' + fmtC(m.c, cv) + ' on ' + clientName + ' (' + A(e.r, m.c) + ')', 'Difference ' + fmtC(m.c, sv - cv) + '.');
          });
        });
        result.employees.forEach(function (e) { if (!hit[e.r]) add('error', 'summary', clientName, e.r, empCol >= 0 ? empCol : nameCol, e.who, e.who + ' is missing from the Summary tab', 'They will not be paid if payroll runs from the Summary.'); });
      }
      // grand totals: Summary total row vs its rows, and vs the whole Client tab
      map.forEach(function (m) {
        var rowsSum = 0; sRows.forEach(function (x) { rowsSum += num(sc(x.r, m.s)); });
        var gt = sTotals.length ? sTotals[sTotals.length - 1] : null;
        if (gt && isNum(sc(gt.r, m.s)) && !close(num(sc(gt.r, m.s)), rowsSum)) add('error', 'summary', summaryName, gt.r, m.s, gt.label, m.label + ' total ' + fmtC(m.c, num(sc(gt.r, m.s))) + ' ≠ Summary rows added up ' + fmtC(m.c, rowsSum), 'The total may not cover every row.');
        if (mode === 'totals') {
          var cv = 0; bodyRows.forEach(function (x) { cv += num(cellAt(x.r, m.c)); });
          var sv = gt && isNum(sc(gt.r, m.s)) ? num(sc(gt.r, m.s)) : rowsSum;
          if (!close(sv, cv)) add('error', 'summary', summaryName, gt ? gt.r : null, gt ? m.s : null, 'All sites', m.label + ': Summary ' + fmtC(m.c, sv) + ' ≠ ' + clientName + ' ' + fmtC(m.c, cv), '');
        }
      });
      // other Summary columns on the total row (budgets, differences) must add up from the rows above too
      var gtRow = sTotals.length ? sTotals[sTotals.length - 1] : null;
      var mapS = {}; map.forEach(function (m) { mapS[m.s] = 1; });
      var totalOk = {};
      if (gtRow && sRows.length) {
        var bad = [];
        heads.forEach(function (x) {
          if (mapS[x.c]) return;
          var cl = sc(gtRow.r, x.c); if (!isNum(cl)) return;
          var sum = 0, any = false; sRows.forEach(function (y) { var c2 = sc(y.r, x.c); if (isNum(c2)) { any = true; sum += num(c2); } });
          if (!any) return;
          if (close(num(cl), sum)) { totalOk[x.c] = 1; return; }
          bad.push({ c: x.c, v: num(cl), sum: sum, typed: !hasF(cl), label: (x.group ? x.group + ' › ' : '') + x.h, isH: /hour|hrs/i.test(x.h) });
        });
        if (bad.length) {
          var roots = bad.filter(function (b2) { return b2.typed; }); if (!roots.length) roots = bad;
          var f2 = function (b2) { return b2.isH ? hrs(b2.v) + ' hrs (rows above ' + hrs(b2.sum) + ')' : money(b2.v) + ' (rows above ' + money(b2.sum) + ')'; };
          add('error', 'summary', summaryName, gtRow.r, roots[0].c, gtRow.label,
            'Total row does not add up from the rows above: ' + roots.map(function (b2) { return A(gtRow.r, b2.c) + ' ' + b2.label + ' ' + f2(b2) + (b2.typed ? ', typed in' : ''); }).join('; '),
            (bad.length > roots.length ? (bad.length - roots.length) + ' more cell(s) on this row are wrong because they use these: ' + bad.filter(function (b2) { return roots.indexOf(b2) < 0; }).map(function (b2) { return A(gtRow.r, b2.c); }).join(', ') + '. ' : '') + 'Make the total row =SUM of the rows above (or point it at them) instead of typing figures in.');
        }
      }
      // "Difference" columns should be Actual - Budget
      heads.forEach(function (x) {
        if (!/difference|variance/i.test(x.h)) return;
        var isH = /hour|hrs/i.test(x.h);
        var act = heads.filter(function (y) { return y.group === x.group && /actual/i.test(y.h) && /hour|hrs/i.test(y.h) === isH; })[0];
        var bud = heads.filter(function (y) { return y.group === x.group && /budget/i.test(y.h) && /hour|hrs/i.test(y.h) === isH; })[0];
        if (!act || !bud) return;
        var holH = heads.filter(function (y) { return /hol/i.test(y.h) && !/hour|hrs/i.test(y.h); })[0], memoH = heads.filter(function (y) { return /memo/i.test(y.h); })[0];
        sRows.concat(sTotals).forEach(function (rw) {
          var d = num(sc(rw.r, x.c)), a = num(sc(rw.r, act.c)), b = num(sc(rw.r, bud.c));
          var extras = (holH ? num(sc(rw.r, holH.c)) : 0) + (memoH ? num(sc(rw.r, memoH.c)) : 0);
          if (rw.label && totalOk[x.c]) return; // total row difference = sum of the row differences; any budget mismatch is reported above
          if (!closeAny(d, [a - b, a - b - (isH ? 0 : extras)])) add('error', 'summary', summaryName, rw.r, x.c, rw.name || rw.key || rw.label, (x.group ? x.group + ' › ' : '') + x.h + ' shows ' + (isH ? hrs(d) : money(d)) + ' but Actual − Budget = ' + (isH ? hrs(a - b) : money(a - b)) + (extras && !isH ? ' (or ' + money(a - b - extras) + ' leaving out holiday and memo)' : ''), 'Check the formula =' + ((sc(rw.r, x.c) || {}).f || '') + '.');
        });
      });
    }

    // ---------- results ----------
    result.layout = {
      dataStartRow: dataStart + 1, headerRows: hdrRows.map(function (x) { return x + 1; }),
      empCol: empCol >= 0 ? colName(empCol) : null, nameCol: nameCol >= 0 ? colName(nameCol) : [firstCol, surCol].filter(function (x) { return x >= 0; }).map(colName).join(' + ') || null,
      rateCol: rateCol >= 0 ? colName(rateCol) : null, costCol: costCol >= 0 ? colName(costCol) : null,
      memoCol: memoCol >= 0 ? colName(memoCol) : null, redundancyCol: redCol >= 0 ? colName(redCol) : null,
      holidayInputCol: holHrsCol >= 0 ? colName(holHrsCol) : null, holidayRateCol: holRateCol >= 0 ? colName(holRateCol) : null, holidayPayCol: holPayCol >= 0 ? colName(holPayCol) : null,
      weeks: weeks.map(function (wk, i) { return { n: i + 1, days: wk.days.length, from: colName(wk.days[0]), to: colName(wk.days[wk.days.length - 1]), summary: Object.keys(wk.summary).map(function (k) { return KIND_LABEL[k] + ' ' + colName(wk.summary[k]); }).join(', ') }; }),
      monthly: monthly.map(function (m) { return { col: colName(m), header: cols[m].bottom, kind: KIND_LABEL[cols[m].kind] }; }),
      columns: cols.filter(function (x) { return x.role; }).map(function (x) { return { col: x.letter, header: x.bottom, role: x.role, formula: !!expectF[x.c] }; }),
      employeeRows: empRows.length, emptyRows: tplRows.length,
      blocks: blocks.filter(function (b) { return bodyRows.some(function (x) { return x.block === b; }); }).map(function (b) { return { site: b.site, headerRow: b.header + 1 }; }),
      totalRows: totalRows.map(function (t) { return { row: t.r + 1, label: t.label }; }), lastCol: colName(lastCol)
    };
    result.rowKinds = rows.map(function (x) { return { r: x.r, kind: x.kind }; });
    result.sites = Object.keys(siteMap).map(function (k) { return siteMap[k]; });
    var T = { headcount: 0, hours: 0, holHours: 0, pay: 0, holPay: 0, memo: 0, gross: 0 };
    result.employees.forEach(function (e) { T.headcount++; T.hours += e.hours; T.holHours += e.holHours; T.pay += e.pay; T.holPay += e.holPay; T.memo += e.memo; T.gross += e.gross; });
    result.totals = T;
    result.monthlyTotals = monthly.map(function (m) { var s = 0; result.employees.forEach(function (e) { s += e.monthly[m] || 0; }); return { col: colName(m), header: cols[m].bottom, kind: cols[m].kind, value: s }; });
    var others = wb.SheetNames.filter(function (n) { return n !== clientName && n !== summaryName; });
    if (others.length) notes.push('Not checked (not part of the Client/Summary check): ' + others.join(', ') + '.');
    return finish(result);
  }

  function finish(result) {
    // one issue per cell+message
    var seenKey = {};
    result.issues = result.issues.filter(function (i) { var k = i.sheet + '|' + i.cell + '|' + i.msg; if (seenKey[k]) return false; seenKey[k] = 1; return true; });
    var by = {};
    CATEGORIES.forEach(function (c) { by[c.id] = { errors: 0, reviews: 0 }; });
    result.issues.forEach(function (i) { if (!by[i.cat]) by[i.cat] = { errors: 0, reviews: 0 }; if (i.sev === 'error') by[i.cat].errors++; else by[i.cat].reviews++; });
    result.byCategory = by;
    result.errorCount = result.issues.filter(function (i) { return i.sev === 'error'; }).length;
    result.reviewCount = result.issues.length - result.errorCount;
    result.pass = result.errorCount === 0;
    var order = { error: 0, review: 1 };
    var sheetOrder = function (s) { return s === result.clientName ? 0 : (s === result.summaryName ? 1 : 2); };
    result.issues.sort(function (a, b) { return (order[a.sev] - order[b.sev]) || (sheetOrder(a.sheet) - sheetOrder(b.sheet)) || ((a.r == null ? -1 : a.r) - (b.r == null ? -1 : b.r)) || ((a.c || 0) - (b.c || 0)); });
    return result;
  }

  // ---------- Statutory Sick Pay (GOV.UK rules for sickness from 6 April 2026) ----------
  // SSP = the lower of the weekly rate (£123.25 in 2026/27) or 80% of average weekly earnings, paid from the
  // first qualifying day (no waiting days, no lower earnings limit) for a period of incapacity for work (PIW):
  // 4 or more days in a row off sick, counting rest days in between. Daily rate = weekly rate / qualifying
  // days in the week (the days the person normally works). Up to 28 weeks.
  // p: { sick: [iso], worked: { iso: earnings }, hol: { iso: earnings } }, opts: { weekly, from (iso of period start) }
  function ssp(p, opts) {
    opts = opts || {};
    var weekly = Number(opts.weekly) || 123.25, DAY = 86400000;
    var iso = function (t) { return new Date(t).toISOString().slice(0, 10); };
    var sick = (p.sick || []).filter(Boolean).filter(function (d, i, a) { return a.indexOf(d) === i; }).sort();
    var worked = p.worked || {}, hol = p.hol || {}, anyWorked = Object.keys(worked).length > 0;
    var out = { weekly: weekly, qualDays: 0, piws: [], days: 0, amount: 0, awe: null, aweFrom: null, capped: false, notes: [] };
    if (!sick.length) return out;
    // qualifying days: the weekdays this person works (hours, holiday or sick on that weekday this period)
    var wd = {}; Object.keys(worked).concat(Object.keys(hol), sick).forEach(function (d) { wd[new Date(d + 'T00:00:00Z').getUTCDay()] = 1; });
    out.qualDays = Math.min(7, Object.keys(wd).length) || 5;
    // spells of sickness: sick days with no worked day between them (rest days in between count)
    var spells = [], cur = null;
    sick.forEach(function (d) {
      var t = Date.parse(d + 'T00:00:00Z'), join = false;
      if (cur) {
        var gap = (t - cur.last) / DAY;
        join = anyWorked ? gap <= 7 : gap <= 3;
        for (var u = cur.last + DAY; join && u < t; u += DAY) if (worked[iso(u)] != null) join = false;
      }
      if (join) { cur.last = t; cur.dates.push(d); } else { cur = { first: t, last: t, dates: [d] }; spells.push(cur); }
    });
    // average weekly earnings: GOV.UK uses the 8 weeks before the sickness; the timesheet only has this period,
    // so use the weeks before the first PIW here, or else the weeks this period with no sickness
    var earn = function (a, b) { var s = 0; Object.keys(worked).forEach(function (d) { if (d >= a && d < b) s += worked[d] || 0; }); Object.keys(hol).forEach(function (d) { if (d >= a && d < b) s += hol[d] || 0; }); return s; };
    var piws = spells.filter(function (sp) { return Math.round((sp.last - sp.first) / DAY) + 1 >= 4; });
    if (piws.length && opts.from && !opts.noEarnings) {
      var start = iso(piws[0].first), weeks = Math.floor((piws[0].first - Date.parse(opts.from + 'T00:00:00Z')) / DAY / 7);
      var before = weeks >= 1 ? earn(iso(piws[0].first - weeks * 7 * DAY), start) : 0;
      if (before > 0) { out.awe = before / weeks; out.aweFrom = weeks + ' week' + (weeks > 1 ? 's' : '') + ' before ' + start; }
      else {
        // whole weeks of this period with no sick day
        var tot = 0, n = 0, f0 = Date.parse(opts.from + 'T00:00:00Z');
        for (var w = 0; w < 6; w++) {
          var a = iso(f0 + w * 7 * DAY), b = iso(f0 + (w + 1) * 7 * DAY);
          if (opts.to && a > opts.to) break;
          if (sick.some(function (d) { return d >= a && d < b; })) continue;
          var e0 = earn(a, b); if (e0 <= 0) continue; // not working that week (or not on the sheet yet)
          tot += e0; n++;
        }
        if (n) { out.awe = tot / n; out.aweFrom = n + ' week' + (n > 1 ? 's' : '') + ' with no sickness this period'; }
      }
    }
    if (out.awe != null && out.awe * 0.8 < weekly) { out.weekly = Math.round(out.awe * 0.8 * 100) / 100; out.capped = true; }
    var daily = out.weekly / out.qualDays;
    spells.forEach(function (sp) {
      var cal = Math.round((sp.last - sp.first) / DAY) + 1, isPiw = cal >= 4;
      out.piws.push({ first: iso(sp.first), last: iso(sp.last), cal: cal, days: sp.dates.length, paid: isPiw ? sp.dates.length : 0 });
      if (isPiw) out.days += sp.dates.length;
    });
    out.days = Math.min(out.days, 28 * out.qualDays);
    out.daily = Math.round(daily * 10000) / 10000;
    out.amount = Math.round(daily * out.days * 100) / 100;
    if (out.awe == null && piws.length) out.notes.push('Earnings before the sickness are not on this sheet: if they were under ' + money(weekly / 0.8) + ' a week, SSP is 80% of them instead.');
    if (spells.some(function (sp) { return Math.round((sp.last - sp.first) / DAY) + 1 < 4; })) out.notes.push('Spells of under 4 days in a row get no SSP.');
    if (p.undated) out.notes.push(p.undated + ' sick day(s) have no date, so are not counted.');
    return out;
  }

  // SSP for one person from their rows on the sheet(s) (all sites together)
  function sspForRows(emps, cfg, range) {
    var iso = function (d) { return new Date(d).toISOString().slice(0, 10); };
    var p = { sick: [], worked: {}, hol: {}, undated: 0 };
    emps.forEach(function (e) {
      (e.sDates || []).forEach(function (x) { if (x.date) p.sick.push(iso(x.date)); else p.undated++; });
      (e.dayLog || []).forEach(function (x) { if (x.date) { var k = iso(x.date); p.worked[k] = (p.worked[k] || 0) + x.v * (e.rate || 0); } });
      var hd = (e.hDates || []).filter(function (x) { return x.date; });
      hd.forEach(function (x) { var k = iso(x.date); p.hol[k] = (p.hol[k] || 0) + (e.holPay || 0) / hd.length; });
    });
    return ssp(p, { weekly: cfg && cfg.sspWeekly, from: range && range.from ? iso(range.from) : null, to: range && range.to ? iso(range.to) : null });
  }

  var api = { ssp: ssp, sspForRows: sspForRows, runChecks: runChecks, DEFAULT_CONFIG: DEFAULT_CONFIG, CATEGORIES: CATEGORIES, money: money, hrs: hrs };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.PayrollChecker = api;
})(typeof window !== 'undefined' ? window : this);
