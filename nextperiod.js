/*
- Next period: turns this period's site workbook into next period's.
- Automatically decrypts password-protected workbooks using "fairbook25" (requires xlsx-populate)
- and removes sheet protection (all tabs), workbook protection, and fileSharing locks.
- Unencrypted files run synchronously (returning the result object directly);
- encrypted files return a Promise that resolves to the result object after decryption.
- Only the Client tab changes, and only these things:
-   - the day headings (Sat 14th November …) move on to the next period's dates
-   - HOL PAY HOURS are emptied
-   - MEMO AMOUNT £ is emptied
-   - the comments (notes) on the Client tab are removed
-   - optionally, day boxes with a letter code (H, S, SSP, ML, PL …) are emptied
- Everything else (formatting, formulas, rates, hours, other tabs) is left byte for byte as it was.
- The workbook is edited inside its own files, so nothing is lost by reading and writing it again.
- Formulas that use the emptied cells get their figures worked out again, and Excel is told to
- recalculate everything when the file is opened.
 */
(function (root) {
  'use strict';
  var CB = root.Combine || (typeof require !== 'undefined' ? require('./combine.js') : null);

  var DEFAULT_PASSWORD = 'fairbook25';
  var MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  var DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
  var DAYS_MID = ['Sun', 'Mon', 'Tues', 'Wed', 'Thurs', 'Fri', 'Sat'];
  var DAY_MS = 86400000;

  function monthOf(tok) {
    var t = String(tok || '').toLowerCase().replace(/\.$/, '');
    if (t.length < 3) return -1;
    for (var i = 0; i < 12; i++) if (MONTHS[i].toLowerCase().indexOf(t) === 0 || (t === 'sept' && i === 8)) return i;
    return -1;
  }
  function weekdayOf(tok) {
    var t = String(tok || '').toLowerCase().replace(/\.$/, '');
    if (t.length < 2) return -1;
    for (var i = 0; i < 7; i++) if (DAYS[i].toLowerCase().indexOf(t) === 0 || (t === 'weds' && i === 3) || (t === 'thur' && i === 4)) return i;
    return -1;
  }
  function ord(n) { return n + ((n % 10 === 1 && n !== 11) ? 'st' : (n % 10 === 2 && n !== 12) ? 'nd' : (n % 10 === 3 && n !== 13) ? 'rd' : 'th'); }
  function utc(y, m, d) { return Date.UTC(y, m, d); }
  function iso(t) { return new Date(t).toISOString().slice(0, 10); }
  function serial(t) { return Math.round((t - Date.UTC(1899, 11, 30)) / DAY_MS); }
  function fromSerial(n) { return Date.UTC(1899, 11, 30) + Math.round(n) * DAY_MS; }

  // Checks if bytes start with OLE/CFB header (encrypted .xlsx) instead of ZIP header (PK\x03\x04)
  function isEncrypted(bytes) {
    var u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    return u8.length >= 8 &&
      u8[0] === 0xD0 && u8[1] === 0xCF && u8[2] === 0x11 && u8[3] === 0xE0 &&
      u8[4] === 0xA1 && u8[5] === 0xB1 && u8[6] === 0x1A && u8[7] === 0xE1;
  }

  // Decrypts a password-protected .xlsx using xlsx-populate and returns a Promise of plain unencrypted bytes
  function decryptBytes(bytes, password) {
    var XlsxPopulate = root.XlsxPopulate || (typeof require !== 'undefined' ? require('xlsx-populate') : null);
    if (!XlsxPopulate) {
      return Promise.reject(new Error('xlsx-populate is required to decrypt password-protected workbooks.'));
    }
    return XlsxPopulate.fromDataAsync(bytes, { password: password }).then(function (wb) {
      return wb.outputAsync({ type: 'uint8array' });
    });
  }

  // "Sat 14th November", "Sun 15th Apr", " Fri 10th Apr", "Saturday 14 November 2026"
  function parseLabel(s) {
    var m = /^\s*([A-Za-z]+)\.?,?\s+(\d{1,2})(st|nd|rd|th)?\s+([A-Za-z]+)\.?(?:\s+(\d{2,4}))?\s*$/.exec(String(s || ''));
    if (!m) return null;
    var wd = weekdayOf(m[1]), mo = monthOf(m[4]), d = +m[2];
    if (wd < 0 || mo < 0 || d < 1 || d > 31) return null;
    var y = m[5] ? (m[5].length === 2 ? 2000 + +m[5] : +m[5]) : null;
    var wt = m[1].replace(/\.$/, '');
    var style = {
      wd: DAYS.indexOf(wt) >= 0 ? 'full' : /^(tues|thurs|weds)$/i.test(wt) ? 'mid' : /^(tue|thu)$/i.test(wt) ? 'short' : null,
      mo: MONTHS.indexOf(m[4].replace(/\.$/, '')) >= 0 && m[4].length > 3 ? 'full' : 'short',
      ord: !!m[3], year: m[5] ? m[5].length : 0
    };
    return { wd: wd, mo: mo, d: d, y: y, style: style };
  }
  function formatLabel(t, style) {
    var dt = new Date(t), wd = dt.getUTCDay(), mo = dt.getUTCMonth(), d = dt.getUTCDate();
    var w = style.wd === 'full' ? DAYS[wd] : style.wd === 'mid' ? DAYS_MID[wd] : DAYS[wd].slice(0, 3);
    var m = style.mo === 'full' ? MONTHS[mo] : MONTHS[mo].slice(0, 3);
    var y = style.year === 4 ? ' ' + dt.getUTCFullYear() : style.year === 2 ? ' ' + String(dt.getUTCFullYear()).slice(2) : '';
    return w + ' ' + (style.ord ? ord(d) : d) + ' ' + m + y;
  }
  function nearestYear(mo, d, near, wd) {
    var y0 = new Date(near).getUTCFullYear(), best = null;
    for (var y = y0 + 1; y >= y0 - 12; y--) {
      var t = utc(y, mo, d);
      if (new Date(t).getUTCMonth() !== mo) continue;
      if (t > near + 62 * DAY_MS) continue;
      if (wd != null && wd >= 0 && new Date(t).getUTCDay() !== wd) continue;
      best = t; break;
    }
    return best;
  }

  // ---------- reading the workbook ----------
  function cellAt(XLSX, ws, r, c) { return ws[XLSX.utils.encode_cell({ r: r, c: c })]; }
  function dayCols(b) { var o = []; b.map.weeks.slice(0, 4).forEach(function (w, wi) { w.days.forEach(function (c, di) { o.push({ c: c, off: wi * 7 + di }); }); }); return o; }

  function detect(XLSX, wb, fileName, today) {
    today = today == null ? Date.now() : today;
    var book = CB.readBook(XLSX, wb);
    var votes = {}, style = null, styleVotes = {}, days = 0;
    book.blocks.forEach(function (b) {
      if (b.map.weeks.length < 4) return;
      var dc = dayCols(b); days = Math.max(days, dc.length);
      dc.forEach(function (x) {
        var cell = cellAt(XLSX, book.ws, b.headerRow, x.c); if (!cell) return;
        var t = null;
        if (cell.v instanceof Date) t = utc(cell.v.getFullYear(), cell.v.getMonth(), cell.v.getDate());
        else if (cell.t === 'n' && cell.v > 20000 && cell.v < 80000) t = fromSerial(cell.v);
        else {
          var p = parseLabel(cell.v); if (!p) return;
          Object.keys(p.style).forEach(function (k) { if (p.style[k] == null) return; var key = k + '=' + JSON.stringify(p.style[k]); styleVotes[key] = (styleVotes[key] || 0) + 1; });
          t = p.y ? utc(p.y, p.mo, p.d) : nearestYear(p.mo, p.d, today, p.wd);
          if (t == null || new Date(t).getUTCDay() !== p.wd) return;
        }
        var start = t - x.off * DAY_MS;
        votes[start] = (votes[start] || 0) + 1;
      });
    });
    var best = null; Object.keys(votes).forEach(function (k) { if (best == null || votes[k] > votes[best]) best = k; });
    style = { wd: 'short', mo: 'full', ord: true, year: 0 };
    ['wd', 'mo', 'ord', 'year'].forEach(function (part) {
      var best2 = null;
      Object.keys(styleVotes).forEach(function (k) { if (k.indexOf(part + '=') !== 0) return; if (best2 == null || styleVotes[k] > styleVotes[best2]) best2 = k; });
      if (best2) style[part] = JSON.parse(best2.slice(part.length + 1));
    });
    var from = best != null ? +best : null, source = 'headings';
    var nameDates = namePeriod(fileName, today);
    if (from == null && nameDates) { from = nameDates.from; source = 'file name'; }
    if (!days) days = 28;
    var pm = String(fileName || '').match(/(?:^|[^a-z])(?:period|p)[\s_\-]*(\d{1,2})(?!\d)/i);
    return {
      book: book, from: from, to: from == null ? null : from + (days - 1) * DAY_MS, days: days, style: style, source: source,
      period: pm ? +pm[1] : null, odd: best != null ? Object.keys(votes).length > 1 : false
    };
  }
  var NAME_DATE = /(\d{1,2})(st|nd|rd|th)?([\s_\-]*)(January|February|March|April|May|June|July|August|September|October|November|December|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sept|Sep|Oct|Nov|Dec)(?![a-z])/gi;
  function namePeriod(name, today) {
    var m, list = []; NAME_DATE.lastIndex = 0;
    while ((m = NAME_DATE.exec(String(name || '')))) list.push(nearestYear(monthOf(m[4]), +m[1], today));
    if (!list.length) return null;
    return { from: list[0], to: list[1] || null };
  }

  function nextName(name, info, newFrom, newTo, newPeriod) {
    var base = String(name || 'workbook.xlsx'), ext = (base.match(/\.[a-z0-9]+$/i) || ['.xlsx'])[0];
    base = base.slice(0, base.length - ext.length);
    var changed = false;
    base = base.replace(/((?:^|[^a-z])(?:period|p)[\s_\-]*)(\d{1,2})(?!\d)/i, function (_, a, n) { changed = true; return a + (newPeriod != null ? newPeriod : (+n % 13) + 1); });
    var i = 0;
    base = base.replace(NAME_DATE, function (all, d, th, sep, mon) {
      var t = i === 0 ? newFrom : i === 1 ? newTo : null; i++;
      if (t == null) return all;
      var dt = new Date(t), mo = dt.getUTCMonth();
      var mt = MONTHS[mo]; mt = (mon.length > 3 && MONTHS.indexOf(mon.charAt(0).toUpperCase() + mon.slice(1).toLowerCase()) >= 0) ? mt : mt.slice(0, 3);
      if (mon === mon.toUpperCase()) mt = mt.toUpperCase(); else if (mon === mon.toLowerCase()) mt = mt.toLowerCase();
      changed = true;
      return dt.getUTCDate() + (th ? ord(dt.getUTCDate()).slice(-2) : '') + sep + mt;
    });
    if (!changed) base += ' P' + (newPeriod != null ? newPeriod : 'next');
    return base + ext;
  }

  // ---------- the files inside the .xlsx ----------
  function Zip(XLSX, bytes) {
    var z = XLSX.CFB.read(bytes, { type: 'array' });
    var root = z.FullPaths[0];
    function idx(p) { return z.FullPaths.indexOf(root + p.replace(/^\//, '')); }
    return {
      has: function (p) { return idx(p) >= 0; },
      text: function (p) { var i = idx(p); return i < 0 ? null : new TextDecoder('utf-8').decode(Uint8Array.from(z.FileIndex[i].content)); },
      put: function (p, s) { var i = idx(p); var b = new TextEncoder().encode(s); if (i < 0) XLSX.CFB.utils.cfb_add(z, p, b); else { z.FileIndex[i].content = b; z.FileIndex[i].size = b.length; } },
      del: function (p) { var i = idx(p); if (i >= 0) { z.FileIndex.splice(i, 1); z.FullPaths.splice(i, 1); } },
      bytes: function () { return new Uint8Array(XLSX.CFB.write(z, { fileType: 'zip', type: 'array', compression: true })); }
    };
  }
  function resolve(base, target) {
    if (target.charAt(0) === '/') return target.slice(1);
    var parts = base.split('/'); parts.pop();
    target.split('/').forEach(function (s) { if (s === '..') parts.pop(); else if (s !== '.') parts.push(s); });
    return parts.join('/');
  }
  function relsPath(p) { var a = p.split('/'), f = a.pop(); return a.concat(['_rels', f + '.rels']).join('/'); }
  function attr(tag, name) { var m = new RegExp('\\s' + name + '="([^"]*)"').exec(tag); return m ? m[1] : null; }
  function xmlEsc(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
  function sheetPath(zip, sheetName) {
    var wbx = zip.text('xl/workbook.xml'), rels = zip.text('xl/_rels/workbook.xml.rels') || '';
    var tags = wbx.match(/<(?:\w+:)?sheet\b[^>]*>/g) || [], rid = null;
    tags.forEach(function (t) { var n = attr(t, 'name'); if (n != null && n.replace(/&amp;/g, '&').replace(/&apos;/g, "'") === sheetName) rid = attr(t, 'r:id'); });
    if (!rid) return null;
    var rel = (rels.match(/<Relationship\b[^>]*>/g) || []).filter(function (t) { return attr(t, 'Id') === rid; })[0];
    return rel ? resolve('xl/workbook.xml', attr(rel, 'Target')) : null;
  }

  function eachCell(xml, fn) {
    return xml.replace(/<c\b([^>]*?)(\/>|>([\s\S]*?)<\/c>)/g, function (all, attrs, _, inner) {
      var ref = attr(attrs, 'r'); if (!ref) return all;
      var out = fn(ref, attrs, inner || '');
      return out == null ? all : out;
    });
  }
  function noType(attrs) { return attrs.replace(/\st="[^"]*"/, ''); }

  function dropComments(zip, path, xml) {
    var rp = relsPath(path), rels = zip.text(rp), removed = 0;
    if (!rels) return { xml: xml, removed: 0 };
    var ct = zip.text('[Content_Types].xml');
    var gone = {};
    (rels.match(/<Relationship\b[^>]*>/g) || []).forEach(function (t) {
      var type = attr(t, 'Type') || '', id = attr(t, 'Id'), target = resolve(path, attr(t, 'Target') || '');
      if (/\/comments$/.test(type)) {
        var cx = zip.text(target) || ''; removed += (cx.match(/<comment\b/g) || []).length;
        gone[id] = target;
      } else if (/threadedComment/i.test(type)) gone[id] = target;
      else if (/\/vmlDrawing$/.test(type)) {
        var v = zip.text(target) || '';
        var kept = v.replace(/<v:shape\b[\s\S]*?<\/v:shape>/g, function (s) { return /ObjectType="Note"/.test(s) ? '' : s; });
        if (!/<v:shape\b/.test(kept)) gone[id] = target;
        else if (kept !== v) zip.put(target, kept);
      }
    });
    Object.keys(gone).forEach(function (id) {
      rels = rels.replace(new RegExp('<Relationship\\b[^>]*\\sId="' + id + '"[^>]*/>'), '');
      xml = xml.replace(new RegExp('<(?:\\w+:)?legacyDrawing\\b[^>]*r:id="' + id + '"[^>]*/>'), '');
      zip.del(gone[id]);
      ct = ct.replace(new RegExp('<Override\\b[^>]*PartName="/' + gone[id].replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '"[^>]*/>'), '');
    });
    zip.put(rp, rels); zip.put('[Content_Types].xml', ct);
    return { xml: xml, removed: removed };
  }

  function dropSheetProtection(xml) {
    var removed = 0;
    var out = xml.replace(/<(?:\w+:)?sheetProtection\b[^>]*?(?:\/>|>[\s\S]*?<\/(?:\w+:)?sheetProtection>)/g, function () {
      removed++;
      return '';
    });
    return { xml: out, removed: removed };
  }

  // ---------- working formulas out ----------
  var SHEET = "(?:'((?:[^']|'')+)'|([A-Za-z0-9_.]+))!";
  var AREA = '\\$?[A-Z]{1,3}(?:\\$?[0-9]+)?(?::\\$?[A-Z]{1,3}(?:\\$?[0-9]+)?)?';
  function sheetOf(m1, m2) { return m1 != null ? m1.replace(/''/g, "'") : m2; }
  function areaOf(XLSX, model, a) {
    var p = a.replace(/\$/g, '').split(':'), lastRow = model['!last'];
    var one = function (x, end) { var m = /^([A-Z]+)([0-9]+)?$/.exec(x); return { c: XLSX.utils.decode_col(m[1]), r: m[2] ? +m[2] - 1 : (end ? lastRow : 0) }; };
    var s = one(p[0], false), e = p[1] ? one(p[1], true) : { c: s.c, r: s.r };
    return { s: s, e: e };
  }
  function num(x) { return x && x.t === 'n' ? x.v : null; }
  function lit(v) { return v < 0 ? '(' + String(v) + ')' : String(v); }
  function inline(XLSX, models, f, here) {
    var bad = false;
    f = f.replace(new RegExp('SUMIF\\(\\s*(?:' + SHEET + ')?(' + AREA + ')\\s*,\\s*(?:(?:' + SHEET + ')?(\\$?[A-Z]{1,3}\\$?[0-9]+)|"([^"]*)"|([0-9.]+))\\s*,\\s*(?:' + SHEET + ')?(' + AREA + ')\\s*\\)', 'gi'),
      function (all, q1, q2, rng, c1, c2, cref, cstr, cnum, s1, s2, srng) {
        var rm = models[sheetOf(q1, q2) || here], sm = models[sheetOf(s1, s2) || here], cm = models[sheetOf(c1, c2) || here];
        if (!rm || !sm || !cm) { bad = true; return all; }
        var crit;
        if (cref != null) { var cc = cm[cref.replace(/\$/g, '')]; crit = cc ? cc.v : ''; } else crit = cstr != null ? cstr : +cnum;
        if (typeof crit === 'string' && /[<>=*?~]/.test(crit)) { bad = true; return all; }
        if (crit === '' || crit == null) { bad = true; return all; }
        var R = areaOf(XLSX, rm, rng), S = areaOf(XLSX, sm, srng), t = 0;
        for (var c = R.s.c; c <= R.e.c; c++) (rm['!byCol'][c] || []).forEach(function (r) {
          if (r < R.s.r || r > R.e.r) return;
          var x = rm[XLSX.utils.encode_cell({ r: r, c: c })], v = x ? x.v : '';
          var hit = typeof crit === 'number' ? (typeof v === 'number' ? v === crit : String(v).trim() !== '' && Number(v) === crit)
            : (v instanceof Date ? false : String(v == null ? '' : v).toLowerCase() === String(crit).toLowerCase());
          if (!hit) return;
          var y = sm[XLSX.utils.encode_cell({ r: S.s.r + (r - R.s.r), c: S.s.c + (c - R.s.c) })];
          if (y && y.t === 'e') { bad = true; } else if (num(y) != null) t += y.v;
        });
        return lit(t);
      });
    if (bad) return null;
    f = f.replace(/SUBTOTAL\(\s*(?:9|109)\s*,([^()]*)\)/gi, function (all, args) {
      args.split(',').forEach(function (a) {
        a = a.trim(); if (!/^\$?[A-Z]{1,3}\$?[0-9]+(:\$?[A-Z]{1,3}\$?[0-9]+)?$/.test(a)) { bad = true; return; }
        var A = areaOf(XLSX, models[here], a);
        for (var r = A.s.r; r <= A.e.r; r++) for (var c = A.s.c; c <= A.e.c; c++) { var x = models[here][XLSX.utils.encode_cell({ r: r, c: c })]; if (x && x.f && /SUBTOTAL/i.test(x.f)) bad = true; }
      });
      return 'SUM(' + args + ')';
    });
    if (bad) return null;
    f = f.replace(new RegExp(SHEET + '(' + AREA + ')', 'g'), function (all, q1, q2, a) {
      var sn = sheetOf(q1, q2);
      if (sn === here) return a;
      if (!models[sn] || /:/.test(a)) { bad = true; return all; }
      var x = models[sn][a.replace(/\$/g, '')];
      if (!x || x.v == null || x.v === '') return '0';
      if (x.t !== 'n') { bad = true; return all; }
      return lit(x.v);
    });
    return bad ? null : f;
  }
  function recalc(XLSX, wb, clearedSheet, cleared) {
    var models = {};
    wb.SheetNames.forEach(function (sn) {
      var ws = wb.Sheets[sn], m = {}, last = 0, byCol = {};
      Object.keys(ws).forEach(function (k) {
        if (k.charAt(0) === '!') return;
        if (sn === clearedSheet && cleared[k]) return;
        m[k] = ws[k]; var d = XLSX.utils.decode_cell(k); if (d.r > last) last = d.r;
        (byCol[d.c] = byCol[d.c] || []).push(d.r);
      });
      m['!last'] = last; m['!byCol'] = byCol; models[sn] = m;
    });
    var out = {};
    for (var pass = 0; pass < 30; pass++) {
      var moved = false;
      wb.SheetNames.forEach(function (sn) {
        var m = models[sn];
        Object.keys(m).forEach(function (k) {
          var cur = m[k]; if (k.charAt(0) === '!' || !cur || !cur.f) return;
          if (cur.t !== 'n' && cur.v != null && cur.v !== '') return;
          var f = inline(XLSX, models, cur.f, sn); if (f == null) return;
          var res = CB.evaluate(f, m, XLSX); if (!res || res.err) return;
          (out[sn] = out[sn] || {})[k] = res.v;
          if (cur.t === 'n' && Math.abs(cur.v - res.v) <= 1e-12 * Math.max(1, Math.abs(res.v))) return;
          m[k] = { t: 'n', v: res.v, f: cur.f }; moved = true;
        });
      });
      if (!moved) break;
    }
    return out;
  }

  // ---------- the change itself ----------
  function rollPlain(XLSX, bytes, opts, decrypted) {
    var wb = XLSX.read(bytes, { type: 'array', cellFormula: true, cellDates: true });
    var info = detect(XLSX, wb, opts.fileName, opts.today);
    var newFrom = opts.from != null ? opts.from : info.from != null ? info.from + info.days * DAY_MS : null;
    if (newFrom == null) throw new Error('Could not work out the dates of this period from the day headings or the file name.');
    var newTo = newFrom + (info.days - 1) * DAY_MS;
    var newPeriod = opts.period != null ? opts.period : info.period != null ? (info.period % 13) + 1 : null;
    var book = info.book, ws = book.ws;
    var zip = Zip(XLSX, bytes), path = sheetPath(zip, book.sheet);
    if (!path) throw new Error('Could not find the ' + book.sheet + ' tab inside the workbook.');
    var xml = zip.text(path);

    var edits = {}, counts = { dates: 0, hol: 0, memo: 0, codes: 0, comments: 0, formulasLeft: 0, unprotected: 0 }, codeList = {};
    function enc(r, c) { return XLSX.utils.encode_cell({ r: r, c: c }); }
    book.blocks.forEach(function (b) {
      if (b.map.weeks.length >= 4) dayCols(b).forEach(function (x) {
        var ref = enc(b.headerRow, x.c), cell = ws[ref], t = newFrom + x.off * DAY_MS;
        if (!cell) return;
        if (cell.f) { counts.formulasLeft++; return; }
        if (cell.t === 'd' || cell.v instanceof Date || (cell.t === 'n' && cell.v > 20000)) edits[ref] = { kind: 'date', num: serial(t) };
        else edits[ref] = { kind: 'date', text: formatLabel(t, info.style) };
      });
      var clear = function (c, kind) {
        if (c == null) return;
        b.rows.forEach(function (r) {
          var ref = enc(r, c), cell = ws[ref];
          if (!cell || cell.f || cell.v == null || cell.v === '') return;
          edits[ref] = { kind: 'clear' }; counts[kind]++;
        });
      };
      clear(b.map.hol.hours, 'hol');
      clear(b.map.hol.memo, 'memo');
      if (opts.clearCodes) b.map.weeks.slice(0, 4).forEach(function (w) {
        w.days.forEach(function (c) {
          b.rows.forEach(function (r) {
            var ref = enc(r, c), cell = ws[ref];
            if (!cell || cell.f || cell.t !== 's' || !String(cell.v).trim()) return;
            if (!isNaN(Number(String(cell.v).trim()))) return;
            edits[ref] = { kind: 'clear' }; counts.codes++;
            var k = String(cell.v).trim().toUpperCase(); codeList[k] = (codeList[k] || 0) + 1;
          });
        });
      });
    });
    counts.dates = Object.keys(edits).filter(function (k) { return edits[k].kind === 'date'; }).length;

    var cleared = {}; Object.keys(edits).forEach(function (k) { if (edits[k].kind === 'clear') cleared[k] = 1; });
    var newVals = {};
    if (Object.keys(cleared).length) {
      var before = recalc(XLSX, wb, null, null), after = recalc(XLSX, wb, book.sheet, cleared);
      Object.keys(after).forEach(function (sn) {
        Object.keys(after[sn]).forEach(function (k) {
          var x = after[sn][k], y = before[sn] ? before[sn][k] : undefined;
          if (x == null || y == null || Math.abs(x - y) <= 1e-9 * Math.max(1, Math.abs(x))) return;
          (newVals[sn] = newVals[sn] || {})[k] = x;
        });
      });
    }
    var setVal = function (sn) {
      var nv = newVals[sn] || {};
      return function (ref, attrs, inner) {
        if (nv[ref] == null || !/<f\b/.test(inner)) return;
        var f = inner.replace(/<v>[\s\S]*?<\/v>|<v\/>/, '');
        return '<c' + noType(attrs) + '>' + f + '<v>' + String(+nv[ref].toPrecision(15)) + '</v></c>';
      };
    };
    var recalculated = 0; Object.keys(newVals).forEach(function (sn) { recalculated += Object.keys(newVals[sn]).length; });
    Object.keys(newVals).forEach(function (sn) {
      if (sn === book.sheet) return;
      var p = sheetPath(zip, sn); if (!p) return;
      zip.put(p, eachCell(zip.text(p), setVal(sn)));
    });
    var own = setVal(book.sheet);

    xml = eachCell(xml, function (ref, attrs, inner) {
      var e = edits[ref];
      if (e && e.kind === 'clear') return '<c' + noType(attrs) + '/>';
      if (e && e.kind === 'date') {
        if (e.text != null) return '<c' + noType(attrs) + ' t="inlineStr"><is><t xml:space="preserve">' + xmlEsc(e.text) + '</t></is></c>';
        return '<c' + noType(attrs) + '><v>' + e.num + '</v></c>';
      }
      return own(ref, attrs, inner);
    });

    var dc = dropComments(zip, path, xml); xml = dc.xml; counts.comments = dc.removed;
    var dp = dropSheetProtection(xml); xml = dp.xml; counts.unprotected += dp.removed;
    zip.put(path, xml);

    // Strip sheetProtection from all other tabs
    wb.SheetNames.forEach(function (sn) {
      if (sn === book.sheet) return;
      var p = sheetPath(zip, sn);
      if (!p) return;
      var otherXml = zip.text(p);
      if (!otherXml || !/sheetProtection/i.test(otherXml)) return;
      var odp = dropSheetProtection(otherXml);
      if (odp.removed) {
        counts.unprotected += odp.removed;
        zip.put(p, odp.xml);
      }
    });

    // Strip workbookProtection and fileSharing (read-only/modify password)
    var wbx = zip.text('xl/workbook.xml');
    wbx = wbx.replace(/<(?:\w+:)?(?:workbookProtection|fileSharing)\b[^>]*?(?:\/>|>[\s\S]*?<\/(?:\w+:)?(?:workbookProtection|fileSharing)>)/g, function () {
      counts.unprotected++;
      return '';
    });
    if (/<(\w+:)?calcPr\b/.test(wbx)) wbx = wbx.replace(/<((?:\w+:)?calcPr\b)([^>]*?)(\/?)>/, function (_, n, a, sl) { return '<' + n + a.replace(/\sfullCalcOnLoad="[^"]*"/, '') + ' fullCalcOnLoad="1"' + sl + '>'; });
    else wbx = wbx.replace(/(<\/(?:\w+:)?definedNames>|<\/(?:\w+:)?sheets>)(?![\s\S]*<\/(?:\w+:)?definedNames>)/, '$1<calcPr fullCalcOnLoad="1"/>');
    zip.put('xl/workbook.xml', wbx);

    return {
      bytes: zip.bytes(), name: nextName(opts.fileName, info, newFrom, newTo, newPeriod),
      from: info.from, to: info.to, newFrom: newFrom, newTo: newTo, days: info.days, period: info.period, newPeriod: newPeriod,
      source: info.source, oddHeadings: info.odd, counts: counts, codes: codeList, recalculated: recalculated, sheet: book.sheet,
      blocks: book.blocks.length, decrypted: !!decrypted
    };
  }

  // bytes: the workbook (encrypted with fairbook25 or unencrypted).
  // opts: { fileName, from (new first day, ms UTC), period, clearCodes, today, password }
  function roll(XLSX, bytes, opts) {
    opts = opts || {};
    if (isEncrypted(bytes)) {
      var pw = opts.password != null ? opts.password : DEFAULT_PASSWORD;
      return decryptBytes(bytes, pw).then(function (plain) {
        return rollPlain(XLSX, plain, opts, true);
      });
    }
    return rollPlain(XLSX, bytes, opts, false);
  }

  var api = { roll: roll, detect: detect, nextName: nextName, parseLabel: parseLabel, formatLabel: formatLabel, iso: iso };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.NextPeriod = api;
})(typeof window !== 'undefined' ? window : this);
