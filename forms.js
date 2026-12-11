/*
 * Holiday forms: read PDF / Word forms in the browser and match them to the timesheet.
 * Works out who the form is for (employee number or name), which site, and which dates,
 * then compares those dates with the H days on the sheet.
 * Runs in the browser (window.HolidayForms) and in Node (module.exports) for tests.
 */
(function (root) {
  'use strict';

  var MONTHS = { jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5, jul: 6, aug: 7, sep: 8, sept: 8, oct: 9, nov: 10, dec: 11 };
  var MON_RE = '(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sept?(?:ember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)';
  var DAY = 86400000;

  function iso(d) { return d.toISOString().slice(0, 10); }
  function utc(y, m, d) { var x = new Date(Date.UTC(y, m, d)); return (x.getUTCMonth() === m && x.getUTCDate() === d) ? x : null; }
  function norm(s) { return String(s || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-z0-9]+/g, ' ').trim(); }

  // ---------- text extraction ----------
  function extractText(name, bytes, libs) {
    var lower = String(name).toLowerCase();
    if (/\.pdf$/.test(lower)) return pdfText(bytes, libs.pdfjs);
    if (/\.docx$/.test(lower)) return Promise.resolve(docxText(bytes, libs.CFB));
    if (/\.(txt|csv)$/.test(lower)) return Promise.resolve(new TextDecoder().decode(bytes));
    if (/\.doc$/.test(lower)) return Promise.reject(new Error('Old Word .doc files cannot be read here. Save it as .docx or PDF and drop it in again.'));
    return Promise.reject(new Error('Not a PDF or Word file.'));
  }
  function pdfText(bytes, pdfjs) {
    return pdfPages(bytes, pdfjs).then(function (r) { return r.pages.join('\n'); });
  }
  // { doc, pages: [text of each page] }
  function pdfPages(bytes, pdfjs) {
    if (!pdfjs) return Promise.reject(new Error('The PDF reader did not load.'));
    // isEvalSupported:false closes the known font-eval hole in this PDF.js version
    return pdfjs.getDocument({ data: bytes, isEvalSupported: false, disableFontFace: true, useSystemFonts: false }).promise.then(function (doc) {
      var pages = [];
      // the page text, plus text typed on with a PDF editor ("Fill & Sign" notes, form fields), which is stored apart from the page
      for (var i = 1; i <= doc.numPages; i++) pages.push(doc.getPage(i).then(function (pg) {
        return Promise.all([pg.getTextContent(), pg.getAnnotations().catch(function () { return []; })]);
      }));
      return Promise.all(pages).then(function (contents) {
        return { doc: doc, pages: contents.map(function (pair) {
          var tc = pair[0], annots = pair[1];
          // rebuild lines from text positions
          var lines = [], cur = null;
          tc.items.forEach(function (it) {
            if (!('str' in it)) return;
            // empty end-of-line markers only end the previous line
            if (!it.str) { if (it.hasEOL) cur = null; return; }
            var y = Math.round(it.transform[5]);
            if (!cur || Math.abs(cur.y - y) > 2) { cur = { y: y, parts: [] }; lines.push(cur); }
            cur.parts.push({ x: it.transform[4], s: it.str });
            if (it.hasEOL) cur = null;
          });
          annots.forEach(function (a) {
            var t = a.textContent ? [].concat(a.textContent).join(' ') : (typeof a.fieldValue === 'string' ? a.fieldValue : a.contentsObj && a.subtype === 'FreeText' ? a.contentsObj.str : '');
            if (!t || !String(t).trim() || !a.rect) return;
            var lo = Math.min(a.rect[1], a.rect[3]), hi = Math.max(a.rect[1], a.rect[3]), mid = (lo + hi) / 2;
            // the line it sits on: a label at the same height, or its own line
            var best = null;
            // a label to the left of it, at about the same height (the box can sit a little lower in its cell than the label)
            lines.forEach(function (l) {
              var d = Math.abs(l.y - mid), left = l.parts.some(function (p) { return !p.field && p.x < Math.min(a.rect[0], a.rect[2]); });
              if (left && d <= 14 && (!best || d < Math.abs(best.y - mid))) best = l;
            });
            if (!best) lines.forEach(function (l) { var d = Math.abs(l.y - mid); if (l.y >= lo - 3 && l.y <= hi + 3 && (!best || d < Math.abs(best.y - mid))) best = l; });
            if (!best) { best = { y: Math.round(mid), parts: [] }; lines.push(best); }
            best.parts.push({ x: Math.min(a.rect[0], a.rect[2]), s: String(t).trim(), field: true });
          });
          lines.sort(function (a, b) { return b.y - a.y; });
          return lines.map(function (l) {
            var ps = l.parts.filter(function (p) { return String(p.s).trim(); }).sort(function (a, b) { return a.x - b.x; }), out = '';
            // typed-on values are separate cells, so keep them apart with " | "
            ps.forEach(function (p, k) { out += (k ? ((p.field || ps[k - 1].field) ? ' | ' : ' ') : '') + p.s; });
            return out.replace(/\s+/g, ' ').trim();
          }).filter(Boolean).join('\n');
        }) };
      });
    });
  }
  function docxText(bytes, CFB) {
    var z = CFB.read(bytes, { type: 'array' });
    var idx = z.FullPaths.findIndex(function (x) { return /\/word\/document\.xml$/i.test(x); });
    var f = idx >= 0 ? z.FileIndex[idx] : null;
    if (!f) throw new Error('This Word file has no text.');
    var xml = typeof f.content === 'string' ? f.content : new TextDecoder().decode(f.content);
    // paragraphs inside one table cell stay on one line
    xml = xml.replace(/<w:tc[ >][\s\S]*?<\/w:tc>/g, function (cell) { return cell.replace(/<\/w:p>(?![\s\S]*<\/w:p>)/, '').replace(/<\/w:p>/g, ' '); });
    return xml.replace(/<\/w:p>\s*<\/w:tc>/g, '</w:tc>').replace(/<\/w:tr>/g, '</w:tr>\n').replace(/<w:tab\/>/g, '\t').replace(/<\/w:tc>/g, ' | ').replace(/<\/w:p>/g, '\n').replace(/<w:br\/>/g, '\n')
      .replace(/<[^>]+>/g, '').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
      .split('\n').map(function (l) { return l.replace(/\s*\|\s*$/, '').replace(/[ \t]+/g, ' ').trim(); }).filter(Boolean).join('\n');
  }

  function isScan(text) { return String(text || '').replace(/\s/g, '').length < 25; }
  // a PDF holding several forms: every page names its own employee
  function separateForms(pages) {
    if (pages.length < 2) return false;
    var nums = pages.map(function (t) { var m = String(t).match(/employee\s*(?:no|number|num|#)\.?\s*[:|]?\s*(\d{3,8})/i); return m ? m[1] : null; });
    return nums.every(Boolean);
  }
  // draw one page on a canvas (browser only); crop = [top, bottom] as fractions of the page height
  function renderPage(doc, index, scale, crop) {
    return doc.getPage(index + 1).then(function (pg) {
      var vp = pg.getViewport({ scale: scale });
      var c = document.createElement('canvas'); c.width = Math.ceil(vp.width); c.height = Math.ceil(vp.height);
      var ctx = c.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
      return pg.render({ canvasContext: ctx, viewport: vp }).promise.then(function () {
        if (!crop) return c;
        var y0 = Math.round(c.height * crop[0]), h = Math.round(c.height * (crop[1] - crop[0]));
        var o = document.createElement('canvas'); o.width = c.width; o.height = h;
        o.getContext('2d').drawImage(c, 0, y0, c.width, h, 0, 0, c.width, h);
        return o;
      });
    });
  }

  // ---------- reading the form ----------
  // dates on these lines are not holiday dates (signatures, approvals, return-to-work day, birthdays...)
  var SKIP_LINE = /sign|approv|authori[sz]|submitted|completed|date of request|request(?:ed)? (?:on|date)|today|return|back to work|birth|d\.?o\.?b|employment|received|issued|printed/i;
  // "|" is a table cell edge: From | To columns
  var RANGE_SEP = /^\s*(?:-|–|—|to|until|till|through|thru|and|\|)\s*$/i;

  function findDates(line, yearHint) {
    var out = [], m, re;
    re = /\b(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{2,4})\b/g;
    while ((m = re.exec(line))) {
      var y = +m[3]; if (y < 100) y += 2000;
      var d = utc(y, +m[2] - 1, +m[1]); if (d) out.push({ i: m.index, end: m.index + m[0].length, d: d });
    }
    re = new RegExp('\\b(\\d{1,2})(?:st|nd|rd|th)?\\s+(?:of\\s+)?' + MON_RE + '\\.?,?(?:\\s+(\\d{4}))?', 'gi');
    while ((m = re.exec(line))) {
      var d2 = withYear(+m[1], MONTHS[m[2].toLowerCase().slice(0, 3)], m[3], yearHint);
      if (d2 && !overlaps(out, m.index)) out.push({ i: m.index, end: m.index + m[0].length, d: d2 });
    }
    re = new RegExp('\\b' + MON_RE + '\\.?\\s+(\\d{1,2})(?!\\d)(?:st|nd|rd|th)?,?(?:\\s+(\\d{4}))?', 'gi');
    while ((m = re.exec(line))) {
      var d3 = withYear(+m[2], MONTHS[m[1].toLowerCase().slice(0, 3)], m[3], yearHint);
      if (d3 && !overlaps(out, m.index)) out.push({ i: m.index, end: m.index + m[0].length, d: d3 });
    }
    return out.sort(function (a, b) { return a.i - b.i; });
  }
  function overlaps(list, i) { return list.some(function (x) { return i >= x.i && i < x.end; }); }
  function withYear(day, mon, year, hint) {
    if (mon == null || isNaN(mon)) return null;
    if (year) return utc(+year, mon, day);
    var y = hint ? hint.getUTCFullYear() : new Date().getUTCFullYear();
    var best = null;
    [y - 1, y, y + 1].forEach(function (yy) { var d = utc(yy, mon, day); if (d && (!best || Math.abs(d - (hint || d)) < Math.abs(best - (hint || best)))) best = d; });
    return best;
  }

  function parse(text, opts) {
    opts = opts || {};
    var hint = opts.periodFrom || null;
    var lines = String(text || '').split(/\r?\n/).map(function (l) { return l.trim(); }).filter(Boolean);
    var singles = [], ranges = [], firstDay = null, lastDay = null, site = null, daysCount = null;
    lines.forEach(function (line, li) {
      var sm = line.match(/\b(?:site|location|building|client|contract|workplace|place of work)\s*(?:name)?\s*[:\-–]\s*(.+)$/i) ||
        line.match(/^(?:site|location|building|workplace|place of work)(?:\s*name)?\s*\|?\s+(.+)$/i);
      if (sm && !site) { var sv = sm[1].replace(/^[\s|:\-–]+/, '').replace(/\s*\|.*$/, '').trim(); if (/[a-z]{2}/i.test(sv)) site = sv; }
      var dm = line.match(/(?:total|number of|no\.? of)\s+(?:working\s+)?days?(?:\s+(?:requested|taken|of holiday|holiday))?\s*\|?\s*[:\-]?\s*(\d+(?:\.\d+)?)/i) ||
        line.match(/(\d+(?:\.\d+)?)\s*(?:working\s*)?days?\s+(?:requested|taken|holiday|in total)/i);
      if (dm && daysCount == null) daysCount = +dm[1];
      if (SKIP_LINE.test(line)) return;
      var ds = findDates(line, hint);
      if (!ds.length) {
        // a label line ("First day of holiday") followed by the date on the next line
        return;
      }
      var label = line.slice(0, ds[0].i);
      var prev = li > 0 ? lines[li - 1] : '';
      var isFirst = /first|start|from|begin|commenc/i.test(label) || (!label.trim() && /first|start|from|begin|commenc/i.test(prev) && !findDates(prev, hint).length);
      var isLast = /last|end|finish|until|to\b/i.test(label) || (!label.trim() && /last|end|finish|until/i.test(prev) && !findDates(prev, hint).length);
      var lineRange = false;
      for (var k = 0; k < ds.length; k++) {
        var between = k + 1 < ds.length ? line.slice(ds[k].end, ds[k + 1].i) : null;
        if (between != null && RANGE_SEP.test(between) && !lineRange) { ranges.push({ from: ds[k].d, to: ds[k + 1].d }); k++; lineRange = true; continue; }
        // other dates on a row that holds a From-To pair are signature dates
        if (lineRange) continue;
        if (ds.length === 1 && isFirst && !isLast) { firstDay = ds[k].d; continue; }
        if (ds.length === 1 && isLast && !isFirst) { lastDay = ds[k].d; continue; }
        singles.push(ds[k].d);
      }
    });
    if (firstDay && lastDay) ranges.push({ from: firstDay, to: lastDay });
    else if (firstDay) singles.push(firstDay);
    else if (lastDay) singles.push(lastDay);
    ranges = ranges.filter(function (r) { return r.to >= r.from && (r.to - r.from) / DAY < 60; });
    var empNos = (String(text).match(/\b\d{4,8}\b/g) || []);
    if (opts.noDates) { singles = []; ranges = []; }
    // the person's name as written in the name box, and the file name (forms are often saved under the person's name)
    var nameText = '';
    lines.forEach(function (l) {
      var nm = l.match(/^(?:employee'?s?\s*|full\s*|staff\s*)?name\s*(?:of\s*employee)?\s*[:|]?\s*\|?\s*(.*)$/i);
      if (nm && !nameText) { var v = nm[1].replace(/\|/g, ' ').trim(); if (/[a-z]{2}/i.test(v) && !/signature|number/i.test(v)) nameText = v; }
    });
    var fileName = String(opts.fileName || '').replace(/\.[a-z0-9]+$/i, '');
    if (fileName) (fileName.match(/\b\d{4,8}\b/g) || []).forEach(function (n) { if (empNos.indexOf(n) < 0) empNos.push(n); });
    return { text: String(text || ''), norm: ' ' + norm(text) + ' ', nameNorm: norm(nameText), fileNorm: norm(fileName), site: site, empNos: empNos, singles: singles.map(iso), ranges: ranges.map(function (r) { return { from: iso(r.from), to: iso(r.to) }; }), daysCount: daysCount };
  }

  // every calendar day the form covers
  function formDays(p) {
    var set = {};
    p.singles.forEach(function (d) { set[d] = true; });
    p.ranges.forEach(function (r) { for (var t = Date.parse(r.from); t <= Date.parse(r.to); t += DAY) set[iso(new Date(t))] = true; });
    return Object.keys(set).sort();
  }

  // ---------- matching ----------
  function siteScore(p, aliases) {
    var best = 0;
    var siteNorm = p.site ? ' ' + norm(p.site) + ' ' : '';
    aliases.forEach(function (a) {
      var an = norm(a); if (an.length < 2) return;
      var padded = ' ' + an + ' ';
      if (siteNorm && (siteNorm.indexOf(padded) >= 0 || padded.indexOf(siteNorm) >= 0)) best = Math.max(best, 3);
      else if (an.length >= 4 && p.norm.indexOf(padded) >= 0) best = Math.max(best, siteNorm ? 1 : 2);
    });
    return best;
  }
  function lev(a, b) {
    if (a === b) return 0; if (Math.abs(a.length - b.length) > 2) return 9;
    var prev = [], cur, i, j;
    for (j = 0; j <= b.length; j++) prev[j] = j;
    for (i = 1; i <= a.length; i++) {
      cur = [i];
      for (j = 1; j <= b.length; j++) cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
      prev = cur;
    }
    return prev[b.length];
  }
  // a name word on the form that is the same, or one or two letters off (spelling, scan misreads)
  function near(t, words) {
    var allow = t.length >= 8 ? 2 : t.length >= 4 ? 1 : 0;
    return words.some(function (w) { return w === t || (allow && w.length >= 3 && lev(w, t) <= allow); });
  }
  // how sure we are that form p is for employee e (5 or more = sure)
  function rawPersonScore(p, e) {
    var no = String(e.empNo || '').trim();
    if (no && p.empNos.indexOf(no) >= 0) return 10;
    var first = norm(e.first || '').split(' ').filter(function (x) { return x.length > 1; });
    var sur = norm(e.surname || '').split(' ').filter(function (x) { return x.length > 1; });
    if (!first.length && !sur.length) { var w = norm(e.name).split(' ').filter(function (x) { return x.length > 1; }); sur = w.slice(-1); first = w.slice(0, -1); }
    // look in the name box and the file name first; the whole form only if neither has a name
    var src = (p.nameNorm || '') + ' ' + (p.fileNorm || '');
    var words = src.trim() ? src.split(' ').filter(Boolean) : String(p.norm || '').split(' ').filter(Boolean);
    var fm = first.filter(function (t) { return near(t, words); }).length, sm = sur.filter(function (t) { return near(t, words); }).length;
    var s = (sm ? 4 : 0) + (sm > 1 ? 1 : 0) + (fm ? 3 : 0) + (fm > 1 ? 1 : 0);
    // an employee number one digit off, with the name agreeing
    if (no && s >= 3 && p.empNos.some(function (n) { return n.length === no.length && lev(n, no) === 1; })) return 9;
    return s;
  }
  function personScore(p, e) { var s = rawPersonScore(p, e); return s >= 5 ? s : 0; }
  // the most likely person when nobody is a sure match (to pre-select in the list), or null
  function suggest(p, books) {
    var best = null, tie = false;
    books.forEach(function (b) {
      var seen = {};
      b.employees.forEach(function (e) {
        var k = e.empNo ? 'n' + e.empNo : 'r' + e.r; if (seen[k]) return; seen[k] = 1;
        var sc = rawPersonScore(p, e); if (sc < 3) return;
        if (!best || sc > best.score) { best = { book: b, key: k, score: sc }; tie = false; } else if (sc === best.score) tie = true;
      });
    });
    return best && !tie ? best : null;
  }
  // which loaded workbook (if any) a form belongs to, and who it is for
  function match(p, books) {
    var best = null;
    books.forEach(function (b) {
      var ss = siteScore(p, b.siteAliases);
      var people = {}, top = 0;
      b.employees.forEach(function (e) {
        var sc = personScore(p, e); if (!sc) return;
        var k = e.empNo ? 'n' + e.empNo : 'r' + e.r;
        if (!people[k] || people[k].score < sc) people[k] = { score: sc, rows: [] };
        people[k].rows.push(e);
        top = Math.max(top, sc);
      });
      var tops = Object.keys(people).filter(function (k) { return people[k].score === top; });
      var person = top && tops.length === 1 ? people[tops[0]].rows : null;
      var days = formDays(p), inP = days.filter(function (d) { return d >= b.from && d <= b.to; });
      var score = ss * 10 + (person ? top : 0) + (inP.length ? 1 : 0);
      if (!ss && !person) return;
      if (!best || score > best.score) best = { book: b, score: score, siteHit: ss > 0, person: person, ambiguous: top && tops.length > 1, daysInPeriod: inP, days: days };
    });
    return best;
  }

  // compare what the form says with the H days on the sheet (both as yyyy-mm-dd lists)
  // workDays: the weekdays (0 = Sunday) this person works; form days on other weekdays are ignored
  function compare(p, hDays, from, to, workDays) {
    var works = function (d) { return !workDays || !workDays.length || workDays.indexOf(new Date(d + 'T00:00:00Z').getUTCDay()) >= 0; };
    var inP = function (d) { return d >= from && d <= to && works(d); };
    var explicit = p.singles.filter(inP);
    var h = hDays.slice().sort();
    var covered = {}, problems = [];
    formDays(p).forEach(function (d) { covered[d] = true; });
    var notOnForm = h.filter(function (d) { return !covered[d]; });
    var notOnSheet = explicit.filter(function (d) { return h.indexOf(d) < 0; });
    // a range: every working day inside it should be H
    p.ranges.forEach(function (r) { for (var t = Date.parse(r.from); t <= Date.parse(r.to); t += DAY) { var d = iso(new Date(t)); if (inP(d) && h.indexOf(d) < 0 && notOnSheet.indexOf(d) < 0) notOnSheet.push(d); } });
    notOnSheet.sort();
    if (notOnForm.length) problems.push({ kind: 'notOnForm', days: notOnForm });
    if (notOnSheet.length) problems.push({ kind: 'notOnSheet', days: notOnSheet });
    return { ok: !problems.length, problems: problems };
  }

  // ---------- signed PDF for one site ----------
  // opts: { site, period, checkedBy, printedAt, people: [{ name, empNo, dates, status }], forms: [{ fileName, kind, bytes, text, stamp: [lines] }] }
  var PINK = { fill: [0.992, 0.894, 0.918], line: [0.89, 0.55, 0.65], ink: [0.55, 0.12, 0.28] };
  function latin(s) { return String(s == null ? '' : s).replace(/[–—]/g, '-').replace(/[‘’]/g, "'").replace(/[“”]/g, '"').replace(/✓/g, '').replace(/[^\x20-\x7E\xA0-\xFF]/g, '?'); }
  // one small light-pink line in the top-left margin, like a hand-written "Checked P9 12/11/26"
  function stamp(P, page, font, bold, lines) {
    var text = latin([].concat(lines).join('  ')), rgb = P.rgb, size = page.getSize();
    var fs = 8.5, tw = bold.widthOfTextAtSize(text, fs), h = 14, w = tw + 24;
    var x = 22, y = size.height - 12 - h;
    page.drawRectangle({ x: x, y: y, width: w, height: h, color: rgb.apply(null, PINK.fill), borderColor: rgb.apply(null, PINK.line), borderWidth: 0.6, opacity: 0.95 });
    // tick mark
    page.drawLine({ start: { x: x + 5, y: y + 7 }, end: { x: x + 8, y: y + 4 }, thickness: 1.3, color: rgb.apply(null, PINK.ink) });
    page.drawLine({ start: { x: x + 8, y: y + 4 }, end: { x: x + 14, y: y + 11 }, thickness: 1.3, color: rgb.apply(null, PINK.ink) });
    page.drawText(text, { x: x + 18, y: y + 4, size: fs, font: bold, color: rgb.apply(null, PINK.ink) });
  }
  function wrap(text, font, size, width) {
    var out = [];
    String(text).split('\n').forEach(function (para) {
      var line = '';
      latin(para).split(' ').forEach(function (word) {
        var t = line ? line + ' ' + word : word;
        if (font.widthOfTextAtSize(t, size) > width && line) { out.push(line); line = word; } else line = t;
      });
      out.push(line);
    });
    return out;
  }
  function buildSitePdf(P, opts) {
    return P.PDFDocument.create().then(function (doc) {
      return Promise.all([doc.embedFont(P.StandardFonts.Helvetica), doc.embedFont(P.StandardFonts.HelveticaBold)]).then(function (fonts) {
        var font = fonts[0], bold = fonts[1], A4 = [595.28, 841.89], rgb = P.rgb;
        // cover sheet
        var page = doc.addPage(A4), y = 800;
        page.drawText(latin('Holiday forms - ' + opts.site), { x: 40, y: y, size: 18, font: bold }); y -= 22;
        page.drawText(latin(opts.period + '   |   checked by ' + (opts.checkedBy || '-') + '   |   printed ' + opts.printedAt), { x: 40, y: y, size: 10, font: font, color: rgb(0.35, 0.35, 0.4) }); y -= 30;
        var cols = [40, 210, 270, 430];
        ['Employee', 'Emp No', 'Holiday dates on the timesheet', 'Form'].forEach(function (t, i) { page.drawText(t, { x: cols[i], y: y, size: 9.5, font: bold }); });
        y -= 6; page.drawLine({ start: { x: 40, y: y }, end: { x: 555, y: y }, thickness: 0.8, color: rgb(0.6, 0.6, 0.65) }); y -= 14;
        opts.people.forEach(function (p) {
          if (y < 60) { page = doc.addPage(A4); y = 800; }
          var good = /^Checked/.test(p.status);
          [p.name, p.empNo, p.dates, p.status].forEach(function (t, i) {
            page.drawText(latin(t).slice(0, i === 2 ? 34 : i === 3 ? 30 : 30), { x: cols[i], y: y, size: 9, font: i === 3 ? bold : font, color: i === 3 ? (good ? rgb(0.08, 0.5, 0.24) : rgb(0.72, 0.11, 0.11)) : rgb(0, 0, 0) });
          });
          y -= 15;
        });
        y -= 10;
        if (y > 60) page.drawText('Every form that follows has been checked against the timesheet and stamped.', { x: 40, y: y, size: 9, font: font, color: rgb(0.35, 0.35, 0.4) });
        // the signed forms
        var chain = Promise.resolve();
        opts.forms.forEach(function (f) {
          chain = chain.then(function () {
            if (f.kind === 'pdf') {
              return P.PDFDocument.load(f.bytes, { ignoreEncryption: true }).then(function (src) {
                var idx = src.getPageIndices();
                if (f.page != null) idx = [f.page];
                // pages are copied whole, so text typed on with a PDF editor stays; the small stamp sits in the top margin
                return doc.copyPages(src, idx).then(function (pgs) {
                  pgs.forEach(function (pg, n) { doc.addPage(pg); if (!n) stamp(P, pg, font, bold, f.stamp); });
                });
              });
            }
            if (f.kind === 'pages') {
              // pictures of a Word form's pages, at the Word page size
              var c2 = Promise.resolve();
              f.pages.forEach(function (pp, n) {
                c2 = c2.then(function () { return doc.embedPng(pp.png); }).then(function (img) {
                  var pg = doc.addPage([pp.w, pp.h]);
                  pg.drawImage(img, { x: 0, y: 0, width: pp.w, height: pp.h });
                  if (!n) stamp(P, pg, font, bold, f.stamp);
                });
              });
              return c2;
            }
            if (f.kind === 'image') {
              var isPng = f.bytes[0] === 0x89;
              return (isPng ? doc.embedPng(f.bytes) : doc.embedJpg(f.bytes)).then(function (img) {
                var pg = doc.addPage(A4), sc = Math.min((A4[0] - 40) / img.width, (A4[1] - 40) / img.height, 1);
                sc = Math.min((A4[0] - 40) / img.width, (A4[1] - 140) / img.height, 1);
                pg.drawImage(img, { x: (A4[0] - img.width * sc) / 2, y: 20, width: img.width * sc, height: img.height * sc });
                stamp(P, pg, font, bold, f.stamp);
              });
            }
            // Word and text forms: the text of the form on a page
            var pg = doc.addPage(A4), firstPg = pg, yy = 690;
            pg.drawText(latin(f.fileName), { x: 40, y: yy + 30, size: 9, font: bold, color: rgb(0.35, 0.35, 0.4) });
            wrap(f.text || '', font, 10.5, 515).forEach(function (ln) {
              if (yy < 40) { pg = doc.addPage(A4); yy = 800; }
              pg.drawText(ln, { x: 40, y: yy, size: 10.5, font: font }); yy -= 14;
            });
            stamp(P, firstPg, font, bold, f.stamp);
          });
        });
        return chain.then(function () { return doc.save(); });
      });
    });
  }

  var api = { suggest: suggest, extractText: extractText, pdfPages: pdfPages, isScan: isScan, separateForms: separateForms, renderPage: renderPage, parse: parse, formDays: formDays, match: match, compare: compare, norm: norm, buildSitePdf: buildSitePdf };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.HolidayForms = api;
})(typeof self !== 'undefined' ? self : this);
