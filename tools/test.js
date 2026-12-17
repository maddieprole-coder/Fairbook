// Regression test: the clean sample must pass and every planted error must be caught.
// Run: node tools/test.js
const fs = require('fs');
const path = require('path');
const XLSX = require(path.join(__dirname, '..', 'vendor', 'xlsx.full.min.js'));
const PC = require(path.join(__dirname, '..', 'checker.js'));
const read = (f) => XLSX.read(fs.readFileSync(path.join(__dirname, '..', 'samples', f)), { type: 'buffer', cellFormula: true, cellDates: true });
let failed = 0;
const ok = (cond, msg) => { console.log((cond ? 'PASS ' : 'FAIL ') + msg); if (!cond) failed++; };

const clean = PC.runChecks(XLSX, read('sample-clean-Dec-2026.xlsx'), {});
ok(clean.pass && clean.errorCount === 0 && clean.reviewCount === 0, 'clean month is ALL PASS');
ok(clean.totals.headcount === 10, 'clean month has 10 employees');

const bad = PC.runChecks(XLSX, read('sample-with-errors-Dec-2026.xlsx'), {});
const has = (cell, re) => bad.issues.some((i) => (i.sheet + '!' + i.cell) === cell && re.test(i.msg));
ok(!bad.pass, 'error month is ISSUES FOUND');
ok(has('Client!U4', /Typed value 0 over the formula/), 'typed 0 over weekly pay formula');
ok(has('Client!K6', /hours 40 .* 45/), 'weekly SUM missing a day');
ok(has('Client!R7', /Stray space/), 'stray space in hours');
ok(has('Client!AJ4', /only spaces/), 'whitespace-only timesheet cell');
ok(has('Client!AE9', /Invalid code "X"/), 'invalid code');
ok(has('Client!A13', /Missing employee number/), 'missing employee number');
ok(has('Client!AN14', /marked H but no holiday hours/), 'H with no holiday hours');
ok(has('Client!AN15', /working pattern/), 'holiday hours vs shift pattern');
ok(has('Client!C16', /rate is £0.00/), 'zero rate with H');
ok(has('Client!AT10', /over the total formula/), 'typed value over site total');
ok(has('Summary!G8', /Summary .* Client/), 'Summary 1p out');
ok(bad.issues.some((i) => i.sev === 'review' && /4 sick days in a row/.test(i.msg)), 'SSP 4+ sick days flagged');
ok(bad.issues.some((i) => i.sev === 'review' && /Maternity/.test(i.msg)), 'ML flagged');
ok(bad.issues.some((i) => i.sev === 'review' && /Absence/.test(i.msg)), 'A flagged');
ok(bad.issues.some((i) => i.sev === 'review' && /Memo/.test(i.msg)), 'Memo flagged');
ok(bad.issues.some((i) => i.sev === 'review' && /Redundancy/.test(i.msg)), 'Redundancy flagged');

// Real monthly timesheet layout (cost-centre Summary, two sites, text day headers)
const meta = (f) => ({ fileName: f });
const tc = PC.runChecks(XLSX, read('demo-timesheet-clean-4Apr-1May.xlsx'), {}, meta('demo-timesheet-clean-4Apr-1May.xlsx'));
ok(tc.pass, 'timesheet layout: clean month is ALL PASS');
ok(tc.summaryMode === 'cost centre', 'timesheet layout: Summary read per cost centre');
ok(tc.layout.monthly.length === 4 && tc.layout.monthly[3].col === 'BC', 'timesheet layout: four monthly totals AZ:BC found');
ok(tc.holidays.length === 2 && tc.holidays[0].dates.length === 5, 'timesheet layout: holiday dates listed');
const te = PC.runChecks(XLSX, read('demo-timesheet-errors-4Apr-1May.xlsx'), {}, meta('demo-timesheet-errors-4Apr-1May.xlsx'));
const th = (cell, re) => te.issues.some((i) => (i.sheet + '!' + i.cell) === cell && re.test(i.msg));
ok(!te.pass, 'timesheet layout: error month is ISSUES FOUND');
ok(th('Client!N4', /Typed value 30 over the formula/), 'typed value over weekly hours');
ok(th('Client!BA14', /Broken formula .*#REF!/), '#REF! formula that still shows a number');
ok(th('Client!BA17', /3 unused rows/), 'broken formula on unused rows grouped');
ok(th('Client!G13', /left over from another period/), 'stale day headers');
ok(th('Client!A14', /no row on the Summary/), 'cost centre missing from Summary');
ok(th('Client!D15', /spelled differently/), 'same employee number, different spelling');
ok(th('Client!AU16', /working pattern/), 'holiday hours vs working pattern');
ok(th('Summary!AI7', /Difference shows/), 'Summary difference formula');

// Period 4 lessons: SSP code, a stray formula past the table, typed figures on the Summary total row
{
  const wb = read('demo-timesheet-clean-4Apr-1May.xlsx');
  const ws = wb.Sheets.Client, sm = wb.Sheets.Summary;
  ['S4', 'T4', 'U4', 'V4'].forEach((a) => { ws[a] = { t: 's', v: 'SSP' }; });
  ws.BF4 = { t: 'e', v: 23, f: 'BE4*#REF!', w: '#REF!' };
  ws['!ref'] = ws['!ref'].replace(/:[A-Z]+(\d+)$/, ':BF$1');
  sm.E9 = { t: 'n', v: 999 };
  const p4 = PC.runChecks(XLSX, wb, {}, meta('demo-timesheet-clean-4Apr-1May.xlsx'));
  const p4h = (cell, re) => p4.issues.some((i) => (i.sheet + '!' + i.cell) === cell && re.test(i.msg));
  ok(!p4.issues.some((i) => /Invalid code "SSP"/.test(i.msg)), 'SSP is an allowed code');
  ok(p4.issues.some((i) => i.sev === 'review' && /sick days in a row \(SSP\)/.test(i.msg)), 'SSP counts towards the sick-days review');
  ok(p4.layout.monthly.map((m) => m.col).join() === 'AZ,BA,BB,BC', 'stray column with no heading is not taken as a monthly total');
  ok(p4h('Client!BF4', /Broken formula .*no heading/), 'stray broken formula past the table reported once');
  ok(p4.issues.filter((i) => /BF/.test(i.cell)).length === 1, 'no knock-on noise from the stray column');
  ok(p4h('Summary!E9', /Total row does not add up/), 'typed figure on the Summary total row');
}
// Same person on several rows (several sites or roles) is normal; booking more than a day's hours on one date is not
{
  const wb = read('demo-timesheet-clean-4Apr-1May.xlsx');
  const ms = PC.runChecks(XLSX, wb, {}, meta('demo-timesheet-clean-4Apr-1May.xlsx'));
  ok(ms.pass && !ms.issues.some((i) => /appears on rows|two roles/.test(i.msg)), 'same employee at two sites is not flagged');
  wb.Sheets.Client.I14 = { t: 'n', v: 14 }; wb.Sheets.Client.I15 = { t: 'n', v: 12 };
  const md = PC.runChecks(XLSX, wb, {}, meta('demo-timesheet-clean-4Apr-1May.xlsx'));
  ok(md.issues.some((i) => /26 hours on .* across their rows/.test(i.msg)), 'more than 24 hours in one day across sites flagged');
}
// PL (paternity leave) is a valid code and goes to HR review, even with older saved settings
{
  const wb = read('demo-timesheet-clean-4Apr-1May.xlsx');
  ['S4', 'T4'].forEach((c) => { wb.Sheets.Client[c] = { t: 's', v: 'PL' }; });
  const pl = PC.runChecks(XLSX, wb, { allowedCodes: 'H, S, A, ML, L' }, meta('demo-timesheet-clean-4Apr-1May.xlsx'));
  ok(!pl.issues.some((i) => /Invalid code "PL"/.test(i.msg)), 'PL accepted even with old saved codes');
  ok(pl.issues.some((i) => i.sev === 'review' && /Paternity leave \(PL\) on 2 day/.test(i.msg)), 'PL flagged for HR review');
  ok(pl.employees.some((e) => e.plDays === 2), 'PL days counted for the payroll report');
}
// Same site twice: fine with a different job title or rate, a duplicate if both match
{
  const wb = read('demo-timesheet-clean-4Apr-1May.xlsx');
  const okRun = PC.runChecks(XLSX, wb, {}, meta('demo-timesheet-clean-4Apr-1May.xlsx'));
  ok(!okRun.issues.some((i) => /Same person twice/.test(i.msg)), 'same site, different job title and rate is fine');
  wb.Sheets.Client.F15 = { t: 's', v: 'Working  supervisor' };
  const rateOnly = PC.runChecks(XLSX, wb, {}, meta('demo-timesheet-clean-4Apr-1May.xlsx'));
  ok(!rateOnly.issues.some((i) => /Same person twice/.test(i.msg)), 'same site and job title, different rate is fine');
  wb.Sheets.Client.O15 = { t: 'n', v: 15.8 };
  const dup = PC.runChecks(XLSX, wb, {}, meta('demo-timesheet-clean-4Apr-1May.xlsx'));
  ok(dup.issues.some((i) => i.sev === 'error' && i.cell === 'F15' && /Same person twice on Riverside .*rows 14 and 15/.test(i.msg)), 'same site, job title and rate flagged as a duplicate');
}
// Same number on 3 rows: an exact match is fine, a small typo is a misspelling (not a different person)
{
  const wb = read('demo-timesheet-clean-4Apr-1May.xlsx');
  const ws = wb.Sheets.Client;
  // copy row 15 into row 16's identity so 200201 appears on rows 14, 15 and 16
  ws.B16 = { t: 'n', v: 200201 }; ws.C16 = { t: 's', v: 'Ana' }; ws.D16 = { t: 's', v: 'De Sooza' };
  const sp = PC.runChecks(XLSX, wb, {}, meta('demo-timesheet-clean-4Apr-1May.xlsx'));
  const msgs = (cell) => sp.issues.filter((i) => i.cell === cell).map((i) => i.msg).join(' / ');
  ok(!/also used|spelled/.test(msgs('B15') + msgs('D15')), 'exact name match on another row is not flagged, even when a third row is misspelled');
  ok(/spelled differently/.test(msgs('D16')) && !/also used/.test(msgs('B16')), 'small typo reported as a misspelling, not a different person');
  ws.C16 = { t: 's', v: 'Bob' }; ws.D16 = { t: 's', v: 'Smith' };
  const dp = PC.runChecks(XLSX, wb, {}, meta('demo-timesheet-clean-4Apr-1May.xlsx'));
  ok(dp.issues.some((i) => i.cell === 'B16' && /also used on row 14/.test(i.msg)), 'a different person on the same number is still an error');
  ok(!dp.issues.some((i) => i.cell === 'B15' && /also used/.test(i.msg)), 'the matching row is not blamed for the different person');
}

{
  const wb = read('demo-timesheet-clean-4Apr-1May.xlsx');
  wb.Sheets.Client.C14.v = wb.Sheets.Client.C14.v + ' ';
  const R = PC.runChecks(XLSX, wb, {}, meta('demo-timesheet-clean-4Apr-1May.xlsx'));
  ok(!R.issues.some((i) => /space/.test(i.msg)), 'a space after a name is ignored');
}

{
  const R = PC.runChecks(XLSX, read('demo-timesheet-clean-4Apr-1May.xlsx'), {}, meta('demo-timesheet-clean-4Apr-1May.xlsx'));
  const sick = R.employees.filter((e) => e.sDates && e.sDates.length);
  ok(sick.length > 0 && sick.every((e) => e.sDates.length === e.sDays && e.sDates.every((x) => x.date && /^(S|SSP)$/.test(x.code))), 'sick days are kept with their dates and codes for the sickness list');
}

// a stray formula a million rows down must not freeze the check
{
  const wb = read('demo-timesheet-clean-4Apr-1May.xlsx');
  const ws = wb.Sheets.Client, rg = XLSX.utils.decode_range(ws['!ref']);
  ws.B1048502 = { t: 'n', v: 0, f: 'SUM(B1:B1048501)' }; rg.e.r = 1048501; ws['!ref'] = XLSX.utils.encode_range(rg);
  const t = Date.now(), R = PC.runChecks(XLSX, wb, {}, meta('demo-timesheet-clean-4Apr-1May.xlsx'));
  ok(Date.now() - t < 5000, 'a stray cell at row 1,048,502 does not make the check slow');
  ok(R.issues.some((i) => i.cell === 'B1048502' && /Stray cell far below/.test(i.msg)), 'the far-away stray cell is reported');
  ok(R.employees.length === 7, 'the people above it are still all checked');
}

// ---------- holiday forms ----------
{
  const HF = require(path.join(__dirname, '..', 'forms.js'));
  const R = PC.runChecks(XLSX, read('demo-timesheet-clean-4Apr-1May.xlsx'), {}, meta('demo-timesheet-clean-4Apr-1May.xlsx'));
  const iso = (d) => d.toISOString().slice(0, 10);
  const al = {}; R.sites.forEach((s) => { al[s.site] = 1; }); R.employees.forEach((e) => { if (e.siteText) al[e.siteText] = 1; });
  const book = { id: 'b', from: iso(R.dateRange.from), to: iso(R.dateRange.to), employees: R.employees, siteAliases: Object.keys(al) };
  const hDaysOf = (m) => [].concat(...R.holidays.filter((h) => m.person.some((e) => e.r === h.r)).map((h) => h.dates.map((d) => iso(d.date))));
  const form = (name, no, site, first, last) => HF.parse('Annual Leave Request Form\nEmployee name: ' + name + '\nEmployee number: ' + no + '\nSite: ' + site +
    '\nFirst day of holiday: ' + first + '\nLast day of holiday: ' + last + '\nEmployee signature: ______ Date: 01/04/2026\nReturn to work date: 27/04/2026', { periodFrom: R.dateRange.from });
  const tom = HF.match(form('Tom Okafor', '200102', 'North Wing', '20/04/2026', '24/04/2026'), [book]);
  ok(tom && tom.person && tom.person[0].name === 'Tom Okafor' && tom.siteHit, 'form matched to its site and person');
  ok(tom && HF.compare(form('Tom Okafor', '200102', 'North Wing', '20/04/2026', '24/04/2026'), hDaysOf(tom), book.from, book.to).ok, 'form dates that match the H days pass (signature and return dates ignored)');
  const sam = form('Sam Reid', '200202', 'Riverside', '13 April 2026', '16 April 2026'), sm = HF.match(sam, [book]);
  const sc = HF.compare(sam, hDaysOf(sm), book.from, book.to);
  ok(!sc.ok && sc.problems.some((x) => x.kind === 'notOnForm' && x.days.join() === '2026-04-17'), 'H day missing from the form is found');
  ok(HF.match(form('Jo Bloggs', '999999', 'Canary Wharf', '20/04/2026', '21/04/2026'), [book]) === null, 'a form for another site is not matched to this workbook');
  const byName = HF.match(HF.parse('Holiday request\nName: Priya Shah\nFrom 27/04/2026 to 28/04/2026', { periodFrom: R.dateRange.from }), [book]);
  ok(byName && byName.person && byName.person[0].name === 'Priya Shah', 'form without a site or number is matched by name');
  // the running-log layout: one row per booking, From | To, then signature dates
  const log = HF.parse('Employee Number: | 100688\nSite: | BQ LANDLORD AREAS\nPayroll Period | From | To | Number of Days Requested | New Balance\n' +
    'P4 | 12-06-2026 | 22-06-2026 | 6 | 14 | | 23-05-26\nP10 | 07-12-2026 | 11-12-26 | 5 | 9 | | 23-11-26', { periodFrom: new Date(Date.UTC(2026, 10, 30)) });
  ok(log.ranges.length === 2 && log.ranges[1].from === '2026-12-07' && log.ranges[1].to === '2026-12-11' && !log.singles.length, 'From | To rows read as ranges, signature dates on the row ignored');
  const wk = HF.compare(log, ['2026-12-07', '2026-12-08', '2026-12-09', '2026-12-10', '2026-12-11'], '2026-11-30', '2026-12-27', [1, 2, 3, 4, 5]);
  ok(wk.ok, 'only this period\'s row is compared (the P4 row is ignored)');
  const wkend = HF.parse('From | To\n12-12-26 | 19-12-26', {});
  ok(HF.compare(wkend, ['2026-12-12', '2026-12-13', '2026-12-19'], '2026-11-30', '2026-12-27', [0, 6]).ok, 'a weekend worker: weekdays inside the range are not expected as H');
  ok(!HF.compare(wkend, ['2026-12-12', '2026-12-19'], '2026-11-30', '2026-12-27', [0, 6]).ok, 'a missing working day inside the range is found');
  ok(HF.isScan('  \n ') && !HF.isScan('Annual Leave Form Employee Name: A Person'), 'scanned pages (no text) are spotted');
  ok(HF.separateForms(['Employee Number: 100688 ...', 'Employee Number: 100712 ...']) && !HF.separateForms(['Employee Number: 100688', 'page two notes']), 'a PDF with one form per page is split');
  // names read harder before asking
  const who = (t, o) => { const m = HF.match(HF.parse(t, Object.assign({ periodFrom: R.dateRange.from }, o || {})), [book]); return m && m.person ? m.person[0].name : null; };
  ok(who('Annual Leave Form\nEmployee Name: | TOM OKAFUR\nApproved: Paul Openibo') === 'Tom Okafor', 'a name one letter off is matched');
  ok(who('Annual Leave Form\nEmployee Name: |\nFrom 20/04/2026 to 24/04/2026', { fileName: 'tom okafor holiday.pdf' }) === 'Tom Okafor', 'the name in the file name is used');
  ok(who('Employee Name: Tom Okafor\nEmployee Number: 200109') === 'Tom Okafor', 'an employee number one digit off is matched when the name agrees');
  ok(who('Employee Name: Okafor\nEmployee Number: 999999') === null && HF.suggest(HF.parse('Employee Name: Okafor', {}), [book]) !== null, 'a surname alone is only a suggestion for the list');
  // ---------- SSP (GOV.UK rules from 6 April 2026) ----------
  {
    const days = (from, to, wds) => { const o = []; for (let t = Date.parse(from); t <= Date.parse(to); t += 864e5) { const d = new Date(t); if (wds.indexOf(d.getUTCDay()) >= 0) o.push(d.toISOString().slice(0, 10)); } return o; };
    const P = { from: '2026-11-14', to: '2026-12-11' };
    const off = PC.ssp({ sick: days('2026-11-14', '2026-12-11', [1, 2, 3, 4, 5]) }, P);
    ok(off.amount === 493 && off.days === 20 && off.qualDays === 5, '4 weeks off sick on a 5-day week = 20 x £24.65 = £493.00 (as the payroll software)');
    const w = {}; days('2026-11-14', '2026-11-27', [1, 2, 3, 4, 5]).forEach((d) => { w[d] = 29.6; });
    const pt = PC.ssp({ sick: days('2026-11-30', '2026-12-11', [1, 2, 3, 4, 5]), worked: w }, P);
    ok(pt.capped && pt.weekly === 118.4 && pt.amount === 236.8, 'a low earner gets 80% of average weekly earnings (£148 a week -> £118.40)');
    ok(PC.ssp({ sick: ['2026-11-16', '2026-11-17', '2026-11-18'], worked: w }, P).amount === 0, 'fewer than 4 days in a row: no SSP');
    const wkend = PC.ssp({ sick: ['2026-11-19', '2026-11-20', '2026-11-23'], worked: w }, P);
    ok(wkend.days === 3 && wkend.piws[0].cal === 5, 'Thu, Fri, then Mon sick: the weekend joins them into one 5-day spell, all 3 days paid (no waiting days)');
    const three = PC.ssp({ sick: days('2026-11-14', '2026-11-27', [1, 3, 5]) }, P);
    ok(three.qualDays === 3 && three.amount === Math.round(123.25 / 3 * 6 * 100) / 100, 'the daily rate divides by the days they normally work (3 a week)');
  }
  // ---------- combine sheets ----------
  {
    const CB = require(path.join(__dirname, '..', 'combine.js'));
    // a site workbook laid out like the real Client tab: title, header, people, total
    const mk = (title, people, opts) => {
      opts = opts || {};
      const hdr = ['Cost Centre', 'Emp No', 'First Name', 'Surname', 'Site', 'Site details'];
      for (let w = 1; w <= 4; w++) { ['Sat', 'Sun', 'Mon', 'Tues', 'Wed', 'Thurs', 'Fri'].forEach((d, i) => hdr.push(d + ' ' + (w * 7 + i) + 'th Nov')); hdr.push('BASIC WK ' + w + ' HOURS', 'BASIC WK ' + w + ' RATE £', 'BASIC WK ' + w + ' TOTAL £'); }
      hdr.push('HOL PAY HOURS', 'HOL PAY RATE £', 'HOL PAY TOTAL £', 'MEMO AMOUNT £', 'Statutory Redundancy Pay');
      if (opts.sickCol) hdr.push('Total Sickness Days');
      hdr.push('BASIC WK 1–4 HOURS', 'BASIC WK 1–4 TOTAL £', 'BASIC INC HOL WK 1–4 HOURS', 'BASIC + HOL + MEMO WK 1–4 TOTAL £');
      const aoa = [[], [' ' + title], hdr];
      const C = (n) => XLSX.utils.encode_col(n);
      const ws = XLSX.utils.aoa_to_sheet(aoa);
      const first = 4; let r = first;
      const set = (c, cell) => { ws[C(c) + r] = cell; };
      const off = opts.sickCol ? 1 : 0;
      people.forEach((p) => {
        set(0, { t: 's', v: 'CC1' }); set(1, { t: 'n', v: p.emp }); set(2, { t: 's', v: p.first + ' ' }); set(3, { t: 's', v: p.sur }); set(4, { t: 's', v: title }); set(5, { t: 's', v: 'Operative' });
        let tot = 0, hrs = 0;
        for (let w = 0; w < 4; w++) {
          const d0 = 6 + w * 10; let h = 0;
          for (let i = 0; i < 7; i++) { const v = p.days[i]; if (v != null) { set(d0 + i, typeof v === 'number' ? { t: 'n', v } : { t: 's', v }); if (typeof v === 'number') h += v; } }
          set(d0 + 7, { t: 'n', v: h, f: 'SUM(' + C(d0) + r + ':' + C(d0 + 6) + r + ')' }); set(d0 + 8, { t: 'n', v: p.rate }); set(d0 + 9, { t: 'n', v: h * p.rate, f: C(d0 + 7) + r + '*' + C(d0 + 8) + r });
          hrs += h; tot += h * p.rate;
        }
        const hc = 46; set(hc, p.hol ? { t: 'n', v: p.hol } : { t: 'z' }); set(hc + 1, { t: 'n', v: p.rate, f: 'O' + r }); set(hc + 2, p.typedHol != null ? { t: 'n', v: p.typedHol } : { t: 'n', v: (p.hol || 0) * p.rate, f: C(hc + 1) + r + '*' + C(hc) + r });
        const hp = p.typedHol != null ? p.typedHol : (p.hol || 0) * p.rate;
        const a = 51 + off;
        set(a, { t: 'n', v: hrs, f: 'N' + r + '+X' + r + '+AH' + r + '+AR' + r });
        set(a + 1, p.brokenRef ? { t: 'e', v: 0x17, w: '#REF!', f: 'P' + r + '+Z' + r + '+#REF!' } : { t: 'n', v: tot, f: 'P' + r + '+Z' + r + '+AJ' + r + '+AT' + r });
        set(a + 2, { t: 'n', v: hrs + (p.hol || 0), f: C(a) + r + '+' + C(46) + r });
        set(a + 3, p.stale != null ? { t: 'n', v: p.stale, f: C(a + 1) + r + '+' + C(48) + r } : { t: 'n', v: tot + hp, f: C(a + 1) + r + '+' + C(48) + r });
        r++;
      });
      const last = r - 1;
      set(0, { t: 's', v: title + ' Total ' });
      [13, 15, 51 + off, 54 + off].forEach((c) => { let s = 0; for (let rr = first; rr <= last; rr++) { const x = ws[C(c) + rr]; if (x && x.t === 'n') s += x.v; } set(c, { t: 'n', v: s, f: 'SUM(' + C(c) + first + ':' + C(c) + last + ')' }); });
      ws['!ref'] = 'A1:' + C(hdr.length) + r;
      if (opts.stray) ws['B1048502'] = { t: 'n', v: 0, f: 'SUM(B1:B1048501)' };
      const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'Client');
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Summary']]), 'Summary');
      return wb;
    };
    const w1 = mk('North Wing', [{ emp: 100001, first: 'Ana', sur: 'Lopez', rate: 14.8, days: [null, null, 2, 2, 2, 'H', 'H'], hol: 6 },
      { emp: 100002, first: 'Bo', sur: 'Diaz', rate: 13.94, days: [null, null, 'S', 'S', 1.5, 1.5, 1.5], typedHol: 0 }], { stray: true });
    const w2 = mk('South Wing', [{ emp: 100003, first: 'Cy', sur: 'Okafor', rate: 15.05, days: [3, 3, null, null, null, null, null] },
      { emp: 100004, first: 'Di', sur: 'Shah', rate: 14, days: [1, 1, 1, 1, 1, null, null], brokenRef: true },
      { emp: 100005, first: 'Ed', sur: 'Jones', rate: 14, days: [2, 2, 2, null, null, null, null], stale: 999 }], { sickCol: true });
    const out = CB.build(XLSX, [{ name: 'p10-north.xlsx', wb: w1 }, { name: 'p10-south.xlsx', wb: w2 }]);
    const ws = out.ws, v = (a) => ws[a] && ws[a].v, f = (a) => ws[a] && ws[a].f;
    ok(out.blocks.length === 2 && v('A1') === 'North Wing' && v('A2') === 'Cost Centre' && v('A5') === 'North Wing Total ' && v('A6') === 'South Wing' && v('A11') === 'South Wing Total ', 'blocks are stacked: title, header, people, total');
    ok(out.rows === 11, 'the stray cell far below the table is not copied');
    ok(v('C3') === 'Ana ' && v('B3') === 100001 && v('L3') === 'H', 'names, numbers and codes are copied exactly (even a trailing space)');
    ok(f('N3') === 'SUM(G3:M3)' && v('N3') === 6 && f('P3') === 'N3*O3', 'weekly formulas move to the new row');
    ok(f('N5') === 'SUM(N3:N4)' && f('N11') === 'SUM(N8:N10)', 'each total row adds up its own block');
    ok(f('AW4') === undefined && v('AW4') === 0, 'a number typed over a formula stays a typed number');
    ok(v('BA9') === 0x17 && ws.BA9.t === 'e' && !f('BA9'), 'a broken #REF! formula keeps its #REF! and is not moved');
    ok(v('BC10') === 999 && !f('BC10'), 'a figure that does not match its own formula keeps the figure');
    ok(v('BA10') === 336 && f('BA10') === 'P10+Z10+AJ10+AT10', 'a column only one workbook has (Total Sickness Days) is left out and the columns after it line up');
    ok(out.stats.kept === 3 && out.stats.verified === out.stats.formulas, 'every moved formula was worked out again and matched (' + out.stats.verified + ')');
    // every copied cell holds exactly the value of its source cell
    let same = 0, diff = 0;
    [['p10-north.xlsx', w1], ['p10-south.xlsx', w2]].forEach(([, wb]) => { const src = wb.Sheets.Client; Object.keys(src).forEach((k) => { if (k[0] === '!' || /^B10485/.test(k)) return; const d = XLSX.utils.decode_cell(k); if (d.r < 3) return; const x = src[k]; if (x.v == null) return; const hit = Object.keys(ws).some((o) => o[0] !== '!' && ws[o].v === x.v); if (hit) same++; else diff++; }); });
    ok(diff === 0 && same > 50, 'every source figure is found in the combined sheet');
    ok(CB.translate('SUM(G5:M5)', { rowMap: { 4: 9 }, rowOk: () => true, colMap: { 6: 6, 7: 7, 8: 8, 9: 9, 10: 10, 11: 11, 12: 12 }, outColSrc: { 6: 6, 7: 7, 8: 8, 9: 9, 10: 10, 11: 11, 12: 12 }, outRowSrc: { 9: 4 }, filled: () => false }) === 'SUM(G10:M10)', 'a range moves with its row');
    ok(CB.translate('Summary!B4*2', { rowMap: {}, rowOk: () => true, colMap: {}, outColSrc: {}, outRowSrc: {}, filled: () => false }) === null, 'a formula using another tab is not moved');
    ok(CB.evaluate('SUM(A1:A2)+A3*2', { A1: { t: 'n', v: 1 }, A2: { t: 's', v: 'H' }, A3: { t: 'n', v: 4 } }, XLSX).v === 9, 'formulas are worked out the way Excel does (SUM skips text)');
    ok(CB.evaluate('A1+A2', { A1: { t: 'n', v: 1 }, A2: { t: 's', v: 'H' } }, XLSX).err === true, 'text in a sum with + is an error, as in Excel');
  }
  // ---------- next period ----------
  let npAsync = Promise.resolve();
  {
    const NP = require(path.join(__dirname, '..', 'nextperiod.js'));
    const DEC = require(path.join(__dirname, '..', 'decrypt.js'));
    // the demo workbook, with two notes on the Client tab added
    const wb0 = XLSX.read(fs.readFileSync(path.join(__dirname, '..', 'samples', 'demo-timesheet-clean-4Apr-1May.xlsx')), { cellFormula: true, cellStyles: true });
    const c0 = wb0.Sheets.Client;
    c0.I4.c = [{ a: 'Manager', t: 'Late in' }]; c0.J5 = c0.J5 || { t: 'n', v: 6 }; c0.J5.c = [{ a: 'Manager', t: 'Swapped shift' }];
    const src = new Uint8Array(XLSX.write(wb0, { type: 'array', bookType: 'xlsx' }));
    const before = XLSX.read(src, { cellFormula: true });
    const holBefore = Object.keys(before.Sheets.Client).filter((k) => /^AU\d+$/.test(k) && before.Sheets.Client[k].t === 'n' && !before.Sheets.Client[k].f).length;
    const r = NP.roll(XLSX, src, { fileName: 'Period 1 North Wing 4Apr - 1May.xlsx', today: Date.UTC(2026, 4, 3) });
    const after = XLSX.read(r.bytes, { cellFormula: true }), ws = after.Sheets.Client, old = before.Sheets.Client;
    ok(r.name === 'Period 2 North Wing 2May - 29May.xlsx', 'next period file name: period number and dates move on (' + r.name + ')');
    ok(NP.iso(r.from) === '2026-04-04' && NP.iso(r.newFrom) === '2026-05-02' && NP.iso(r.newTo) === '2026-05-29', 'next period starts the day after this one ends');
    ok(ws.G3.v === 'Sat 2nd May' && ws.J3.v === 'Tues 5th May' && ws.AQ3.v === 'Fri 29th May', 'day headings show the new dates, written the same way');
    ok(holBefore > 0 && r.counts.hol === holBefore && Object.keys(ws).every((k) => !/^AU\d+$/.test(k) || ws[k].f || ws[k].v == null || /HOL/.test(ws[k].v)), 'holiday hours are emptied');
    ok(r.counts.memo > 0 && Object.keys(ws).every((k) => !/^AX\d+$/.test(k) || ws[k].f || ws[k].v == null || /MEMO/.test(ws[k].v)), 'memo amounts are emptied');
    ok(r.counts.comments === 2 && !Object.keys(ws).some((k) => ws[k] && ws[k].c), 'comments on the Client tab are removed');
    // nothing else changes, and every formula that used an emptied cell shows the figure Excel would give
    let other = 0, stale = 0;
    Object.keys(old).forEach((k) => {
      if (k[0] === '!') return;
      const a = old[k], b = ws[k] || {}, col = k.replace(/\d+/g, ''), row = +k.replace(/\D+/g, '');
      if ((old['A' + row] && old['A' + row].v === 'Cost Centre') || ((col === 'AU' || col === 'AX') && !a.f)) return; // header rows hold the dates
      if (a.f !== b.f) other++;
      else if (!a.f && a.v !== b.v) other++;
    });
    const CB = require(path.join(__dirname, '..', 'combine.js'));
    Object.keys(ws).forEach((k) => { if (k[0] === '!' || !ws[k].f) return; const e = CB.evaluate(ws[k].f, ws, XLSX); if (e && !e.err && ws[k].t === 'n' && Math.abs(e.v - ws[k].v) > 1e-9) stale++; });
    ok(other === 0, 'hours, rates, names and formulas are left exactly as they were');
    ok(stale === 0 && r.recalculated > 0, 'figures that used holiday hours or memos are worked out again (' + r.recalculated + ')');
    ok(XLSX.utils.sheet_to_csv(after.Sheets.Summary) !== '' && after.SheetNames.join() === before.SheetNames.join(), 'the other tabs are still there');
    ok(NP.parseLabel(' Fri 10th Apr').d === 10 && NP.formatLabel(Date.UTC(2027, 0, 1), { wd: 'short', mo: 'full', ord: true, year: 0 }) === 'Fri 1st January', 'day headings are read and written like the sheet');
    ok(NP.nextName('Period_13_BQ_6Feb_-_5Mar.xlsx', null, Date.UTC(2027, 2, 6), Date.UTC(2027, 3, 2), null) === 'Period_1_BQ_6Mar_-_2Apr.xlsx', 'after period 13 comes period 1');
    const rc = NP.roll(XLSX, new Uint8Array(fs.readFileSync(path.join(__dirname, '..', 'samples', 'demo-timesheet-errors-4Apr-1May.xlsx'))), { fileName: 'x.xlsx', today: Date.UTC(2026, 4, 3), clearCodes: true });
    ok(rc.counts.codes > 0 && rc.oddHeadings, 'day codes can be emptied too, and an odd day heading is outvoted by the rest');
    const rj = NP.roll(XLSX, src, { fileName: 'x.xlsx', from: Date.UTC(2026, 11, 12) });
    const cj = PC.runChecks(XLSX, XLSX.read(rj.bytes, { cellFormula: true, cellDates: true }), {}, { fileName: 'x.xlsx', modified: Date.UTC(2026, 11, 17) });
    ok(XLSX.read(rj.bytes).Sheets.Client.AK3.v === 'Sat 2nd Jan' && !cj.issues.some((i) => /Date header/.test(i.col || '') || /day headers? (are wrong|jump)/i.test(i.msg)) && cj.dateRange.to.toISOString().slice(0, 10) === '2027-01-08', 'a period running from December into January is read with the right years');
    // the same password goes back on
    const z = XLSX.CFB.utils.cfb_new(); XLSX.CFB.utils.cfb_add(z, 'EncryptionInfo', new Uint8Array(8)); XLSX.CFB.utils.cfb_add(z, 'EncryptedPackage', new Uint8Array(8));
    const shell = new Uint8Array(XLSX.CFB.write(z, { type: 'array', fileType: 'cfb' }));
    npAsync = DEC.encrypt(XLSX.CFB, r.bytes, 'Test-Pa55', shell)
      .then((enc) => DEC.isEncrypted(XLSX.CFB, enc) ? DEC.decrypt(XLSX.CFB, enc, 'Test-Pa55') : null)
      .then((back) => ok(back && Buffer.compare(Buffer.from(back), Buffer.from(r.bytes)) === 0, 'the new workbook gets the same password back'))
      .catch((e) => ok(false, 'the new workbook gets the same password back: ' + e.message));
  }
  const PDFLib = require(path.join(__dirname, '..', 'vendor', 'pdf-lib.min.js'));
  npAsync.then(() => HF.buildSitePdf(PDFLib, { site: 'North Wing', period: '4 Apr 2026 - 1 May 2026', checkedBy: 'MP', printedAt: '10 Dec 2026',
    people: [{ name: 'Tom Okafor', empNo: '200102', dates: 'Mon 20 - Fri 24 Apr', status: 'Checked 10 Dec 2026' }],
    forms: [{ fileName: 'tom.txt', kind: 'docx', text: 'Annual leave request\nTom Okafor', stamp: ['10 Dec 2026 | by MP', 'Matches timesheet', 'North Wing'] }] }))
    .then((bytes) => ok(bytes.length > 1000 && String.fromCharCode.apply(null, bytes.slice(0, 5)) === '%PDF-', 'signed site PDF is built'))
    .catch((e) => ok(false, 'signed site PDF is built: ' + e.message))
    .then(() => { console.log(failed ? `\n${failed} check(s) failed` : '\nAll checks passed'); process.exit(failed ? 1 : 0); });
}
