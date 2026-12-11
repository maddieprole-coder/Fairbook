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
  const PDFLib = require(path.join(__dirname, '..', 'vendor', 'pdf-lib.min.js'));
  Promise.resolve(HF.buildSitePdf(PDFLib, { site: 'North Wing', period: '4 Apr 2026 - 1 May 2026', checkedBy: 'MP', printedAt: '10 Dec 2026',
    people: [{ name: 'Tom Okafor', empNo: '200102', dates: 'Mon 20 - Fri 24 Apr', status: 'Checked 10 Dec 2026' }],
    forms: [{ fileName: 'tom.txt', kind: 'docx', text: 'Annual leave request\nTom Okafor', stamp: ['10 Dec 2026 | by MP', 'Matches timesheet', 'North Wing'] }] }))
    .then((bytes) => ok(bytes.length > 1000 && String.fromCharCode.apply(null, bytes.slice(0, 5)) === '%PDF-', 'signed site PDF is built'))
    .catch((e) => ok(false, 'signed site PDF is built: ' + e.message))
    .then(() => { console.log(failed ? `\n${failed} check(s) failed` : '\nAll checks passed'); process.exit(failed ? 1 : 0); });
}
