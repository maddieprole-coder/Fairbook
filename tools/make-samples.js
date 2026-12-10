// Builds the two demo workbooks in samples/.  Run:  node tools/make-samples.js
// Uses the bundled SheetJS build so cached values and formulas are both written.
const path = require('path');
const XLSX = require(path.join(__dirname, '..', 'vendor', 'xlsx.full.min.js'));

const U = XLSX.utils;
const A = (r, c) => U.encode_cell({ r, c });
const COL = (c) => U.encode_col(c);
const DAYS = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'];
const WEEKS = 4;
const W0 = 3;                       // first day column (D)
const wkBase = (w) => W0 + w * 9;   // 7 days + Total Hrs + Weekly Pay
const HOL = W0 + WEEKS * 9;         // Holiday Hrs input
const MEMO = HOL + 1, RED = HOL + 2;
const M_HRS = HOL + 3, M_PAY = HOL + 4, M_HOLPAY = HOL + 5, M_GROSS = HOL + 6;
const LAST = M_GROSS;
const round2 = (n) => Math.round((n + Number.EPSILON) * 100) / 100;

function staff() {
  // day pattern per week (7 entries); weeks repeat unless overridden
  const p75 = [7.5, 7.5, 7.5, 7.5, 7.5, '', ''];
  const p6 = [6, 6, 6, 6, '', '', ''];
  const p4 = ['', '', '', '', '', 4, 4];
  const p8 = [8, 8, 8, '', 8, 8, ''];
  return [
    { site: 'Leeds', no: 'E1001', name: 'Amira Khan', rate: 12.21, weeks: [p75, p75, p75, p75], hol: 0 },
    { site: 'Leeds', no: 'E1002', name: 'Ben Doyle', rate: 12.21, weeks: [p6, p6, ['H', 'H', 6, 6, '', '', ''], p6], hol: 12 },
    { site: 'Leeds', no: 'E1003', name: 'Chloe Ross', rate: 12.75, weeks: [p8, p8, p8, p8], hol: 0 },
    { site: 'Leeds', no: 'E1004', name: 'Dev Patel', rate: 12.21, weeks: [p4, p4, p4, p4], hol: 0 },
    { site: 'Leeds', no: 'E1005', name: 'Ellen Shaw', rate: 13.10, weeks: [p75, p75, p75, p75], hol: 0 },
    { site: 'Leeds', no: 'E1006', name: 'Femi Ade', rate: 12.21, weeks: [p6, p6, p6, p6], hol: 0 },
    { site: 'York', no: 'E2001', name: 'Grace Lowe', rate: 12.21, weeks: [p75, p75, p75, p75], hol: 0 },
    { site: 'York', no: 'E2002', name: 'Harry Wu', rate: 12.50, weeks: [p8, p8, p8, p8], hol: 0 },
    { site: 'York', no: 'E2003', name: 'Isla Grant', rate: 12.21, weeks: [p6, p6, p6, p6], hol: 0 },
    { site: 'York', no: 'E2004', name: 'Jack Moore', rate: 12.21, weeks: [p4, p4, p4, p4], hol: 0 },
  ];
}

function build(people, mutate) {
  const ws = {};
  const set = (r, c, cell) => { ws[A(r, c)] = cell; };
  const str = (v) => ({ t: 's', v });
  const n = (v, f) => (f ? { t: 'n', v, f } : { t: 'n', v });

  set(0, 0, str('Brightclean Services — Monthly Payroll Timesheet'));
  const merges = [{ s: { r: 0, c: 0 }, e: { r: 0, c: 5 } }];
  const start = new Date(Date.UTC(2026, 10, 30)); // Mon 30 Nov 2026
  for (let w = 0; w < WEEKS; w++) {
    const b = wkBase(w);
    for (let d = 0; d < 7; d++) {
      const dt = new Date(start.getTime() + (w * 7 + d) * 86400000);
      set(1, b + d, { t: 'd', v: dt, z: 'dd/mm' });
      set(2, b + d, str(DAYS[d]));
    }
    set(1, b + 7, str('Week ' + (w + 1)));
    set(2, b + 7, str('Total Hrs'));
    set(2, b + 8, str('Weekly Pay'));
  }
  [['Emp No', 0], ['Name', 1], ['Rate', 2], ['Holiday Hrs', HOL], ['Memo', MEMO], ['Redundancy', RED],
   ['Month Hrs', M_HRS], ['Basic Pay', M_PAY], ['Holiday Pay', M_HOLPAY], ['Gross Pay', M_GROSS]].forEach(([h, c]) => set(2, c, str(h)));
  set(1, M_HRS, str('Monthly totals'));

  let r = 3;
  const siteRows = {};
  const totalRowOf = {};
  const sites = [...new Set(people.map((p) => p.site))];
  const out = []; // {row, p}
  sites.forEach((site, si) => {
    if (si > 0) { r++; set(r, 0, str('Site: ' + site)); r++; }
    const first = r;
    people.filter((p) => p.site === site).forEach((p) => {
      set(r, 0, str(p.no)); set(r, 1, str(p.name)); set(r, 2, n(p.rate));
      let mh = 0, mp = 0;
      for (let w = 0; w < WEEKS; w++) {
        const b = wkBase(w);
        let wh = 0;
        p.weeks[w].forEach((v, d) => {
          if (v === '') return;
          if (typeof v === 'number') { set(r, b + d, n(v)); wh += v; } else set(r, b + d, str(v));
        });
        const wp = round2(wh * p.rate);
        set(r, b + 7, n(wh, `SUM(${A(r, b)}:${A(r, b + 6)})`));
        set(r, b + 8, n(wp, `${A(r, b + 7)}*$C${r + 1}`));
        mh += wh; mp += wp;
      }
      set(r, HOL, n(p.hol));
      if (p.memo) set(r, MEMO, str(p.memo));
      if (p.red) set(r, RED, str(p.red));
      const hp = round2(p.hol * p.rate);
      set(r, M_HRS, n(mh, Array.from({ length: WEEKS }, (_, w) => A(r, wkBase(w) + 7)).join('+')));
      set(r, M_PAY, n(round2(mp), Array.from({ length: WEEKS }, (_, w) => A(r, wkBase(w) + 8)).join('+')));
      set(r, M_HOLPAY, n(hp, `${A(r, HOL)}*C${r + 1}`));
      set(r, M_GROSS, n(round2(mp + hp), `${A(r, M_PAY)}+${A(r, M_HOLPAY)}`));
      out.push({ row: r, p });
      r++;
    });
    const last = r - 1;
    siteRows[site] = [first, last];
    set(r, 1, str(site + ' Total'));
    const sumCols = [];
    for (let w = 0; w < WEEKS; w++) sumCols.push(wkBase(w) + 7, wkBase(w) + 8);
    sumCols.push(HOL, M_HRS, M_PAY, M_HOLPAY, M_GROSS);
    sumCols.forEach((c) => {
      let s = 0; for (let rr = first; rr <= last; rr++) s += ws[A(rr, c)] ? ws[A(rr, c)].v : 0;
      set(r, c, n(round2(s), `SUM(${A(first, c)}:${A(last, c)})`));
    });
    totalRowOf[site] = r;
    r++;
  });
  r++;
  set(r, 1, str('GRAND TOTAL'));
  const gCols = [];
  for (let w = 0; w < WEEKS; w++) gCols.push(wkBase(w) + 7, wkBase(w) + 8);
  gCols.push(HOL, M_HRS, M_PAY, M_HOLPAY, M_GROSS);
  gCols.forEach((c) => {
    const refs = sites.map((s) => A(totalRowOf[s], c));
    const v = round2(sites.reduce((a, s) => a + ws[A(totalRowOf[s], c)].v, 0));
    set(r, c, n(v, refs.join('+')));
  });
  const grandRow = r;
  ws['!ref'] = U.encode_range({ s: { r: 0, c: 0 }, e: { r: grandRow, c: LAST } });
  ws['!merges'] = merges;
  ws['!cols'] = [{ wch: 8 }, { wch: 14 }, { wch: 7 }];

  // Summary tab
  const ss = {};
  const sset = (rr, c, cell) => { ss[A(rr, c)] = cell; };
  sset(0, 0, str('Payroll Summary'));
  ['Emp No', 'Name', 'Site', 'Month Hrs', 'Basic Pay', 'Holiday Pay', 'Gross Pay'].forEach((h, i) => sset(2, i, str(h)));
  let sr = 3;
  out.forEach(({ row, p }) => {
    sset(sr, 0, { t: 's', v: p.no, f: `Client!A${row + 1}` });
    sset(sr, 1, { t: 's', v: p.name, f: `Client!B${row + 1}` });
    sset(sr, 2, str(p.site));
    [M_HRS, M_PAY, M_HOLPAY, M_GROSS].forEach((c, i) => sset(sr, 3 + i, n(ws[A(row, c)].v, `Client!${A(row, c)}`)));
    sr++;
  });
  sset(sr, 1, str('Total'));
  for (let i = 0; i < 4; i++) {
    let s = 0; for (let x = 3; x < sr; x++) s += ss[A(x, 3 + i)].v;
    sset(sr, 3 + i, n(round2(s), `SUM(${A(3, 3 + i)}:${A(sr - 1, 3 + i)})`));
  }
  ss['!ref'] = U.encode_range({ s: { r: 0, c: 0 }, e: { r: sr, c: 6 } });

  const ctx = { ws, ss, A, n, str, out, totalRowOf, grandRow, wkBase, HOL, MEMO, RED, M_HRS, M_PAY, M_HOLPAY, M_GROSS, summaryTotalRow: sr };
  if (mutate) mutate(ctx);
  const wb = U.book_new();
  U.book_append_sheet(wb, ws, 'Client');
  U.book_append_sheet(wb, ss, 'Summary');
  return wb;
}

const outDir = path.join(__dirname, '..', 'samples');
// Formula cells are written without cached values, then LibreOffice recalculates them
// so the samples behave exactly like a saved Excel file (knock-on totals update).
const { execFileSync } = require('child_process');
const os = require('os');
const save = (wb, name) => {
  wb.SheetNames.forEach((sn) => {
    const sh = wb.Sheets[sn];
    Object.keys(sh).forEach((k) => { if (k[0] !== '!' && sh[k].f) { delete sh[k].v; delete sh[k].w; } });
  });
  const tmp = require('fs').mkdtempSync(path.join(os.tmpdir(), 'pc-'));
  const raw = path.join(tmp, name);
  require('fs').writeFileSync(raw, XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }));
  const outTmp = path.join(tmp, 'out');
  execFileSync('soffice', ['--headless', '--calc', '--convert-to', 'xlsx:Calc MS Excel 2007 XML', '--outdir', outTmp, raw], { stdio: 'ignore' });
  require('fs').copyFileSync(path.join(outTmp, name), path.join(outDir, name));
};
save(build(staff()), 'sample-clean-Dec-2026.xlsx');

save(build((() => {
  const s = staff();
  s[3].weeks = s[3].weeks.map((w) => w.slice());
  s[3].weeks[1] = ['', '', '', '', '', ' 4', 4];          // stray space -> text
  s[5].weeks = [s[5].weeks[0], ['S', 'S', 'S', 'S', '', '', ''], s[5].weeks[2], ['X', 6, 6, 6, '', '', '']]; // 4 sick days, invalid code
  s[5].memo = 'Fit note received 08/12';
  s[6].no = '';                                            // missing employee number
  s[7].weeks = [s[7].weeks[0], s[7].weeks[1], ['H', 'H', 8, '', 8, 8, ''], s[7].weeks[3]];
  s[7].hol = 0;                                            // H with no holiday hours
  s[8].weeks = [['H', 6, 6, 6, '', '', ''], s[8].weeks[1], s[8].weeks[2], ['A', 'A', 6, 6, '', '', '']];
  s[8].hol = 4;                                            // shift is 6 hrs, 1 H day -> should be 6
  s[9].rate = 0; s[9].weeks = [['', '', '', '', '', 'H', 4], s[9].weeks[1], s[9].weeks[2], s[9].weeks[3]]; s[9].hol = 4; // rate 0 with H
  s[4].red = 'Leaving 31/12 — redundancy pay due';
  s[1].weeks = [s[1].weeks[0], s[1].weeks[1], ['H', 'H', 6, 6, '', '', ''], ['ML', 'ML', 'ML', 'ML', '', '', '']];
  return s;
})(), (x) => {
  const { ws, ss, A, n, out, totalRowOf, wkBase } = x;
  // 1. someone typed 0 over a weekly pay formula (Amira, week 2)
  const amira = out[0].row;
  ws[A(amira, wkBase(1) + 8)] = n(0);
  // 2. weekly SUM misses Sunday for Chloe week 1 -> make a Sunday shift so it matters
  const chloe = out[2].row;
  ws[A(chloe, wkBase(0) + 6)] = n(5);
  ws[A(chloe, wkBase(0) + 7)].f = `SUM(${A(chloe, wkBase(0))}:${A(chloe, wkBase(0) + 5)})`;
  // 3. Leeds total: typed static number over gross total
  const lt = totalRowOf['Leeds'];
  ws[A(lt, x.M_GROSS)] = n(ws[A(lt, x.M_GROSS)].v);
  // 4. Summary: Ellen's gross pay 1p out and typed over
  const ellenSummaryRow = 3 + 4;
  ss[A(ellenSummaryRow, 6)] = n(round2(ss[A(ellenSummaryRow, 6)].v + 0.01));
  // 5. whitespace-only cell in a timesheet
  ws[A(out[0].row, wkBase(3) + 5)] = { t: 's', v: '  ' };
}), 'sample-with-errors-Dec-2026.xlsx');

console.log('Samples written to', outDir);

// ---------------------------------------------------------------------------
// Demo in the real monthly timesheet layout (two sites, cost-centre Summary).
// ---------------------------------------------------------------------------
function buildTimesheet(withErrors) {
  const C = { cost: 0, emp: 1, first: 2, sur: 3, site: 4, det: 5 };
  const wk = (w) => 6 + w * 10;              // 7 days + HOURS + RATE + TOTAL
  const HOLH = 46, HOLR = 47, HOLP = 48, MEMO = 49, RED = 50, MH = 51, MB = 52, MI = 53, MG = 54;
  const ws = {}, ss = {};
  const set = (o, r, c, cell) => { o[A(r, c)] = cell; };
  const s = (v) => ({ t: 's', v });
  const nv = (v) => ({ t: 'n', v });
  const fx = (f) => ({ t: 'n', f });
  const DN = ['Sat', 'Sun', 'Mon', 'Tues', 'Wed', 'Thurs', 'Fri'];
  const ord = (d) => d + (d % 10 === 1 && d !== 11 ? 'st' : d % 10 === 2 && d !== 12 ? 'nd' : d % 10 === 3 && d !== 13 ? 'rd' : 'th');
  const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const p6 = ['', '', 6, 6, 6, 6, 6], p4 = ['', '', 4, 4, 4, 4, 4], p3 = ['', '', 3, 3, 3, 3, 3], p8 = [8, 8, '', '', '', 8, 8];
  const sites = [
    { name: 'North Wing', cc: '5001', staleHeaders: false, people: [
      { no: 200101, first: 'Priya', sur: 'Shah', det: 'Supervisor', rate: 15.5, weeks: [p6, p6, p6, p6] },
      { no: 200102, first: 'Tom', sur: 'Okafor', det: 'Operative', rate: 14.8, weeks: [p4, p4, ['', '', 'H', 'H', 'H', 'H', 'H'], p4], hol: 20 },
      { no: 200103, first: 'Lena', sur: 'Novak', det: 'Operative', rate: 14.8, weeks: [p3, ['', '', 'S', 'S', 'S', 'S', 3], p3, p3] },
      { no: 200104, first: 'Marco', sur: 'Bianchi', det: 'Operative', rate: 14.8, weeks: [p8, p8, p8, p8], memo: 12 },
    ], blanks: 2 },
    { name: 'Riverside', cc: '5002', staleHeaders: withErrors, people: [
      { no: 200201, first: 'Ana', sur: 'De Souza', det: 'Working Supervisor', rate: 15.8, weeks: [p3, p3, p3, p3] },
      { no: 200201, first: 'Ana', sur: withErrors ? 'DeSouza' : 'De Souza', det: 'Operative', rate: 14.8, weeks: [['', '', 1, 1, 1, 1, 1], ['', '', 1, 1, 1, 1, 1], ['', '', 1, 1, 1, 1, 1], ['', '', 1, 1, 1, 1, 1]] },
      { no: 200202, first: 'Sam', sur: 'Reid', det: 'Operative', rate: 14.8, weeks: [p6, ['', '', 'H', 'H', 'H', 'H', 'H'], p6, ['', '', 6, 'A', 6, 6, 'L']], hol: withErrors ? 24 : 30 },
    ], blanks: 3 },
  ];
  let r = 1;
  const start = Date.UTC(2026, 3, 4); // Sat 4 Apr 2026
  const totals = [];
  sites.forEach((site) => {
    set(ws, r, 0, s(site.name)); r++;
    const hdr = r;
    [['Cost Centre', C.cost], ['Emp No', C.emp], ['First Name', C.first], ['Surname', C.sur], ['Site', C.site], ['Site details e.g. Supervisor, cover, room cleans, window cleaner', C.det]].forEach(([h, c]) => set(ws, hdr, c, s(h)));
    for (let w = 0; w < 4; w++) {
      for (let d = 0; d < 7; d++) {
        const off = site.staleHeaders ? 10 : 0;
        const dt = new Date(start + (w * 7 + d + off) * 86400000);
        const label = DN[d] + ' ' + ord(site.staleHeaders && dt.getUTCDate() === 1 && dt.getUTCMonth() === 4 ? 31 : dt.getUTCDate()) + ' ' + MON[site.staleHeaders ? 3 : dt.getUTCMonth()];
        set(ws, hdr, wk(w) + d, s(label));
      }
      set(ws, hdr, wk(w) + 7, s(`BASIC WK ${w + 1} HOURS`)); set(ws, hdr, wk(w) + 8, s(`BASIC WK ${w + 1} RATE £`)); set(ws, hdr, wk(w) + 9, s(`BASIC WK ${w + 1} TOTAL £`));
    }
    [['HOL PAY HOURS', HOLH], ['HOL PAY RATE £', HOLR], ['HOL PAY TOTAL £', HOLP], ['MEMO AMOUNT £', MEMO], ['Statutory Redundancy Pay', RED], ['BASIC WK 1–4 HOURS', MH], ['BASIC WK 1–4 TOTAL £', MB], ['BASIC INC HOL WK 1–4 HOURS', MI], ['BASIC + HOL + MEMO WK 1–4 TOTAL £', MG]].forEach(([h, c]) => set(ws, hdr, c, s(h)));
    r++;
    const first = r;
    const rowsOut = site.people.map((p) => ({ p })).concat(Array.from({ length: site.blanks }, () => ({ p: null })));
    rowsOut.forEach(({ p }, i) => {
      const R = r + 1; // 1-based for formulas
      set(ws, r, C.cost, s(site.cc)); set(ws, r, C.site, s(site.name));
      if (p) { set(ws, r, C.emp, nv(p.no)); set(ws, r, C.first, s(p.first)); set(ws, r, C.sur, s(p.sur)); set(ws, r, C.det, s(p.det)); set(ws, r, wk(0) + 8, nv(p.rate)); }
      else { set(ws, r, C.det, s('Operative')); set(ws, r, wk(0) + 8, nv(14.8)); }
      for (let w = 0; w < 4; w++) {
        const b = wk(w);
        if (p) p.weeks[w].forEach((v, d) => { if (v === '') return; set(ws, r, b + d, typeof v === 'number' ? nv(v) : s(v)); });
        set(ws, r, b + 7, fx(`SUM(${A(r, b)}:${A(r, b + 6)})`));
        if (w > 0) set(ws, r, b + 8, fx(`${COL(wk(0) + 8)}${R}`));
        set(ws, r, b + 9, fx(`${COL(b + 7)}${R}*${COL(b + 8)}${R}`));
      }
      if (p && p.hol) set(ws, r, HOLH, nv(p.hol));
      set(ws, r, HOLR, fx(`${COL(wk(0) + 8)}${R}`));
      set(ws, r, HOLP, fx(`${COL(HOLR)}${R}*${COL(HOLH)}${R}`));
      if (p && p.memo) set(ws, r, MEMO, nv(p.memo));
      set(ws, r, MH, fx([0, 1, 2, 3].map((w) => COL(wk(w) + 7) + R).join('+')));
      set(ws, r, MB, fx(withErrors && site.name === 'Riverside' ? `${COL(wk(0) + 9)}${R}+${COL(wk(1) + 9)}${R}+#REF!+#REF!` : [0, 1, 2, 3].map((w) => COL(wk(w) + 9) + R).join('+')));
      set(ws, r, MI, fx(`${COL(MH)}${R}+${COL(HOLH)}${R}`));
      set(ws, r, MG, fx(`${COL(MB)}${R}+${COL(HOLP)}${R}+${COL(MEMO)}${R}+${COL(RED)}${R}`));
      r++;
    });
    const last = r - 1;
    if (withErrors && site.name === 'North Wing') ws[A(first, wk(0) + 7)] = nv(30); // typed over week 1 hours (Priya: 6 x 5 = 30)
    set(ws, r, 0, s(site.name + ' Total '));
    for (let c = wk(0); c <= MG; c++) {
      if ([wk(0) + 8, wk(1) + 8, wk(2) + 8, wk(3) + 8, HOLR].includes(c)) continue;
      set(ws, r, c, fx(`SUM(${A(first, c)}:${A(last, c)})`));
    }
    totals.push(r);
    r += 2;
  });
  ws['!ref'] = U.encode_range({ s: { r: 1, c: 0 }, e: { r: r, c: MG } });

  // Summary per cost centre
  const sh = ['Cost Centre', 'Client', 'Site'];
  set(ss, 4, 0, s('Location'));
  const groups = [['Week 1', 'N', 'P'], ['Week 2', 'X', 'Z'], ['Week 3', 'AH', 'AJ'], ['Week 4', 'AR', 'AT']];
  sh.forEach((h, i) => set(ss, 5, i, s(h)));
  let c0 = 3;
  const merges = [{ s: { r: 4, c: 0 }, e: { r: 4, c: 2 } }];
  const colsOf = {};
  groups.forEach(([g, hc, pc], gi) => {
    set(ss, 4, c0, s(g)); merges.push({ s: { r: 4, c: c0 }, e: { r: 4, c: c0 + 5 } });
    ['Actual Hours', 'Budget Hours', 'Hours Difference', 'Actual Pay £', 'Budget Pay £', 'Pay £ Difference'].forEach((h, i) => set(ss, 5, c0 + i, s(h)));
    colsOf[gi] = { c: c0, hc, pc }; c0 += 6;
  });
  set(ss, 5, c0, s('Holiday Pay')); set(ss, 5, c0 + 1, s('Memo'));
  const holC = c0, memoC = c0 + 1; c0 += 2;
  set(ss, 4, c0, s('Total ')); merges.push({ s: { r: 4, c: c0 }, e: { r: 4, c: c0 + 5 } });
  ['Actual Hours', 'Budget Hours', 'Hours Difference', 'Actual Pay £', 'Budget Pay £', 'Pay £ Difference'].forEach((h, i) => set(ss, 5, c0 + i, s(h)));
  const totC = c0;
  const ccs = withErrors ? [sites[0]] : sites;
  let sr = 6;
  ccs.forEach((site) => {
    const R = sr + 1;
    set(ss, sr, 0, s(site.cc)); set(ss, sr, 1, s('Demo Client')); set(ss, sr, 2, s(site.name));
    const sumif = (col) => fx(`SUMIF(Client!$A:$A,Summary!$A${R},Client!${col}:${col})`);
    groups.forEach((g, gi) => {
      const { c, hc, pc } = colsOf[gi];
      set(ss, sr, c, sumif(hc)); set(ss, sr, c + 1, fx(`${COL(c)}${R}`)); set(ss, sr, c + 2, fx(`${COL(c)}${R}-${COL(c + 1)}${R}`));
      set(ss, sr, c + 3, sumif(pc)); set(ss, sr, c + 4, fx(`${COL(c + 3)}${R}`)); set(ss, sr, c + 5, fx(`${COL(c + 3)}${R}-${COL(c + 4)}${R}`));
    });
    set(ss, sr, holC, sumif('AW')); set(ss, sr, memoC, sumif('AX'));
    const hrsRefs = [0, 1, 2, 3].map((gi) => COL(colsOf[gi].c) + R).join('+'), budH = [0, 1, 2, 3].map((gi) => COL(colsOf[gi].c + 1) + R).join('+');
    const payRefs = [0, 1, 2, 3].map((gi) => COL(colsOf[gi].c + 3) + R).join('+'), budP = [0, 1, 2, 3].map((gi) => COL(colsOf[gi].c + 4) + R).join('+');
    set(ss, sr, totC, fx(`SUM(${hrsRefs})`)); set(ss, sr, totC + 1, fx(`SUM(${budH})`)); set(ss, sr, totC + 2, fx(`${COL(totC)}${R}-${COL(totC + 1)}${R}`));
    set(ss, sr, totC + 3, fx(`SUM(${payRefs}+${COL(holC)}${R}+${COL(memoC)}${R})`)); set(ss, sr, totC + 4, fx(`SUM(${budP})`));
    set(ss, sr, totC + 5, fx(withErrors ? `((${COL(totC + 3)}${R}-${COL(totC + 4)}${R})-${COL(holC)}${R}+${COL(memoC)}${R})` : `((${COL(totC + 3)}${R}-${COL(totC + 4)}${R})-${COL(holC)}${R}-${COL(memoC)}${R})`));
    sr++;
  });
  for (let c = 3; c <= totC + 5; c++) set(ss, sr, c, fx(`SUBTOTAL(9,${A(6, c)}:${A(sr - 1, c)})`));
  merges.push({ s: { r: sr, c: 0 }, e: { r: sr, c: 2 } });
  ss['!ref'] = U.encode_range({ s: { r: 0, c: 0 }, e: { r: sr, c: totC + 5 } });
  ss['!merges'] = merges;
  const wb = U.book_new();
  U.book_append_sheet(wb, ws, 'Client');
  U.book_append_sheet(wb, ss, 'Summary');
  return wb;
}
save(buildTimesheet(false), 'demo-timesheet-clean-4Apr-1May.xlsx');
save(buildTimesheet(true), 'demo-timesheet-errors-4Apr-1May.xlsx');
console.log('Timesheet-layout demos written');
