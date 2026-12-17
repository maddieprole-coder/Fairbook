/* Payroll Check: user interface. All work happens in this browser tab. */
(function () {
  'use strict';
  var VERSION = (function () { var s = document.currentScript && document.currentScript.src || ''; var m = s.match(/[?&]v=([^&#]+)/); return m ? m[1] : ''; })();
  var PC = window.PayrollChecker, XLSX = window.XLSX, DEC = window.OfficeDecrypt, CB = window.Combine;
  var money = PC.money, hrs = PC.hrs;
  var $ = function (s, el) { return (el || document).querySelector(s); };
  var $$ = function (s, el) { return Array.prototype.slice.call((el || document).querySelectorAll(s)); };
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
  function toast(msg) { var t = $('#toast'); t.textContent = msg; t.classList.add('show'); clearTimeout(toast._t); toast._t = setTimeout(function () { t.classList.remove('show'); }, 2600); }
  function fmtDate(d) { return d ? new Date(d).toLocaleDateString('en-GB', { day: 'numeric', month: 'short', year: 'numeric' }) : ''; }
  function fmtDateTime(d) { return new Date(d).toLocaleString('en-GB', { day: 'numeric', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' }); }

  // ---------- storage ----------
  var CFG_KEY = 'payrollcheck.config.v1', HIST_KEY = 'payrollcheck.history.v1';
  // localStorage can be blocked (private windows, some file:// or preview viewers): fall back to memory
  var store = (function () {
    try { var ls = window.localStorage; ls.setItem('payrollcheck.t', '1'); ls.removeItem('payrollcheck.t'); return ls; }
    catch (e) { var m = {}; return { getItem: function (k) { return k in m ? m[k] : null; }, setItem: function (k, v) { m[k] = String(v); }, removeItem: function (k) { delete m[k]; }, key: function (i) { return Object.keys(m)[i] || null; }, get length() { return Object.keys(m).length; } }; }
  })();
  function loadCfg() { try { return Object.assign({}, PC.DEFAULT_CONFIG, JSON.parse(store.getItem(CFG_KEY) || '{}')); } catch (e) { return Object.assign({}, PC.DEFAULT_CONFIG); } }
  function saveCfg(c) { store.setItem(CFG_KEY, JSON.stringify(c)); }
  function loadHist() { try { return JSON.parse(store.getItem(HIST_KEY) || '[]'); } catch (e) { return []; } }
  function saveHist(h) { store.setItem(HIST_KEY, JSON.stringify(h)); updateHistCount(); }
  function updateHistCount() { $('#histCount').textContent = loadHist().length; }

  // Two pages share this app: the site-by-site checker (#check, the default) and the payroll report (#report).
  // Each page keeps its own files.
  var state = { files: [], forms: [], activeBy: {}, page: pageFromHash(), cfg: loadCfg(), sessionPassword: null };
  function pageFromHash() { return /^#report/i.test(location.hash) ? 'report' : /^#sick/i.test(location.hash) ? 'sick' : /^#combine/i.test(location.hash) ? 'combine' : /^#next/i.test(location.hash) ? 'next' : 'check'; }
  function pageFiles() { return state.files.filter(function (f) { return f.page === state.page; }); }
  Object.defineProperty(state, 'active', { get: function () { return state.activeBy[state.page] || null; }, set: function (v) { state.activeBy[state.page] = v; } });
  function applyPage() {
    var rep = state.page === 'report', sick = state.page === 'sick', comb = state.page === 'combine', nxt = state.page === 'next';
    document.body.classList.toggle('page-sick', sick);
    document.body.classList.toggle('page-next', nxt);
    document.body.classList.toggle('page-combine', comb);
    document.body.classList.toggle('page-report', rep);
    $$('[data-page]').forEach(function (a) { var on = a.dataset.page === state.page; a.classList.toggle('on', on); if (on) a.setAttribute('aria-current', 'page'); else a.removeAttribute('aria-current'); });
    $('#dropTitle').textContent = rep ? 'Drop the summary sheet here' : "Drop this month's payroll workbook and holiday forms here";
    $('.brand-sub').textContent = rep ? 'Payroll report: expected pay per person to compare with the payroll software' : 'Pre-payroll checks for the Client & Summary tabs';
    $('#checkIntro').hidden = rep || comb || nxt; $('#reportIntro').hidden = !rep; $('#combineIntro').hidden = !comb; $('#nextIntro').hidden = !nxt;
    $('.samples').hidden = comb || nxt;
    $('#dropHint').textContent = comb || nxt ? '.xlsx workbooks \u00b7 drop all of them at once' : '.xlsx workbooks, plus holiday forms as PDF or Word \u00b7 several at once is fine';
    if (comb) { $('#dropTitle').textContent = 'Drop all the site payroll workbooks here'; $('.brand-sub').textContent = 'One sheet made from the Client tab of every site workbook'; }
    if (nxt) { $('#dropTitle').textContent = "Drop this period's site workbooks here"; $('.brand-sub').textContent = "Makes next period's workbooks: new dates, no holiday hours, memos or comments"; }
    document.title = rep ? 'Payroll report \u00b7 Payroll Check' : sick ? 'Sickness to send \u00b7 Payroll Check' : comb ? 'Combine sheets \u00b7 Payroll Check' : nxt ? 'Next period \u00b7 Payroll Check' : 'Payroll Check';
    if (sick) $('.brand-sub').textContent = 'Sickness to send to payroll, from every workbook checked this period';
    render();
  }
  window.addEventListener('hashchange', function () { state.page = pageFromHash(); applyPage(); });
  var seq = 0;

  // ---------- intro ----------
  $('#checkIntro').innerHTML = PC.CATEGORIES.map(function (c) {
    return '<div class="intro-card"><b>' + esc(c.label) + '</b><span>' + esc(c.desc) + '</span></div>';
  }).join('');

  // ---------- file intake ----------
  var drop = $('#drop'), input = $('#fileInput');
  drop.addEventListener('click', function (e) { if (e.target.closest('button') && e.target.id !== 'btnBrowse') return; input.click(); });
  drop.addEventListener('keydown', function (e) { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); input.click(); } });
  input.addEventListener('change', function () { handleFiles(input.files); input.value = ''; });
  var dragDepth = 0;
  window.addEventListener('dragenter', function (e) { if (!hasFiles(e)) return; e.preventDefault(); dragDepth++; $('#dragOverlay').hidden = false; drop.classList.add('hot'); });
  window.addEventListener('dragover', function (e) { if (hasFiles(e)) e.preventDefault(); });
  window.addEventListener('dragleave', function () { dragDepth = Math.max(0, dragDepth - 1); if (!dragDepth) { $('#dragOverlay').hidden = true; drop.classList.remove('hot'); } });
  window.addEventListener('drop', function (e) {
    if (!hasFiles(e)) return;
    e.preventDefault(); dragDepth = 0; $('#dragOverlay').hidden = true; drop.classList.remove('hot');
    handleFiles(e.dataTransfer.files);
  });
  function hasFiles(e) { return e.dataTransfer && Array.prototype.indexOf.call(e.dataTransfer.types || [], 'Files') >= 0; }
  // the one-file copy cannot download itself
  if (window.PC_SAMPLES && $('#offlineLink')) $('#offlineLink').hidden = true;
  $$('[data-sample]').forEach(function (b) {
    b.addEventListener('click', function () {
      var url = b.getAttribute('data-sample'), name = url.split('/').pop();
      // the single-file version carries the demos inside it (fetch does not work from a file on disk)
      if (window.PC_SAMPLES && window.PC_SAMPLES[name]) { var bin = atob(window.PC_SAMPLES[name]), u8 = new Uint8Array(bin.length); for (var i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i); addBuffer(name, u8.buffer); return; }
      fetch(url).then(function (r) { if (!r.ok) throw new Error(r.status); return r.arrayBuffer(); })
        .then(function (buf) { addBuffer(url.split('/').pop(), buf); })
        .catch(function () { toast('Could not load the demo file. Drag it in from the samples folder instead.'); });
    });
  });

  function readFile(f) {
    if (f.arrayBuffer) return f.arrayBuffer();
    return new Promise(function (res, rej) { var fr = new FileReader(); fr.onload = function () { res(fr.result); }; fr.onerror = rej; fr.readAsArrayBuffer(f); });
  }
  function handleFiles(list) {
    var forms = [];
    Array.prototype.forEach.call(list || [], function (f) {
      if ((state.page === 'combine' || state.page === 'next') && !/\.(xlsx|xlsm)$/i.test(f.name)) { toast(f.name + ' is not an Excel workbook (.xlsx)'); return; }
      if (FORM_RE.test(f.name) && !/\.(xlsx|xlsm|xls|xlsb)$/i.test(f.name)) { forms.push(f); return; }
      if (!/\.(xlsx|xlsm|xls|xlsb)$/i.test(f.name)) { toast(f.name + ' is not an Excel workbook or a holiday form'); return; }
      var order = ++dropSeq; // keep the order the files were dropped in, whichever is read first
      readFile(f).then(function (buf) { addBuffer(f.name, buf, f.lastModified, order); }, function () { toast('Could not read ' + f.name); });
    });
    if (forms.length) addForms(forms);
  }

  var pwQueue = Promise.resolve();
  var dropSeq = 0;
  function addBuffer(name, buf, modified, order) {
    var entry = { id: 'f' + (++seq), order: order || ++dropSeq, page: state.page, name: name, modified: modified, status: 'loading', ui: { tab: state.page === 'check' && state.forms.length ? 'holiday' : 'issues', sev: 'all', cat: 'all', q: '', sheet: null } };
    state.files.push(entry);
    state.active = entry.id;
    render();
    var bytes = new Uint8Array(buf);
    if (entry.page === 'next') entry.raw = bytes; // the original, to put the same password back on
    sha256(bytes).then(function (h) { entry.sha256 = h; });
    var open;
    if (DEC.isEncrypted(XLSX.CFB, bytes)) {
      entry.encrypted = true;
      // ask for passwords one file at a time
      open = pwQueue = pwQueue.then(function () { return unlock(entry, bytes); });
    } else open = Promise.resolve(bytes);
    open.then(function (plain) {
      if (!plain) { removeFile(entry.id); return; }
      // the next period page edits the workbook's own files, so it keeps the bytes and reads nothing else here
      if (entry.page === 'next') { entry.plain = plain; entry.status = 'done'; render(); return; }
      // the combine page keeps number formats so the combined sheet shows figures the same way
      entry.wb = XLSX.read(plain, { type: 'array', cellFormula: true, cellDates: true, cellNF: entry.page === 'combine', cellStyles: false });
      runEntry(entry);
    }).catch(function (err) {
      entry.status = 'error';
      entry.error = /password-protected/i.test(err.message) ? 'This workbook is password-protected with an older Excel format. Open it in Excel, save it as .xlsx, and drop it in again.' : err.message;
      render();
    });
  }

  function runEntry(entry) {
    try {
      entry.result = PC.runChecks(XLSX, entry.wb, state.cfg, { fileName: entry.name, modified: entry.modified });
      entry.status = 'done'; entry._book = null;
      if (entry.page !== 'combine') recordSick(entry);
      if (entry.page === 'check') autoTickAll();
      if (!entry.ui.sheet) entry.ui.sheet = entry.result.clientName;
    } catch (e) {
      console.error(e);
      entry.status = 'error'; entry.error = 'The checker could not read this workbook: ' + e.message;
    }
    render();
  }

  async function unlock(entry, bytes) {
    if (state.sessionPassword) {
      try { var o = await DEC.decrypt(XLSX.CFB, bytes, state.sessionPassword); entry.password = state.sessionPassword; return o; } catch (e) { if (e.code !== 'BAD_PASSWORD') throw e; }
    }
    var dlg = $('#dlgPassword'), inp = $('#pwInput'), err = $('#pwErr');
    $('#pwFile').textContent = entry.name;
    err.hidden = true; inp.value = '';
    dlg.showModal(); inp.focus();
    return new Promise(function (resolve, reject) {
      function cleanup() { $('#pwForm').removeEventListener('submit', onSubmit); $('#pwCancel').removeEventListener('click', onCancel); dlg.removeEventListener('cancel', onCancel); }
      function onCancel(e) { if (e) e.preventDefault(); cleanup(); dlg.close(); resolve(null); }
      async function onSubmit(e) {
        e.preventDefault();
        var pw = inp.value;
        $('#pwOk').disabled = true; $('#pwOk').textContent = 'Opening…';
        try {
          var out = await DEC.decrypt(XLSX.CFB, bytes, pw);
          entry.password = pw; // kept in memory only, so the next period's copy gets the same password
          if ($('#pwRemember').checked) state.sessionPassword = pw;
          cleanup(); dlg.close(); resolve(out);
        } catch (ex) {
          if (ex.code === 'BAD_PASSWORD') { err.textContent = 'That password is not right. Try again.'; err.hidden = false; inp.select(); }
          else { cleanup(); dlg.close(); reject(ex); }
        } finally { $('#pwOk').disabled = false; $('#pwOk').textContent = 'Open'; }
      }
      $('#pwForm').addEventListener('submit', onSubmit);
      $('#pwCancel').addEventListener('click', onCancel);
      dlg.addEventListener('cancel', onCancel);
    });
  }

  function sha256(bytes) {
    if (!(window.crypto && crypto.subtle)) return Promise.resolve('');
    return crypto.subtle.digest('SHA-256', bytes).then(function (d) {
      return Array.prototype.map.call(new Uint8Array(d), function (b) { return b.toString(16).padStart(2, '0'); }).join('');
    }).catch(function () { return ''; });
  }

  function removeFile(id) {
    state.files = state.files.filter(function (f) { return f.id !== id; });
    var left = pageFiles();
    if (state.active === id) state.active = left.length ? left[left.length - 1].id : null;
    render();
  }

  // ---------- render ----------
  function render() {
    if (state.page === 'sick') { renderSick($('#results')); return; }
    drop.hidden = false;
    if (state.page === 'combine') { renderCombine($('#results')); return; }
    if (state.page === 'next') { renderNext($('#results')); return; }
    var files = pageFiles(), any = files.length > 0;
    $('#empty').hidden = any;
    drop.classList.toggle('compact', any);
    var tabs = $('#fileTabs');
    tabs.hidden = !any;
    tabs.innerHTML = files.map(function (f) {
      var cls = f.status === 'loading' ? 'busy' : f.status === 'error' ? 'fail' : (f.result && f.result.pass ? 'pass' : 'fail');
      return '<div class="filetab' + (f.id === state.active ? ' on' : '') + '" data-id="' + f.id + '" role="tab" tabindex="0"><span class="dot ' + cls + '"></span><span class="nm" title="' + esc(f.name) + '">' + esc(f.name) + '</span><button class="x" data-close="' + f.id + '" aria-label="Close ' + esc(f.name) + '">&times;</button></div>';
    }).join('');
    $$('.filetab', tabs).forEach(function (t) {
      t.addEventListener('click', function (e) {
        if (e.target.dataset.close) { removeFile(e.target.dataset.close); return; }
        state.active = t.dataset.id; render();
      });
      t.addEventListener('keydown', function (e) { if (e.key === 'Enter') { state.active = t.dataset.id; render(); } });
    });
    var f = files.filter(function (x) { return x.id === state.active; })[0];
    var out = $('#results');
    if (!f) { out.innerHTML = ''; return; }
    if (f.status === 'loading') { out.innerHTML = '<div class="card loading"><div class="spinner"></div>' + (f.encrypted ? 'Waiting for the password…' : 'Checking ' + esc(f.name) + '…') + '</div>'; return; }
    if (f.status === 'error') { out.innerHTML = '<div class="hero fail"><div class="light"><i class="r"></i><i class="a"></i><i class="g"></i></div><div><div class="verdict">COULD NOT CHECK</div><div class="hero-sub">' + esc(f.error) + '</div></div><div></div></div>'; return; }
    if (f.page === 'report') renderReport(f, out); else renderResult(f, out);
  }

  // The payroll report page: a short status line about the sheet, then the report itself.
  function renderReport(f, out) {
    applyForms(f);
    var R = f.result;
    if (!R.employees.length) {
      var tabsFound = (f.wb && f.wb.SheetNames || []).join(', ');
      var why = R.issues.filter(function (i) { return i.sev === 'error'; }).slice(0, 3).map(function (i) { return '<li>' + esc(i.msg) + '</li>'; }).join('');
      out.innerHTML = '<div class="card report-status bad" style="display:block"><b>No one to pay was found in this file.</b>' +
        '<p style="margin:8px 0">This page reads each person\'s row (employee number, name, weekly hours and pay) from the <b>' + esc(state.cfg.clientSheet || 'Client') + '</b> tab. ' +
        'Tabs in this file: <b>' + esc(tabsFound || 'none') + '</b>.</p>' + (why ? '<ul style="margin:0 0 8px">' + why + '</ul>' : '') +
        '<p style="margin:0">If the people are on a tab with a different name, set it in <b>Settings › Client tab name</b>. If your summary sheet is laid out differently, send an example so the report can be taught to read it.</p></div>';
      return;
    }
    out.innerHTML = '<div class="card report-status ' + (R.pass ? 'ok' : 'bad') + '"><span class="dot ' + (R.pass ? 'pass' : 'fail') + '"></span><div>' +
      (R.pass ? '<b>The sheet passes every check.</b>' : '<b>' + R.errorCount + ' error' + (R.errorCount > 1 ? 's' : '') + ' on this sheet</b>: those people are shaded red below. Drop the same file on the <a href="#check">Site checker</a> to see and fix them.') +
      '</div></div><div class="card"><div class="panel" data-p="payroll"></div></div>';
    panelPayroll(f, $('.panel', out), out);
  }

  function renderResult(f, out) {
    applyForms(f);
    var R = f.result, T = R.totals;
    var hasRev = R.reviewCount > 0;
    var rangeTxt = R.dateRange ? fmtDate(R.dateRange.from) + ' – ' + fmtDate(R.dateRange.to) : '';
    var signed = f.signed;
    out.innerHTML =
      '<div class="hero ' + (R.pass ? 'pass' : 'fail') + (hasRev ? ' has-review' : '') + '">' +
        '<div class="light" aria-hidden="true"><i class="r"></i><i class="a"></i><i class="g"></i></div>' +
        '<div><div class="verdict">' + (R.pass ? 'ALL PASS' : 'ISSUES FOUND') + '</div>' +
        '<div class="hero-sub">' + (R.pass
          ? 'Every formula, total and input check passed' + (hasRev ? ', with <b>' + R.reviewCount + ' item' + (R.reviewCount > 1 ? 's' : '') + '</b> to review before payroll.' : '. Ready to sign off.')
          : '<b>' + R.errorCount + ' error' + (R.errorCount > 1 ? 's' : '') + '</b> must be fixed before payroll' + (hasRev ? ', plus ' + R.reviewCount + ' item' + (R.reviewCount > 1 ? 's' : '') + ' to review.' : '.')) + '</div>' +
        '<div class="hero-meta"><span>' + esc(f.name) + '</span>' + (rangeTxt ? '<span>' + rangeTxt + '</span>' : '') +
          '<span>Tabs: ' + esc(R.clientName || '—') + ' + ' + esc(R.summaryName || 'no Summary') + '</span>' +
          (R.sites.length > 1 ? '<span>' + R.sites.length + ' sites</span>' : '') +
          (signed ? '<span class="sev ok">Signed off ' + fmtDateTime(signed.signedAt) + '</span>' : '') + '</div></div>' +
        '<div class="hero-actions">' +
          '<button class="btn primary" data-act="signoff" type="button">' + (signed ? 'View sign-off' : 'Sign off period') + '</button>' +
          '<button class="btn" data-act="report" type="button">Download report</button>' +
          '<button class="btn ghost" data-act="print" type="button">Print</button>' +
        '</div>' +
      '</div>' +
      '<div class="kpis">' +
        kpi('Employees', T.headcount) + kpi('Total hours', hrs(T.hours)) + kpi('Holiday hours', hrs(T.holHours)) +
        kpi('Gross pay', money(T.gross)) + kpi('Errors', R.errorCount, R.errorCount ? 'bad' : 'good') + kpi('To review', R.reviewCount, R.reviewCount ? 'warn' : '') +
      '</div>' +
      '<div class="checks">' + PC.CATEGORIES.map(function (c) {
        var b = R.byCategory[c.id] || { errors: 0, reviews: 0 };
        var cls = b.errors ? 'bad' : (b.reviews ? 'rev' : 'ok');
        var badge = b.errors ? b.errors : (b.reviews ? b.reviews : '✓');
        var sub = b.errors ? b.errors + ' error' + (b.errors > 1 ? 's' : '') : (b.reviews ? b.reviews + ' to review' : 'Passed');
        return '<button type="button" class="chk ' + cls + (f.ui.cat === c.id ? ' on' : '') + '" data-cat="' + c.id + '" title="' + esc(c.desc) + '"><span class="badge">' + badge + '</span><span><b>' + esc(c.label) + '</b><span>' + sub + '</span></span></button>';
      }).join('') + '</div>' +
      '<div class="card">' +
        '<div class="tabs" role="tablist">' +
          tabBtn('issues', 'Issues', R.issues.length, R.errorCount ? 'red' : '') + tabBtn('holiday', 'Holiday dates', R.holidays.length) + tabBtn('sheet', 'Sheet view') + tabBtn('sites', 'Totals by site') + tabBtn('layout', 'Detected layout') + tabBtn('signoff', 'Sign-off') +
        '</div>' +
        '<div class="panel" data-p="issues"></div><div class="panel" data-p="holiday"></div><div class="panel" data-p="sheet"></div><div class="panel" data-p="sites"></div><div class="panel" data-p="layout"></div><div class="panel" data-p="signoff"></div>' +
      '</div>';

    $$('.tab', out).forEach(function (t) { t.addEventListener('click', function () { f.ui.tab = t.dataset.t; showTab(f, out); }); });
    $$('.chk', out).forEach(function (b) {
      b.addEventListener('click', function () { f.ui.cat = f.ui.cat === b.dataset.cat ? 'all' : b.dataset.cat; f.ui.tab = 'issues'; renderResult(f, out); });
    });
    $('[data-act="signoff"]', out).addEventListener('click', function () { f.ui.tab = 'signoff'; showTab(f, out); $('.card', out).scrollIntoView({ behavior: 'smooth' }); });
    $('[data-act="report"]', out).addEventListener('click', function () { downloadReport(f); });
    $('[data-act="print"]', out).addEventListener('click', function () { window.print(); });
    showTab(f, out);

    function kpi(k, v, cls) { return '<div class="kpi ' + (cls || '') + '"><div class="k">' + k + '</div><div class="v">' + v + '</div></div>'; }
    function tabBtn(id, label, n, cls) { return '<button class="tab" type="button" role="tab" data-t="' + id + '">' + label + (n != null ? ' <span class="pill ' + (cls || '') + '">' + n + '</span>' : '') + '</button>'; }
  }

  function showTab(f, out) {
    $$('.tab', out).forEach(function (t) { t.classList.toggle('on', t.dataset.t === f.ui.tab); t.setAttribute('aria-selected', t.dataset.t === f.ui.tab); });
    $$('.panel', out).forEach(function (p) { p.hidden = p.dataset.p !== f.ui.tab; });
    var p = $('.panel[data-p="' + f.ui.tab + '"]', out);
    ({ issues: panelIssues, holiday: panelHoliday, payroll: panelPayroll, sheet: panelSheet, sites: panelSites, layout: panelLayout, signoff: panelSignoff })[f.ui.tab](f, p, out);
    // the holiday forms uploader lives at the top of the Holiday dates tab
    if (f.ui.tab === 'holiday') { var slot = document.createElement('div'); p.insertBefore(slot, p.firstChild); renderFormsCard(f, slot); }
  }

  // ---------- issues ----------
  function panelIssues(f, p, out) {
    var R = f.result;
    var cats = {}; PC.CATEGORIES.forEach(function (c) { cats[c.id] = c.label; });
    p.innerHTML =
      '<div class="filters">' +
        ['all', 'error', 'review'].map(function (s) { return '<button type="button" class="chip' + (f.ui.sev === s ? ' on' : '') + '" data-sev="' + s + '">' + { all: 'All', error: 'Errors', review: 'To review' }[s] + '</button>'; }).join('') +
        (f.ui.cat !== 'all' ? '<button type="button" class="chip on" data-clearcat="1">' + esc(cats[f.ui.cat]) + ' &times;</button>' : '') +
        '<input class="search" type="search" placeholder="Search name, cell or problem…" value="' + esc(f.ui.q) + '">' +
      '</div><div class="list"></div>' +
      (R.notes.length ? '<ul class="notes">' + R.notes.map(function (n) { return '<li>' + esc(n) + '</li>'; }).join('') + '</ul>' : '');
    $$('.chip[data-sev]', p).forEach(function (c) { c.addEventListener('click', function () { f.ui.sev = c.dataset.sev; panelIssues(f, p, out); }); });
    var cc = $('[data-clearcat]', p); if (cc) cc.addEventListener('click', function () { f.ui.cat = 'all'; renderResult(f, out); });
    var search = $('.search', p);
    search.addEventListener('input', function () { f.ui.q = search.value; drawList(); });
    drawList();
    function drawList() {
      var q = f.ui.q.toLowerCase().trim();
      var list = R.issues.filter(function (i) {
        if (f.ui.sev !== 'all' && i.sev !== f.ui.sev) return false;
        if (f.ui.cat !== 'all' && i.cat !== f.ui.cat) return false;
        if (q && (i.who + ' ' + i.cell + ' ' + i.msg + ' ' + i.detail + ' ' + i.sheet).toLowerCase().indexOf(q) < 0) return false;
        return true;
      });
      var box = $('.list', p);
      if (!R.issues.length) { box.innerHTML = '<div class="none"><b>Nothing to fix</b>Every check passed for this workbook.</div>'; return; }
      if (!list.length) { box.innerHTML = '<div class="none">No issues match this filter.</div>'; return; }
      // separate lists: errors, sickness/absence/leave, other reviews, and formatting tidy-up (folded)
      var GROUPS = [
        { id: 'fix', title: 'Must fix before payroll' },
        { id: 'hr', title: 'Sickness, absence and leave' },
        { id: 'review', title: 'Other things to review' },
        { id: 'tidy', title: 'Tidy-up (formatting)', fold: true }
      ];
      var groupOf = function (i) {
        if (i.sev === 'error') return 'fix';
        if (i.cat === 'hr' && !/\brate\b/i.test(i.msg)) return 'hr';
        if (i.cat === 'input') return 'tidy';
        return 'review';
      };
      f.ui.open = f.ui.open || {};
      box.innerHTML = '<div class="table-wrap"><table class="tbl issues-grouped"><thead><tr><th></th><th>Check</th><th>Cell</th><th>Employee / row</th><th>Problem and fix</th></tr></thead>' +
        GROUPS.map(function (g) {
          var items = list.filter(function (i) { return groupOf(i) === g.id; });
          if (!items.length) return '';
          var open = !g.fold || f.ui.open[g.id] || !!q;
          return '<tbody><tr class="grp grp-' + g.id + '"><th colspan="5">' +
            (g.fold ? '<button type="button" class="grp-tog" data-grp="' + g.id + '" aria-expanded="' + open + '">' + (open ? '▾ ' : '▸ ') + esc(g.title) + ' <span class="grp-n">' + items.length + '</span></button>'
              : esc(g.title) + ' <span class="grp-n">' + items.length + '</span>') + '</th></tr>' +
            (open ? items.map(row).join('') : '') + '</tbody>';
        }).join('') + '</table></div>';
      $$('.grp-tog', box).forEach(function (b) { b.addEventListener('click', function () { f.ui.open[b.dataset.grp] = !f.ui.open[b.dataset.grp]; drawList(); }); });
      function row(i) {
          return '<tr class="' + (i.r != null ? 'click' : '') + '" data-n="' + R.issues.indexOf(i) + '"><td><span class="sev ' + i.sev + '">' + (i.sev === 'error' ? 'Error' : 'Review') + '</span></td>' +
            '<td>' + esc(cats[i.cat] || i.cat) + '</td>' +
            '<td>' + (i.cell ? '<span class="cellref">' + esc((i.sheet ? i.sheet + '!' : '') + i.cell) + '</span>' : '') + '</td>' +
            '<td>' + esc(i.who) + '</td>' +
            '<td><div>' + esc(i.msg) + '</div>' + (i.detail ? '<div class="fix">' + esc(i.detail) + '</div>' : '') + '</td></tr>';
      }
      $$('tr.click', box).forEach(function (tr) {
        tr.addEventListener('click', function () {
          var i = R.issues[+tr.dataset.n];
          f.ui.tab = 'sheet'; f.ui.sheet = i.sheet || R.clientName; f.ui.focus = { r: i.r, c: i.c };
          showTab(f, out);
        });
      });
    }
  }

  // ---------- payroll report: what each person should be paid, laid out like the payroll software's report ----------
  function payName(e) {
    var first = e.first, sur = e.surname;
    if (!first && !sur) { var w = String(e.name || '').trim().split(/\s+/); sur = w.length > 1 ? w.pop() : w[0] || ''; first = w.join(' '); }
    var ini = String(first || '').split(/[\s-]+/).filter(Boolean).map(function (x) { return x.charAt(0).toUpperCase(); }).join('');
    return (ini ? ini + ' ' : '') + sur;
  }
  function payrollRows(f, files) {
    var by = {}, list = [];
    files.forEach(function (ff) { var R = ff.result; R.employees.forEach(function (e) {
      var k = e.empNo ? 'n' + e.empNo : 'r' + e.r;
      var x = by[k];
      if (!x) { x = by[k] = { empNo: e.empNo, name: payName(e), full: e.name, sort: (e.surname || e.name || '').toLowerCase(), r: e.r, fileIdx: files.indexOf(ff), rows: [], sites: [], files: [], hours: 0, pay: 0, holHours: 0, holPay: 0, memo: 0, red: 0, gross: 0, sDays: 0, mlDays: 0, plDays: 0, aDays: 0, leaver: false, errors: 0 }; list.push(x); }
      x.rows.push(ff.id + ':' + (e.r + 1)); (x.emps = x.emps || []).push(e); x.range = x.range || R.dateRange; if (x.sites.indexOf(e.site) < 0) x.sites.push(e.site); if (x.files.indexOf(ff.name) < 0) x.files.push(ff.name);
      ['hours', 'pay', 'holHours', 'holPay', 'memo', 'red', 'gross', 'mlDays', 'plDays', 'aDays'].forEach(function (k2) { x[k2] += e[k2] || 0; });
      if (e.leaver) x.leaver = true;
      // a sick day on two rows (two jobs, or the same workbook dropped twice) is still one sick day
      x.sickSeen = x.sickSeen || {};
      var undated = (e.sDays || 0) - (e.sDates || []).length;
      (e.sDates || []).forEach(function (d) { x.sickSeen[d.date ? new Date(d.date).toISOString().slice(0, 10) : d.cell] = 1; });
      x.sDaysUndated = Math.max(x.sDaysUndated || 0, undated);
      x.sDays = Object.keys(x.sickSeen).length + x.sDaysUndated;
    });
    R.issues.forEach(function (i) {
      if (i.sev !== 'error' || i.sheet !== R.clientName || i.r == null) return;
      list.forEach(function (x) { if (x.rows.indexOf(ff.id + ':' + (i.r + 1)) >= 0) x.errors++; });
    }); });
    var sortBy = f.ui.prSort || 'emp';
    var numOf = function (x) { var n = parseFloat(String(x.empNo).replace(/[^\d.]/g, '')); return isNaN(n) ? Infinity : n; };
    list.sort(function (a, b) {
      if (sortBy === 'name') return a.sort < b.sort ? -1 : a.sort > b.sort ? 1 : 0;
      if (sortBy === 'sheet') return a.fileIdx - b.fileIdx || a.r - b.r;
      return numOf(a) - numOf(b) || a.r - b.r;
    });
    return list;
  }
  function n2(v) { return (Math.round((v || 0) * 100) / 100).toFixed(2); }
  // The payroll software's report columns, in its order. The timesheet gives the pay; payroll works out the rest.
  var SW_COLS = [
    { k: 'ref', h: 'E&#39;ee<br>Ref' }, { k: 'name', h: 'Employee<br>Name' }, { k: 'total', h: 'Total<br>Gross', num: 1 }, { k: 'taxable', h: 'Taxable<br>Gross', num: 1 },
    { k: 'pre', h: 'Pre-Tax<br>Payment', num: 1 }, { k: 'preDed', h: 'Pre-Tax<br>Ded&#39;n', num: 1 }, { k: 'loan', h: 'Student/<br>Postgrad<br>Loan', num: 1 },
    { k: 'paye', h: 'PAYE', num: 1 }, { k: 'nic', h: 'Employee<br>NIC', num: 1 }, { k: 'pension', h: 'Employee<br>Pension*', num: 1 }, { k: 'ssp', h: 'SSP', num: 1 },
    { k: 'parental', h: 'Parental<br>Payments', num: 1 }, { k: 'postPay', h: 'Post-Tax<br>Payment', num: 1 }, { k: 'postDed', h: 'Post-Tax<br>Ded&#39;n', num: 1 },
    { k: 'bf', h: 'B/F', num: 1 }, { k: 'cf', h: 'C/F', num: 1 }, { k: 'net', h: 'Net<br>Pay', num: 1 }
  ];
  // SSP worked out with the GOV.UK rules (see checker.js ssp); cached on the row
  function rowMm() { return parseFloat(state.cfg.reportRowMm) || 3.9; }
  // always left off the payroll report (paid separately); listed under it instead
  var ALWAYS_SKIP = ['100678'];
  function sspOf(x) {
    if (x.ssp === undefined) x.ssp = x.sDays && x.emps ? PC.sspForRows(x.emps, state.cfg, x.range) : null;
    return x.ssp;
  }
  function sspTip(S) {
    if (!S) return '';
    return 'SSP: ' + S.days + ' qualifying day' + (S.days === 1 ? '' : 's') + ' x ' + S.daily + ' (' + S.weekly.toFixed(2) + ' a week / ' + S.qualDays + ' working days)' +
      (S.capped ? '. 80% of average weekly earnings (' + S.awe.toFixed(2) + ', ' + S.aweFrom + ')' : '') +
      S.piws.map(function (sp) { return '\n' + sp.first + ' to ' + sp.last + ': ' + sp.cal + ' calendar days, ' + sp.days + ' sick, ' + (sp.paid ? sp.paid + ' paid' : 'under 4 days in a row, no SSP'); }).join('') +
      (S.notes.length ? '\n' + S.notes.join('\n') : '');
  }
  function swRow(x, plain) {
    var S = sspOf(x), sspAmt = S ? S.amount : 0;
    var g = n2(x.gross + sspAmt), parental = x.mlDays || x.plDays;
    var par = [x.mlDays ? x.mlDays + ' ML' : '', x.plDays ? x.plDays + ' PL' : ''].filter(Boolean).join(', ');
    var plus = parental ? (plain ? ' + parental' : ' <span class="pr-plus">+ parental</span>') : '';
    var flag = S && (S.notes.length || S.capped) ? '*' : '';
    return {
      ref: plain ? x.empNo : esc(x.empNo), name: plain ? x.name : esc(x.name),
      total: plain && !plus ? +g : g + plus, taxable: plain && !plus ? +g : g + plus,
      pre: plain ? +n2(x.gross) : n2(x.gross),
      ssp: S ? (plain ? +n2(S.amount) : '<span title="' + esc(sspTip(S)) + '">' + n2(S.amount) + '<span class="no-print">' + flag + '</span></span>') : null,
      parental: par ? (plain ? par + ' days' : '<span class="pr-days">' + par + ' days</span>') : null
    };
  }
  function panelPayroll(f, p, out) {
    var pk = function (x) { var d = x.result.dateRange; return d ? new Date(d.from).toISOString().slice(0, 10) + '_' + new Date(d.to).toISOString().slice(0, 10) : ''; };
    var mine = state.files.filter(function (x) { return x.page === f.page; });
    var done = mine.filter(function (x) { return x.status === 'done' && x.result && pk(x) === pk(f); });
    var otherPeriods = mine.filter(function (x) { return x.status === 'done' && x.result && pk(x) !== pk(f); }).length;
    var all = done.length > 1 && f.ui.prAll !== false;
    var files = all ? done : [f];
    var R = f.result, all0 = payrollRows(f, files);
    // people paid separately are left off and listed under the report
    var skipSet = {}; String(state.cfg.reportSkip || '').split(/[\s,;]+/).filter(Boolean).concat(ALWAYS_SKIP).forEach(function (n) { skipSet[n] = 1; });
    var list = all0.filter(function (x) { return !skipSet[x.empNo]; }), left = all0.filter(function (x) { return skipSet[x.empNo]; });
    var d0 = R.dateRange, prKey = 'payrollcheck.payroll.' + (d0 ? new Date(d0.from).toISOString().slice(0, 10) + '_' + new Date(d0.to).toISOString().slice(0, 10) : f.name.toLowerCase());
    var fm = { pr: {} }; try { fm.pr = JSON.parse(store.getItem(prKey) || '{}') || {}; } catch (e) { fm.pr = {}; }
    var savePr = function () { try { store.setItem(prKey, JSON.stringify(fm.pr)); } catch (e) { /* storage blocked */ } };
    var errTotal = files.reduce(function (a, x) { return a + x.result.errorCount; }, 0);
    var tot = list.reduce(function (a, x) { ['hours', 'pay', 'holHours', 'holPay', 'memo', 'red', 'gross'].forEach(function (k) { a[k] = (a[k] || 0) + x[k]; }); var S = sspOf(x); a.ssp = (a.ssp || 0) + (S ? S.amount : 0); return a; }, {});
    var ticked = list.filter(function (x) { return fm.pr[x.empNo || x.full]; }).length;
    var range = R.dateRange ? fmtDate(R.dateRange.from) + ' – ' + fmtDate(R.dateRange.to) : '';
    var sites = []; files.forEach(function (x) { x.result.sites.forEach(function (s2) { if (sites.indexOf(s2.site) < 0) sites.push(s2.site); }); }); sites = sites.join(', ');
    var fileTxt = all ? files.length + ' workbooks' : f.name;
    p.innerHTML =
      '<div class="pr-tools no-print"><p class="muted" style="margin:0 0 12px">What each person should be paid this period from the timesheet, one line per person (all their sites added together), named and ordered like the payroll report. ' +
        '<b>Pay due</b> should match the report\'s <b>Pre-Tax Payment</b>. SSP, maternity and paternity pay are worked out by payroll, so people with SSP, ML or PL days should have a figure in the report\'s SSP or Parental Payments column instead.</p>' +
        (otherPeriods ? '<p class="muted small" style="margin:0 0 10px">' + otherPeriods + ' other workbook(s) loaded are for a different period, so they are not added in.</p>' : '') + (done.length > 1 ? '<div class="filters"><button type="button" class="chip' + (all ? ' on' : '') + '" data-pall="1">All ' + done.length + ' workbooks combined</button><button type="button" class="chip' + (!all ? ' on' : '') + '" data-pall="0">This workbook only</button></div>' : '') +
        '<div class="filters"><span class="sev ' + (ticked === list.length && list.length ? 'ok' : 'review') + '">' + ticked + ' of ' + list.length + ' ticked</span>' +
        '<label class="muted small">Order <select class="search" style="width:auto" data-act="prsort">' + [['emp', 'Employee number'], ['name', 'Surname'], ['sheet', 'Sheet order']].map(function (o) { return '<option value="' + o[0] + '"' + ((f.ui.prSort || 'emp') === o[0] ? ' selected' : '') + '>' + o[1] + '</option>'; }).join('') + '</select></label>' +
        '<span class="pr-space" title="Printed row spacing: set it so the rows line up with the Sage Payment Summary">Row spacing <button class="btn" type="button" data-rowmm="-1" aria-label="Rows closer">&minus;</button><b>' + rowMm().toFixed(1) + ' mm</b><button class="btn" type="button" data-rowmm="1" aria-label="Rows further apart">+</button></span>' +
        '<span class="grow"></span><button class="btn" type="button" data-act="prxlsx">Download (Excel)</button><button class="btn primary" type="button" data-act="prprint">Print payroll report</button></div></div>' +
      '<div class="pr-doc"><div class="pr-head sage-head"><div class="sage-l">' + esc(sites || fileTxt) + '<br>Pay period: ' + esc(range) + '</div><div class="sage-c"><b>Payment Summary (Part 1)</b><br>Expected from timesheet</div><div class="sage-r">Date: ' + esc(new Date().toLocaleDateString('en-GB')) + '<br>' + esc(fileTxt) + '</div></div>' +
        (errTotal ? '<div class="small bad-ink no-print" style="margin:0 0 8px"><b>' + errTotal + ' error(s) still to fix on the sheet</b></div>' : '') +
      '<div class="table-wrap"><table class="tbl pr pr-sw"><thead><tr><th class="no-print">Matches</th>' + SW_COLS.map(function (c) { return '<th class="' + (c.num ? 'num' : '') + (c.k === 'pre' ? ' due' : '') + '">' + c.h + '</th>'; }).join('') + '<th class="print-only">&#10003;</th></tr></thead><tbody>' +
      list.map(function (x) {
        var key = x.empNo || x.full, on = !!fm.pr[key], v = swRow(x);
        var notes = [];
        if (x.files.length > 1) notes.push(x.files.length + ' workbooks');
        if (x.sites.length > 1) notes.push(x.sites.length + ' sites');
        else if (x.rows.length > 1 && x.files.length === 1) notes.push(x.rows.length + ' rows');
        if (x.leaver) notes.push('Leaver');
        if (x.aDays) notes.push(x.aDays + ' A day' + (x.aDays > 1 ? 's' : ''));
        if (x.errors) notes.push(x.errors + ' error' + (x.errors > 1 ? 's' : '') + ' on sheet');
        var tip = x.full + ' — ' + x.sites.join(', ') + '\nBasic ' + n2(x.hours) + ' hrs £' + n2(x.pay) + ' · Holiday ' + n2(x.holHours) + ' hrs £' + n2(x.holPay) + (x.memo ? ' · Memo £' + n2(x.memo) : '') + (x.red ? ' · Redundancy £' + n2(x.red) : '') + (notes.length ? '\n' + notes.join(' · ') : '');
        return '<tr class="' + (x.errors ? 'rowbad' : on ? 'rowok' : '') + '" title="' + esc(tip) + '"><td class="no-print"><input type="checkbox" data-pk="' + esc(key) + '"' + (on ? ' checked' : '') + ' aria-label="Matches the payroll report">' + (x.empNo ? '<button type="button" class="iconbtn pr-skip" data-skip="' + esc(x.empNo) + '" title="Leave off the report (paid separately). Listed under the report instead.">&times;</button>' : '') + '</td>' +
          SW_COLS.map(function (c) { return '<td class="' + (c.num ? 'num' : '') + (c.k === 'pre' ? ' due' : '') + '">' + (v[c.k] == null ? '' : v[c.k]) + '</td>'; }).join('') +
          '<td class="print-only"><span class="tickbox"></span></td></tr>';
      }).join('') +
      '</tbody><tfoot><tr><td class="no-print"></td><td></td><td><b>Total (' + list.length + ')</b></td><td class="num">' + n2(tot.gross + tot.ssp) + '</td><td class="num">' + n2(tot.gross + tot.ssp) + '</td><td class="num due">' + n2(tot.gross) + '</td>' + SW_COLS.slice(5).map(function (c) { return '<td class="num">' + (c.k === 'ssp' && tot.ssp ? n2(tot.ssp) : '') + '</td>'; }).join('') + '<td class="print-only"></td></tr></tfoot></table></div>' +
      (left.length ? '<div class="pr-left"><b>Left off this report (paid separately):</b> ' + left.map(function (x) { return esc(x.empNo + ' ' + x.name) + ' &middot; Pre-Tax &pound;' + n2(x.gross) + (sspOf(x) ? ' + SSP &pound;' + n2(sspOf(x).amount) : '') + ' &middot; ' + esc(x.sites.join(', ')) + (ALWAYS_SKIP.indexOf(String(x.empNo)) < 0 ? ' <button type="button" class="linkbtn no-print" data-unskip="' + esc(x.empNo) + '">put back</button>' : ''); }).join('; ') + '</div>' : '') +
      '<p class="muted small pr-key no-print">Laid out like the Sage 50 Payroll Payment Summary (Part 1) report. From the timesheet: <b>Pre-Tax Payment</b> (basic + holiday + memo + redundancy) and Total / Taxable Gross. <b>SSP</b> follows the GOV.UK rules: the lower of &pound;' + Number(state.cfg.sspWeekly || 123.25).toFixed(2) + ' a week or 80% of average weekly earnings, from the first day of a spell of 4 or more days in a row, divided by the days they normally work (* = estimate; hover for how it was worked out). Parental Payments show the ML / PL days, as payroll works those out. Blank columns (tax, NIC, pension, net pay) come from the payroll software. Errors on the sheet are shaded red; hover a row for the hours and sites.</p></div>';
    $$('input[data-pk]', p).forEach(function (cb) { cb.addEventListener('change', function () { if (cb.checked) fm.pr[cb.dataset.pk] = true; else delete fm.pr[cb.dataset.pk]; savePr(); panelPayroll(f, p, out); }); });
    document.body.style.setProperty('--pr-row', rowMm() + 'mm');
    $$('[data-rowmm]', p).forEach(function (b) { b.addEventListener('click', function () {
      state.cfg.reportRowMm = Math.min(8, Math.max(2.5, Math.round((rowMm() + 0.1 * b.dataset.rowmm) * 10) / 10)); saveCfg(state.cfg); panelPayroll(f, p, out);
    }); });
    var setSkip = function (n, add) {
      var set = String(state.cfg.reportSkip || '').split(/[\s,;]+/).filter(Boolean).filter(function (y) { return y !== n; });
      if (add) set.push(n);
      state.cfg.reportSkip = set.join(', '); saveCfg(state.cfg); panelPayroll(f, p, out);
    };
    $$('[data-skip]', p).forEach(function (b) { b.addEventListener('click', function (e) { e.stopPropagation(); setSkip(b.dataset.skip, true); toast(b.dataset.skip + ' left off the report from now on (change in Settings)'); }); });
    $$('[data-unskip]', p).forEach(function (b) { b.addEventListener('click', function () { setSkip(b.dataset.unskip, false); }); });
    $$('[data-pall]', p).forEach(function (b) { b.addEventListener('click', function () { f.ui.prAll = b.dataset.pall === '1'; panelPayroll(f, p, out); }); });
    $('[data-act="prsort"]', p).addEventListener('change', function (e) { f.ui.prSort = e.target.value; panelPayroll(f, p, out); });
    $('[data-act="prprint"]', p).addEventListener('click', function () {
      var st = document.createElement('style'); st.textContent = '@page { size: A4 landscape; margin: 10mm; }'; document.head.appendChild(st);
      document.body.classList.add('print-payroll');
      var done = function () { document.body.classList.remove('print-payroll'); st.remove(); window.removeEventListener('afterprint', done); };
      window.addEventListener('afterprint', done);
      window.print();
      setTimeout(function () { if (document.body.classList.contains('print-payroll') && !window.matchMedia('print').matches) done(); }, 1000);
    });
    $('[data-act="prxlsx"]', p).addEventListener('click', function () {
      // the payroll software's columns first, then the timesheet detail behind them
      var head = SW_COLS.map(function (c) { return c.h.replace(/<br>/g, ' ').replace(/&#39;/g, "'"); });
      var rows = [head.concat(['', 'Full name', 'Sites', 'Basic Hrs', 'Basic Pay', 'Hol Hrs', 'Hol Pay', 'Memo', 'Redundancy', 'SSP days', 'ML days', 'PL days', 'Leaver', 'Errors on sheet', 'Matches report'])]
        .concat(list.map(function (x) {
          var v = swRow(x, true);
          return SW_COLS.map(function (c) { return v[c.k] == null ? '' : v[c.k]; })
            .concat(['', x.full, x.sites.join(', '), +n2(x.hours), +n2(x.pay), +n2(x.holHours), +n2(x.holPay), +n2(x.memo), +n2(x.red), x.sDays, x.mlDays, x.plDays, x.leaver ? 'Yes' : '', x.errors, fm.pr[x.empNo || x.full] ? 'Yes' : '']);
        }))
        .concat([['', 'Total', +n2(tot.gross), +n2(tot.gross), +n2(tot.gross)]]);
      var wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), 'Payroll report');
      XLSX.writeFile(wb, 'Payroll report check - ' + (all ? 'all workbooks' : f.name.replace(/\.[^.]+$/, '')) + '.xlsx');
    });
  }

  // ---------- holiday dates & forms ----------
  function dateRanges(list) {
    var ds = list.map(function (x) { return x.date; }).filter(Boolean).sort(function (a, b) { return a - b; });
    var out = [], i = 0;
    while (i < ds.length) {
      var j = i; while (j + 1 < ds.length && Math.round((ds[j + 1] - ds[j]) / 86400000) === 1) j++;
      var f = function (d, withMonth) { return d.toLocaleDateString('en-GB', { weekday: 'short', day: 'numeric', month: withMonth ? 'short' : undefined, timeZone: 'UTC' }); };
      out.push(i === j ? f(ds[i], true) : f(ds[i], ds[i].getUTCMonth() !== ds[j].getUTCMonth()) + ' – ' + f(ds[j], true));
      i = j + 1;
    }
    var undated = list.filter(function (x) { return !x.date; }).map(function (x) { return x.cell; });
    if (undated.length) out.push('cells ' + undated.join(', '));
    return out;
  }
  // Ticks are kept per period and sites (not per exact file), so they survive fixing and re-saving the workbook,
  // and per person (not per row), so they survive rows being inserted or moved.
  function formsKey(f) {
    var R = f.result, d = R && R.dateRange;
    var sites = R ? Object.keys((R.sites || []).reduce(function (a, s) { a[s.site] = 1; return a; }, {})).sort().join(',') : '';
    if (d) return 'payrollcheck.forms.' + new Date(d.from).toISOString().slice(0, 10) + '_' + new Date(d.to).toISOString().slice(0, 10) + '|' + sites;
    return 'payrollcheck.forms.' + f.name.toLowerCase().replace(/\.[^.]+$/, '').replace(/\s*\(\d+\)$/, '');
  }
  function hk(h) { return [h.empNo, String(h.name || '').replace(/\s+/g, ' ').trim().toLowerCase(), h.site, h.dates[0] && h.dates[0].date ? new Date(h.dates[0].date).toISOString().slice(0, 10) : ''].join('|'); }
  function loadForms(f) { if (!f.forms) { try { f.forms = JSON.parse(store.getItem(formsKey(f)) || 'null'); } catch (e) { f.forms = null; } f.forms = f.forms || { ticked: {}, extra: [] }; } return f.forms; }
  function saveForms(f) { try { store.setItem(formsKey(f), JSON.stringify(f.forms)); } catch (e) { /* storage full or blocked */ } }
  function formsStatus(f) {
    var H = f.result.holidays, fm = loadForms(f);
    var got = H.filter(function (h) { return fm.ticked[hk(h)]; }).length;
    return { people: H.length, got: got, missing: H.length - got, extra: fm.extra.filter(function (x) { return x.name; }).length };
  }
  // Holiday forms feed the result: a holiday with no form ticked is a yellow review item until "Received" is ticked,
  // and a form that is not on the spreadsheet is an error (the holiday would not be paid).
  function applyForms(f) {
    var R = f.result, fm = loadForms(f);
    R.issues = R.issues.filter(function (i) { return !i.form; });
    var differ = {};
    formEvals(f).forEach(function (ev) { if (ev.status === 'differ') ev.hRows.forEach(function (h) { differ[hk(h)] = 1; }); });
    R.holidays.forEach(function (h) {
      if (fm.ticked[hk(h)] || differ[hk(h)]) return;
      var cell = (h.dates[0] && h.dates[0].cell) || '', pos = cell ? XLSX.utils.decode_cell(cell) : null;
      R.issues.push({ sev: 'review', cat: 'holiday', sheet: R.clientName, cell: cell, r: pos ? pos.r : h.r, c: pos ? pos.c : null, who: h.who, form: true,
        msg: 'Holiday form not ticked as received: ' + dateRanges(h.dates).join(', ') + ' (' + h.dates.length + ' day' + (h.dates.length === 1 ? '' : 's') + ', ' + hrs(h.holHours) + ' hrs)',
        detail: 'Check the holiday form matches these exact dates, then tick Received on the Holiday dates tab.' });
    });
    formIssues(f).forEach(function (i) { R.issues.push(i); });
    fm.extra.filter(function (x) { return x.name; }).forEach(function (x) {
      R.issues.push({ sev: 'error', cat: 'holiday', sheet: '', cell: '', r: null, c: null, who: x.name, form: true,
        msg: 'Holiday form received but not on the spreadsheet' + (x.dates ? ': ' + x.dates : ''),
        detail: 'Add the H days and holiday hours so the holiday is paid, then re-check. Remove it from the list on the Holiday dates tab if it was added by mistake.' });
    });
    var order = { error: 0, review: 1 };
    R.issues.sort(function (a, b) { return order[a.sev] - order[b.sev]; });
    var by = {}; PC.CATEGORIES.forEach(function (c) { by[c.id] = { errors: 0, reviews: 0 }; });
    R.issues.forEach(function (i) { var b = by[i.cat] = by[i.cat] || { errors: 0, reviews: 0 }; if (i.sev === 'error') b.errors++; else b.reviews++; });
    R.byCategory = by;
    R.errorCount = R.issues.filter(function (i) { return i.sev === 'error'; }).length;
    R.reviewCount = R.issues.length - R.errorCount;
    R.pass = R.errorCount === 0;
  }
  function panelHoliday(f, p, out) {
    var H = f.result.holidays, fm = loadForms(f), st = formsStatus(f), evsH = formEvals(f);
    p.innerHTML = '<p class="muted" style="margin:0 0 12px">Everyone marked <b>H</b> on the timesheet, with the exact dates. Tick each person once their holiday form matches these dates. Then add any form you hold that is <b>not</b> on the spreadsheet. Until a form is ticked, that person shows as a yellow item to review. Ticks are remembered for this period, even if you fix the workbook and drop it in again.</p>' +
      '<div class="filters"><span class="sev ' + (st.missing ? 'review' : 'ok') + '">' + st.got + ' of ' + st.people + ' forms ticked</span>' + (st.extra ? '<span class="sev error">' + st.extra + ' form(s) not on the spreadsheet</span>' : '') +
      '<span class="grow"></span><button class="btn" type="button" data-act="holcsv">Download list</button></div>' +
      (H.length ? '<div class="table-wrap"><table class="tbl"><thead><tr><th>Form matches</th><th>Employee</th><th>Site</th><th>Holiday dates (from the H cells)</th><th class="num">Days</th><th class="num">Holiday hrs</th><th>Uploaded form</th></tr></thead><tbody>' +
        H.map(function (h) {
          var evh = evsH.filter(function (e) { return e.hRows.indexOf(h) >= 0; });
          var formCell = evh.map(function (e) { return '<div>' + statusChip(e) + ' <span class="small">' + esc(e.form.fileName) + '</span></div>'; }).join('') || '<span class="muted small">none</span>';
          var tk = tickInfo(fm.ticked[hk(h)]);
          return '<tr class="' + (fm.ticked[hk(h)] ? 'rowok' : 'rowwarn') + '"><td><label class="check" style="margin:0"><input type="checkbox" data-k="' + esc(hk(h)) + '"' + (fm.ticked[hk(h)] ? ' checked' : '') + '> Received</label></td><td>' + esc(h.who) + '</td><td>' + esc(h.site) + '</td><td>' + dateRanges(h.dates).map(esc).join('<br>') + '</td><td class="num">' + h.dates.length + '</td><td class="num">' + hrs(h.holHours) + '</td><td>' + formCell + (tk && tk.at ? '<div class="muted small">ticked ' + esc(fmtDate(tk.at)) + (tk.by ? ' by ' + esc(tk.by) : '') + '</div>' : '') + '</td></tr>';
        }).join('') + '</tbody></table></div>' : '<div class="none">Nobody is marked H this period.</div>') +
      '<h3 style="margin:18px 0 8px;font-size:14.5px">Holiday forms received that are not on the spreadsheet</h3>' +
      '<div class="extra-list">' + fm.extra.map(function (x, i) {
        return '<div class="grid4" style="grid-template-columns:1fr 1.4fr auto;margin:6px 0"><input class="search" style="max-width:none" data-xi="' + i + '" data-xf="name" placeholder="Employee" value="' + esc(x.name) + '"><input class="search" style="max-width:none" data-xi="' + i + '" data-xf="dates" placeholder="Dates on the form, e.g. 13–17 Apr" value="' + esc(x.dates) + '"><button class="iconbtn" type="button" data-xdel="' + i + '" aria-label="Remove">&times;</button></div>';
      }).join('') + '</div><button class="btn" type="button" data-act="addextra">+ Add a form</button>' +
      '<p class="muted small" style="margin-top:10px">A form with no matching H means the holiday was not entered, so the person would not be paid for it. Add the H days and holiday hours, then re-check.</p>';
    $$('input[type=checkbox][data-k]', p).forEach(function (cb) { cb.addEventListener('change', function () { if (cb.checked) fm.ticked[cb.dataset.k] = { at: Date.now(), by: checkedBy() }; else delete fm.ticked[cb.dataset.k]; saveForms(f); render(); }); });
    $$('input[data-xi]', p).forEach(function (inp) { inp.addEventListener('change', function () { fm.extra[+inp.dataset.xi][inp.dataset.xf] = inp.value.trim(); saveForms(f); render(); }); });
    $$('[data-xdel]', p).forEach(function (b) { b.addEventListener('click', function () { fm.extra.splice(+b.dataset.xdel, 1); saveForms(f); render(); }); });
    $('[data-act="addextra"]', p).addEventListener('click', function () { fm.extra.push({ name: '', dates: '' }); saveForms(f); panelHoliday(f, p, out); var ins = $$('input[data-xf="name"]', p); if (ins.length) ins[ins.length - 1].focus(); });
    $('[data-act="holcsv"]', p).addEventListener('click', function () {
      var rows = [['Employee', 'Emp No', 'Site', 'Holiday dates', 'Days', 'Holiday hours', 'Form received']].concat(H.map(function (h) { return [h.name, h.empNo, h.site, dateRanges(h.dates).join('; '), h.dates.length, h.holHours, fm.ticked[hk(h)] ? 'Yes' : '']; }))
        .concat(fm.extra.filter(function (x) { return x.name; }).map(function (x) { return [x.name, '', '', x.dates, '', '', 'FORM NOT ON SPREADSHEET']; }));
      var wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), 'Holiday dates');
      XLSX.writeFile(wb, 'Holiday dates - ' + f.name.replace(/\.[^.]+$/, '') + '.xlsx');
    });
  }


  // ---------- holiday forms: upload, match, sign off ----------
  var HF = window.HolidayForms;
  var FORM_RE = /\.(pdf|docx|doc|txt|jpe?g|png)$/i;
  function isoD(d) { return new Date(d).toISOString().slice(0, 10); }
  function fromIso(s) { return new Date(s + 'T00:00:00Z'); }
  function isoRanges(list) { return dateRanges(list.map(function (s) { return { date: fromIso(s) }; })); }
  function checkedBy() { return store.getItem('payrollcheck.by') || ''; }

  // libraries for PDFs are loaded only when the first form arrives
  var libPromises = {};
  function loadScript(src) {
    var inline = document.querySelector('script[type="text/plain"][data-lib="' + src + '"]');
    return new Promise(function (res, rej) {
      var s = document.createElement('script');
      s.src = inline ? URL.createObjectURL(new Blob([inline.textContent], { type: 'text/javascript' })) : src + (VERSION ? '?v=' + VERSION : '');
      s.onload = res; s.onerror = function () { rej(new Error('Could not load ' + src)); };
      document.head.appendChild(s);
    });
  }
  function lib(name) {
    if (!libPromises[name]) {
      libPromises[name] = name === 'xlsxstyle'
        // writes the combined workbook with colours and borders (a copy of SheetJS that can save styles)
        ? loadScript('vendor/xlsx-style/xlsx-style.min.js').then(function () { return window.XLSXStyle; })
        : name === 'docx'
        // Word forms are drawn as they look in Word: docx-preview lays them out, html2canvas takes a picture of each page
        ? loadScript('vendor/docx/jszip.min.js').then(function () { return loadScript('vendor/docx/docx-preview.min.js'); }).then(function () { return loadScript('vendor/docx/html2canvas.min.js'); }).then(function () { return window.docx; })
        : name === 'pdfjs'
        // the worker script is loaded on the page itself, so PDF.js runs without a separate worker (works from a file on disk too)
        ? loadScript('vendor/pdfjs/pdf.worker.min.js').then(function () { return loadScript('vendor/pdfjs/pdf.min.js'); }).then(function () { return window.pdfjsLib; })
        : loadScript('vendor/pdf-lib.min.js').then(function () { return window.PDFLib; });
      libPromises[name].catch(function () { delete libPromises[name]; });
    }
    return libPromises[name];
  }

  function addForms(list) {
    if (state.page !== 'check') { toast('Holiday forms go on the Site checker page'); return; }
    var books = checkBooks();
    var hint = books.length ? books[0].result.dateRange.from : null;
    list.forEach(function (file) {
      var kind = /\.pdf$/i.test(file.name) ? 'pdf' : /\.docx?$/i.test(file.name) ? 'docx' : /\.(jpe?g|png)$/i.test(file.name) ? 'image' : 'text';
      var form = { id: 'h' + (++seq), fileName: file.name, kind: kind, status: 'reading', parsed: null, error: null, assign: null, autoDone: {} };
      state.forms.push(form);
      readFile(file).then(function (buf) {
        form.bytes = new Uint8Array(buf);
        form.url = URL.createObjectURL(new Blob([buf], { type: file.type || (kind === 'pdf' ? 'application/pdf' : 'application/octet-stream') }));
        if (kind === 'image') { form.error = 'A photo or scan: its text cannot be read. Choose who it is for.'; return; }
        if (kind === 'pdf') return lib('pdfjs').then(function (pdfjs) {
          // PDF.js takes ownership of the bytes it is given, so give it a copy
          return HF.pdfPages(form.bytes.slice(), pdfjs);
        }).then(function (res) { return readPdfForms(form, res, hint); });
        return HF.extractText(form.fileName, form.bytes, { CFB: XLSX.CFB }).then(function (text) {
          form.text = text;
          if (!String(text).replace(/\s/g, '').length) form.error = 'No text in this file. Choose who it is for.';
          else form.parsed = HF.parse(text, { periodFrom: hint, fileName: form.fileName });
        });
      }).catch(function (e) { form.error = e.message || String(e); })
        .then(function () { form.status = 'done'; autoTickAll(); render(); });
    });
    state.files.forEach(function (x) { if (x.page === 'check' && x.ui) x.ui.tab = 'holiday'; });
    render();
    toast(list.length + ' holiday form' + (list.length > 1 ? 's' : '') + ' added');
  }

  // a PDF: one form, or one form per page (scans, or several people's forms in one file)
  function readPdfForms(form, res, hint) {
    var pages = res.pages, scan = pages.every(HF.isScan);
    if (!scan && !HF.separateForms(pages)) {
      form.text = pages.join('\n'); form.parsed = HF.parse(form.text, { periodFrom: hint, fileName: form.fileName }); return;
    }
    var base = form.fileName, parts = pages.map(function (t, i) {
      if (i === 0) return form;
      var x = { id: 'h' + (++seq), kind: 'pdf', status: 'reading', parsed: null, error: null, assign: null, autoDone: {}, bytes: form.bytes, url: form.url };
      state.forms.splice(state.forms.indexOf(form) + i, 0, x);
      return x;
    });
    parts.forEach(function (x, i) { x.page = i; x.fileName = pages.length > 1 ? base + ' · page ' + (i + 1) : base; x.scanned = scan; });
    render();
    return Promise.all(parts.map(function (x, i) {
      if (!scan) { x.text = pages[i]; x.parsed = HF.parse(x.text, { periodFrom: hint, fileName: pages.length === 1 ? base : '' }); return finish(x, i); }
      // scanned page: picture of the dates table to check by eye, and the typed name and number read from the top half
      return HF.renderPage(res.doc, i, 1.6, [0.4, 0.88]).then(function (c) { x.thumb = c.toDataURL('image/jpeg', 0.82); })
        .then(function () { return HF.renderPage(res.doc, i, 2.2, [0, 0.5]); })
        .then(ocr)
        .then(function (text) {
          x.text = text;
          x.parsed = HF.parse(text, { periodFrom: hint, noDates: true, fileName: pages.length === 1 ? base : '' });
          if (!x.parsed.empNos.length && !/name/i.test(text)) { x.parsed = null; x.error = 'Scanned form: the name could not be read. Choose who it is for.'; }
        }, function (e) { x.error = 'Scanned form' + (e && e.message ? ' (' + e.message + ')' : '') + '. Choose who it is for.'; })
        .then(function () { return finish(x, i); });
    }));
    function finish(x, i) { if (i > 0) { x.status = 'done'; autoTickAll(); render(); } }
  }

  // reading typed text on scans, on this computer (website only: a file opened from disk cannot start the reader)
  var ocrWorker = null;
  function ocr(canvas) {
    if (location.protocol === 'file:') return Promise.reject(new Error('names on scans are read on the website version only'));
    if (!ocrWorker) {
      var dir = new URL('vendor/tesseract/', location.href).href;
      ocrWorker = loadScript('vendor/tesseract/tesseract.min.js').then(function () {
        return window.Tesseract.createWorker('eng', 1, { workerPath: dir + 'worker.min.js', corePath: dir, langPath: dir.replace(/\/$/, ''), gzip: true, workerBlobURL: false })
          // page layout "single column of lines" reads the label | value rows of a form table best
          .then(function (w) { return w.setParameters({ tessedit_pageseg_mode: '4' }).then(function () { return w; }); });
      });
      ocrWorker.catch(function () { ocrWorker = null; });
    }
    return ocrWorker.then(function (w) { return w.recognize(canvas); }).then(function (r) { return r.data.text; });
  }

  function checkBooks() { return state.files.filter(function (x) { return x.page === 'check' && x.status === 'done' && x.result && x.result.dateRange; }); }
  function bookOf(x) {
    if (!x._book) {
      var R = x.result, al = {};
      R.sites.forEach(function (s) { al[s.site] = 1; });
      R.employees.forEach(function (e) { if (e.siteText) al[e.siteText] = 1; if (e.costCentre) al[e.costCentre] = 1; });
      x._book = { id: x.id, file: x, from: isoD(R.dateRange.from), to: isoD(R.dateRange.to), employees: R.employees, siteAliases: Object.keys(al) };
    }
    return x._book;
  }
  function empKey(e) { return e.empNo ? 'n' + e.empNo : 'r' + e.r; }
  // which workbook and person a form belongs to
  function formMatch(form) {
    var books = checkBooks();
    if (form.assign) {
      var bf = books.filter(function (x) { return x.id === form.assign.fileId; })[0];
      if (!bf) return null;
      var bk = bookOf(bf), rows = bk.employees.filter(function (e) { return empKey(e) === form.assign.key; });
      return { file: bf, book: bk, person: rows.length ? rows : null, manual: true, siteHit: true };
    }
    if (!form.parsed) return null;
    var m = HF.match(form.parsed, books.map(bookOf));
    if (!m) return null;
    return { file: m.book.file, book: m.book, person: m.person, ambiguous: m.ambiguous, siteHit: m.siteHit };
  }
  function evalForm(form, m) {
    var R = m.file.result, ev = { form: form, m: m, person: m.person, hRows: [], hDays: [], status: '' };
    if (!m.person) { ev.status = m.ambiguous ? 'ambiguous' : 'nobody'; return ev; }
    // narrowing to the row the form is about must never drop the rows that hold the H days
    var hRowsOf = function (list) { var rs = list.map(function (e) { return e.r; }); return R.holidays.filter(function (h) { return rs.indexOf(h.r) >= 0; }).length; };
    var narrow = function (keep) {
      if (!keep.length || keep.length === m.person.length) return;
      if (!hRowsOf(keep) && hRowsOf(m.person)) return;
      m = Object.assign({}, m, { person: keep }); ev.m = m; ev.person = keep;
    };
    // someone on several sites: keep the rows for the site written on the form
    var fs = form.parsed && form.parsed.site ? HF.norm(form.parsed.site) : '';
    if (fs && m.person.length > 1) {
      var sc = function (e) { return Math.max.apply(null, [e.site, e.siteText, e.costCentre].map(function (t) { t = HF.norm(t); return !t ? 0 : t === fs ? 3 : (fs.indexOf(t) >= 0 || t.indexOf(fs) >= 0) ? 1 : 0; })); };
      var top = Math.max.apply(null, m.person.map(sc));
      if (top) narrow(m.person.filter(function (e) { return sc(e) === top; }));
    }
    // weekend / night / evening work on its own row: use the row that fits the form
    if (m.person.length > 1) {
      var SHIFT = /\b(weekends?|nights?|evenings?|mornings?)\b/g;
      var words = function (t) { return (HF.norm(t).match(SHIFT) || []).map(function (w) { return w.replace(/s$/, ''); }); };
      var fw = words(form.parsed && form.parsed.site ? form.parsed.site : (form.text || '').split('\n').filter(function (l) { return /site|location/i.test(l); }).join(' '));
      var rw = function (e) { return words([e.site, e.siteText, e.role].join(' ')); };
      var keep = fw.length ? m.person.filter(function (e) { return rw(e).some(function (w) { return fw.indexOf(w) >= 0; }); })
        : m.person.filter(function (e) { return !rw(e).length; });
      narrow(keep);
    }
    var rows = m.person.map(function (e) { return e.r; });
    ev.hRows = R.holidays.filter(function (h) { return rows.indexOf(h.r) >= 0; });
    ev.hRows.forEach(function (h) { h.dates.forEach(function (d) { if (d.date) ev.hDays.push(isoD(d.date)); }); });
    ev.site = m.person[0].site;
    // the weekdays this person works (from the days with hours and the H days)
    var wd = {};
    m.person.forEach(function (e) { (e.dayLog || []).forEach(function (d) { if (d.date) wd[new Date(d.date).getUTCDay()] = 1; }); });
    ev.hDays.forEach(function (d) { wd[fromIso(d).getUTCDay()] = 1; });
    ev.workDays = Object.keys(wd).map(Number);
    if (!ev.workDays.length) ev.workDays = [1, 2, 3, 4, 5];
    if (form.decision) { ev.status = form.decision; ev.byEye = true; return ev; }
    var days = form.parsed ? HF.formDays(form.parsed) : [];
    ev.formDays = days;
    if (!days.length) { ev.status = 'confirm'; return ev; }
    if (!days.some(function (d) { return d >= m.book.from && d <= m.book.to; })) { ev.status = 'outside'; return ev; }
    if (!ev.hRows.length) { ev.status = 'noH'; return ev; }
    ev.cmp = HF.compare(form.parsed, ev.hDays, m.book.from, m.book.to, ev.workDays);
    ev.status = ev.cmp.ok ? 'match' : 'differ';
    return ev;
  }
  function formEvals(f) {
    var out = [];
    state.forms.forEach(function (form) {
      if (form.status !== 'done') return;
      var m = formMatch(form);
      if (m && m.file === f) out.push(evalForm(form, m));
    });
    return out;
  }
  function looseForms() {
    return state.forms.filter(function (form) { return form.status === 'done' && !formMatch(form); });
  }
  function tickInfo(v) { return v && typeof v === 'object' ? v : (v ? { at: null } : null); }
  // forms whose dates match the sheet tick "Received" by themselves (once, so a later untick sticks)
  function autoTickAll() {
    checkBooks().forEach(function (f) {
      var fm = loadForms(f), changed = false;
      formEvals(f).forEach(function (ev) {
        if (ev.form.autoDone[f.id]) return;
        ev.form.autoDone[f.id] = true;
        if (ev.status !== 'match') return;
        ev.hRows.forEach(function (h) { if (!fm.ticked[hk(h)]) { fm.ticked[hk(h)] = { at: Date.now(), by: checkedBy(), form: ev.form.fileName }; changed = true; } });
      });
      if (changed) saveForms(f);
    });
  }
  function personName(ev) { return ev.person ? ev.person[0].who : ''; }
  function evProblem(ev) {
    if (ev.status === 'differ' && ev.byEye) return 'checked by eye: the dates on the form are not the H days';
    if (ev.status === 'differ') return ev.cmp.problems.map(function (p) {
      return p.kind === 'notOnForm' ? 'H on ' + isoRanges(p.days).join(', ') + ' is not on the form' : 'the form includes ' + isoRanges(p.days).join(', ') + ' but there is no H';
    }).join('; ');
    if (ev.status === 'noH') return 'the form covers ' + isoRanges(ev.formDays).join(', ') + ' but there is no H on the sheet';
    return '';
  }
  function formIssues(f) {
    var issues = [], R = f.result;
    formEvals(f).forEach(function (ev) {
      var name = personName(ev), file = ev.form.fileName;
      var h0 = ev.hRows[0], cell = h0 && h0.dates[0] ? h0.dates[0].cell : '', pos = cell ? XLSX.utils.decode_cell(cell) : null;
      var base = { cat: 'holiday', sheet: R.clientName, cell: cell, r: pos ? pos.r : (ev.person ? ev.person[0].r : null), c: pos ? pos.c : null, who: name || file, form: true };
      if (ev.status === 'differ') issues.push(Object.assign({}, base, { sev: 'error', msg: 'Holiday form does not match the sheet: ' + evProblem(ev), detail: 'Form: ' + file + '. Correct the H days (or get a corrected form), then tick Received.' }));
      else if (ev.status === 'noH') issues.push(Object.assign({}, base, { sev: 'error', msg: 'Holiday form but no holiday on the sheet: ' + evProblem(ev), detail: 'Form: ' + file + '. Add the H days and holiday hours so the holiday is paid.' }));
      else if (ev.status === 'nobody' || ev.status === 'ambiguous') issues.push(Object.assign({}, base, { sev: 'review', r: null, cell: '', msg: 'Cannot tell who holiday form ' + file + ' is for', detail: 'Choose the person in the Holiday forms panel.' }));
      else if (ev.status === 'differ' && ev.byEye) issues.push(Object.assign({}, base, { sev: 'error', msg: 'Holiday form dates do not match the H days on the sheet', detail: 'Form: ' + file + ' (checked by eye). Correct the H days or get a corrected form.' }));
      else if (ev.status === 'confirm' && !ev.hRows.length) issues.push(Object.assign({}, base, { sev: 'review', msg: 'Holiday form for someone with no H on the sheet: ' + file, detail: 'Look at the form. If it has dates in this period, add the H days; if not, click "Not this period".' }));
    });
    return issues;
  }

  function guessFor(form) {
    if (!form.parsed) return '';
    var g = HF.suggest(form.parsed, checkBooks().map(bookOf));
    return g ? g.book.id + '|' + g.key : '';
  }
  // what the reader found on a form, to show why it did not match
  function whatWasRead(form) {
    var t = form.text || '', bits = [];
    var nm = t.match(/(?:employee\s*)?name\s*:?\s*\|?\s*([A-Za-z][A-Za-z' .\-]{2,40})/i);
    if (nm && !/number|signature/i.test(nm[1])) bits.push('Name: ' + nm[1].trim());
    var nos = (form.parsed ? form.parsed.empNos : []).filter(function (n) { return !/^(19|20)\d\d$/.test(n); });
    if (nos.length) bits.push('Number: ' + nos.slice(0, 2).join(', '));
    if (form.parsed && form.parsed.site) bits.push('Site: ' + form.parsed.site);
    return bits.length ? 'Read on the form: ' + bits.join(' · ') : 'No name or number could be read';
  }
  function statusChip(ev) {
    return ({
      match: '<span class="sev ok">Matches · ticked</span>', differ: '<span class="sev error">Dates differ</span>', noH: '<span class="sev error">No H on sheet</span>',
      outside: '<span class="sev">Not this period</span>', nodates: '<span class="sev review">No dates read</span>', nobody: '<span class="sev review">Who is this?</span>',
      ambiguous: '<span class="sev review">Who is this?</span>', confirm: '<span class="sev review">Look at the dates</span>'
    })[ev.status] || '';
  }
  function personSelect(form, files, current) {
    var opts = '<option value="">Choose the person…</option>';
    files.forEach(function (bf) {
      var seen = {};
      bf.result.employees.forEach(function (e) {
        var k = empKey(e); if (seen[k]) return; seen[k] = 1;
        var v = bf.id + '|' + k;
        opts += '<option value="' + esc(v) + '"' + (current === v ? ' selected' : '') + '>' + esc(e.who + ' · ' + e.site) + '</option>';
      });
    });
    return '<select class="search fc-assign" data-fid="' + form.id + '" style="max-width:260px">' + opts + '</select>';
  }
  function renderFormsCard(f, el) {
    var evs = formEvals(f), loose = looseForms(), reading = state.forms.filter(function (x) { return x.status === 'reading'; }).length;
    var fm = loadForms(f), period = f.result.dateRange ? fmtDate(f.result.dateRange.from) + ' – ' + fmtDate(f.result.dateRange.to) : '';
    var count = function (st) { return evs.filter(function (e) { return e.status === st; }).length; };
    var byEye = function (ev) {
      // a scanned page: the dates table next to the H days, and one click to confirm
      if (ev.status !== 'confirm' && !(ev.byEye && ev.form.thumb)) return '';
      var form = ev.form;
      if (ev.status !== 'confirm' && !form.open) return '';
      return '<tr class="fc-confirm"><td colspan="7"><div class="fc-eye">' +
        (form.thumb ? '<a href="' + form.url + '" target="_blank" rel="noopener" title="Open the whole form"><img src="' + form.thumb + '" alt="Dates table on ' + esc(form.fileName) + '"></a>' : '<a class="btn" href="' + form.url + '" target="_blank" rel="noopener">Open the form</a>') +
        '<div><p class="fc-q">Do the dates on this form for <b>' + esc(f.result.dateRange ? period : '') + '</b> match the sheet?</p>' +
        '<p>H on the sheet for <b>' + esc(personName(ev)) + '</b> at ' + esc(ev.site || '') + ':<br><b class="fc-h">' + (ev.hDays.length ? isoRanges(ev.hDays).map(esc).join(', ') : 'none') + '</b></p>' +
        (ev.status === 'confirm' ? '<div class="fc-btns"><button class="btn primary" type="button" data-fdec="match" data-fid="' + form.id + '"' + (ev.hDays.length ? '' : ' disabled') + '>Dates match: tick and sign</button>' +
          '<button class="btn" type="button" data-fdec="differ" data-fid="' + form.id + '">Dates differ</button>' +
          '<button class="btn" type="button" data-fdec="outside" data-fid="' + form.id + '">Nothing in this period</button></div>'
          : '<button class="linkbtn" type="button" data-fdec="" data-fid="' + form.id + '">Undo</button>') +
        '</div></div></td></tr>';
    };
    // forms still waiting for an answer first; forms with an outcome fold up to one line
    var waiting = function (e) { return /confirm|nobody|ambiguous/.test(e.status) ? 0 : 1; };
    var mine = evs.filter(function (e) { return e.status !== 'outside' || e.byEye; })
      .map(function (e, i) { return { e: e, i: i }; }).sort(function (a, b) { return waiting(a.e) - waiting(b.e) || a.i - b.i; }).map(function (x) { return x.e; });
    // sites with holiday or forms, for the print buttons
    var sites = [];
    f.result.holidays.forEach(function (h) { if (sites.indexOf(h.site) < 0) sites.push(h.site); });
    evs.forEach(function (e) { if (e.site && e.status === 'noH' && sites.indexOf(e.site) < 0) sites.push(e.site); });
    var unreadable = loose.filter(function (x) { return !x.parsed; });
    var elsewhere = loose.filter(function (x) { return x.parsed; });
    el.innerHTML = '<div class="card formscard' + (state.forms.length ? '' : ' slim') + '">' +
      '<div class="fc-head"><div><b>Holiday forms</b> <span class="muted small">Drop PDF or Word forms anywhere on this page, as many as you like. Each one is matched to its site, person and dates; matching forms are ticked as received.</span></div>' +
      '<span class="grow"></span><label class="small fc-by">Checked by <input class="search" data-act="fcby" value="' + esc(checkedBy()) + '" placeholder="Initials"></label>' +
      '<button class="btn" type="button" data-act="fcadd">Add forms</button></div>' +
      (reading ? '<p class="muted small">Reading ' + reading + ' form' + (reading > 1 ? 's' : '') + '…</p>' : '') +
      (mine.length ? '<div class="filters">' +
        (count('match') ? '<span class="sev ok">' + count('match') + ' match</span>' : '') +
        (count('differ') ? '<span class="sev error">' + count('differ') + ' dates differ</span>' : '') +
        (count('noH') ? '<span class="sev error">' + count('noH') + ' no H on sheet</span>' : '') +
        (count('nobody') + count('ambiguous') + count('confirm') ? '<span class="sev review">' + (count('nobody') + count('ambiguous') + count('confirm')) + ' to look at</span>' : '') +
        '<span class="grow"></span>' + sites.map(function (s) { return '<button class="btn primary" type="button" data-print-site="' + esc(s) + '">Print signed forms · ' + esc(s) + '</button>'; }).join('') + '</div>' +
        '<div class="table-wrap"><table class="tbl"><thead><tr><th>Form</th><th>Employee</th><th>Site</th><th>Dates on the form</th><th>H on the sheet</th><th>Result</th><th></th></tr></thead><tbody>' +
        mine.map(function (ev) {
          var form = ev.form, needsPick = ev.status === 'nobody' || ev.status === 'ambiguous' || ev.m.manual;
          var rowCls = ev.status === 'outside' ? '' : ev.status === 'match' ? 'rowok' : /differ|noH/.test(ev.status) ? 'rowbad' : 'rowwarn';
          return '<tr class="' + rowCls + '"><td>' + (form.url ? '<a href="' + form.url + '" target="_blank" rel="noopener">' + esc(form.fileName) + '</a>' : esc(form.fileName)) + '</td>' +
            '<td>' + (needsPick ? personSelect(form, [f], form.assign ? form.assign.fileId + '|' + form.assign.key : '') : esc(personName(ev))) + '</td>' +
            '<td>' + esc(ev.site || (form.parsed && form.parsed.site) || '') + '</td>' +
            '<td>' + (ev.formDays && ev.formDays.length ? isoRanges(ev.formDays).map(esc).join('<br>') : '<span class="muted">–</span>') + '</td>' +
            '<td>' + (ev.hDays.length ? isoRanges(ev.hDays).map(esc).join('<br>') : '<span class="muted">none</span>') + '</td>' +
            '<td>' + statusChip(ev) + (evProblem(ev) ? '<div class="fix">' + esc(evProblem(ev)) + '</div>' : '') +
              (ev.byEye && form.thumb ? ' <button class="linkbtn fc-tog" type="button" data-ftog="' + form.id + '" aria-expanded="' + !!form.open + '">' + (form.open ? 'Hide form ▴' : 'Show form ▾') + '</button>' : '') + '</td>' +
            '<td><button class="iconbtn" type="button" data-fdel="' + form.id + '" aria-label="Remove ' + esc(form.fileName) + '">&times;</button></td></tr>' + byEye(ev);
        }).join('') + '</tbody></table></div>' : '') +
      (unreadable.length ? '<h4 class="fc-sub">Could not be read: choose who each one is for</h4><div class="table-wrap"><table class="tbl"><tbody>' + unreadable.map(function (form) {
          return '<tr class="rowwarn"><td>' + (form.url ? '<a href="' + form.url + '" target="_blank" rel="noopener">' + esc(form.fileName) + '</a>' : esc(form.fileName)) + '</td><td class="small">' + esc(form.error || '') + '</td><td>' + personSelect(form, checkBooks(), '') + '</td><td><button class="iconbtn" type="button" data-fdel="' + form.id + '" aria-label="Remove">&times;</button></td></tr>';
        }).join('') + '</tbody></table></div>' : '') +
      (elsewhere.length ? '<h4 class="fc-sub">Not matched to anyone: choose who each one is for</h4>' +
        '<p class="muted small" style="margin:0 0 6px">The name and number on these forms did not match anyone on the loaded workbook' + (checkBooks().length > 1 ? 's' : '') + '. If a form is for another site, drop that site\'s workbook too and it is matched by itself.</p>' +
        '<div class="table-wrap"><table class="tbl"><tbody>' + elsewhere.map(function (form) {
          return '<tr class="rowwarn"><td>' + (form.url ? '<a href="' + form.url + '" target="_blank" rel="noopener">' + esc(form.fileName) + '</a>' : esc(form.fileName)) + '</td>' +
            '<td class="small">' + esc(whatWasRead(form)) + (guessFor(form) ? '<div><b>Best guess selected: check it, then press Use.</b></div>' : '') + '</td><td>' + personSelect(form, checkBooks(), guessFor(form)) +
              (guessFor(form) ? ' <button class="btn primary" type="button" data-fuse="' + form.id + '">Use</button>' : '') + '</td>' +
            '<td><button class="iconbtn" type="button" data-fdel="' + form.id + '" aria-label="Remove ' + esc(form.fileName) + '">&times;</button></td></tr>';
        }).join('') + '</tbody></table></div>' : '') +
      (evs.length - mine.length ? '<p class="muted small">' + (evs.length - mine.length) + ' form(s) for this site are for a different period, so they are left out.</p>' : '') +
      (state.forms.length ? '<p class="muted small" style="margin:6px 0 0">Forms are kept only while this page is open. Ticks are remembered.</p>' : '') +
      '</div>';
    $('[data-act="fcadd"]', el).addEventListener('click', function () { $('#formInput').click(); });
    $('[data-act="fcby"]', el).addEventListener('change', function (e) { store.setItem('payrollcheck.by', e.target.value.trim()); });
    $$('[data-fdel]', el).forEach(function (b) { b.addEventListener('click', function () { state.forms = state.forms.filter(function (x) { return x.id !== b.dataset.fdel; }); render(); }); });
    $$('.fc-assign', el).forEach(function (s) {
      s.addEventListener('change', function () {
        var form = state.forms.filter(function (x) { return x.id === s.dataset.fid; })[0]; if (!form) return;
        var v = s.value.split('|');
        form.assign = s.value ? { fileId: v[0], key: v.slice(1).join('|') } : null; form.autoDone = {};
        autoTickAll(); render();
      });
    });
    $$('[data-ftog]', el).forEach(function (b) {
      b.addEventListener('click', function () { var form = state.forms.filter(function (x) { return x.id === b.dataset.ftog; })[0]; if (form) { form.open = !form.open; render(); } });
    });
    $$('[data-fuse]', el).forEach(function (b) {
      b.addEventListener('click', function () {
        var sel = b.parentNode.querySelector('.fc-assign'), form = state.forms.filter(function (x) { return x.id === b.dataset.fuse; })[0];
        if (!form || !sel.value) return; var v = sel.value.split('|');
        form.assign = { fileId: v[0], key: v.slice(1).join('|') }; form.autoDone = {}; autoTickAll(); render();
      });
    });
    $$('[data-fdec]', el).forEach(function (b) {
      b.addEventListener('click', function () {
        var form = state.forms.filter(function (x) { return x.id === b.dataset.fid; })[0]; if (!form) return;
        form.decision = b.dataset.fdec || null;
        form.open = !form.decision;
        var ev = formEvals(f).filter(function (e) { return e.form === form; })[0];
        var fm = loadForms(f);
        if (ev && ev.hRows.length) {
          ev.hRows.forEach(function (h) {
            if (form.decision === 'match') fm.ticked[hk(h)] = { at: Date.now(), by: checkedBy(), form: form.fileName };
            else if (!form.decision && fm.ticked[hk(h)] && fm.ticked[hk(h)].form === form.fileName) delete fm.ticked[hk(h)];
          });
          saveForms(f);
        }
        render();
      });
    });
    $$('[data-print-site]', el).forEach(function (b) { b.addEventListener('click', function () { printSiteForms(f, b.dataset.printSite, b); }); });
  }

  // a Word form as page pictures, keeping its tables, fonts, colours and logo
  function docxPages(form) {
    if (form.docxPages) return Promise.resolve(form.docxPages);
    return lib('docx').then(function (docx) {
      var host = document.createElement('div');
      host.style.cssText = 'position:fixed;left:-30000px;top:0;background:#fff';
      document.body.appendChild(host);
      return docx.renderAsync(new Blob([form.bytes]), host, null, { inWrapper: false, breakPages: true, ignoreLastRenderedPageBreak: false, experimental: true, useBase64URL: true, renderHeaders: true, renderFooters: true })
        .then(function () {
          var out = [], chain = Promise.resolve();
          $$('section.docx', host).forEach(function (sec) {
            chain = chain.then(function () {
              var w = sec.offsetWidth, h = sec.offsetHeight;
              return window.html2canvas(sec, { scale: 2, backgroundColor: '#ffffff', logging: false, useCORS: true }).then(function (c) {
                var bin = atob(c.toDataURL('image/png').split(',')[1]), u8 = new Uint8Array(bin.length);
                for (var i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);
                out.push({ png: u8, w: w * 0.75, h: h * 0.75 });
              });
            });
          });
          return chain.then(function () { if (!out.length) throw new Error('no pages'); form.docxPages = out; return out; });
        })
        .then(function (r) { host.remove(); return r; }, function (e) { host.remove(); throw e; });
    });
  }

  function printSiteForms(f, site, btn) {
    var R = f.result, fm = loadForms(f), evs = formEvals(f).filter(function (e) { return e.site === site; });
    var by = checkedBy();
    if (!by) { toast('Enter your initials in "Checked by" first'); var bi = $('[data-act="fcby"]'); if (bi) bi.focus(); return; }
    var period = fmtDate(R.dateRange.from) + ' - ' + fmtDate(R.dateRange.to);
    // "P10" from a file name like Period_10_BQ_..., otherwise the period dates
    var pm = String(f.name).match(/(?:^|[^a-z])(?:period|p)[\s_\-]*(\d{1,2})(?!\d)/i);
    var periodLabel = pm ? 'P' + (+pm[1]) : fmtShort(R.dateRange.from) + '-' + fmtShort(R.dateRange.to);
    function two(n) { return (n < 10 ? '0' : '') + n; }
    function ddmmyy(t) { var d = new Date(t); return two(d.getDate()) + '/' + two(d.getMonth() + 1) + '/' + String(d.getFullYear()).slice(2); }
    function fmtShort(t) { var d = new Date(t); return two(d.getUTCDate()) + '/' + two(d.getUTCMonth() + 1); }
    var people = [], forms = [];
    var groups = {};
    R.holidays.filter(function (h) { return h.site === site; }).forEach(function (h) { var k = h.empNo || h.name; (groups[k] = groups[k] || []).push(h); });
    Object.keys(groups).forEach(function (k) {
      var hs = groups[k], all = []; hs.forEach(function (h) { all = all.concat(h.dates); });
      var ticks = hs.map(function (h) { return tickInfo(fm.ticked[hk(h)]); });
      var ticked = ticks.every(Boolean);
      var at = ticks.filter(Boolean).map(function (t) { return t.at || Date.now(); }).sort().pop();
      var ev = evs.filter(function (e) { return e.hRows.some(function (h) { return hs.indexOf(h) >= 0; }); });
      people.push({ name: hs[0].name, empNo: hs[0].empNo, dates: dateRanges(all).join(', '), status: ticked ? 'Checked ' + fmtDate(at) : (ev.some(function (e) { return e.status === 'differ'; }) ? 'Form dates differ' : 'No form yet') });
      if (!ticked) return;
      ev.forEach(function (e) {
        if (!e.form.bytes) return;
        forms.push({ form: e.form, page: e.form.page, fileName: e.form.fileName, kind: e.form.kind === 'docx' || e.form.kind === 'text' ? 'docx' : e.form.kind, bytes: e.form.bytes, text: e.form.text,
          stamp: ['Checked ' + periodLabel + ' ' + ddmmyy(at) + ' ' + by] });
      });
    });
    evs.filter(function (e) { return e.status === 'noH'; }).forEach(function (e) { people.push({ name: e.person[0].name, empNo: e.person[0].empNo, dates: '-', status: 'Form but no H on sheet' }); });
    btn.disabled = true; var label = btn.textContent; btn.textContent = 'Making PDF…';
    // Word forms keep their look; if one cannot be drawn, its text is used instead
    Promise.all(forms.filter(function (x) { return x.form.kind === 'docx' && x.form.bytes && /\.docx$/i.test(x.form.fileName); }).map(function (x) {
      return docxPages(x.form).then(function (pgs) { x.kind = 'pages'; x.pages = pgs; }, function (err) { console.warn('Word form drawn as text:', err); });
    })).then(function () { return lib('pdflib'); }).then(function (P) {
      return HF.buildSitePdf(P, { site: site, period: period, checkedBy: by, printedAt: fmtDate(Date.now()), people: people, forms: forms });
    }).then(function (bytes) {
      var url = URL.createObjectURL(new Blob([bytes], { type: 'application/pdf' }));
      var a = document.createElement('a'); a.href = url; a.download = 'Holiday forms - ' + site + ' - ' + period + '.pdf'; document.body.appendChild(a); a.click(); a.remove();
      setTimeout(function () { URL.revokeObjectURL(url); }, 60000);
      toast('Signed forms PDF ready: ' + forms.length + ' form' + (forms.length === 1 ? '' : 's'));
    }).catch(function (e) { console.error(e); toast('Could not make the PDF: ' + (e.message || e)); })
      .then(function () { btn.disabled = false; btn.textContent = label; });
  }

  // ---------- sickness: a running list for the period, built up from every workbook checked ----------
  function sickIso(d) { return new Date(d).toISOString().slice(0, 10); }
  function sickPeriods() { try { return JSON.parse(store.getItem('payrollcheck.sick.periods') || '[]'); } catch (e) { return []; } }
  function sickLoad(pk) { try { return JSON.parse(store.getItem('payrollcheck.sick.' + pk) || 'null') || { books: {}, sent: {} }; } catch (e) { return { books: {}, sent: {} }; } }
  function sickSave(pk, d) { store.setItem('payrollcheck.sick.' + pk, JSON.stringify(d)); }
  function recordSick(f) {
    var R = f.result; if (!R || !R.dateRange || !R.employees.length) return;
    var pk = sickIso(R.dateRange.from) + '_' + sickIso(R.dateRange.to);
    var sites = R.sites.map(function (x) { return x.site; }).sort();
    var d = sickLoad(pk);
    // the same sites checked again (say after a fix) replace the earlier copy
    var bk = sites.join(' + ') || f.name;
    var pm = String(f.name).match(/(?:^|[^a-z])(?:period|p)[\s_\-]*(\d{1,2})(?!\d)/i);
    if (pm) d.no = +pm[1];
    d.books[bk] = { file: f.name, at: Date.now(), sites: sites, people: R.employees.filter(function (e) { return e.sDates && e.sDates.length; }).map(function (e) {
      return { empNo: e.empNo || '', name: e.name, site: e.site, role: e.role || '', days: e.sDates.map(function (x) { return { d: x.date ? sickIso(x.date) : null, code: x.code, cell: x.cell }; }),
        worked: (e.dayLog || []).filter(function (x) { return x.date; }).map(function (x) { return sickIso(x.date); }),
        earn: (e.dayLog || []).reduce(function (m, x) { if (x.date) { var k = sickIso(x.date); m[k] = (m[k] || 0) + x.v * (e.rate || 0); } return m; }, {}),
        hol: (function () { var hd = (e.hDates || []).filter(function (x) { return x.date; }); return hd.reduce(function (m, x) { var k = sickIso(x.date); m[k] = (m[k] || 0) + (e.holPay || 0) / hd.length; return m; }, {}); })() };
    }) };
    sickSave(pk, d);
    var ps = sickPeriods(); if (ps.indexOf(pk) < 0) { ps.push(pk); ps.sort().reverse(); store.setItem('payrollcheck.sick.periods', JSON.stringify(ps)); }
  }
  function sickPeriodLabel(pk, short) {
    var x = pk.split('_'), no = sickLoad(pk).no;
    var dates = short ? fmtShortDay(x[0]) + ' – ' + fmtShortDay(x[1]) : fmtDate(x[0] + 'T00:00:00Z') + ' – ' + fmtDate(x[1] + 'T00:00:00Z');
    return (no ? 'Period ' + no + ' · ' : '') + dates;
  }
  function fmtShortDay(iso) { return new Date(iso + 'T00:00:00Z').toLocaleDateString('en-GB', { day: 'numeric', month: 'short', timeZone: 'UTC' }); }
  // one line per person, all their sites together
  function sickRows(d, pk) {
    var by = {}, list = [];
    Object.keys(d.books).forEach(function (bk) {
      d.books[bk].people.forEach(function (p) {
        var k = p.empNo ? 'n' + p.empNo : 'm' + String(p.name).toLowerCase().replace(/\s+/g, ' ').trim();
        var x = by[k]; if (!x) { x = by[k] = { key: k, empNo: p.empNo, name: p.name, sites: [], days: [], worked: {}, hasWorked: false }; list.push(x); }
        if (p.worked) { x.hasWorked = true; p.worked.forEach(function (w) { x.worked[w] = 1; }); }
        x.earn = x.earn || {}; x.hol = x.hol || {}; if (!p.earn) x.noEarn = true;
        Object.keys(p.earn || {}).forEach(function (k2) { x.earn[k2] = (x.earn[k2] || 0) + p.earn[k2]; });
        Object.keys(p.hol || {}).forEach(function (k2) { x.hol[k2] = (x.hol[k2] || 0) + p.hol[k2]; });
        if (x.sites.indexOf(p.site) < 0) x.sites.push(p.site);
        p.days.forEach(function (dy) { x.days.push(Object.assign({ site: p.site }, dy)); });
      });
    });
    list.forEach(function (x) {
      var seen = {}, dated = [];
      x.days.forEach(function (dy) { if (dy.d && !seen[dy.d]) { seen[dy.d] = 1; dated.push(dy); } });
      x.dates = Object.keys(seen).sort();
      x.undated = x.days.filter(function (dy) { return !dy.d; }).length;
      x.codes = x.days.map(function (dy) { return dy.code; }).filter(function (c, i, a) { return a.indexOf(c) === i; });
      // spells: sick days with no worked day between them (rest days in between still count as calendar days)
      var spells = [], cur = null, DAYMS = 86400000;
      x.dates.forEach(function (ds) {
        var t = Date.parse(ds), joined = false;
        if (cur) {
          var gap = (t - cur.last) / DAYMS;
          if (x.hasWorked) {
            joined = gap <= 7;
            for (var u = cur.last + DAYMS; joined && u < t; u += DAYMS) if (x.worked[new Date(u).toISOString().slice(0, 10)]) joined = false;
          } else joined = gap <= 3;
        }
        if (joined) { cur.last = t; cur.n++; } else { cur = { first: t, last: t, n: 1 }; spells.push(cur); }
      });
      spells.forEach(function (sp) { sp.cal = Math.round((sp.last - sp.first) / DAYMS) + 1; });
      x.spells = spells;
      x.noteDays = parseInt(state.cfg.sickNoteDays, 10) || 5;
      x.fitNote = spells.some(function (sp) { return sp.cal > x.noteDays; });
      // SSP with the GOV.UK rules
      var wk = {}; Object.keys(x.worked).forEach(function (k2) { wk[k2] = x.earn[k2] || 0; });
      x.sspCalc = PC.ssp({ sick: x.dates, worked: wk, hol: x.hol, undated: x.undated }, { weekly: state.cfg.sspWeekly, from: pk ? pk.split('_')[0] : null, to: pk ? pk.split('_')[1] : null, noEarnings: x.noEarn });
    });
    list.sort(function (a, b) { return (+a.empNo || 1e12) - (+b.empNo || 1e12) || String(a.name).localeCompare(b.name); });
    return list;
  }
  function spellText(sp) {
    var f = function (t, m) { return new Date(t).toLocaleDateString('en-GB', { weekday: 'short', day: 'numeric', month: m ? 'short' : undefined, timeZone: 'UTC' }); };
    var range = sp.first === sp.last ? f(sp.first, true) : f(sp.first, new Date(sp.first).getUTCMonth() !== new Date(sp.last).getUTCMonth()) + ' – ' + f(sp.last, true);
    return range + ' (' + sp.cal + ' calendar day' + (sp.cal === 1 ? '' : 's') + ')';
  }
  // ---------- combine sheets (#combine) ----------
  // Every site workbook's Client tab, stacked into one sheet. Figures are copied exactly; see combine.js.
  function combineFiles() { return state.files.filter(function (f) { return f.page === 'combine'; }).sort(function (a, b) { return a.order - b.order; }); }
  function combineResult() {
    var files = combineFiles().filter(function (f) { return f.status === 'done' && f.wb; });
    var key = files.map(function (f) { return f.id; }).join(',');
    if (state.combineKey !== key) {
      state.combineKey = key;
      state.combine = files.length ? CB.build(XLSX, files.map(function (f) { return { name: f.name, wb: f.wb }; })) : null;
    }
    return state.combine;
  }
  function combineName(files) {
    var p = null, dates = null;
    files.forEach(function (f) {
      var m = String(f.name).match(/(?:^|[^a-z])(?:period|p)[\s_\-]*(\d{1,2})(?!\d)/i); if (m && !p) p = m[1];
      var d = String(f.name).match(/(\d{1,2}\s*[A-Za-z]{3,9}\s*[-–]\s*\d{1,2}\s*[A-Za-z]{3,9})/); if (d && !dates) dates = d[1].replace(/\s+/g, '');
    });
    return 'Combined payroll' + (p ? ' Period ' + p : '') + (dates ? ' ' + dates : '') + '.xlsx';
  }
  function cbMoney(v) { return v == null ? '' : '£' + Number(v).toLocaleString('en-GB', { minimumFractionDigits: 2, maximumFractionDigits: 2 }); }
  function renderCombine(out) {
    var files = combineFiles();
    $('#fileTabs').hidden = true;
    $('#empty').hidden = files.length > 0;
    drop.classList.toggle('compact', files.length > 0);
    if (!files.length) { out.innerHTML = ''; return; }
    var busy = files.filter(function (f) { return f.status === 'loading'; }).length;
    var C = combineResult(), blocks = C ? C.blocks : [];
    var totPay = 0, totPeople = 0;
    blocks.forEach(function (b) { totPay += b.pay || 0; totPeople += b.people; });
    var rows = files.map(function (f, i) {
      var bl = blocks.filter(function (b) { return b.file === f.name; });
      var err = f.status === 'error' ? '<span class="sev err">' + esc(f.error) + '</span>' : f.status === 'loading' ? '<span class="muted">' + (f.encrypted ? 'Waiting for the password…' : 'Reading…') + '</span>' : '';
      var checks = f.result ? (f.result.errorCount ? '<span class="sev err" title="Open it on the Site checker to see them">' + f.result.errorCount + ' error' + (f.result.errorCount === 1 ? '' : 's') + '</span>' : '<span class="sev ok">No errors</span>') : '';
      return '<tr><td class="cb-move no-print"><button class="iconbtn" type="button" data-cbup="' + f.id + '"' + (i ? '' : ' disabled') + ' aria-label="Move up">↑</button><button class="iconbtn" type="button" data-cbdown="' + f.id + '"' + (i < files.length - 1 ? '' : ' disabled') + ' aria-label="Move down">↓</button></td>' +
        '<td><b>' + esc(f.name) + '</b>' + (err ? '<div>' + err + '</div>' : '') + '</td>' +
        '<td>' + bl.map(function (b) { return '<div>' + esc(b.title) + ' <span class="muted small">' + b.people + ' ' + (b.people === 1 ? 'person' : 'people') + '</span></div>'; }).join('') + '</td>' +
        '<td class="num">' + bl.map(function (b) { return '<div>' + cbMoney(b.pay) + '</div>'; }).join('') + '</td>' +
        '<td>' + checks + '</td>' +
        '<td class="no-print"><button class="iconbtn" type="button" data-cbdel="' + f.id + '" aria-label="Remove ' + esc(f.name) + '">&times;</button></td></tr>';
    }).join('');
    var st = C ? C.stats : null;
    out.innerHTML = '<div class="card combine">' +
      '<div class="sick-head"><div><h2>Combined sheet</h2><div class="muted">' + files.length + ' workbook' + (files.length === 1 ? '' : 's') + ' &middot; ' + blocks.length + ' site block' + (blocks.length === 1 ? '' : 's') + ' &middot; ' + totPeople + ' people rows &middot; ' + cbMoney(totPay) + ' in total (BASIC + HOL + MEMO)</div></div>' +
        '<span class="grow"></span><button class="btn primary" type="button" data-act="cbdl"' + (busy || !blocks.length ? ' disabled' : '') + '>Download combined workbook</button></div>' +
      (st ? '<div class="cb-proof ' + (st.kept ? 'warn' : 'ok') + '">' + (st.kept ? '⚠' : '✓') + ' Every figure is copied exactly as it is in the site workbooks: ' + st.cells.toLocaleString('en-GB') + ' cells. ' +
        st.formulas.toLocaleString('en-GB') + ' formulas were moved to their new rows, and each one was worked out again and gives the same figure as before.' +
        (st.kept ? ' <b>' + st.kept + ' cell' + (st.kept === 1 ? '' : 's') + ' kept the figure without the formula</b> (listed below).' : '') + '</div>' : '') +
      (C && C.notes.length ? '<ul class="notes">' + C.notes.map(function (n) { return '<li>' + esc(n) + '</li>'; }).join('') + '</ul>' : '') +
      '<div class="table-wrap"><table class="tbl"><thead><tr><th class="no-print">Order</th><th>Workbook</th><th>Sites in it</th><th class="num">Total £</th><th>Site checker</th><th class="no-print"></th></tr></thead><tbody>' + rows + '</tbody></table></div>' +
      (st && st.kept ? '<details class="cb-kept"><summary>Cells that kept their figure (' + st.kept + ')</summary><table class="tbl"><thead><tr><th>Workbook</th><th>Cell</th><th>Formula there</th><th>In the combined sheet</th><th>Why</th></tr></thead><tbody>' +
        st.keptCells.map(function (k) { return '<tr><td>' + esc(k.file) + '</td><td><code>' + esc(k.sheet + '!' + k.cell) + '</code></td><td><code>=' + esc(k.formula) + '</code></td><td><code>' + esc(k.to) + '</code></td><td class="small">' + (k.differs ? 'The figure shown does not match what its formula gives now' : /#REF!/i.test(k.formula) ? 'Broken reference (#REF!)' : 'Uses a cell or tab that is not copied') + '</td></tr>'; }).join('') +
        '</tbody></table></details>' : '') +
      '<p class="muted small">Blocks appear in the order of the list. Use the arrows to change it. Totals are read from each site\'s own total row.</p>' +
      '</div>';
    $$('[data-cbdel]', out).forEach(function (b) { b.addEventListener('click', function () { removeFile(b.dataset.cbdel); }); });
    $$('[data-cbup],[data-cbdown]', out).forEach(function (b) {
      b.addEventListener('click', function () {
        var id = b.dataset.cbup || b.dataset.cbdown, up = !!b.dataset.cbup;
        var list = combineFiles(), i = list.map(function (f) { return f.id; }).indexOf(id), j = up ? i - 1 : i + 1;
        if (j < 0 || j >= list.length) return;
        var t = list[i].order; list[i].order = list[j].order; list[j].order = t;
        render();
      });
    });
    var dl = $('[data-act="cbdl"]', out);
    if (dl) dl.addEventListener('click', function () {
      dl.disabled = true; dl.textContent = 'Preparing…';
      lib('xlsxstyle').then(function (XS) {
        var buf = XS.write(C.wb, { type: 'array', bookType: 'xlsx', sheetStubs: true }); // empty cells keep their colour and borders
        var a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
        a.download = combineName(combineFiles()); document.body.appendChild(a); a.click(); a.remove();
        setTimeout(function () { URL.revokeObjectURL(a.href); }, 5000);
      }).catch(function (e) { toast('Could not make the workbook: ' + e.message); })
        .then(function () { dl.disabled = false; dl.textContent = 'Download combined workbook'; });
    });
  }

  // ---------- next period (#next) ----------
  // Each site workbook made ready for next period; see nextperiod.js. Only the Client tab's dates,
  // holiday hours, memo amounts and comments change, and the file name.
  var NP = window.NextPeriod;
  state.next = { from: null, period: null, codes: false };
  function nextFiles() { return state.files.filter(function (f) { return f.page === 'next'; }).sort(function (a, b) { return a.order - b.order; }); }
  function npDate(t, yr) { return t == null ? '' : new Date(t).toLocaleDateString('en-GB', { weekday: yr === 'w' ? 'short' : undefined, day: 'numeric', month: 'short', year: yr ? 'numeric' : undefined, timeZone: 'UTC' }); }
  function npRange(a, b) { return a == null ? '?' : npDate(a, new Date(a).getUTCFullYear() !== new Date(b).getUTCFullYear()) + ' – ' + npDate(b, true); }
  function npMost(list) { var c = {}, best = null; list.forEach(function (x) { if (x == null) return; c[x] = (c[x] || 0) + 1; if (best == null || c[x] > c[best]) best = x; }); return best == null ? null : +best; }
  function npRoll(f, from, period, codes) {
    var key = [from, period, codes].join('|');
    if (f._np && f._np.key === key) return f._np;
    var r = { key: key };
    try { r.res = NP.roll(XLSX, f.plain, { fileName: f.name, from: from, period: period, clearCodes: codes }); }
    catch (e) { console.error(e); r.err = e.message; }
    f._np = r; return r;
  }
  function npSettings(files) {
    // the next period most of the workbooks lead to, unless it has been changed by hand
    var auto = files.map(function (f) { if (!f._auto) f._auto = npRoll(f, null, null, false); return f._auto.res; }).filter(Boolean);
    var autoFrom = npMost(auto.map(function (r) { return r.newFrom; }));
    var from = state.next.from != null ? state.next.from : autoFrom;
    var period = state.next.period != null ? state.next.period : npMost(auto.map(function (r) { return r.newPeriod; }));
    var days = npMost(auto.map(function (r) { return r.days; })) || 28;
    return { from: from, autoFrom: autoFrom, period: period, days: days, auto: auto };
  }
  function npSave(f, r) {
    var p = (f.encrypted && f.password) ? DEC.encrypt(XLSX.CFB, r.bytes, f.password, f.raw) : Promise.resolve(r.bytes);
    return p.then(function (bytes) { return { name: r.name, bytes: bytes }; });
  }
  function npDownload(name, bytes, type) {
    var a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([bytes], { type: type || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
    a.download = name; document.body.appendChild(a); a.click(); a.remove();
    setTimeout(function () { URL.revokeObjectURL(a.href); }, 5000);
  }
  // the zip writer leaves the files' dates empty (shown as 1980); give them today's
  function npZipTimes(u, d) {
    var dv = new DataView(u.buffer, u.byteOffset, u.byteLength);
    var time = (d.getHours() << 11) | (d.getMinutes() << 5) | (d.getSeconds() >> 1), date = ((d.getFullYear() - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate();
    for (var e = u.length - 22; e >= 0; e--) {
      if (dv.getUint32(e, true) !== 0x06054b50) continue;
      var n = dv.getUint16(e + 10, true), p = dv.getUint32(e + 16, true);
      for (var i = 0; i < n && p + 46 <= u.length && dv.getUint32(p, true) === 0x02014b50; i++) {
        dv.setUint16(p + 12, time, true); dv.setUint16(p + 14, date, true);
        var loc = dv.getUint32(p + 42, true);
        if (dv.getUint32(loc, true) === 0x04034b50) { dv.setUint16(loc + 10, time, true); dv.setUint16(loc + 12, date, true); }
        p += 46 + dv.getUint16(p + 28, true) + dv.getUint16(p + 30, true) + dv.getUint16(p + 32, true);
      }
      break;
    }
    return u;
  }
  function renderNext(out) {
    var files = nextFiles();
    $('#fileTabs').hidden = true;
    $('#empty').hidden = files.length > 0;
    drop.classList.toggle('compact', files.length > 0);
    if (!files.length) { out.innerHTML = ''; return; }
    var ready = files.filter(function (f) { return f.status === 'done'; });
    var busy = files.some(function (f) { return f.status === 'loading'; });
    var S = npSettings(ready), codes = state.next.codes;
    var to = S.from == null ? null : S.from + (S.days - 1) * 86400000;
    var good = 0;
    var rows = files.map(function (f) {
      var au = f._auto && f._auto.res, r = null;
      if (f.status === 'done' && S.from != null) {
        // the worked-out dates are the ones in use: no need to make the workbook again
        if (au && au.newFrom === S.from && au.newPeriod === S.period && !codes) { r = f._np = f._auto; } else r = npRoll(f, S.from, S.period, codes);
      }
      var x = r && r.res;
      var status = f.status === 'error' ? '<span class="sev err">' + esc(f.error) + '</span>' : f.status === 'loading' ? '<span class="muted">' + (f.encrypted ? 'Waiting for the password…' : 'Reading…') + '</span>' : r && r.err ? '<span class="sev err">' + esc(r.err) + '</span>' : '';
      var notes = [];
      if (x) {
        good++;
        if (au && au.newFrom !== S.autoFrom) notes.push('This workbook was for ' + npRange(x.from, x.to) + ', not the same period as the others. It still gets the dates above.');
        if (x.oddHeadings) notes.push('Some day headings did not match the rest. They all show the new dates now.');
        if (x.counts.formulasLeft) notes.push(x.counts.formulasLeft + ' day heading' + (x.counts.formulasLeft === 1 ? ' is a formula and was' : 's are formulas and were') + ' left as they are.');
        if (f.encrypted && !f.password) notes.push('The password could not be kept, so the new file has none.');
      }
      var ch = x ? [x.counts.dates + ' day heading' + (x.counts.dates === 1 ? '' : 's'),
        x.counts.hol + ' holiday hours', x.counts.memo + ' memo amount' + (x.counts.memo === 1 ? '' : 's'), x.counts.comments + ' comment' + (x.counts.comments === 1 ? '' : 's')]
        .concat(codes ? [x.counts.codes + ' day code' + (x.counts.codes === 1 ? '' : 's') + (x.counts.codes ? ' (' + Object.keys(x.codes).map(function (k) { return x.codes[k] + ' ' + k; }).join(', ') + ')' : '')] : []) : [];
      return '<tr><td><b>' + esc(f.name) + '</b>' + (status ? '<div>' + status + '</div>' : '') + (x ? '<div class="muted small">' + esc(npRange(x.from, x.to)) + (x.period != null ? ' &middot; Period ' + x.period : '') + '</div>' : '') + '</td>' +
        '<td>' + (x ? '<b>' + esc(x.name) + '</b><div class="muted small">' + esc(npRange(x.newFrom, x.newTo)) + (f.encrypted && f.password ? ' &middot; same password' : '') + '</div>' : '') + '</td>' +
        '<td class="small">' + (x ? 'Changed: ' + ch.join(' &middot; ') : '') + (notes.length ? '<ul class="notes">' + notes.map(function (n) { return '<li>' + esc(n) + '</li>'; }).join('') + '</ul>' : '') + '</td>' +
        '<td class="no-print">' + (x ? '<button class="btn" type="button" data-npdl="' + f.id + '">Download</button>' : '') + '</td>' +
        '<td class="no-print"><button class="iconbtn" type="button" data-npdel="' + f.id + '" aria-label="Remove ' + esc(f.name) + '">&times;</button></td></tr>';
    }).join('');
    out.innerHTML = '<div class="card combine nextp">' +
      '<div class="sick-head"><div><h2>Next period</h2><div class="muted">' + files.length + ' workbook' + (files.length === 1 ? '' : 's') + (S.from != null ? ' &middot; becomes ' + esc(npRange(S.from, to)) : '') + '</div></div>' +
        '<span class="grow"></span><button class="btn primary" type="button" data-act="npall"' + (busy || !good ? ' disabled' : '') + '>Download all (' + good + ') as one .zip</button></div>' +
      '<div class="np-set">' +
        '<label>Period <input type="number" min="1" max="13" id="npPeriod" value="' + (S.period != null ? S.period : '') + '"></label>' +
        '<label>First day <input type="date" id="npFrom" value="' + (S.from != null ? NP.iso(S.from) : '') + '"></label>' +
        '<span class="muted">to ' + (to != null ? esc(npDate(to, 'w')) : '?') + '</span>' +
        (state.next.from != null || state.next.period != null ? '<button class="linkbtn" type="button" data-act="npauto">Back to the worked-out dates</button>' : '') +
        '<label class="np-codes"><input type="checkbox" id="npCodes"' + (codes ? ' checked' : '') + '> Also empty day boxes that hold a letter (H, S, SSP, ML, PL…)</label>' +
      '</div>' +
      '<div class="table-wrap"><table class="tbl"><thead><tr><th>This period\'s workbook</th><th>Next period\'s workbook</th><th>What changes</th><th class="no-print"></th><th class="no-print"></th></tr></thead><tbody>' + rows + '</tbody></table></div>' +
      '<p class="muted small">Only the Client tab changes. Hours, rates, people, formulas, formatting and the other tabs stay as they are. Figures that used the holiday hours or memo amounts (holiday pay, totals, the Summary tab) are worked out again, and Excel works everything out again when the file is opened.</p>' +
      '</div>';
    $$('[data-npdel]', out).forEach(function (b) { b.addEventListener('click', function () { removeFile(b.dataset.npdel); }); });
    var pIn = $('#npPeriod', out), dIn = $('#npFrom', out), cIn = $('#npCodes', out);
    pIn.addEventListener('change', function () { var n = parseInt(pIn.value, 10); state.next.period = n >= 1 && n <= 13 ? n : null; render(); });
    dIn.addEventListener('change', function () { var t = Date.parse(dIn.value + 'T00:00:00Z'); state.next.from = isNaN(t) ? null : t; render(); });
    cIn.addEventListener('change', function () { state.next.codes = cIn.checked; render(); });
    var au = $('[data-act="npauto"]', out); if (au) au.addEventListener('click', function () { state.next.from = null; state.next.period = null; render(); });
    $$('[data-npdl]', out).forEach(function (b) {
      b.addEventListener('click', function () {
        var f = files.filter(function (x) { return x.id === b.dataset.npdl; })[0];
        b.disabled = true; b.textContent = f.encrypted ? 'Adding the password…' : 'Preparing…';
        npSave(f, f._np.res).then(function (o) { npDownload(o.name, o.bytes); }).catch(function (e) { toast('Could not make the workbook: ' + e.message); })
          .then(function () { b.disabled = false; b.textContent = 'Download'; });
      });
    });
    var all = $('[data-act="npall"]', out);
    if (all) all.addEventListener('click', function () {
      all.disabled = true; all.textContent = 'Preparing…';
      var list = files.filter(function (f) { return f._np && f._np.res && f.status === 'done'; });
      list.reduce(function (p, f) { return p.then(function (acc) { return npSave(f, f._np.res).then(function (o) { acc.push(o); return acc; }); }); }, Promise.resolve([]))
        .then(function (outs) {
          var z = XLSX.CFB.utils.cfb_new(), used = {};
          outs.forEach(function (o) { var n = o.name, i = 1; while (used[n.toLowerCase()]) n = o.name.replace(/(\.[^.]+)$/, ' (' + (++i) + ')$1'); used[n.toLowerCase()] = 1; XLSX.CFB.utils.cfb_add(z, n, o.bytes, { mt: new Date() }); });
          var zip = npZipTimes(new Uint8Array(XLSX.CFB.write(z, { fileType: 'zip', type: 'array', compression: true })), new Date());
          npDownload((S.period != null ? 'Period ' + S.period + ' ' : 'Next period ') + 'workbooks.zip', zip, 'application/zip');
        }).catch(function (e) { toast('Could not make the zip: ' + e.message); })
        .then(function () { all.disabled = false; all.textContent = 'Download all (' + good + ') as one .zip'; });
    });
  }

  function renderSick(out) {
    $('#empty').hidden = true; $('#fileTabs').hidden = true; drop.hidden = true;
    var ps = sickPeriods();
    if (!state.sickPeriod || ps.indexOf(state.sickPeriod) < 0) state.sickPeriod = ps[0] || null;
    if (!ps.length) {
      out.innerHTML = '<div class="card sick-empty"><h2>Sickness to send to payroll</h2><p>Nothing yet. Every workbook you check on the <a href="#check">Site checker</a> adds its sick days (S and SSP) here, so by the end of the period this page lists everyone\'s sickness from all your sheets.</p></div>';
      return;
    }
    var pk = state.sickPeriod, d = sickLoad(pk), rows = sickRows(d, pk), books = Object.keys(d.books).sort();
    d.sent = d.sent || {};
    var sent = rows.filter(function (x) { return d.sent[x.key]; }).length;
    var total = rows.reduce(function (t, x) { return t + x.dates.length + x.undated; }, 0);
    out.innerHTML = '<div class="sick-periods no-print" role="tablist" aria-label="Period">' + ps.map(function (x) {
        return '<button type="button" role="tab" class="chip' + (x === pk ? ' on' : '') + '" aria-selected="' + (x === pk) + '" data-sickperiod="' + x + '">' + esc(sickPeriodLabel(x, true)) + '</button>';
      }).join('') + '</div>' +
      '<div class="card sick">' +
      '<div class="sick-head"><div><h2>Sickness to send to payroll</h2><div class="muted">' + esc(sickPeriodLabel(pk)) + ' &middot; ' + books.length + ' workbook' + (books.length === 1 ? '' : 's') + ' checked &middot; ' + rows.length + ' ' + (rows.length === 1 ? 'person' : 'people') + ', ' + total + ' sick day' + (total === 1 ? '' : 's') + '</div></div>' +
        '<span class="grow"></span>' + (pk === ps[0] ? '<span class="sev ok no-print">Current period</span>' : '<span class="sev no-print">Earlier period</span>') +
        '<button class="btn no-print" type="button" data-act="sickxlsx">Download Excel</button><button class="btn primary no-print" type="button" data-act="sickprint">Print</button></div>' +
      '<div class="sick-books no-print">' + books.map(function (bk) {
        var b = d.books[bk];
        return '<span class="sick-book" title="' + esc(b.file) + '"><b>' + esc(bk) + '</b> ' + b.people.length + ' sick &middot; checked ' + esc(fmtDate(b.at)) + ' <button class="iconbtn" type="button" data-sickdel="' + esc(bk) + '" aria-label="Remove ' + esc(bk) + '">&times;</button></span>';
      }).join('') + '<span class="muted small">Check each site\'s workbook on the Site checker and it is added here. Checking it again replaces it.</span></div>' +
      (rows.length ? '<div class="table-wrap"><table class="tbl sicktbl"><thead><tr><th>Emp No</th><th>Name</th><th>Site</th><th>Sick spells (calendar days)</th><th class="num">Days sick</th><th class="num">SSP &pound;</th><th>Code</th><th>Sick note</th><th class="no-print">Sent</th><th class="print-only">Sent</th></tr></thead><tbody>' +
        rows.map(function (x) {
          var dates = x.spells.map(function (sp) { return spellText(sp); });
          if (x.undated) dates.push(x.undated + ' undated cell(s)');
          var note = x.fitNote ? 'Sick note needed (more than ' + x.noteDays + ' calendar days)' : 'Self-certify';
          return '<tr class="' + (d.sent[x.key] ? 'rowok' : x.fitNote ? 'rowwarn' : '') + '"><td>' + esc(x.empNo) + '</td><td>' + esc(x.name) + '</td><td>' + x.sites.map(esc).join('<br>') + '</td><td>' + dates.map(esc).join('<br>') + '</td>' +
            '<td class="num">' + (x.dates.length + x.undated) + '</td><td class="num" title="' + esc(sspTip(x.sspCalc)) + '">' + x.sspCalc.amount.toFixed(2) + (x.sspCalc.notes.length || x.sspCalc.capped ? '*' : '') + '</td><td>' + esc(x.codes.join(', ')) + '</td><td class="small">' + esc(note) + '</td>' +
            '<td class="no-print"><label class="tick"><input type="checkbox" data-sicksent="' + esc(x.key) + '"' + (d.sent[x.key] ? ' checked' : '') + '> ' + (d.sent[x.key] ? esc(fmtDate(d.sent[x.key])) : '') + '</label></td><td class="print-only"><span class="tickbox"></span></td></tr>';
        }).join('') + '</tbody></table></div>' +
        '<p class="muted small sick-foot">' + sent + ' of ' + rows.length + ' sent to payroll.</p>'
        : '<div class="none"><b>No sickness</b>None of the workbooks checked for this period has S or SSP days.</div>') +
      '</div>';
    $$('[data-sickperiod]', out).forEach(function (b) { b.addEventListener('click', function () { state.sickPeriod = b.dataset.sickperiod; render(); }); });
    $$('[data-sickdel]', out).forEach(function (b) { b.addEventListener('click', function () { delete d.books[b.dataset.sickdel]; sickSave(pk, d); render(); }); });
    $$('[data-sicksent]', out).forEach(function (cb) { cb.addEventListener('change', function () { if (cb.checked) d.sent[cb.dataset.sicksent] = Date.now(); else delete d.sent[cb.dataset.sicksent]; sickSave(pk, d); render(); }); });
    $('[data-act="sickprint"]', out).addEventListener('click', function () { window.print(); });
    $('[data-act="sickxlsx"]', out).addEventListener('click', function () {
      var aoa = [['Sickness to send to payroll', sickPeriodLabel(pk).replace(/·/g, '-')], [], ['Emp No', 'Name', 'Site', 'Sick spells (calendar days)', 'Days sick', 'SSP £', 'How SSP was worked out', 'Code', 'Sick note', 'Each sick date']];
      rows.forEach(function (x) {
        aoa.push([x.empNo, x.name, x.sites.join(', '), x.spells.map(spellText).join('; '), x.dates.length + x.undated, x.sspCalc.amount, sspTip(x.sspCalc).replace(/\n/g, '; '), x.codes.join(', '), x.fitNote ? 'Sick note needed (more than ' + x.noteDays + ' calendar days)' : 'Self-certify',
          x.dates.map(function (ds) { return ds.split('-').reverse().join('/'); }).join(', ')]);
      });
      var wb = XLSX.utils.book_new(), ws = XLSX.utils.aoa_to_sheet(aoa);
      ws['!cols'] = [{ wch: 10 }, { wch: 28 }, { wch: 28 }, { wch: 36 }, { wch: 6 }, { wch: 9 }, { wch: 60 }, { wch: 8 }, { wch: 32 }, { wch: 60 }];
      XLSX.utils.book_append_sheet(wb, ws, 'Sickness');
      XLSX.writeFile(wb, 'Sickness to send to payroll - ' + sickPeriodLabel(pk).replace(/[–·]/g, '-').replace(/\s+/g, ' ') + '.xlsx');
    });
  }

  // ---------- sheet view ----------
  function panelSheet(f, p) {
    var R = f.result, wb = f.wb;
    var name = f.ui.sheet && wb.Sheets[f.ui.sheet] ? f.ui.sheet : R.clientName;
    var ws = wb.Sheets[name];
    var sheetsWithRef = wb.SheetNames.filter(function (n) { return wb.Sheets[n] && wb.Sheets[n]['!ref']; });
    p.innerHTML = '<div class="sheet-tools"><label class="field" style="flex-direction:row;align-items:center;gap:8px">Tab <select class="sheetSel">' +
      sheetsWithRef.map(function (n) { return '<option' + (n === name ? ' selected' : '') + '>' + esc(n) + '</option>'; }).join('') + '</select></label>' +
      '<div class="legend"><span><i style="background:var(--fail-soft);box-shadow:inset 0 0 0 2px var(--fail)"></i>Error</span><span><i style="background:var(--rev-soft);box-shadow:inset 0 0 0 2px var(--rev-line)"></i>HR review</span><span><i style="background:var(--accent);opacity:.55;border-radius:50%;width:6px;height:6px;vertical-align:1px"></i>Formula cell</span></div>' +
      '<span class="muted small">Hover a red cell to see the problem. Click an issue on the Issues tab to jump here.</span></div><div class="grid-wrap"></div>';
    $('.sheetSel', p).addEventListener('change', function (e) { f.ui.sheet = e.target.value; f.ui.focus = null; panelSheet(f, p); });
    if (!ws || !ws['!ref']) { $('.grid-wrap', p).innerHTML = '<div class="none">This tab is empty.</div>'; return; }
    var rng = XLSX.utils.decode_range(ws['!ref']);
    var maxR = Math.min(rng.e.r, rng.s.r + 1500), maxC = Math.min(rng.e.c, 120);
    var marks = {};
    R.issues.forEach(function (i) { if (i.sheet === name && i.r != null && i.c != null) { var k = i.r + ',' + i.c; (marks[k] = marks[k] || []).push(i); } });
    var kinds = {};
    if (name === R.clientName && R.rowKinds) R.rowKinds.forEach(function (x) { kinds[x.r] = x.kind; });
    var hdrRows = name === R.clientName ? (R.layout ? R.layout.headerRows : []) : [];
    var h = ['<table class="grid"><thead><tr><th></th>'];
    for (var c = 0; c <= maxC; c++) h.push('<th>' + XLSX.utils.encode_col(c) + '</th>');
    h.push('</tr></thead><tbody>');
    for (var r = 0; r <= maxR; r++) {
      var rowCls = kinds[r] ? 'k-' + kinds[r] : (hdrRows.indexOf(r + 1) >= 0 ? 'hdr' : '');
      h.push('<tr class="' + rowCls + '"><th>' + (r + 1) + '</th>');
      for (c = 0; c <= maxC; c++) {
        var cell = ws[XLSX.utils.encode_cell({ r: r, c: c })];
        var cls = [], title = '';
        var v = '';
        if (cell && cell.v !== undefined && cell.v !== null) {
          if (cell.v instanceof Date) v = cell.v.toLocaleDateString('en-GB', { day: '2-digit', month: 'short' });
          else if (cell.t === 'n') { v = Math.abs(cell.v - Math.round(cell.v)) > 1e-9 ? cell.v.toFixed(2) : String(cell.v); cls.push('n'); }
          else if (cell.t === 's') v = cell.v.replace(/^\s+|\s+$/g, function (m) { return new Array(m.length + 1).join('\u2423'); });
          else v = cell.w || String(cell.v);
        }
        if (cell && cell.f) { cls.push('f'); title = '=' + cell.f; }
        var m = marks[r + ',' + c];
        if (m) { cls.push(m.some(function (x) { return x.sev === 'error'; }) ? 'e' : 'r'); title = m.map(function (x) { return x.msg; }).join('\n') + (title ? '\n\n' + title : ''); }
        h.push('<td id="' + f.id + '-' + r + '-' + c + '" class="' + cls.join(' ') + '"' + (title ? ' title="' + esc(title) + '"' : '') + '>' + esc(v) + '</td>');
      }
      h.push('</tr>');
    }
    h.push('</tbody></table>');
    $('.grid-wrap', p).innerHTML = h.join('');
    if (f.ui.focus && f.ui.focus.r != null) {
      var td = document.getElementById(f.id + '-' + f.ui.focus.r + '-' + (f.ui.focus.c || 0));
      if (td) {
        var wrap = $('.grid-wrap', p);
        wrap.scrollTop = Math.max(0, td.offsetTop - wrap.clientHeight / 2);
        wrap.scrollLeft = Math.max(0, td.offsetLeft - wrap.clientWidth / 2);
        td.classList.add('flash');
        $('.grid-wrap', p).scrollIntoView({ block: 'nearest' });
      }
    }
  }

  // ---------- sites ----------
  function panelSites(f, p) {
    var R = f.result;
    var rows = R.sites.map(function (s) {
      return '<tr><td>' + esc(s.site) + '</td><td class="num">' + s.headcount + '</td><td class="num">' + hrs(s.hours) + '</td><td class="num">' + hrs(s.holHours) + '</td><td class="num">' + money(s.pay) + '</td><td class="num">' + money(s.holPay) + '</td><td class="num"><b>' + money(s.gross) + '</b></td></tr>';
    }).join('');
    var T = R.totals;
    p.innerHTML = '<div class="table-wrap"><table class="tbl"><thead><tr><th>Site</th><th class="num">Employees</th><th class="num">Hours</th><th class="num">Holiday hrs</th><th class="num">Basic pay</th><th class="num">Holiday pay</th><th class="num">Gross pay</th></tr></thead><tbody>' + rows +
      '<tr><td><b>All sites</b></td><td class="num"><b>' + T.headcount + '</b></td><td class="num"><b>' + hrs(T.hours) + '</b></td><td class="num"><b>' + hrs(T.holHours) + '</b></td><td class="num"><b>' + money(T.pay) + '</b></td><td class="num"><b>' + money(T.holPay) + '</b></td><td class="num"><b>' + money(T.gross) + '</b></td></tr></tbody></table></div>' +
      '<h3 style="margin:18px 0 8px;font-size:14.5px">Monthly total columns (from ' + esc(R.clientName) + ')</h3>' +
      '<div class="table-wrap"><table class="tbl"><thead><tr><th>Column</th><th>Header</th><th class="num">Total</th><th>Summary column</th></tr></thead><tbody>' +
      (R.monthlyTotals || []).map(function (m, i) {
        var sm = (R.summaryMap || [])[i];
        var isH = m.kind === 'hrs' || m.kind === 'holhrs';
        return '<tr><td><span class="cellref">' + m.col + '</span></td><td>' + esc(m.header) + '</td><td class="num">' + (isH ? hrs(m.value) : money(m.value)) + '</td><td>' + (sm && sm.summary ? '<span class="cellref">' + esc(R.summaryName) + '!' + sm.summary + '</span> ' + esc(sm.summaryHeader) : '<span class="sev error">not matched</span>') + '</td></tr>';
      }).join('') + '</tbody></table></div>';
  }

  // ---------- layout ----------
  function panelLayout(f, p) {
    var R = f.result, L = R.layout;
    if (!L) { p.innerHTML = '<div class="none">No layout could be read.</div>'; return; }
    p.innerHTML = '<div class="two"><div class="box"><h3>What the checker found</h3><dl class="kv">' +
      kv('Client tab', R.clientName) + kv('Summary tab', (R.summaryName || 'not found') + (R.summaryMode ? ' (' + R.summaryMode + ')' : '')) +
      kv('Header rows', L.headerRows.join(', ')) + kv('Employee rows start', 'Row ' + L.dataStartRow) + kv('Employees found', L.employeeRows) +
      kv('Cost centre', L.costCol || 'none') + kv('Employee no.', L.empCol || 'not found') + kv('Name', L.nameCol || 'not found') + kv('Rate', L.rateCol || 'not found') +
      kv('Holiday hours / rate / pay', [L.holidayInputCol, L.holidayRateCol, L.holidayPayCol].map(function (x) { return x || '—'; }).join(' / ')) + kv('Memo', L.memoCol || 'none') + kv('Redundancy', L.redundancyCol || 'none') +
      kv('Sites', (L.blocks || []).map(function (b) { return (b.site || 'unnamed') + ' (header row ' + b.headerRow + ')'; }).join(', ')) + kv('Unused template rows', L.emptyRows || 0) +
      kv('Total rows', L.totalRows.map(function (t) { return t.row + ' (' + t.label + ')'; }).join(', ') || 'none') +
      '</dl></div><div class="box"><h3>Weeks</h3><div class="table-wrap"><table class="tbl"><thead><tr><th>Week</th><th>Days</th><th>Columns</th><th>Totals</th></tr></thead><tbody>' +
      L.weeks.map(function (w) { return '<tr><td>' + w.n + '</td><td>' + w.days + '</td><td>' + w.from + '–' + w.to + '</td><td>' + esc(w.summary) + '</td></tr>'; }).join('') +
      '</tbody></table></div><h3 style="margin-top:14px">Monthly total columns</h3><div class="table-wrap"><table class="tbl"><thead><tr><th>Col</th><th>Header</th><th>Treated as</th></tr></thead><tbody>' +
      L.monthly.map(function (m) { return '<tr><td>' + m.col + '</td><td>' + esc(m.header) + '</td><td>' + esc(m.kind) + '</td></tr>'; }).join('') +
      '</tbody></table></div></div></div>' +
      '<h3 style="margin:18px 0 8px;font-size:14.5px">All recognised columns</h3><div class="table-wrap"><table class="tbl"><thead><tr><th>Col</th><th>Header</th><th>Role</th><th>Formula expected</th></tr></thead><tbody>' +
      L.columns.map(function (c) { return '<tr><td><span class="cellref">' + c.col + '</span></td><td>' + esc(c.header) + '</td><td>' + esc(c.role) + '</td><td>' + (c.formula ? 'Yes' : '') + '</td></tr>'; }).join('') +
      '</tbody></table></div><p class="muted small" style="margin-top:10px">If a column is missing or wrong, set it in <button type="button" class="linkbtn" id="openSet">Settings</button>. Settings are remembered in this browser.</p>';
    $('#openSet', p).addEventListener('click', openSettings);
    function kv(k, v) { return '<dt>' + esc(k) + '</dt><dd>' + esc(v) + '</dd>'; }
  }

  // ---------- sign-off ----------
  function panelSignoff(f, p, out) {
    var R = f.result, T = R.totals;
    var rec = f.signed;
    var guessSite = R.sites.filter(function (s) { return s.site !== '(All staff)'; }).map(function (s) { return s.site; }).join(', ') || f.name.replace(/\.[^.]+$/, '').replace(/_/g, ' ');
    var guessPeriod = R.dateRange ? fmtDate(R.dateRange.from) + ' – ' + fmtDate(R.dateRange.to) : '';
    var lines = [['Employees', T.headcount], ['Total hours', hrs(T.hours)], ['Holiday hours', hrs(T.holHours)], ['Basic pay', money(T.pay)], ['Holiday pay', money(T.holPay)], ['Gross pay', money(T.gross)]]
      .concat((R.monthlyTotals || []).map(function (m) { return [m.header + ' (' + m.col + ')', (m.kind === 'hrs' || m.kind === 'holhrs') ? hrs(m.value) : money(m.value)]; }));
    p.innerHTML = '<div class="signoff"><div class="strip"><div class="strip-head"><b>Figures to freeze</b><span class="sev ' + (R.pass ? 'ok' : 'error') + '">' + (R.pass ? 'ALL PASS' : R.errorCount + ' errors') + '</span></div><table>' +
      lines.map(function (l) { return '<tr><td>' + esc(l[0]) + '</td><td>' + esc(l[1]) + '</td></tr>'; }).join('') + '</table></div>' +
      '<div>' + (rec ? stampHtml(rec) :
        '<form class="sform"><div class="grid2" style="margin-top:0">' +
          '<label class="field"><span>Site / contract</span><input name="site" required value="' + esc(guessSite) + '"></label>' +
          '<label class="field"><span>Pay period</span><input name="period" required value="' + esc(guessPeriod) + '" placeholder="e.g. Period 1, 7 Mar – 3 Apr"></label>' +
          '<label class="field"><span>Checked by</span><input name="by" required placeholder="Your name or initials" value="' + esc(store.getItem('payrollcheck.by') || '') + '"></label>' +
          '<label class="field"><span>Holiday forms</span><input name="forms" readonly value="' + esc(formsText(f)) + '" title="Tick forms on the Holiday dates tab"></label>' +
        '</div><label class="field"><span>Notes (optional)</span><input name="notes" placeholder="e.g. SSP for Femi agreed with HR"></label>' +
        (R.pass ? '' : '<label class="check"><input type="checkbox" name="override"> Sign off anyway with ' + R.errorCount + ' known error' + (R.errorCount > 1 ? 's' : '') + ' (the record will say so)</label>') +
        '<div class="dlg-actions" style="justify-content:flex-start"><button class="btn primary" type="submit"' + (R.pass ? '' : ' disabled') + '>Freeze &amp; sign off</button></div>' +
        '<p class="muted small">Freezing saves these figures, the file fingerprint and your name to the sign-off history. Rolling into the next period won\'t change them.</p></form>') +
      '</div></div>';
    var form = $('.sform', p);
    if (!form) return;
    var ov = form.elements.override, btn = $('button[type=submit]', form);
    if (ov) ov.addEventListener('change', function () { btn.disabled = !ov.checked; });
    form.addEventListener('submit', function (e) {
      e.preventDefault();
      var el = form.elements;
      store.setItem('payrollcheck.by', el.by.value.trim());
      var record = {
        id: 'S' + Date.now().toString(36), signedAt: new Date().toISOString(), site: el.site.value.trim(), period: el.period.value.trim(), checkedBy: el.by.value.trim(),
        holidayForms: el.forms.value, notes: el.notes.value.trim(), file: f.name, sha256: f.sha256 || '', status: R.pass ? 'ALL PASS' : 'SIGNED WITH ISSUES',
        errors: R.errorCount, reviews: R.reviewCount, headcount: T.headcount, hours: round(T.hours), holHours: round(T.holHours), pay: round(T.pay), holPay: round(T.holPay), gross: round(T.gross),
        monthly: (R.monthlyTotals || []).map(function (m) { return { col: m.col, header: m.header, value: round(m.value) }; }),
        sites: R.sites.map(function (s) { return { site: s.site, headcount: s.headcount, hours: round(s.hours), gross: round(s.gross) }; })
      };
      var hist = loadHist(); hist.unshift(record); saveHist(hist);
      f.signed = record;
      toast('Signed off and saved to history');
      renderResult(f, out);
      f.ui.tab = 'signoff'; showTab(f, out);
    });
  }
  function round(n) { return Math.round(n * 100) / 100; }
  function formsText(f) {
    var st = formsStatus(f);
    if (!st.people && !st.extra) return 'No holiday this period';
    return st.got + ' of ' + st.people + ' forms ticked' + (st.extra ? ', ' + st.extra + ' form(s) not on the spreadsheet' : '');
  }
  function stampHtml(rec) {
    return '<div class="stamp' + (rec.status === 'ALL PASS' ? '' : ' override') + '"><b>' + (rec.status === 'ALL PASS' ? '✔ SIGNED OFF — ALL PASS' : '⚠ SIGNED OFF WITH ' + rec.errors + ' KNOWN ERRORS') + '</b>' +
      '<div>' + esc(rec.site) + ' · ' + esc(rec.period) + '</div><div>By ' + esc(rec.checkedBy) + ' on ' + fmtDateTime(rec.signedAt) + '</div>' +
      (rec.holidayForms ? '<div>Holiday forms: ' + esc(rec.holidayForms) + '</div>' : '') + (rec.notes ? '<div>Notes: ' + esc(rec.notes) + '</div>' : '') +
      '<div style="margin-top:6px">File: ' + esc(rec.file) + '</div>' + (rec.sha256 ? '<div>Fingerprint: <code>' + rec.sha256 + '</code></div>' : '') + '</div>' +
      '<p class="muted small">Find this in Sign-off history. The fingerprint changes if anyone edits the workbook after sign-off.</p>';
  }

  // ---------- report ----------
  function downloadReport(f) {
    var R = f.result, T = R.totals, U = XLSX.utils, wb = U.book_new();
    var cats = {}; PC.CATEGORIES.forEach(function (c) { cats[c.id] = c.label; });
    var top = [
      ['Payroll Check report'], [],
      ['Result', R.pass ? 'ALL PASS' : 'ISSUES FOUND'], ['Errors', R.errorCount], ['HR items to review', R.reviewCount],
      ['Workbook', f.name], ['File fingerprint (SHA-256)', f.sha256 || ''], ['Checked at', fmtDateTime(Date.now())],
      ['Period', R.dateRange ? fmtDate(R.dateRange.from) + ' – ' + fmtDate(R.dateRange.to) : ''], [],
      ['Employees', T.headcount], ['Total hours', round(T.hours)], ['Holiday hours', round(T.holHours)], ['Basic pay', round(T.pay)], ['Holiday pay', round(T.holPay)], ['Gross pay', round(T.gross)], [],
      ['Check', 'Errors', 'To review', 'Status']
    ].concat(PC.CATEGORIES.map(function (c) { var b = R.byCategory[c.id]; return [c.label, b.errors, b.reviews, b.errors ? 'FAIL' : 'PASS']; }));
    if (f.signed) top.push([], ['Signed off by', f.signed.checkedBy], ['Signed off at', fmtDateTime(f.signed.signedAt)], ['Site', f.signed.site], ['Pay period', f.signed.period], ['Holiday forms', f.signed.holidayForms], ['Notes', f.signed.notes]);
    var s1 = U.aoa_to_sheet(top); s1['!cols'] = [{ wch: 28 }, { wch: 40 }, { wch: 12 }, { wch: 10 }];
    U.book_append_sheet(wb, s1, 'Result');
    var iss = [['Severity', 'Check', 'Tab', 'Cell', 'Employee / row', 'Problem', 'How to fix', 'Done']].concat(R.issues.map(function (i) { return [i.sev === 'error' ? 'Error' : 'Review', cats[i.cat] || i.cat, i.sheet, i.cell, i.who, i.msg, i.detail, '']; }));
    var s2 = U.aoa_to_sheet(iss); s2['!cols'] = [{ wch: 9 }, { wch: 20 }, { wch: 10 }, { wch: 8 }, { wch: 24 }, { wch: 70 }, { wch: 60 }, { wch: 6 }];
    U.book_append_sheet(wb, s2, 'Issues');
    var emp = [['Row', 'Emp No', 'Name', 'Site', 'Rate', 'Hours', 'Holiday hrs', 'H days', 'S days', 'Basic pay', 'Holiday pay', 'Gross pay']].concat(R.employees.map(function (e) { return [e.r + 1, e.empNo, e.name, e.site || '', e.rate, round(e.hours), round(e.holHours), e.hDays, e.sDays || 0, round(e.pay), round(e.holPay), round(e.gross)]; }));
    U.book_append_sheet(wb, U.aoa_to_sheet(emp), 'Employees');
    var sites = [['Site', 'Employees', 'Hours', 'Holiday hrs', 'Basic pay', 'Holiday pay', 'Gross pay']].concat(R.sites.map(function (s) { return [s.site, s.headcount, round(s.hours), round(s.holHours), round(s.pay), round(s.holPay), round(s.gross)]; }));
    U.book_append_sheet(wb, U.aoa_to_sheet(sites), 'Sites');
    XLSX.writeFile(wb, 'Payroll check - ' + f.name.replace(/\.[^.]+$/, '') + '.xlsx');
  }

  // ---------- settings ----------
  var setDlg = $('#dlgSettings'), setForm = $('#setForm');
  function openSettings() {
    Object.keys(PC.DEFAULT_CONFIG).forEach(function (k) { if (setForm.elements[k]) setForm.elements[k].value = state.cfg[k]; });
    setDlg.showModal();
  }
  $('#btnSettings').addEventListener('click', openSettings);
  $('#setCancel').addEventListener('click', function () { setDlg.close(); });
  $('#setReset').addEventListener('click', function () { Object.keys(PC.DEFAULT_CONFIG).forEach(function (k) { if (setForm.elements[k]) setForm.elements[k].value = PC.DEFAULT_CONFIG[k]; }); });
  setForm.addEventListener('submit', function (e) {
    e.preventDefault();
    var c = {};
    Object.keys(PC.DEFAULT_CONFIG).forEach(function (k) {
      var el = setForm.elements[k]; if (!el) return;
      c[k] = typeof PC.DEFAULT_CONFIG[k] === 'number' ? (parseFloat(el.value) || PC.DEFAULT_CONFIG[k]) : el.value.trim();
    });
    state.cfg = Object.assign({}, PC.DEFAULT_CONFIG, c);
    saveCfg(state.cfg);
    setDlg.close();
    state.files.forEach(function (f) { if (f.wb) runEntry(f); });
    toast('Settings saved' + (state.files.length ? ' — re-checked' : ''));
  });

  // ---------- history ----------
  var histDlg = $('#dlgHistory');
  $('#btnHistory').addEventListener('click', function () { drawHistory(); histDlg.showModal(); });
  $('#histClose').addEventListener('click', function () { histDlg.close(); });
  function drawHistory() {
    var h = loadHist(), t = $('#histTable');
    if (!h.length) { t.innerHTML = '<tbody><tr><td class="none">No sign-offs yet. Check a workbook, then use <b>Sign off period</b>.</td></tr></tbody>'; return; }
    t.innerHTML = '<thead><tr><th>Signed</th><th>Site</th><th>Period</th><th>Status</th><th class="num">Staff</th><th class="num">Hours</th><th class="num">Holiday hrs</th><th class="num">Gross pay</th><th>By</th><th>File / fingerprint</th><th></th></tr></thead><tbody>' +
      h.map(function (r, i) {
        return '<tr><td>' + fmtDateTime(r.signedAt) + '</td><td>' + esc(r.site) + '</td><td>' + esc(r.period) + '</td><td><span class="sev ' + (r.status === 'ALL PASS' ? 'ok' : 'review') + '">' + esc(r.status) + '</span></td>' +
          '<td class="num">' + r.headcount + '</td><td class="num">' + hrs(r.hours) + '</td><td class="num">' + hrs(r.holHours) + '</td><td class="num">' + money(r.gross) + '</td><td>' + esc(r.checkedBy) + '</td>' +
          '<td><div>' + esc(r.file) + '</div><div class="fix"><code>' + esc((r.sha256 || '').slice(0, 16)) + '</code></div></td><td><button class="iconbtn" data-del="' + i + '" title="Delete this record" aria-label="Delete">&times;</button></td></tr>';
      }).join('') + '</tbody>';
    $$('[data-del]', t).forEach(function (b) {
      b.addEventListener('click', function () {
        var i = +b.dataset.del, hh = loadHist();
        if (!confirm('Delete the sign-off for ' + hh[i].site + ', ' + hh[i].period + '? This cannot be undone unless you have a backup.')) return;
        hh.splice(i, 1); saveHist(hh); drawHistory();
      });
    });
  }
  function histRows() {
    return [['Signed at', 'Site', 'Period', 'Status', 'Errors', 'To review', 'Employees', 'Hours', 'Holiday hours', 'Basic pay', 'Holiday pay', 'Gross pay', 'Checked by', 'Holiday forms', 'Notes', 'File', 'SHA-256']]
      .concat(loadHist().map(function (r) { return [r.signedAt, r.site, r.period, r.status, r.errors, r.reviews, r.headcount, r.hours, r.holHours, r.pay, r.holPay, r.gross, r.checkedBy, r.holidayForms || '', r.notes, r.file, r.sha256]; }));
  }
  function download(name, text, type) { var a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([text], { type: type })); a.download = name; a.click(); setTimeout(function () { URL.revokeObjectURL(a.href); }, 2000); }
  $('#histCsv').addEventListener('click', function () {
    download('payroll-signoffs.csv', histRows().map(function (r) { return r.map(function (v) { v = String(v == null ? '' : v); return /[",\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v; }).join(','); }).join('\r\n'), 'text/csv');
  });
  $('#histXlsx').addEventListener('click', function () { var wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(histRows()), 'Sign-offs'); XLSX.writeFile(wb, 'payroll-signoffs.xlsx'); });
  $('#histJson').addEventListener('click', function () { download('payroll-signoffs-backup-' + new Date().toISOString().slice(0, 10) + '.json', JSON.stringify({ app: 'payroll-check', version: 1, exported: new Date().toISOString(), records: loadHist() }, null, 2), 'application/json'); });
  $('#histImport').addEventListener('change', function (e) {
    var file = e.target.files[0]; if (!file) return;
    file.text().then(function (txt) {
      var data = JSON.parse(txt), recs = Array.isArray(data) ? data : data.records;
      if (!Array.isArray(recs)) throw new Error('bad file');
      var hist = loadHist(), ids = {}; hist.forEach(function (r) { ids[r.id] = 1; });
      var added = 0; recs.forEach(function (r) { if (r && r.id && !ids[r.id]) { hist.push(r); added++; } });
      hist.sort(function (a, b) { return a.signedAt < b.signedAt ? 1 : -1; });
      saveHist(hist); drawHistory(); toast('Restored ' + added + ' record' + (added === 1 ? '' : 's'));
    }).catch(function () { toast('That is not a Payroll Check backup file'); });
    e.target.value = '';
  });

  updateHistCount();
  applyPage();
})();
