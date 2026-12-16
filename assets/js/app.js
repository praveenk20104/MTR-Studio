/*!
 * MTR Studio – user interface
 * Created & Designed by Praveen Kumar · praveenk20104@gmail.com · https://praveenjha.netlify.app/
 */
(function () {
  'use strict';
  const E = window.MTREngine;
  const $ = (s, r) => (r || document).querySelector(s);
  const $$ = (s, r) => Array.from((r || document).querySelectorAll(s));
  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

  const SHEET_COLORS = ['#1F3864', '#2F75B5', '#548235', '#BF8F00'];
  const state = { mode: 'B2C', file: null, det: null, mapping: {}, analysis: null, gstins: [], preview: null, info: null, blob: null, built: false, tab: 0, busy: false, ms: null, buildMs: 0, autoRun: false };

  /* ------------------------------------------------------------ runner */
  const Runner = (() => {
    let worker = null, local = null, useLocal = false, gotMessage = false;
    const listeners = [];
    const emit = (m) => { gotMessage = true; listeners.forEach((fn) => fn(m)); };
    function startWorker() {
      try {
        worker = new Worker('assets/js/worker.js');
        worker.onmessage = (e) => emit(e.data);
        worker.onerror = (e) => {
          e.preventDefault && e.preventDefault();
          if (!gotMessage) { useLocal = true; worker && worker.terminate(); worker = null; listeners.forEach((fn) => fn({ type: 'fallback' })); }
          else emit({ type: 'error', message: 'The background processor stopped unexpectedly. Please try again.' });
        };
      } catch (err) { useLocal = true; }
    }
    function getLocal() { if (!local) local = window.createMTRHost((m) => setTimeout(() => emit(m), 0)); return local; }
    startWorker();
    return {
      on(fn) { listeners.push(fn); },
      send(msg, transfer) {
        if (!useLocal && worker) worker.postMessage(msg, transfer || []);
        else getLocal()(msg);
      },
      get local() { return useLocal; }
    };
  })();

  /* ------------------------------------------------------------ formatting */
  const nf2 = new Intl.NumberFormat('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const nf0 = new Intl.NumberFormat('en-IN', { maximumFractionDigits: 0 });
  const nfR = new Intl.NumberFormat('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 4 });
  const money = (v) => nf2.format(v || 0);
  const int = (v) => nf0.format(v || 0);
  const rate = (v) => (v == null || Number.isNaN(v) ? '' : nfR.format(v));
  const compactINR = (v) => {
    const a = Math.abs(v);
    if (a >= 1e7) return '₹' + (v / 1e7).toFixed(2) + ' Cr';
    if (a >= 1e5) return '₹' + (v / 1e5).toFixed(2) + ' L';
    return '₹' + nf2.format(v);
  };
  const secs = (ms) => (ms < 1000 ? (ms / 1000).toFixed(2) : (ms / 1000).toFixed(1)) + ' s';
  const bytes = (n) => (n > 1048576 ? (n / 1048576).toFixed(1) + ' MB' : Math.max(1, Math.round(n / 1024)) + ' KB');
  function serialToText(v) {
    if (typeof v === 'string') return v;
    if (v == null || Number.isNaN(v)) return '';
    const d = new Date(Math.round((v - 25569) * 86400000));
    const p = (x) => String(x).padStart(2, '0');
    return p(d.getUTCDate()) + '-' + p(d.getUTCMonth() + 1) + '-' + d.getUTCFullYear() + ' ' + p(d.getUTCHours()) + ':' + p(d.getUTCMinutes());
  }

  /* ------------------------------------------------------------ toast */
  let toastT = 0;
  function toast(msg, err) {
    const t = $('#toast');
    t.textContent = msg; t.classList.toggle('err', !!err); t.classList.add('show');
    clearTimeout(toastT); toastT = setTimeout(() => t.classList.remove('show'), err ? 5200 : 3200);
  }

  /* ------------------------------------------------------------ nav + reveal */
  const nav = $('#nav');
  const onScroll = () => nav.classList.toggle('is-scrolled', window.scrollY > 20);
  window.addEventListener('scroll', onScroll, { passive: true }); onScroll();
  $('#year').textContent = new Date().getFullYear();
  if ('IntersectionObserver' in window) {
    const io = new IntersectionObserver((es) => es.forEach((e) => { if (e.isIntersecting) { e.target.classList.add('in'); io.unobserve(e.target); } }), { threshold: 0.12 });
    $$('.feature, .step, .creator, .section__head').forEach((el) => { el.classList.add('reveal'); io.observe(el); });
  }

  /* ------------------------------------------------------------ mode */
  function setMode(m, silent) {
    state.mode = m;
    $$('.seg__btn').forEach((b) => { const on = b.dataset.mode === m; b.classList.toggle('is-active', on); b.setAttribute('aria-selected', on); });
    $('#dropMode').textContent = m;
    $('#modeChip').textContent = m + ' Sales';
    if (state.det) {
      checkTypeWarning();
      renderCheck();
      if (!silent && state.analysis && validMapping()) run();
    }
  }
  $$('.seg__btn').forEach((b) => b.addEventListener('click', () => setMode(b.dataset.mode)));

  /* ------------------------------------------------------------ file input */
  const drop = $('#drop'), input = $('#fileInput');
  drop.addEventListener('keydown', (e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); input.click(); } });
  ['dragenter', 'dragover'].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add('is-over'); }));
  ['dragleave', 'drop'].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.remove('is-over'); }));
  drop.addEventListener('drop', (e) => { const f = e.dataTransfer.files && e.dataTransfer.files[0]; if (f) handleFile(f); });
  input.addEventListener('change', () => { const f = input.files[0]; if (f) handleFile(f); input.value = ''; });
  $('#changeFile').addEventListener('click', () => { document.getElementById('converter').scrollIntoView({ behavior: 'smooth' }); setTimeout(() => input.click(), 350); });
  // dropping anywhere on the page also works
  window.addEventListener('dragover', (e) => e.preventDefault());
  window.addEventListener('drop', (e) => { e.preventDefault(); if (e.target.closest && e.target.closest('#drop')) return; const f = e.dataTransfer.files && e.dataTransfer.files[0]; if (f) handleFile(f); });

  function handleFile(f) {
    if (state.busy) { toast('Please wait – the current file is still processing.'); return; }
    const name = f.name || 'file';
    if (/\.xls$/i.test(name)) { toast('Old .xls format: open it in Excel and "Save As" .xlsx, then upload again.', true); return; }
    if (!/\.(xlsx|xlsm|csv)$/i.test(name)) { toast('Please upload an Excel file (.xlsx, .xlsm) or a .csv MTR report.', true); return; }
    if (f.size === 0) { toast('This file is empty.', true); return; }
    state.file = f; state.det = null; state.analysis = null; state.blob = null; state.built = false; state.tab = 0;
    $('#workspace').hidden = false;
    $('#fileName').textContent = name;
    $('#fileMeta').textContent = bytes(f.size) + ' · reading…';
    $('#checkPanel').hidden = true; $('#results').hidden = true; $('#typeWarn').hidden = true;
    clearError();
    setStep(2);
    showProgress('Opening your workbook…', 'Finding the sheet and header row.', 0, true);
    state.busy = true;
    if (/b2b/i.test(name) && state.mode === 'B2C') setMode('B2B', true);
    else if (/b2c/i.test(name) && state.mode === 'B2B') setMode('B2C', true);
    if (f.size > 120 * 1048576) toast('Large file (' + bytes(f.size) + ') – this can take a little longer.');
    setTimeout(() => document.getElementById('workspace').scrollIntoView({ behavior: 'smooth', block: 'start' }), 60);
    f.arrayBuffer().then((buf) => {
      Runner.send({ type: 'open', buffer: buf, name, mode: state.mode }, [buf]);
    }).catch(() => fail('Could not read this file. Please try again.'));
  }

  /* ------------------------------------------------------------ messages */
  Runner.on((m) => {
    if (m.type === 'fallback') { if (state.file && state.busy) { state.busy = false; handleFile(state.file); } return; }
    if (m.type === 'detected') onDetected(m);
    else if (m.type === 'progress') onProgress(m);
    else if (m.type === 'analyzed') onAnalyzed(m);
    else if (m.type === 'built') onBuilt(m);
    else if (m.type === 'error') fail(m.message);
  });

  function onDetected(m) {
    state.busy = false;
    state.det = m.det; state.colsOpen = null;
    state.mapping = Object.assign({}, m.det.mapping);
    $('#fileMeta').textContent = bytes(state.file.size) + ' · sheet “' + m.det.sheetName + '” · header on row ' + (m.det.headerRow + 1) + ' · ' + m.det.headers.length + ' columns';
    hideProgress();
    checkTypeWarning();
    renderCheck();
    $('#checkPanel').hidden = false;
    if (validMapping()) { run(); } else { setStep(2); toast('Some mandatory columns are missing – see the column check.', true); }
  }

  function checkTypeWarning() {
    const w = $('#typeWarn');
    if (!state.det) { w.hidden = true; return; }
    const looksB2B = state.det.fileLooksB2B;
    if (looksB2B && state.mode === 'B2C') {
      w.innerHTML = '<span>This file has buyer GSTIN columns, so it looks like a <b>B2B</b> report.</span><button class="btn btn--soft" type="button" data-switch="B2B">Switch to B2B</button>';
      w.hidden = false;
    } else w.hidden = true;
    const b = w.querySelector('[data-switch]'); if (b) b.onclick = () => setMode(b.dataset.switch);
  }

  /* ------------------------------------------------------------ column check */
  function validMapping() {
    const p = E.PROFILES[state.mode];
    return p.mandatory.every((f) => state.mapping[f] != null);
  }
  function renderCheck() {
    const p = E.PROFILES[state.mode], F = E.FIELDS, headers = state.det.headers;
    const optHtml = (sel) => '<option value="">— Not in file —</option>' + headers.map((h) => '<option value="' + h.index + '"' + (sel === h.index ? ' selected' : '') + '>' + esc(h.name) + '  ·  col ' + colLetter(h.index) + '</option>').join('');
    const group = (title, sub, fields, kind) => {
      const items = fields.map((f) => {
        const mapped = state.mapping[f] != null;
        const cls = mapped ? 'ok' : (kind === 'mandatory' || kind === 'summary') ? 'miss' : 'opt';
        const tag = mapped ? 'Found' : kind === 'mandatory' ? 'Missing' : kind === 'summary' ? 'Missing' : 'Optional';
        const icon = mapped ? '<svg viewBox="0 0 24 24"><path d="m5 12 4 4 10-10"/></svg>' : (cls === 'miss' ? '<svg viewBox="0 0 24 24"><path d="M7 7l10 10M17 7 7 17"/></svg>' : '<svg viewBox="0 0 24 24"><path d="M6 12h12"/></svg>');
        return '<div class="colitem ' + cls + '"><div class="colitem__top"><span class="st">' + icon + '</span>' + esc(F[f].label) + '<span class="tag">' + tag + '</span></div><div class="select"><select data-field="' + f + '" aria-label="Column for ' + esc(F[f].label) + '">' + optHtml(state.mapping[f]) + '</select></div></div>';
      }).join('');
      return '<div class="colgroup"><h4>' + title + (sub ? ' <em>· ' + sub + '</em>' : '') + '</h4><div class="colgrid">' + items + '</div></div>';
    };
    const found = p.mandatory.filter((f) => state.mapping[f] != null).length;
    const missing = p.mandatory.filter((f) => state.mapping[f] == null).map((f) => F[f].label);
    const sumMissing = p.summary.filter((f) => state.mapping[f] == null).map((f) => F[f].label);
    $('#colGroups').innerHTML =
      group('Mandatory columns', found + ' of ' + p.mandatory.length + ' found', p.mandatory, 'mandatory') +
      group('Needed for summaries', 'HSN Summary & Doc Summary', p.summary, 'summary') +
      group('Optional', 'used when present', p.optional, 'optional');
    const pill = $('#checkPill');
    if (missing.length) { pill.className = 'pill pill--bad'; pill.textContent = missing.length + ' missing'; }
    else { pill.className = 'pill pill--ok'; pill.textContent = 'All ' + p.mandatory.length + ' mandatory columns found'; }
    const hint = $('#checkHint');
    if (missing.length) hint.innerHTML = '<b style="color:var(--rose)">Missing:</b> ' + missing.map(esc).join(', ') + '. Pick the matching column from your file in the boxes above.';
    else if (sumMissing.length) hint.textContent = 'Ready. ' + sumMissing.join(' & ') + ' not found — the related summary sheet will show a note.';
    else hint.textContent = state.mapping.totalTaxAmount == null ? 'Ready. "Total Tax Amount" not found – it will be calculated as Invoice Amount − Tax Exclusive Gross.' : 'Everything looks good.';
    // collapse the panel once everything is mapped (user can expand it)
    const panel = $('#checkPanel'), tg = $('#toggleCols');
    if (missing.length) state.colsOpen = true;
    else if (state.colsOpen == null) state.colsOpen = false;
    panel.classList.toggle('is-collapsed', !state.colsOpen);
    tg.hidden = !!missing.length;
    tg.textContent = state.colsOpen ? 'Hide columns' : 'Review / change columns';
    const btn = $('#runBtn');
    btn.disabled = !!missing.length || state.busy;
    btn.lastChild.textContent = state.analysis ? ' Regenerate report' : ' Generate report';
    $$('#colGroups select').forEach((s) => s.addEventListener('change', () => {
      const v = s.value === '' ? null : +s.value;
      if (v == null) delete state.mapping[s.dataset.field]; else state.mapping[s.dataset.field] = v;
      renderCheck();
    }));
  }
  function colLetter(i) { let s = ''; i += 1; while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = (i - m - 1) / 26; } return s; }
  $('#toggleCols').addEventListener('click', () => { state.colsOpen = !state.colsOpen; renderCheck(); });
  $('#runBtn').addEventListener('click', () => { if (validMapping()) run(); });

  function run() {
    if (state.busy) return;
    state.busy = true; state.built = false; state.blob = null;
    clearError();
    $('#runBtn').disabled = true;
    setStep(3);
    showProgress('Reading rows…', 'Only the needed columns are read, so this stays fast.', 0);
    Runner.send({ type: 'process', mapping: state.mapping, mode: state.mode });
  }

  /* ------------------------------------------------------------ progress */
  function showProgress(title, sub, p, indeterminate) {
    $('#progressCard').hidden = false;
    $('#progressTitle').textContent = title; $('#progressSub').textContent = sub;
    setPct(p, indeterminate);
  }
  function setPct(p, indeterminate) {
    const pct = Math.max(0, Math.min(100, Math.round(p * 100)));
    $('#progressPct').textContent = indeterminate ? '' : pct + '%';
    $('#progressBar').style.width = (indeterminate ? 15 : pct) + '%';
  }
  function hideProgress() { $('#progressCard').hidden = true; }
  function onProgress(m) {
    if (m.stage === 'read') { $('#progressTitle').textContent = 'Reading rows…'; setPct(m.p * 0.7); }
    else if (m.stage === 'build') {
      if (!$('#results').hidden) { $('#dlLabel').textContent = 'Building Excel… ' + Math.round(m.p * 100) + '%'; }
      $('#progressTitle').textContent = 'Building your Excel workbook…'; setPct(0.7 + m.p * 0.3);
    }
  }

  function fail(msg) {
    state.busy = false;
    hideProgress();
    const w = $('#typeWarn');
    w.className = 'alert alert--error'; w.hidden = false;
    w.innerHTML = '<span><b>Could not process this file.</b> ' + esc(msg) + '</span>';
    toast(msg, true);
    if (state.det) { $('#runBtn').disabled = !validMapping(); }
  }
  function clearError() { const w = $('#typeWarn'); if (w.classList.contains('alert--error')) { w.className = 'alert alert--warn'; w.hidden = true; } }

  /* ------------------------------------------------------------ results */
  function onAnalyzed(m) {
    state.analysis = m.analysis; state.gstins = m.gstins; state.preview = m.preview; state.info = m.info; state.ms = m.ms;
    $('#results').hidden = false;
    $('#dlBtn').disabled = true; $('#dlLabel').textContent = 'Building Excel…';
    renderGstin(); renderKpis(); renderBars(); renderSheets(); renderTabs(); renderTab();
    renderCheck();
    if (!m.filtered) setTimeout(() => $('#results').scrollIntoView({ behavior: 'smooth', block: 'start' }), 80);
  }
  function onBuilt(m) {
    state.busy = false; state.built = true; state.blob = m.blob; state.buildMs = m.ms;
    hideProgress();
    setStep(4);
    const btn = $('#dlBtn');
    btn.disabled = false;
    $('#dlLabel').textContent = 'Download Excel · ' + bytes(m.size);
    $('#dlName').textContent = outName();
    $('#runBtn').disabled = !validMapping();
    const total = (state.ms.read || 0) + (state.ms.analyze || 0) + m.ms;
    const rows = state.analysis.kpis.rows;
    $('#timing').innerHTML = '<b>' + int(rows) + '</b> rows' + (state.analysis.gstin !== '(All)' ? ' for GSTIN ' + esc(state.analysis.gstin) : '') + ' from sheet “' + esc(state.info.sheetName) + '” processed in <b>' + secs(total) + '</b>' +
      (state.info.skipped ? ' · ' + state.info.skipped + ' blank/summary row' + (state.info.skipped > 1 ? 's' : '') + ' ignored' : '') +
      (state.info.rateFactor === 1 ? ' · rates were already in %' : '');
    toast('Your Excel report is ready to download.');
  }
  function outName() {
    const base = (state.file ? state.file.name : 'MTR').replace(/\.[^.]+$/, '').replace(/[^A-Za-z0-9 ._-]+/g, '_').slice(0, 80);
    const g = state.analysis && state.analysis.gstin !== '(All)' ? '_' + state.analysis.gstin : '';
    return base + g + '_GST_Report.xlsx';
  }
  $('#dlBtn').addEventListener('click', () => {
    if (!state.blob) return;
    const url = URL.createObjectURL(state.blob);
    const a = document.createElement('a');
    a.href = url; a.download = outName();
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 60000);
    $$('#stepper li')[3].classList.add('is-done');
  });

  function renderGstin() {
    const sel = $('#gstinSel');
    const cur = state.analysis.gstin;
    sel.innerHTML = '<option value="(All)">(All) · ' + (state.gstins.length || 1) + ' GSTIN' + (state.gstins.length === 1 ? '' : 's') + '</option>' + state.gstins.map((g) => '<option' + (g === cur ? ' selected' : '') + '>' + esc(g) + '</option>').join('');
    sel.disabled = state.gstins.length < 2;
    sel.closest('.filter').title = state.gstins.length < 2 ? 'Only one Seller GSTIN in this file' : '';
  }
  $('#gstinSel').addEventListener('change', (e) => {
    if (state.busy) return;
    state.busy = true; state.built = false; state.blob = null;
    $('#dlBtn').disabled = true; $('#dlLabel').textContent = 'Building Excel…';
    Runner.send({ type: 'filter', gstin: e.target.value });
  });

  function renderKpis() {
    const k = state.analysis.kpis;
    const card = (label, value, sub, color, title) => '<div class="kpi" style="--c:' + color + '" title="' + esc(title || '') + '"><span>' + label + '</span><strong>' + value + '</strong>' + (sub ? '<em>' + sub + '</em>' : '') + '</div>';
    $('#kpis').innerHTML =
      card('Rows', int(k.rows), state.info.skipped ? state.info.skipped + ' ignored' : 'all valid', '#6366f1') +
      card('Invoices', int(k.invoices), k.states + ' ship-to states', '#8b5cf6') +
      card('Quantity', int(k.qty), 'units', '#06b6d4') +
      card('Taxable value', compactINR(k.gross), Math.abs(k.gross) >= 1e5 ? '₹' + money(k.gross) : 'excluding GST', '#10b981', '₹' + money(k.gross)) +
      card('Total tax', compactINR(k.tax), 'TCS ₹' + money(k.tcs), '#f59e0b', '₹' + money(k.tax)) +
      card('Invoice value', compactINR(k.amount), Math.abs(k.amount) >= 1e5 ? '₹' + money(k.amount) : 'including GST', '#ec4899', '₹' + money(k.amount));
  }
  function renderBars() {
    const by = new Map();
    state.analysis.state.rows.forEach((r) => { const k = r.label == null ? '(blank)' : r.label; by.set(k, (by.get(k) || 0) + r.gross); });
    const arr = Array.from(by.entries()).sort((a, b) => b[1] - a[1]);
    const top = arr.slice(0, 8), max = top.length ? Math.max(top[0][1], 1) : 1;
    $('#chartNote').textContent = arr.length + ' state' + (arr.length === 1 ? '' : 's');
    $('#stateBars').innerHTML = top.length ? top.map(([s, v]) => '<div class="barrow"><b title="' + esc(s) + '">' + esc(s) + '</b><div class="track"><i class="fill" style="width:' + Math.max(2, (v / max) * 100).toFixed(1) + '%"></i></div><span>' + compactINR(v) + '</span></div>').join('') : '<p class="muted">No data</p>';
  }
  function renderSheets() {
    const names = E.PROFILES[state.mode].sheetNames;
    $('#sheetList').innerHTML = names.map((n, i) => '<li><i style="background:' + SHEET_COLORS[i] + '"></i>' + esc(n) + '</li>').join('');
  }
  function renderTabs() {
    const names = E.PROFILES[state.mode].sheetNames;
    $('#tabs').innerHTML = names.map((n, i) => '<button class="tab' + (i === state.tab ? ' is-active' : '') + '" role="tab" aria-selected="' + (i === state.tab) + '" data-i="' + i + '"><i style="background:' + SHEET_COLORS[i] + '"></i>' + esc(n) + '</button>').join('');
    $$('#tabs .tab').forEach((b) => b.addEventListener('click', () => { state.tab = +b.dataset.i; renderTabs(); renderTab(); }));
  }
  function renderTab() {
    const a = state.analysis, wrap = $('#tableWrap'), note = $('#previewNote');
    const filt = '<div class="filterline"><b>Seller Gstin</b><span>' + esc(a.gstin) + '</span></div>';
    if (state.tab === 0) {
      const pv = state.preview;
      note.textContent = 'Showing the first ' + int(pv.rows.length) + ' of ' + int(pv.total) + ' rows. Rates are shown ×100 (e.g. 0.05 → 5). The download contains every row.';
      const head = '<tr>' + pv.headers.map((h) => '<th>' + esc(h) + '</th>').join('') + '</tr>';
      const body = pv.rows.map((r, i) => '<tr' + (i & 1 ? ' class="band"' : '') + '>' + r.map((v, c) => {
        const k = pv.kinds[c];
        if (k === 'text') return '<td>' + esc(v) + '</td>';
        if (k === 'date') return '<td class="c">' + esc(serialToText(v)) + '</td>';
        if (v == null) return '<td></td>';
        if (k === 'int') return '<td class="n">' + (v % 1 ? money(v) : int(v)) + '</td>';
        if (k === 'rate') return '<td class="c">' + rate(v) + '</td>';
        return '<td class="n">' + money(v) + '</td>';
      }).join('') + '</tr>').join('');
      wrap.innerHTML = '<table class="xl"><thead>' + head + '</thead><tbody>' + body + '</tbody></table>';
    } else if (state.tab === 1 || state.tab === 2) {
      const pv = state.tab === 1 ? a.state : a.hsn;
      note.textContent = state.tab === 1 ? 'Grouped by Ship To State and tax rates, exactly like the Excel pivot.' : 'Grouped by HSN/SAC and tax rates.';
      if (!pv) { wrap.innerHTML = filt + '<div class="empty">The “Hsn/sac” column was not mapped, so the HSN Summary sheet will contain a note instead.</div>'; return; }
      const rl = { cgstRate: 'Cgst Rate', sgstRate: 'Sgst Rate', utgstRate: 'Utgst Rate', igstRate: 'Igst Rate' };
      const heads = [state.tab === 1 ? 'Ship To State' : 'Hsn/sac'].concat(pv.rateFields.map((f) => rl[f]), ['Sum of Quantity', 'Sum of Tax Exclusive Gross', 'Sum of Total Tax Amount']);
      let band = 0, prev = null;
      const body = pv.rows.map((r) => {
        const key = r.label == null ? '\u0000' : String(r.label).toUpperCase();
        if (prev !== null && key !== prev) band ^= 1; prev = key;
        return '<tr' + (band ? ' class="band"' : '') + '><td class="l">' + esc(r.label == null ? '(blank)' : r.label) + '</td>' + r.rates.map((v) => '<td class="c">' + rate(v) + '</td>').join('') + '<td class="n">' + int(r.qty) + '</td><td class="n">' + money(r.gross) + '</td><td class="n">' + money(r.tax) + '</td></tr>';
      }).join('');
      const tot = '<tr class="total"><td>Grand Total</td>' + pv.rateFields.map(() => '<td></td>').join('') + '<td class="n">' + int(pv.total.qty) + '</td><td class="n">' + money(pv.total.gross) + '</td><td class="n">' + money(pv.total.tax) + '</td></tr>';
      wrap.innerHTML = filt + '<table class="xl"><thead><tr>' + heads.map((h) => '<th>' + esc(h) + '</th>').join('') + '</tr></thead><tbody>' + body + tot + '</tbody></table>';
    } else {
      const d = a.doc;
      if (!d) { wrap.innerHTML = filt + '<div class="empty">Invoice Number is needed for the Doc Summary.</div>'; note.textContent = ''; return; }
      note.textContent = d.pairCount > d.pairs.length ? 'Showing the first ' + int(d.pairs.length) + ' of ' + int(d.pairCount) + ' invoice lines. The download contains all of them.' : 'Invoice numbers with their transaction types, plus the series summary used for GSTR-1 Table 13.';
      const multi = d.series.length > 1;
      const hdr = (multi ? ['Series'] : []).concat(['Minimum Invoice Number', 'Maximum Invoice Number', 'Total Number of invoice', 'Cancelled', 'Final Invoice Number']);
      let grid = hdr.map((h) => '<div class="h">' + h + '</div>').join('');
      d.series.forEach((s) => {
        grid += (multi ? '<div>' + esc(s.series) + '</div>' : '') + '<div>' + esc(s.min) + '</div><div>' + esc(s.max) + '</div><div>' + int(s.total) + '</div><div>' + int(s.cancelled) + '</div><div class="hi">' + int(s.final) + '</div>';
      });
      const notes = '<p class="docnote">Cancelled = invoice numbers in the series that were fully cancelled, plus any missing numbers.</p>' + (d.blankCancel ? '<p class="docnote">Cancelled orders without an invoice number (not part of the series): ' + int(d.blankCancel) + '</p>' : '');
      let band = 0, prev = null;
      const rows = d.pairs.map((p) => {
        const key = p.inv == null ? '\u0000' : p.inv.toUpperCase();
        if (prev !== null && key !== prev) band ^= 1; prev = key;
        return '<tr' + (band ? ' class="band"' : '') + '><td class="l">' + esc(p.inv == null ? '(blank)' : p.inv) + '</td><td>' + esc(a.hasTxnType ? (p.type == null ? '(blank)' : p.type) : '') + '</td></tr>';
      }).join('');
      wrap.innerHTML = filt + '<div class="docwrap"><div><table class="xl"><thead><tr><th>Invoice Number</th><th>Transaction Type</th></tr></thead><tbody>' + rows + (d.pairCount === d.pairs.length ? '<tr class="total"><td>Grand Total</td><td></td></tr>' : '') + '</tbody></table></div><div class="docbox"><div class="docbox__grid' + (multi ? ' multi' : '') + '">' + grid + '</div>' + notes + '</div></div>';
    }
  }

  /* ------------------------------------------------------------ stepper */
  function setStep(n) {
    $$('#stepper li').forEach((li, i) => {
      li.classList.toggle('is-done', i + 1 < n || (n === 4 && i === 3 && state.built));
      li.classList.toggle('is-active', i + 1 === n && !(n === 4 && state.built));
    });
  }
})();
