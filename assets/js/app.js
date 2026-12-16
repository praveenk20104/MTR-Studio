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

  const SHEET_COLORS = {
    'B2C Sales Raw Data': '#1F3864', 'B2B Sales Raw Data': '#1F3864', 'B2C Sales': '#2F75B5', 'B2B Sales': '#2F75B5',
    'B2B Credit Notes': '#C0504D', 'HSN Summary': '#548235', 'Doc Summary': '#BF8F00'
  };
  const state = { mode: 'B2C', file: null, det: null, mapping: {}, analysis: null, gstins: [], preview: null, info: null, blob: null, built: false, tab: 0, busy: false, ms: null, colsOpen: null };

  /* ------------------------------------------------------------ runner */
  const Runner = (() => {
    let worker = null, local = null, useLocal = false, gotMessage = false;
    const listeners = [];
    const emit = (m) => { gotMessage = true; listeners.forEach((fn) => fn(m)); };
    try {
      worker = new Worker('assets/js/worker.js');
      worker.onmessage = (e) => emit(e.data);
      worker.onerror = (e) => {
        if (e && e.preventDefault) e.preventDefault();
        if (!gotMessage) { useLocal = true; if (worker) worker.terminate(); worker = null; listeners.forEach((fn) => fn({ type: 'fallback' })); }
        else emit({ type: 'error', message: 'The background processor stopped unexpectedly. Please try again.' });
      };
    } catch (err) { useLocal = true; }
    function getLocal() { if (!local) local = window.createMTRHost((m) => setTimeout(() => emit(m), 0)); return local; }
    return {
      on(fn) { listeners.push(fn); },
      send(msg, transfer) { if (!useLocal && worker) worker.postMessage(msg, transfer || []); else getLocal()(msg); }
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
  function dateText(v) { // Excel serial -> dd-mm-yyyy (date only)
    if (typeof v === 'string') return v;
    if (v == null || Number.isNaN(v)) return '';
    const d = new Date(Math.round((Math.floor(v) - 25569) * 86400000));
    const p = (x) => String(x).padStart(2, '0');
    return p(d.getUTCDate()) + '-' + p(d.getUTCMonth() + 1) + '-' + d.getUTCFullYear();
  }

  /* ------------------------------------------------------------ toast */
  let toastT = 0;
  function toast(msg, err) {
    const t = $('#toast');
    t.textContent = msg; t.classList.toggle('err', !!err); t.classList.add('show');
    clearTimeout(toastT); toastT = setTimeout(() => t.classList.remove('show'), err ? 5200 : 3200);
  }

  /* ------------------------------------------------------------ nav, reveal, creator */
  const nav = $('#nav');
  const onScroll = () => nav.classList.toggle('is-scrolled', window.scrollY > 20);
  window.addEventListener('scroll', onScroll, { passive: true }); onScroll();
  $('#year').textContent = new Date().getFullYear();
  if ('IntersectionObserver' in window) {
    const io = new IntersectionObserver((es) => es.forEach((e) => { if (e.isIntersecting) { e.target.classList.add('in'); io.unobserve(e.target); } }), { threshold: 0.12 });
    $$('.feature, .step, .profile, .services, .svc, .collab, .section__head').forEach((el) => { el.classList.add('reveal'); io.observe(el); });
  }
  $$('[data-copy]').forEach((b) => b.addEventListener('click', () => {
    const text = b.dataset.copy;
    const done = () => { const o = b.innerHTML; b.classList.add('is-copied'); b.innerHTML = '<svg class="ic" viewBox="0 0 24 24"><path d="m5 12 4 4 10-10"/></svg>Copied'; setTimeout(() => { b.classList.remove('is-copied'); b.innerHTML = o; }, 1600); };
    if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(text).then(done, () => toast('Email: ' + text));
    else toast('Email: ' + text);
  }));

  /* ------------------------------------------------------------ mode */
  function setMode(m, silent) {
    state.mode = m;
    $$('.seg__btn').forEach((b) => { const on = b.dataset.mode === m; b.classList.toggle('is-active', on); b.setAttribute('aria-selected', on); });
    $('#dropMode').textContent = m;
    $('#modeChip').textContent = m + ' Sales';
    if (state.det) {
      checkTypeWarning();
      state.colsOpen = null;
      renderCheck();
      if (!silent && !state.busy) {
        state.tab = 0;
        if (validMapping()) run();
        else if (state.analysis) { $('#results').hidden = true; state.analysis = null; setStep(2); renderCheck(); }
      }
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
  window.addEventListener('dragover', (e) => e.preventDefault());
  window.addEventListener('drop', (e) => { e.preventDefault(); if (e.target.closest && e.target.closest('#drop')) return; const f = e.dataTransfer.files && e.dataTransfer.files[0]; if (f) handleFile(f); });

  function handleFile(f) {
    if (state.busy) { toast('Please wait – the current file is still processing.'); return; }
    const name = f.name || 'file';
    if (/\.xls$/i.test(name)) { toast('Old .xls format: open it in Excel and "Save As" .xlsx, then upload again.', true); return; }
    if (!/\.(xlsx|xlsm|csv)$/i.test(name)) { toast('Please upload an Excel file (.xlsx, .xlsm) or a .csv MTR report.', true); return; }
    if (f.size === 0) { toast('This file is empty.', true); return; }
    state.file = f; state.det = null; state.analysis = null; state.blob = null; state.built = false; state.tab = 0; state.colsOpen = null;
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
    state.det = m.det;
    state.mapping = Object.assign({}, m.det.mapping);
    $('#fileMeta').textContent = bytes(state.file.size) + ' · sheet “' + m.det.sheetName + '” · header on row ' + (m.det.headerRow + 1) + ' · ' + m.det.headers.length + ' columns';
    hideProgress();
    checkTypeWarning();
    renderCheck();
    $('#checkPanel').hidden = false;
    if (validMapping()) run();
    else { setStep(2); toast('Some mandatory columns are missing – see the column check.', true); }
  }

  function checkTypeWarning() {
    const w = $('#typeWarn');
    if (!state.det || w.classList.contains('alert--error')) return;
    const looksB2B = state.det.fileLooksB2B;
    if (looksB2B && state.mode === 'B2C') {
      w.innerHTML = '<span>This file has a buyer GSTIN column, so it looks like a <b>B2B</b> report.</span><button class="btn btn--soft" type="button" data-switch="B2B">Switch to B2B</button>';
      w.hidden = false;
    } else if (!looksB2B && state.mode === 'B2B') {
      w.innerHTML = '<span>No “Customer Bill To Gstid” column was found, so this looks like a <b>B2C</b> report.</span><button class="btn btn--soft" type="button" data-switch="B2C">Switch to B2C</button>';
      w.hidden = false;
    } else w.hidden = true;
    const b = w.querySelector('[data-switch]'); if (b) b.onclick = () => setMode(b.dataset.switch);
  }

  /* ------------------------------------------------------------ column check */
  function validMapping() { return E.PROFILES[state.mode].mandatory.every((f) => state.mapping[f] != null); }
  function colLetter(i) { let s = ''; i += 1; while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = (i - m - 1) / 26; } return s; }
  function renderCheck() {
    const p = E.PROFILES[state.mode], F = E.FIELDS, headers = state.det.headers;
    const optHtml = (sel) => '<option value="">— Not in file —</option>' + headers.map((h) => '<option value="' + h.index + '"' + (sel === h.index ? ' selected' : '') + '>' + esc(h.name) + '  ·  col ' + colLetter(h.index) + '</option>').join('');
    const group = (title, sub, fields, kind) => {
      const items = fields.map((f) => {
        const mapped = state.mapping[f] != null;
        const cls = mapped ? 'ok' : kind === 'optional' ? 'opt' : kind === 'summary' ? 'warn' : 'miss';
        const tag = mapped ? 'Found' : kind === 'optional' ? 'Optional' : kind === 'summary' ? 'Not found' : 'Missing';
        const icon = mapped ? '<svg viewBox="0 0 24 24"><path d="m5 12 4 4 10-10"/></svg>' : cls === 'miss' ? '<svg viewBox="0 0 24 24"><path d="M7 7l10 10M17 7 7 17"/></svg>' : cls === 'warn' ? '<svg viewBox="0 0 24 24"><path d="M12 7v6M12 17h.01"/></svg>' : '<svg viewBox="0 0 24 24"><path d="M6 12h12"/></svg>';
        return '<div class="colitem ' + cls + '"><div class="colitem__top"><span class="st">' + icon + '</span>' + esc(F[f].label) + '<span class="tag">' + tag + '</span></div><div class="select"><select data-field="' + f + '" aria-label="Column for ' + esc(F[f].label) + '">' + optHtml(state.mapping[f]) + '</select></div></div>';
      }).join('');
      return '<div class="colgroup"><h4>' + title + (sub ? ' <em>· ' + sub + '</em>' : '') + '</h4><div class="colgrid">' + items + '</div></div>';
    };
    const found = p.mandatory.filter((f) => state.mapping[f] != null).length;
    const missing = p.mandatory.filter((f) => state.mapping[f] == null).map((f) => F[f].label);
    const sumMissing = p.summary.filter((f) => state.mapping[f] == null).map((f) => F[f].label);
    $('#colGroups').innerHTML =
      group('Mandatory columns · ' + state.mode, found + ' of ' + p.mandatory.length + ' found', p.mandatory, 'mandatory') +
      group('Needed for summaries', 'net quantity, HSN Summary & Doc Summary', p.summary, 'summary') +
      group('Optional', 'used when present', p.optional, 'optional');
    const pill = $('#checkPill');
    if (missing.length) { pill.className = 'pill pill--bad'; pill.textContent = missing.length + ' missing'; }
    else { pill.className = 'pill pill--ok'; pill.textContent = 'All ' + p.mandatory.length + ' mandatory columns found'; }
    const hint = $('#checkHint');
    if (missing.length) hint.innerHTML = '<b style="color:var(--rose)">Missing:</b> ' + missing.map(esc).join(', ') + '. Pick the matching column from your file in the boxes above.';
    else if (sumMissing.length) hint.textContent = 'Ready. ' + sumMissing.join(' & ') + ' not found – the related summary will show a note.';
    else hint.textContent = state.mapping.totalTaxAmount == null ? 'Ready. "Total Tax Amount" not found – it will be calculated as Invoice Amount − Tax Exclusive Gross.' : 'Everything looks good.';
    const panel = $('#checkPanel'), tg = $('#toggleCols');
    if (missing.length) state.colsOpen = true;
    else if (state.colsOpen == null) state.colsOpen = false;
    panel.classList.toggle('is-collapsed', !state.colsOpen);
    tg.hidden = !!missing.length;
    tg.textContent = state.colsOpen ? 'Hide columns' : 'Review / change columns';
    const btn = $('#runBtn');
    btn.disabled = !!missing.length || state.busy;
    $('#runLabel').textContent = state.analysis ? 'Regenerate report' : 'Generate report';
    $$('#colGroups select').forEach((s) => s.addEventListener('change', () => {
      const v = s.value === '' ? null : +s.value;
      if (v == null) delete state.mapping[s.dataset.field]; else state.mapping[s.dataset.field] = v;
      renderCheck();
    }));
  }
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
      if (!$('#results').hidden) $('#dlLabel').textContent = 'Building Excel… ' + Math.round(m.p * 100) + '%';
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
    if (state.det) $('#runBtn').disabled = !validMapping();
    if (state.analysis) { $('#dlBtn').disabled = !state.blob; $('#dlLabel').textContent = state.blob ? 'Download Excel' : 'Not available'; }
  }
  function clearError() { const w = $('#typeWarn'); if (w.classList.contains('alert--error')) { w.className = 'alert alert--warn'; w.hidden = true; } }

  /* ------------------------------------------------------------ results */
  function sheetNames() { return E.PROFILES[state.analysis ? state.analysis.profileKey : state.mode].sheetNames; }
  function onAnalyzed(m) {
    state.analysis = m.analysis; state.gstins = m.gstins; state.preview = m.preview; state.info = m.info; state.ms = m.ms;
    if (state.tab >= sheetNames().length) state.tab = 0;
    $('#results').hidden = false;
    $('#dlBtn').disabled = true; $('#dlLabel').textContent = 'Building Excel…';
    renderGstin(); renderKpis(); renderBars(); renderSheets(); renderTabs(); renderTab();
    renderCheck();
    if (!m.filtered) setTimeout(() => $('#results').scrollIntoView({ behavior: 'smooth', block: 'start' }), 80);
  }
  function onBuilt(m) {
    state.busy = false; state.built = true; state.blob = m.blob;
    hideProgress();
    setStep(4);
    $('#dlBtn').disabled = false;
    $('#dlLabel').textContent = 'Download Excel · ' + bytes(m.size);
    $('#dlName').textContent = outName();
    $('#runBtn').disabled = !validMapping();
    const total = (state.ms.read || 0) + (state.ms.analyze || 0) + m.ms;
    const a = state.analysis;
    $('#timing').innerHTML = '<b>' + int(a.kpis.rows) + '</b> rows' + (a.gstin !== '(All)' ? ' for GSTIN <b>' + esc(a.gstin) + '</b>' : '') + ' from sheet “' + esc(state.info.sheetName) + '” processed in <b>' + secs(total) + '</b>' +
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
    let framed = false; try { framed = window.self !== window.top; } catch (err) { framed = true; }
    if (framed) $('#dlHint').hidden = false;
    $$('#stepper li')[3].classList.add('is-done');
  });

  /* GSTIN filter – always usable: (All) plus every GSTIN found in the file */
  function renderGstin() {
    const sel = $('#gstinSel'), cur = state.analysis.gstin;
    const n = state.gstins.length;
    sel.innerHTML = '<option value="(All)"' + (cur === '(All)' ? ' selected' : '') + '>(All) · ' + n + ' GSTIN' + (n === 1 ? '' : 's') + '</option>' +
      state.gstins.map((g) => '<option value="' + esc(g) + '"' + (g === cur ? ' selected' : '') + '>' + esc(g) + '</option>').join('');
    sel.disabled = false;
    $('#gstinHint').textContent = n ? 'The downloaded Excel also has a working GSTIN dropdown on every summary sheet.' : 'No “Seller Gstin” column in this file.';
  }
  $('#gstinSel').addEventListener('change', (e) => {
    if (state.busy) { e.target.value = state.analysis.gstin; toast('Please wait – still building the current report.'); return; }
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
      card('Net quantity', int(k.qty), 'shipped − refunded', '#06b6d4') +
      card('Taxable value', compactINR(k.gross), Math.abs(k.gross) >= 1e5 ? '₹' + money(k.gross) : 'excluding GST', '#10b981', '₹' + money(k.gross)) +
      card('Total tax', compactINR(k.tax), 'TCS ₹' + money(k.tcs), '#f59e0b', '₹' + money(k.tax)) +
      card('Invoice value', compactINR(k.amount), Math.abs(k.amount) >= 1e5 ? '₹' + money(k.amount) : 'including GST', '#ec4899', '₹' + money(k.amount));
  }
  function renderBars() {
    const by = new Map();
    state.analysis.state.rows.forEach((r) => { const k = r.label == null ? '(blank)' : r.label; by.set(k, (by.get(k) || 0) + r.gross); });
    const arr = Array.from(by.entries()).sort((a, b) => b[1] - a[1]);
    const top = arr.slice(0, 8), max = top.length ? Math.max(Math.abs(top[0][1]), 1) : 1;
    $('#chartNote').textContent = arr.length + ' state' + (arr.length === 1 ? '' : 's');
    $('#stateBars').innerHTML = top.length ? top.map(([s, v]) => '<div class="barrow"><b title="' + esc(s) + '">' + esc(s) + '</b><div class="track"><i class="fill" style="width:' + Math.max(2, (Math.abs(v) / max) * 100).toFixed(1) + '%"></i></div><span>' + compactINR(v) + '</span></div>').join('') : '<p class="muted">No data</p>';
  }
  function renderSheets() {
    $('#sheetList').innerHTML = sheetNames().map((n) => '<li><i style="background:' + (SHEET_COLORS[n] || '#64748b') + '"></i>' + esc(n) + '</li>').join('');
  }
  function renderTabs() {
    $('#tabs').innerHTML = sheetNames().map((n, i) => '<button class="tab' + (i === state.tab ? ' is-active' : '') + '" role="tab" aria-selected="' + (i === state.tab) + '" data-i="' + i + '"><i style="background:' + (SHEET_COLORS[n] || '#64748b') + '"></i>' + esc(n) + '</button>').join('');
    $$('#tabs .tab').forEach((b) => b.addEventListener('click', () => { state.tab = +b.dataset.i; renderTabs(); renderTab(); }));
  }

  /* ------------------------------------------------------------ previews */
  const table = (heads, body, foot) => '<table class="xl"><thead><tr>' + heads.map((h) => '<th>' + esc(h) + '</th>').join('') + '</tr></thead><tbody>' + body + (foot || '') + '</tbody></table>';
  function renderTab() {
    const a = state.analysis, wrap = $('#tableWrap'), note = $('#previewNote');
    const name = sheetNames()[state.tab];
    const filt = '<div class="filterline"><b>Seller GSTIN</b><span>' + esc(a.gstin) + '</span></div>';
    if (state.tab === 0) {
      const pv = state.preview;
      note.textContent = 'Showing the first ' + int(pv.rows.length) + ' of ' + int(pv.total) + ' rows. Rates are ×100 (0.05 → 5). Net Quantity = Shipment + / Refund − / Cancel 0. The download contains every row.';
      const body = pv.rows.map((r, i) => '<tr' + (i & 1 ? ' class="band"' : '') + '>' + r.map((v, c) => {
        const k = pv.kinds[c];
        if (k === 'text' || k === 'hsn') return '<td>' + esc(v) + '</td>';
        if (k === 'date') return '<td class="c">' + esc(dateText(v)) + '</td>';
        if (v == null) return '<td></td>';
        if (k === 'int') return '<td class="n' + (v < 0 ? ' neg' : '') + '">' + (v % 1 ? money(v) : int(v)) + '</td>';
        if (k === 'rate') return '<td class="c">' + rate(v) + '</td>';
        return '<td class="n' + (v < 0 ? ' neg' : '') + '">' + money(v) + '</td>';
      }).join('') + '</tr>').join('');
      wrap.innerHTML = table(pv.headers, body);
    } else if (name === 'B2C Sales' || name === 'HSN Summary') {
      const pv = name === 'B2C Sales' ? a.state : a.hsn;
      note.textContent = (name === 'B2C Sales' ? 'Grouped by Ship To State and tax rates.' : 'Grouped by HSN / SAC and tax rates.') + ' In Excel these are live formulas: pick a GSTIN in cell B1 and every number updates.';
      if (!pv) { wrap.innerHTML = filt + '<div class="empty">The “HSN / SAC” column was not mapped, so the HSN Summary sheet will contain a note instead.</div>'; return; }
      const rl = { cgstRate: 'CGST Rate (%)', sgstRate: 'SGST Rate (%)', utgstRate: 'UTGST Rate (%)', igstRate: 'IGST Rate (%)' };
      const heads = [name === 'B2C Sales' ? 'Ship To State' : 'HSN / SAC'].concat(pv.rateFields.map((f) => rl[f]), ['Net Quantity', 'Tax Exclusive Gross', 'Total Tax Amount']);
      let band = 0, prev = null;
      const body = pv.rows.map((r) => {
        const key = r.label == null ? '\u0000' : String(r.label).toUpperCase();
        if (prev !== null && key !== prev) band ^= 1; prev = key;
        return '<tr' + (band ? ' class="band"' : '') + '><td class="l">' + esc(r.label == null ? '(blank)' : r.label) + '</td>' + r.rates.map((v) => '<td class="c">' + rate(v) + '</td>').join('') + '<td class="n">' + int(r.qty) + '</td><td class="n">' + money(r.gross) + '</td><td class="n">' + money(r.tax) + '</td></tr>';
      }).join('');
      const foot = '<tr class="total"><td>Grand Total</td>' + pv.rateFields.map(() => '<td></td>').join('') + '<td class="n">' + int(pv.total.qty) + '</td><td class="n">' + money(pv.total.gross) + '</td><td class="n">' + money(pv.total.tax) + '</td></tr>';
      wrap.innerHTML = filt + table(heads, body, foot);
    } else if (name === 'B2B Sales' || name === 'B2B Credit Notes') {
      const b = a.b2b, inv = name === 'B2B Sales';
      const rows = inv ? b.invoices : b.notes, count = inv ? b.invCount : b.noteCount, tot = inv ? b.invTotal : b.noteTotal;
      note.textContent = (inv ? 'GSTR-1 Table 4A: invoice- and rate-wise B2B supplies (shipments only).' : 'GSTR-1 Table 9B (CDNR): refunds as credit notes.') + (count > rows.length ? ' Showing ' + int(rows.length) + ' of ' + int(count) + ' lines.' : '') + ' Every column has a filter in Excel.';
      if (!count) { wrap.innerHTML = '<div class="empty">' + (inv ? 'No B2B shipments in this report.' : 'No refunds / credit notes in this report.') + '</div>'; return; }
      const heads = inv ? ['Seller GSTIN', 'Recipient GSTIN', 'Receiver Name', 'Invoice No', 'Invoice Date', 'Invoice Value', 'Place of Supply', 'Rate (%)', 'Taxable Value', 'IGST', 'CGST', 'SGST/UTGST']
        : ['Seller GSTIN', 'Recipient GSTIN', 'Receiver Name', 'Note No', 'Note Date', 'Original Invoice', 'Place of Supply', 'Note Value', 'Rate (%)', 'Taxable Value', 'IGST', 'CGST', 'SGST/UTGST'];
      const body = rows.map((r, i) => '<tr' + (i & 1 ? ' class="band"' : '') + '><td>' + esc(r.seller) + '</td><td class="l">' + esc(r.gstin) + '</td><td>' + esc(r.name) + '</td>' +
        (inv ? '<td>' + esc(r.inv) + '</td><td class="c">' + dateText(r.date) + '</td><td class="n">' + money(r.value) + '</td><td>' + esc(r.pos) + '</td>'
          : '<td>' + esc(r.note) + '</td><td class="c">' + dateText(r.noteDate) + '</td><td>' + esc(r.inv) + '</td><td>' + esc(r.pos) + '</td><td class="n">' + money(r.value) + '</td>') +
        '<td class="c">' + rate(r.rate) + '</td><td class="n">' + money(r.taxable) + '</td><td class="n">' + money(r.igst) + '</td><td class="n">' + money(r.cgst) + '</td><td class="n">' + money(r.sgst) + '</td></tr>').join('');
      const pad = inv ? 7 : 8;
      const foot = '<tr class="total"><td>Total</td>' + '<td></td>'.repeat(pad) + '<td class="n">' + money(tot.taxable) + '</td><td class="n">' + money(tot.igst) + '</td><td class="n">' + money(tot.cgst) + '</td><td class="n">' + money(tot.sgst) + '</td></tr>';
      wrap.innerHTML = table(heads, body, foot);
    } else { // Doc Summary
      const d = a.doc;
      note.textContent = 'One row per invoice. Document series summary as required for GSTR-1 Table 13.' + (d.rowCount > d.rows.length ? ' Showing ' + int(d.rows.length) + ' of ' + int(d.rowCount) + ' invoices.' : '');
      const box = d.boxes['(All)'] || [];
      const grid = ['Nature of Document', 'Sr. No. From', 'Sr. No. To', 'Total Number', 'Cancelled', 'Net Issued'].map((h) => '<div class="h">' + h + '</div>').join('') +
        box.map((s) => {
          const many = box.filter((x) => x.nature === s.nature).length > 1;
          return '<div class="lft">' + esc(s.nature + (many ? ' (' + s.series + ')' : '')) + '</div><div>' + esc(s.min) + '</div><div>' + esc(s.max) + '</div><div>' + int(s.total) + '</div><div>' + int(s.cancelled) + '</div><div class="hi">' + int(s.final) + '</div>';
        }).join('');
      const notes = '<p class="docnote">Cancelled = numbers in the series that were fully cancelled, plus any numbers missing from the series.</p>' +
        (d.hasCn ? '' : '<p class="docnote">No “Credit Note No” column was found, so credit notes are not listed.</p>') +
        (d.blankCancel ? '<p class="docnote">Orders cancelled before an invoice number was issued (not part of the series): ' + int(d.blankCancel) + '</p>' : '');
      const statusCls = { Cancelled: 'st-c', Refunded: 'st-r', Issued: 'st-i' };
      const body = d.rows.map((r, i) => '<tr' + (i & 1 ? ' class="band"' : '') + '><td class="l">' + esc(r.inv) + '</td><td class="c">' + dateText(r.date) + '</td><td>' + esc(d.hasTxn ? r.type : '') + '</td><td><span class="status ' + (statusCls[r.status] || '') + '">' + esc(r.status) + '</span></td><td>' + esc(r.cn) + '</td><td>' + esc(r.gstin) + '</td></tr>').join('');
      const foot = d.rowCount === d.rows.length ? '<tr class="total"><td>Total invoices</td><td class="n">' + int(d.rowCount) + '</td><td></td><td></td><td></td><td></td></tr>' : '';
      wrap.innerHTML = filt + '<div class="docwrap"><div class="docbox"><div class="docbox__grid">' + grid + '</div>' + notes + '</div><div>' + table(['Invoice Number', 'Invoice Date', 'Transaction Type', 'Status', 'Credit Note No', 'Seller GSTIN'], body, foot) + '</div></div>';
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
