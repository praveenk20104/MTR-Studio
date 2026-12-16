/*!
 * MTR Studio – processing host (runs inside the Web Worker, or on the page as a fallback)
 * Created & Designed by Praveen Kumar
 */
(function (root) {
  'use strict';

  function createHost(post) {
    const E = root.MTREngine;
    const st = { wb: null, det: null, ds: null, mode: 'B2C', name: '' };
    const t = () => (typeof performance !== 'undefined' ? performance.now() : Date.now());

    function slimAnalysis(an) {
      const d = an.doc;
      const doc = d ? { rows: d.rows.slice(0, 400), rowCount: d.rows.length, blankCancel: d.blankCancel, boxes: d.boxes, choices: d.choices, hasTxn: d.hasTxn, hasCn: d.hasCn, noteCount: d.noteCount } : null;
      const b = an.b2b;
      const b2b = b ? { invoices: b.invoices.slice(0, 300), invCount: b.invoices.length, invTotal: b.invTotal, notes: b.notes.slice(0, 300), noteCount: b.notes.length, noteTotal: b.noteTotal } : null;
      return { gstin: an.gstin, profileKey: an.profileKey, kpis: an.kpis, state: an.state, hsn: an.hsn, doc, b2b, choices: an.choices };
    }

    async function build(an) {
      const t0 = t();
      const res = await E.buildWorkbook(st.ds, an, {}, (p) => post({ type: 'progress', stage: 'build', p }));
      const blob = new Blob(res.parts, { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      post({ type: 'built', blob, size: blob.size, ms: t() - t0, gstin: an.gstin });
    }

    return async function handle(m) {
      try {
        if (m.type === 'open') {
          const t0 = t();
          st.mode = m.mode; st.name = m.name;
          st.wb = await E.openFile(m.buffer, m.name);
          st.det = await E.detect(st.wb, m.mode);
          post({
            type: 'detected',
            det: { sheetName: st.det.sheetName, headerRow: st.det.headerRow, headers: st.det.headers, mapping: st.det.mapping, fileLooksB2B: st.det.fileLooksB2B, sheetCount: st.wb.sheets.length },
            ms: t() - t0
          });
        } else if (m.type === 'process') {
          st.mode = m.mode;
          const t0 = t();
          post({ type: 'progress', stage: 'read', p: 0 });
          st.ds = await E.extract(st.wb, st.det, m.mapping, m.mode, (p) => post({ type: 'progress', stage: 'read', p }));
          const t1 = t();
          const an = E.analyze(st.ds, '(All)');
          const t2 = t();
          post({
            type: 'analyzed',
            analysis: slimAnalysis(an),
            gstins: E.gstinList(st.ds),
            preview: E.rawPreview(st.ds, an.idx, 60),
            info: { rows: st.ds.n, skipped: st.ds.skipped, rateFactor: st.ds.rateFactor, sheetName: st.ds.sheetName },
            ms: { read: t1 - t0, analyze: t2 - t1 }
          });
          await build(an);
        } else if (m.type === 'filter') {
          const t0 = t();
          const an = E.analyze(st.ds, m.gstin);
          post({ type: 'analyzed', analysis: slimAnalysis(an), gstins: E.gstinList(st.ds), preview: E.rawPreview(st.ds, an.idx, 60), info: { rows: st.ds.n, skipped: st.ds.skipped, rateFactor: st.ds.rateFactor, sheetName: st.ds.sheetName }, ms: { read: 0, analyze: t() - t0 }, filtered: true });
          await build(an);
        } else if (m.type === 'reset') {
          st.wb = st.det = st.ds = null;
        }
      } catch (err) {
        post({ type: 'error', message: (err && err.message) || String(err) });
      }
    };
  }

  root.createMTRHost = createHost;

  // Inside a dedicated worker: wire it up.
  if (typeof WorkerGlobalScope !== 'undefined' && root instanceof WorkerGlobalScope) {
    const handle = createHost((msg) => root.postMessage(msg));
    root.onmessage = (e) => handle(e.data);
  }
})(typeof self !== 'undefined' ? self : this);
