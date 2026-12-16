/*!
 * MTR Studio – conversion engine
 * Created & Designed by Praveen Kumar
 *
 * Pure JavaScript. Runs inside a Web Worker (browser) or in Node.
 * - Streaming XLSX reader: inflates the sheet in slices and extracts only the
 *   columns that are needed, so very large Amazon MTR files stay light on memory.
 * - Streaming CSV reader.
 * - Pivot calculations (state-wise, HSN-wise, document summary).
 * - Streaming, fully styled XLSX writer.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('../vendor/fflate.min.js'));
  else root.MTREngine = factory(root.fflate);
})(typeof self !== 'undefined' ? self : this, function (fflate) {
  'use strict';

  /* ------------------------------------------------------------------ *
   * Field definitions
   * ------------------------------------------------------------------ */
  // kind: text | date | int | num | rate
  // label = clean display name used on the website and in the Excel headers
  const FIELDS = {
    sellerGstin: { label: 'Seller GSTIN', kind: 'text', aliases: ['sellergstin', 'gstinofsupplier'] },
    invoiceNumber: { label: 'Invoice Number', kind: 'text', aliases: ['invoicenumber', 'invoiceno', 'invoicenum'] },
    invoiceDate: { label: 'Invoice Date', kind: 'date', aliases: ['invoicedate'] },
    transactionType: { label: 'Transaction Type', kind: 'text', aliases: ['transactiontype'] },
    quantity: { label: 'Quantity', kind: 'int', aliases: ['quantity', 'qty'] },
    sku: { label: 'SKU', kind: 'text', aliases: ['sku', 'sellersku', 'merchantsku'] },
    hsn: { label: 'HSN / SAC', kind: 'text', aliases: ['hsnsac', 'hsn', 'hsncode', 'hsnsaccode'] },
    shipToState: { label: 'Ship To State', kind: 'text', aliases: ['shiptostate'] },
    invoiceAmount: { label: 'Invoice Amount', kind: 'num', aliases: ['invoiceamount'] },
    taxExclusiveGross: { label: 'Tax Exclusive Gross', kind: 'num', aliases: ['taxexclusivegross'] },
    totalTaxAmount: { label: 'Total Tax Amount', kind: 'num', aliases: ['totaltaxamount'] },
    cgstRate: { label: 'CGST Rate', kind: 'rate', aliases: ['cgstrate'] },
    sgstRate: { label: 'SGST Rate', kind: 'rate', aliases: ['sgstrate'] },
    utgstRate: { label: 'UTGST Rate', kind: 'rate', aliases: ['utgstrate'] },
    igstRate: { label: 'IGST Rate', kind: 'rate', aliases: ['igstrate'] },
    tcsCgstAmount: { label: 'TCS CGST Amount', kind: 'num', aliases: ['tcscgstamount'] },
    tcsSgstAmount: { label: 'TCS SGST Amount', kind: 'num', aliases: ['tcssgstamount'] },
    tcsUtgstAmount: { label: 'TCS UTGST Amount', kind: 'num', aliases: ['tcsutgstamount'] },
    tcsIgstAmount: { label: 'TCS IGST Amount', kind: 'num', aliases: ['tcsigstamount'] },
    customerGstin: { label: 'Customer Bill To GSTIN', kind: 'text', aliases: ['customerbilltogstid', 'customerbilltogstin', 'buyergstin', 'recipientgstin'] },
    buyerName: { label: 'Buyer Name', kind: 'text', aliases: ['buyername', 'customername', 'receivername'] },
    customerShipGstin: { label: 'Customer Ship To GSTIN', kind: 'text', aliases: ['customershiptogstid', 'customershiptogstin'] },
    billToState: { label: 'Bill To State', kind: 'text', aliases: ['billtostate'] },
    creditNoteNo: { label: 'Credit Note No', kind: 'text', aliases: ['creditnoteno', 'creditnotenumber'] },
    creditNoteDate: { label: 'Credit Note Date', kind: 'date', aliases: ['creditnotedate'] }
  };

  const MANDATORY = ['invoiceNumber', 'invoiceDate', 'quantity', 'sku', 'shipToState', 'invoiceAmount',
    'taxExclusiveGross', 'cgstRate', 'sgstRate', 'utgstRate', 'igstRate',
    'tcsCgstAmount', 'tcsSgstAmount', 'tcsUtgstAmount', 'tcsIgstAmount'];

  const PROFILES = {
    B2C: {
      key: 'B2C',
      mandatory: MANDATORY,
      summary: ['transactionType', 'hsn'],
      optional: ['sellerGstin', 'totalTaxAmount', 'creditNoteNo', 'creditNoteDate'],
      sheetNames: ['B2C Sales Raw Data', 'B2C Sales', 'HSN Summary', 'Doc Summary']
    },
    B2B: {
      key: 'B2B',
      // GSTR-1 Table 4A is filed invoice-wise: the recipient GSTIN and name are required
      mandatory: MANDATORY.concat(['customerGstin', 'buyerName']),
      summary: ['transactionType', 'hsn'],
      optional: ['sellerGstin', 'totalTaxAmount', 'customerShipGstin', 'billToState', 'creditNoteNo', 'creditNoteDate'],
      sheetNames: ['B2B Sales Raw Data', 'B2B Sales', 'B2B Credit Notes', 'HSN Summary', 'Doc Summary']
    }
  };

  /* GST state codes (place of supply) */
  const STATE_CODES = [
    ['01', 'Jammu and Kashmir', ['jammuandkashmir', 'jammukashmir']], ['02', 'Himachal Pradesh', ['himachalpradesh']],
    ['03', 'Punjab', ['punjab']], ['04', 'Chandigarh', ['chandigarh']], ['05', 'Uttarakhand', ['uttarakhand', 'uttaranchal']],
    ['06', 'Haryana', ['haryana']], ['07', 'Delhi', ['delhi', 'newdelhi', 'nctofdelhi']], ['08', 'Rajasthan', ['rajasthan']],
    ['09', 'Uttar Pradesh', ['uttarpradesh']], ['10', 'Bihar', ['bihar']], ['11', 'Sikkim', ['sikkim']],
    ['12', 'Arunachal Pradesh', ['arunachalpradesh']], ['13', 'Nagaland', ['nagaland']], ['14', 'Manipur', ['manipur']],
    ['15', 'Mizoram', ['mizoram']], ['16', 'Tripura', ['tripura']], ['17', 'Meghalaya', ['meghalaya']], ['18', 'Assam', ['assam']],
    ['19', 'West Bengal', ['westbengal']], ['20', 'Jharkhand', ['jharkhand']], ['21', 'Odisha', ['odisha', 'orissa']],
    ['22', 'Chhattisgarh', ['chhattisgarh', 'chattisgarh']], ['23', 'Madhya Pradesh', ['madhyapradesh']], ['24', 'Gujarat', ['gujarat']],
    ['26', 'Dadra and Nagar Haveli and Daman and Diu', ['dadraandnagarhavelianddamananddiu', 'dadranagarhavelidamandiu', 'dadraandnagarhaveli', 'damananddiu', 'dadranagarhaveli', 'damandiu']],
    ['27', 'Maharashtra', ['maharashtra']], ['29', 'Karnataka', ['karnataka']], ['30', 'Goa', ['goa']], ['31', 'Lakshadweep', ['lakshadweep']],
    ['32', 'Kerala', ['kerala']], ['33', 'Tamil Nadu', ['tamilnadu']], ['34', 'Puducherry', ['puducherry', 'pondicherry']],
    ['35', 'Andaman and Nicobar Islands', ['andamanandnicobarislands', 'andamannicobarislands', 'andamanandnicobar', 'andamannicobar']],
    ['36', 'Telangana', ['telangana']], ['37', 'Andhra Pradesh', ['andhrapradesh']], ['38', 'Ladakh', ['ladakh']]
  ];
  const POS = new Map();
  STATE_CODES.forEach(([c, n, keys]) => keys.forEach((k) => POS.set(k, c + '-' + n)));
  function placeOfSupply(state) {
    if (!state) return '';
    const k = String(state).toLowerCase().replace(/&/g, 'and').replace(/[^a-z]/g, '');
    return POS.get(k) || String(state);
  }

  const api = { forceJsInflate: false, forceJsDeflate: false };
  const norm = (s) => String(s == null ? '' : s).toLowerCase().replace(/[^a-z0-9]/g, '');

  /* ------------------------------------------------------------------ *
   * Small helpers
   * ------------------------------------------------------------------ */
  const now = () => (typeof performance !== 'undefined' ? performance.now() : Date.now());
  const r6 = (v) => Math.round(v * 1e6) / 1e6;

  function colIndex(ref) { // "AB12" -> 27 (0 based)
    let n = 0;
    for (let i = 0; i < ref.length; i++) {
      const c = ref.charCodeAt(i);
      if (c >= 65 && c <= 90) n = n * 26 + (c - 64);
      else if (c >= 97 && c <= 122) n = n * 26 + (c - 96);
      else break;
    }
    return n - 1;
  }
  function colLetter(i) {
    let s = ''; i += 1;
    while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = (i - m - 1) / 26; }
    return s;
  }

  const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
  function unescapeXml(s) {
    if (s.indexOf('&') !== -1) {
      s = s.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|amp|lt|gt|quot|apos);/g, (m, e) => {
        if (e[0] === '#') return String.fromCodePoint(e[1] === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10));
        return ENT[e];
      });
    }
    if (s.indexOf('_x') !== -1) s = s.replace(/_x([0-9A-Fa-f]{4})_/g, (m, h) => String.fromCharCode(parseInt(h, 16)));
    return s;
  }
  const XML_BAD = /[&<>\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/;
  function escapeXml(s) {
    if (!XML_BAD.test(s)) return s;
    return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g, '');
  }

  /* Text inside <si> / <is>: concatenate every <t>, skipping phonetic <rPh>. */
  function richText(x) {
    if (x.indexOf('<rPh') !== -1) x = x.replace(/<rPh[\s\S]*?<\/rPh>/g, '');
    let out = '', p = 0;
    for (;;) {
      const s = x.indexOf('<t', p); if (s === -1) break;
      const ch = x.charCodeAt(s + 2);
      if (ch !== 62 && ch !== 32) { p = s + 2; continue; } // not <t> / <t ...>
      const gt = x.indexOf('>', s);
      if (x.charCodeAt(gt - 1) === 47) { p = gt + 1; continue; } // <t/>
      const e = x.indexOf('</t>', gt);
      out += x.slice(gt + 1, e); p = e + 4;
    }
    return unescapeXml(out);
  }

  /* ------------------------------------------------------------------ *
   * ZIP directory reader (central directory) + streaming inflate
   * ------------------------------------------------------------------ */
  function readZipDirectory(u8) {
    const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
    let eocd = -1;
    for (let i = u8.length - 22; i >= Math.max(0, u8.length - 65557); i--) {
      if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) throw new Error('This file is not a valid .xlsx workbook (it may be corrupted or password protected).');
    const count = dv.getUint16(eocd + 10, true);
    let p = dv.getUint32(eocd + 16, true);
    const dec = new TextDecoder();
    const entries = {};
    for (let i = 0; i < count; i++) {
      if (dv.getUint32(p, true) !== 0x02014b50) break;
      const method = dv.getUint16(p + 10, true);
      const csize = dv.getUint32(p + 20, true);
      const usize = dv.getUint32(p + 24, true);
      const nlen = dv.getUint16(p + 28, true), xlen = dv.getUint16(p + 30, true), clen = dv.getUint16(p + 32, true);
      const off = dv.getUint32(p + 42, true);
      const name = dec.decode(u8.subarray(p + 46, p + 46 + nlen)).replace(/\\/g, '/');
      entries[name.toLowerCase()] = { name, method, csize, usize, off };
      p += 46 + nlen + xlen + clen;
    }
    return entries;
  }

  function entryData(u8, e) {
    const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
    const nlen = dv.getUint16(e.off + 26, true), xlen = dv.getUint16(e.off + 28, true);
    const start = e.off + 30 + nlen + xlen;
    return u8.subarray(start, start + e.csize);
  }

  function concatU8(list, len) {
    if (list.length === 1) return list[0];
    const out = new Uint8Array(len); let o = 0;
    for (const c of list) { out.set(c, o); o += c.length; }
    return out;
  }
  const HAS_NATIVE_INFLATE = (() => {
    try { return typeof DecompressionStream !== 'undefined' && !!new DecompressionStream('deflate-raw'); } catch (e) { return false; }
  })();

  /* Streams an entry as raw bytes in ~4 MB blocks. onBytes(u8, final) may return false to stop.
   * Uses the browser's native DecompressionStream when available, otherwise fflate. */
  async function streamEntryBytes(u8, e, onBytes) {
    const data = entryData(u8, e);
    const BLOCK = 4 << 20;
    let stopped = false;
    if (e.method === 0) {
      for (let i = 0; i < data.length && !stopped; i += BLOCK) {
        if (onBytes(data.subarray(i, Math.min(i + BLOCK, data.length)), i + BLOCK >= data.length) === false) stopped = true;
      }
      return;
    }
    if (e.method !== 8) throw new Error('Unsupported compression in workbook.');
    let pend = [], plen = 0;
    const flush = (final) => {
      const blk = plen ? concatU8(pend, plen) : new Uint8Array(0);
      pend = []; plen = 0;
      if (onBytes(blk, final) === false) stopped = true;
    };
    if (HAS_NATIVE_INFLATE && data.length > 64 * 1024 && !api.forceJsInflate) {
      let emitted = false;
      try {
        const ds = new DecompressionStream('deflate-raw');
        const writer = ds.writable.getWriter(), reader = ds.readable.getReader();
        const SL = 1 << 20;
        const feed = (async () => {
          try {
            for (let i = 0; i < data.length && !stopped; i += SL) await writer.write(data.subarray(i, Math.min(i + SL, data.length)));
            if (!stopped) await writer.close();
          } catch (err) { /* cancelled or bad data – surfaced by reader */ }
        })();
        for (;;) {
          const { done, value } = await reader.read();
          if (done) break;
          pend.push(value); plen += value.length;
          if (plen >= BLOCK) {
            emitted = true; flush(false);
            if (stopped) { reader.cancel().catch(() => {}); writer.abort().catch(() => {}); return; }
          }
        }
        await feed;
        emitted = true;
        flush(true);
        return;
      } catch (err) {
        if (emitted || stopped) throw err;
        pend = []; plen = 0; // fall back to fflate
      }
    }
    const inf = new fflate.Inflate((chunk, final) => {
      if (stopped) return;
      pend.push(chunk); plen += chunk.length;
      if (plen >= BLOCK || final) flush(final);
    });
    const SL = 512 * 1024;
    for (let i = 0; i < data.length && !stopped; i += SL) {
      inf.push(data.subarray(i, Math.min(i + SL, data.length)), i + SL >= data.length);
    }
  }

  async function streamEntryText(u8, e, onText) {
    const td = new TextDecoder('utf-8');
    await streamEntryBytes(u8, e, (b, final) => onText(td.decode(b, { stream: !final }), final));
  }
  const PREFIX_RE = /<(\/?)[A-Za-z_][\w.-]*:(?=[A-Za-z_])/g;
  const stripPrefixes = (t) => (t.indexOf(':') === -1 ? t : t.replace(PREFIX_RE, '<$1'));
  function detectPrefix(u8, e) {
    // look at the first bytes of the part: <x:worksheet …> means every tag carries a prefix
    const data = entryData(u8, e);
    let head = '';
    try {
      if (e.method === 0) head = new TextDecoder().decode(data.subarray(0, 4096));
      else { const inf = new fflate.Inflate((c) => { if (head.length < 4096) head += new TextDecoder().decode(c); }); inf.push(data.subarray(0, Math.min(data.length, 8192)), false); }
    } catch (err) { /* partial inflate may throw – head is enough */ }
    return /<[A-Za-z_][\w.-]*:(worksheet|sst|workbook)\b/.test(head);
  }

  async function entryText(u8, e) {
    const parts = [];
    await streamEntryText(u8, e, (t) => { parts.push(t); });
    return parts.join('');
  }

  /* ------------------------------------------------------------------ *
   * XLSX workbook
   * ------------------------------------------------------------------ */
  async function openXlsx(buffer) {
    const u8 = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
    if (u8[0] !== 0x50 || u8[1] !== 0x4b) throw new Error('This file is not a valid .xlsx workbook. If it is password protected, remove the password in Excel and upload again.');
    const entries = readZipDirectory(u8);
    const get = (n) => entries[n.toLowerCase()];
    const wbE = get('xl/workbook.xml');
    if (!wbE) throw new Error('This file is not a valid Excel workbook.');
    const wbXml = stripPrefixes(await entryText(u8, wbE));
    const date1904 = /date1904="(1|true)"/i.test(wbXml);
    const relsE = get('xl/_rels/workbook.xml.rels');
    const rels = {};
    let sstPath = 'xl/sharedStrings.xml';
    if (relsE) {
      const rx = await entryText(u8, relsE);
      rx.replace(/<Relationship\b([^>]*)>/g, (m, a) => {
        const id = /\bId="([^"]*)"/.exec(a), tg = /\bTarget="([^"]*)"/.exec(a), ty = /\bType="([^"]*)"/.exec(a);
        if (id && tg) rels[id[1]] = tg[1];
        if (tg && ty && /sharedStrings$/.test(ty[1])) sstPath = tg[1].charAt(0) === '/' ? tg[1].slice(1) : 'xl/' + tg[1];
        return '';
      });
    }
    const sheets = [];
    wbXml.replace(/<sheet\b([^>]*)\/?>/g, (m, a) => {
      const nm = /\bname="([^"]*)"/.exec(a), rid = /\br:id="([^"]*)"/.exec(a) || /\bid="([^"]*)"/.exec(a);
      const st = /\bstate="([^"]*)"/.exec(a);
      if (!nm || !rid) return '';
      let t = rels[rid[1]] || '';
      t = t.charAt(0) === '/' ? t.slice(1) : 'xl/' + t;
      t = t.replace(/\/\.\//g, '/');
      sheets.push({ name: unescapeXml(nm[1]), path: t, hidden: !!(st && st[1] !== 'visible') });
      return '';
    });
    // shared strings (streamed)
    const sst = [];
    const sstE = get(sstPath) || get('xl/sharedStrings.xml');
    if (sstE) {
      let carry = '';
      await streamEntryText(u8, sstE, (t) => {
        const buf = stripPrefixes(carry + t);
        let p = 0;
        for (;;) {
          const s = buf.indexOf('<si', p); if (s === -1) { p = buf.length; break; }
          const gt = buf.indexOf('>', s); if (gt === -1) { p = s; break; }
          if (buf.charCodeAt(gt - 1) === 47) { sst.push(''); p = gt + 1; continue; }
          const e = buf.indexOf('</si>', gt); if (e === -1) { p = s; break; }
          // fast path: <si><t>text</t></si>
          const inner = buf.substring(gt + 1, e);
          if (inner.charCodeAt(0) === 60 && inner.charCodeAt(1) === 116 && inner.charCodeAt(2) === 62 && inner.indexOf('<', 3) === inner.length - 4) {
            const v = inner.substring(3, inner.length - 4);
            sst.push(v.indexOf('&') === -1 && v.indexOf('_x') === -1 ? v : unescapeXml(v));
          } else sst.push(richText(inner));
          p = e + 5;
        }
        carry = buf.substring(p);
      });
    }
    return { type: 'xlsx', u8, entries, sheets, sst, date1904 };
  }

  /* ---- Byte-level worksheet scanner ---------------------------------
   * Works directly on the inflated UTF-8 bytes: native Uint8Array.indexOf
   * (memchr) to hop between tags, numbers parsed straight from digits,
   * and cells of columns that are not needed are skipped without decoding. */
  const POW10 = [1, 1e1, 1e2, 1e3, 1e4, 1e5, 1e6, 1e7, 1e8, 1e9, 1e10, 1e11, 1e12, 1e13, 1e14, 1e15, 1e16, 1e17, 1e18, 1e19, 1e20, 1e21, 1e22];
  const tdec = new TextDecoder('utf-8');
  function numFromBytes(b, s, e) { // returns NaN if not a plain number
    let i = s, neg = false;
    if (b[i] === 45) { neg = true; i++; } else if (b[i] === 43) i++;
    let m = 0, digits = 0, frac = 0, seenDot = false;
    for (; i < e; i++) {
      const c = b[i];
      if (c >= 48 && c <= 57) { m = m * 10 + (c - 48); digits++; if (seenDot) frac++; }
      else if (c === 46 && !seenDot) seenDot = true;
      else break;
    }
    if (i === e && digits > 0 && digits <= 15 && frac <= 22) { const v = frac ? m / POW10[frac] : m; return neg ? -v : v; }
    // exponent or long mantissa: exact JS parsing
    const str = asciiStr(b, s, e);
    const v = +str;
    return str === '' ? NaN : v;
  }
  function asciiStr(b, s, e) {
    let out = '';
    for (let i = s; i < e; i += 4096) out += String.fromCharCode.apply(null, b.subarray(i, Math.min(e, i + 4096)));
    return out;
  }
  function textFromBytes(b, s, e) { return unescapeXml(tdec.decode(b.subarray(s, e))); }

  /* parse cells of one row; returns position of '</row>' or -1 if incomplete */
  function parseRowBytes(b, from, n, sst, map, row) {
    let p = from, col = -1;
    const mlen = map ? map.length : 0;
    for (;;) {
      let s = b[p] === 60 ? p : b.indexOf(60, p);
      if (s === -1 || s + 2 >= n) return -1;
      const c1 = b[s + 1];
      if (c1 === 47) { // '</'
        if (b[s + 2] === 114) return s; // </row>
        p = s + 2; continue;
      }
      const c2 = b[s + 2];
      if (c1 !== 99 || (c2 !== 32 && c2 !== 62 && c2 !== 47)) { const g = b.indexOf(62, s); if (g === -1) return -1; p = g + 1; continue; }
      // ---- attributes of <c ...>
      let q = s + 2, gt = -1, cIdx = -1, tcode = 0; // tcode: 0 num,1 s,2 str,3 inlineStr,4 b,5 e,6 d
      while (q < n) {
        const ch = b[q];
        if (ch === 62) { gt = q; break; }
        if (ch === 32 && b[q + 2] === 61 && b[q + 3] === 34) {
          const an = b[q + 1];
          if (an === 114) { // r="
            let k = q + 4, v = 0, cc;
            while ((cc = b[k]) >= 65 && cc <= 90) { v = v * 26 + cc - 64; k++; }
            cIdx = v - 1; q = k; continue;
          }
          if (an === 116) { // t="
            const t0 = b[q + 4], t1 = b[q + 5];
            tcode = t0 === 115 ? (t1 === 34 ? 1 : 2) : t0 === 105 ? 3 : t0 === 98 ? 4 : t0 === 101 ? 5 : t0 === 100 ? 6 : 0;
            q += 5; continue;
          }
        }
        q++;
      }
      if (gt === -1) return -1;
      col = cIdx >= 0 ? cIdx : col + 1;
      const selfClose = b[gt - 1] === 47;
      if (map && col >= mlen) return lastClose(b, gt, n, selfClose); // past last needed column
      const slot = map ? map[col] : col;
      if (selfClose) { p = gt + 1; continue; }
      // ---- content
      let vs = gt + 1;
      if (slot < 0) {
        // skip quickly: common shape <v>..</v></c>
        if (b[vs] === 60 && b[vs + 1] === 118 && b[vs + 2] === 62) {
          const ve = b.indexOf(60, vs + 3);
          if (ve === -1) return -1;
          if (b[ve + 4] === 60 && b[ve + 5] === 47 && b[ve + 6] === 99 && b[ve + 7] === 62) { p = ve + 8; continue; }
        }
        const ce = indexOfCloseC(b, gt, n); if (ce === -1) return -1; p = ce + 4; continue;
      }
      const ce = indexOfCloseC(b, gt, n); if (ce === -1) return -1;
      p = ce + 4;
      let val = null;
      if (tcode === 3) { // inline string: <is><t>..</t></is> (possibly rich)
        val = richText(tdec.decode(b.subarray(gt + 1, ce)));
      } else {
        // find <v>
        if (!(b[vs] === 60 && b[vs + 1] === 118 && (b[vs + 2] === 62 || b[vs + 2] === 32))) {
          vs = -1;
          for (let k = gt + 1; k < ce; k++) if (b[k] === 60 && b[k + 1] === 118 && (b[k + 2] === 62 || b[k + 2] === 32)) { vs = k; break; }
          if (vs === -1) continue;
        }
        const vgt = b.indexOf(62, vs);
        if (b[vgt - 1] === 47) continue; // <v/>
        const ve = b.indexOf(60, vgt + 1);
        const s0 = vgt + 1;
        if (tcode === 0) { if (ve > s0) { const v = numFromBytes(b, s0, ve); val = v === v ? v : textFromBytes(b, s0, ve); } }
        else if (tcode === 1) { let k = 0; for (let x = s0; x < ve; x++) k = k * 10 + (b[x] - 48); val = sst[k]; }
        else if (tcode === 2 || tcode === 5) val = textFromBytes(b, s0, ve);
        else if (tcode === 4) val = b[s0] === 49;
        else if (tcode === 6) val = { iso: textFromBytes(b, s0, ve) };
      }
      if (val != null) row[slot] = val;
    }
  }
  function indexOfCloseC(b, from, n) {
    let p = from;
    for (;;) {
      const k = b.indexOf(60, p); if (k === -1 || k + 3 >= n) return -1;
      if (b[k + 1] === 47 && b[k + 2] === 99 && b[k + 3] === 62) return k;
      p = k + 1;
    }
  }
  function lastClose(b, gt, n, selfClose) {
    // find the </row> of this row from the current position
    let p = gt + 1;
    for (;;) {
      const k = b.indexOf(60, p); if (k === -1 || k + 2 >= n) return -1;
      if (b[k + 1] === 47 && b[k + 2] === 114) return k;
      p = k + 1;
    }
  }

  /* Row streamer for one worksheet.
   * want: null => all columns (header scan), or { map: Int32Array colIdx -> slot (-1 = skip), slots }
   * onRow(rowArray) ; return false to stop. The array is reused when `want` is given. */
  async function streamSheetRows(wb, sheet, want, onRow, onProgress) {
    const e = wb.entries[sheet.path.toLowerCase()];
    if (!e) throw new Error('Worksheet "' + sheet.name + '" could not be read.');
    const sst = wb.sst;
    let carry = null, stop = false, consumed = 0;
    const total = e.usize || 1;
    const map = want ? want.map : null;
    const width = want ? want.slots : 0;
    const shared = map ? new Array(width) : null;
    const prefixed = detectPrefix(wb.u8, e);
    const tenc = new TextEncoder(), tdx = new TextDecoder();
    await streamEntryBytes(wb.u8, e, (chunk) => {
      consumed += chunk.length;
      let b = chunk;
      if (carry && carry.length) { b = new Uint8Array(carry.length + chunk.length); b.set(carry, 0); b.set(chunk, carry.length); }
      let tailStart = -1;
      if (prefixed) {
        // cut at the last '>' so no tag (or multi-byte character) is split, carry the rest
        let cut = b.lastIndexOf(62) + 1;
        const tail = b.slice(cut);
        b = tenc.encode(stripPrefixes(tdx.decode(b.subarray(0, cut))));
        tailStart = b.length;
        if (tail.length) { const nb = new Uint8Array(b.length + tail.length); nb.set(b, 0); nb.set(tail, b.length); b = nb; }
      }
      const n = b.length;
      let p = 0, keep = -1;
      for (;;) {
        const s = b.indexOf(60, p);
        if (s === -1) { keep = -1; break; }
        if (s + 5 >= n) { keep = s; break; }
        if (!(b[s + 1] === 114 && b[s + 2] === 111 && b[s + 3] === 119 && (b[s + 4] === 32 || b[s + 4] === 62))) {
          p = s + 1; continue;
        }
        const gt = b.indexOf(62, s); if (gt === -1) { keep = s; break; }
        if (b[gt - 1] === 47) { p = gt + 1; continue; } // empty <row/>
        let row;
        if (map) { row = shared; for (let k = 0; k < width; k++) row[k] = undefined; } else row = [];
        const end = parseRowBytes(b, gt + 1, n, sst, map, row);
        if (end === -1) { keep = s; break; }
        p = end + 6;
        if (onRow(row) === false) { stop = true; break; }
      }
      if (prefixed && tailStart >= 0 && tailStart < b.length && (keep === -1 || keep > tailStart)) keep = tailStart;
      carry = (!stop && keep >= 0) ? b.slice(keep) : null;
      if (onProgress) onProgress(Math.min(consumed / total, 1));
      return !stop;
    });
  }

  /* ------------------------------------------------------------------ *
   * CSV (streamed from a Uint8Array)
   * ------------------------------------------------------------------ */
  function openCsv(buffer) {
    const u8 = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
    return { type: 'csv', u8, sheets: [{ name: 'CSV', path: '' }], date1904: false };
  }
  function streamCsvRows(wb, want, onRow, onProgress) {
    const u8 = wb.u8, td = new TextDecoder('utf-8');
    const SL = 4 << 20;
    let field = '', row = [], inQ = false, col = 0, stop = false, first = true, pendingQuote = false;
    const map = want ? want.map : null;
    const push = () => {
      if (map) { const sl = col < map.length ? map[col] : -1; if (sl >= 0) row[sl] = csvVal(field); }
      else row[col] = csvVal(field);
      field = ''; col++;
    };
    const endRow = () => {
      push();
      const out = row; row = want ? new Array(want.slots) : []; col = 0;
      if (onRow(out) === false) stop = true;
    };
    if (want) row = new Array(want.slots);
    for (let off = 0; off < u8.length && !stop; off += SL) {
      let t = td.decode(u8.subarray(off, off + SL), { stream: off + SL < u8.length });
      if (first) { if (t.charCodeAt(0) === 0xFEFF) t = t.slice(1); first = false; }
      let i = 0, start = 0;
      const n = t.length;
      while (i < n && !stop) {
        const c = t.charCodeAt(i);
        if (pendingQuote) { // previous chunk ended with a quote inside quoted field
          pendingQuote = false;
          if (c === 34) { field += '"'; i++; start = i; continue; }
          inQ = false;
        }
        if (inQ) {
          if (c === 34) {
            field += t.slice(start, i);
            if (i + 1 >= n) { pendingQuote = true; i++; start = i; continue; }
            if (t.charCodeAt(i + 1) === 34) { field += '"'; i += 2; start = i; continue; }
            inQ = false; i++; start = i; continue;
          }
          i++; continue;
        }
        if (c === 34) { field += t.slice(start, i); inQ = true; i++; start = i; continue; }
        if (c === 44) { field += t.slice(start, i); push(); i++; start = i; continue; }
        if (c === 10 || c === 13) {
          field += t.slice(start, i); endRow();
          if (c === 13 && t.charCodeAt(i + 1) === 10) i++;
          i++; start = i; continue;
        }
        i++;
      }
      if (!stop) field += t.slice(start, n);
      if (onProgress) onProgress(Math.min((off + SL) / u8.length, 1));
    }
    if (!stop && (field !== '' || col > 0)) endRow();
  }
  function csvVal(s) {
    if (s === '') return null;
    const t = s.trim();
    if (t !== '' && /^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/.test(t)) {
      // keep long digit strings (e.g. order ids, leading zeros) as text
      if ((t.length > 15 && t.indexOf('.') === -1) || (t.length > 1 && t[0] === '0' && t[1] !== '.')) return s;
      return +t;
    }
    return s;
  }

  /* ------------------------------------------------------------------ *
   * Open + header detection + auto mapping
   * ------------------------------------------------------------------ */
  async function openFile(buffer, fileName) {
    const lower = String(fileName || '').toLowerCase();
    if (/\.csv$/.test(lower)) return openCsv(buffer);
    if (/\.xls$/.test(lower)) throw new Error('Old .xls files are not supported. Please open it in Excel and "Save As" .xlsx, then upload again.');
    return openXlsx(buffer);
  }

  async function rowsOf(wb, sheet, want, onRow, onProgress) {
    if (wb.type === 'csv') return streamCsvRows(wb, want, onRow, onProgress);
    return streamSheetRows(wb, sheet, want, onRow, onProgress);
  }

  const ALL_FIELDS = Object.keys(FIELDS);
  function matchField(h) {
    const n = norm(h);
    if (!n) return null;
    for (const k of ALL_FIELDS) if (FIELDS[k].aliases.indexOf(n) !== -1) return k;
    return null;
  }

  /* Scan every sheet's first rows, pick the sheet + header row that best matches. */
  async function detect(wb, profileKey) {
    const profile = PROFILES[profileKey] || PROFILES.B2C;
    const needed = profile.mandatory.concat(profile.summary);
    let best = null;
    for (let si = 0; si < wb.sheets.length; si++) {
      const sh = wb.sheets[si];
      const rows = [];
      try {
        await rowsOf(wb, sh, null, (r) => { rows.push(r); return rows.length < 30; });
      } catch (err) { continue; }
      rows.forEach((r, ri) => {
        let score = 0;
        const seen = {};
        for (let c = 0; c < r.length; c++) {
          const f = matchField(r[c]);
          if (f && !seen[f]) { seen[f] = 1; if (needed.indexOf(f) !== -1) score++; }
        }
        if (score > 0 && (!best || score > best.score)) best = { sheetIndex: si, headerRow: ri, score, row: r };
      });
    }
    if (!best) {
      // fall back to the first sheet / first non-empty row
      const rows = [];
      await rowsOf(wb, wb.sheets[0], null, (r) => { rows.push(r); return rows.length < 30; });
      let ri = rows.findIndex((r) => r.some((v) => v != null && v !== ''));
      if (ri < 0) throw new Error('The file looks empty – no header row was found.');
      best = { sheetIndex: 0, headerRow: ri, score: 0, row: rows[ri] };
    }
    const headers = [];
    for (let c = 0; c < best.row.length; c++) {
      const v = best.row[c];
      if (v != null && String(v).trim() !== '') headers.push({ index: c, name: String(v).trim() });
    }
    const mapping = {};
    headers.forEach((h) => {
      const f = matchField(h.name);
      if (f && mapping[f] == null) mapping[f] = h.index;
    });
    const fileLooksB2B = mapping.customerGstin != null || /b2b/i.test(wb.sheets[best.sheetIndex].name || '');
    return {
      sheetIndex: best.sheetIndex,
      sheetName: wb.sheets[best.sheetIndex].name,
      headerRow: best.headerRow,
      headers,
      mapping,
      fileLooksB2B
    };
  }

  function validate(profileKey, mapping) {
    const p = PROFILES[profileKey];
    const missing = p.mandatory.filter((f) => mapping[f] == null);
    const missingSummary = p.summary.filter((f) => mapping[f] == null);
    return { missing, missingSummary, ok: missing.length === 0 };
  }

  /* ------------------------------------------------------------------ *
   * Column extraction
   * ------------------------------------------------------------------ */
  class Col {
    constructor(kind) { this.kind = kind; this.len = 0; this.cap = 1024; this.alloc(); }
    alloc() { this.data = (this.kind === 'text') ? new Array(this.cap) : new Float64Array(this.cap).fill(NaN); }
    grow() {
      const n = this.cap * 2;
      if (this.kind === 'text') { this.data.length = n; } else { const d = new Float64Array(n).fill(NaN); d.set(this.data); this.data = d; }
      this.cap = n;
    }
  }

  function excelSerialFromParts(y, mo, d, h, mi, s, base1904) {
    const ms = Date.UTC(y, mo - 1, d, h || 0, mi || 0, s || 0);
    const serial = ms / 86400000 + 25569; // days since 1899-12-30
    return base1904 ? serial - 1462 : serial;
  }
  function parseDateString(s) {
    let m = /^\s*(\d{4})-(\d{1,2})-(\d{1,2})(?:[T ](\d{1,2}):(\d{2})(?::(\d{2}))?)?/.exec(s);
    if (m) return excelSerialFromParts(+m[1], +m[2], +m[3], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0));
    const MON = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, sept: 9, oct: 10, nov: 11, dec: 12 };
    let mm = /^\s*(\d{1,2})[-\/. ]([A-Za-z]{3,9})[-\/., ]+(\d{2,4})/.exec(s);
    if (mm && MON[mm[2].toLowerCase().slice(0, mm[2].length === 4 ? 4 : 3)]) {
      const y = +mm[3] < 100 ? 2000 + +mm[3] : +mm[3];
      return excelSerialFromParts(y, MON[mm[2].toLowerCase().slice(0, mm[2].length === 4 ? 4 : 3)], +mm[1], 0, 0, 0);
    }
    m = /^\s*(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{4})(?:[ T,]+(\d{1,2}):(\d{2})(?::(\d{2}))?\s*([AaPp][Mm])?)?/.exec(s);
    if (m) {
      let h = +(m[4] || 0);
      if (m[7]) { const pm = /p/i.test(m[7]); if (pm && h < 12) h += 12; if (!pm && h === 12) h = 0; }
      return excelSerialFromParts(+m[3], +m[2], +m[1], h, +(m[5] || 0), +(m[6] || 0));
    }
    return NaN;
  }
  function toNumber(v) {
    if (typeof v === 'number') return v;
    if (v == null) return NaN;
    if (typeof v === 'boolean') return v ? 1 : 0;
    const t = String(v).replace(/[,\s₹]/g, '');
    if (t === '' || t === '-') return NaN;
    if (/%$/.test(t)) return +t.slice(0, -1) / 100;
    const n = +t;
    return n;
  }

  /* Reads the whole data sheet and returns typed columns. */
  async function extract(wb, det, mapping, profileKey, onProgress) {
    const p = PROFILES[profileKey];
    const fields = ALL_FIELDS.filter((f) => mapping[f] != null);
    const sheet = wb.sheets[det.sheetIndex];
    const maxCol = Math.max.apply(null, fields.map((f) => mapping[f])) + 1;
    const map = new Int32Array(maxCol).fill(-1);
    // two fields may point to the same source column – handle with an alias list
    const slotOfField = {}; const srcSlots = [];
    fields.forEach((f) => {
      const c = mapping[f];
      if (map[c] === -1) { map[c] = srcSlots.length; srcSlots.push(c); }
      slotOfField[f] = map[c];
    });
    const want = { map, slots: srcSlots.length };
    const cols = {};
    fields.forEach((f) => { cols[f] = new Col(FIELDS[f].kind === 'text' ? 'text' : 'num'); });
    const keyFields = ['invoiceNumber', 'invoiceDate', 'sku', 'shipToState', 'transactionType'].filter((f) => mapping[f] != null);
    let rowNo = -1, n = 0, skipped = 0;
    const dateText = []; // keep unparsable date strings
    const dateShift = wb.date1904 ? 1462 : 0; // output always uses the 1900 date system
    const F = fields.length;
    const fCols = fields.map((f) => cols[f]);
    const fSlot = Int32Array.from(fields.map((f) => slotOfField[f]));
    const fKind = fields.map((f) => { const k = FIELDS[f].kind; return k === 'text' ? 0 : k === 'date' ? 1 : 2; });
    const kSlot = Int32Array.from(keyFields.map((f) => slotOfField[f]));
    let lastPct = -1;
    await rowsOf(wb, sheet, want, (r) => {
      rowNo++;
      if (rowNo <= det.headerRow) return true;
      // skip blank rows and stray "total" rows (no identifying fields)
      let has = false;
      for (let k = 0; k < kSlot.length; k++) {
        const v = r[kSlot[k]];
        if (v != null && (typeof v !== 'string' || v.trim() !== '')) { has = true; break; }
      }
      if (!has) {
        for (let k = 0; k < r.length; k++) if (r[k] != null && r[k] !== '') { skipped++; break; }
        return true;
      }
      for (let k = 0; k < F; k++) {
        const c = fCols[k];
        if (n >= c.cap) c.grow();
        const v = r[fSlot[k]];
        const kind = fKind[k];
        if (kind === 0) {
          c.data[n] = v == null ? null : (typeof v === 'string' ? (v.length && (v.charCodeAt(0) <= 32 || v.charCodeAt(v.length - 1) <= 32) ? v.trim() : v) : (typeof v === 'object' ? v.iso : String(v)));
        } else if (kind === 1) {
          let d = NaN;
          if (typeof v === 'number') d = v + dateShift;
          else if (v && typeof v === 'object') d = parseDateString(v.iso);
          else if (v != null && v !== '') { d = parseDateString(String(v)); if (d !== d && fields[k] === 'invoiceDate') dateText[n] = String(v); }
          c.data[n] = d === d ? Math.floor(d + 1e-9) : d; // keep the date only (no time)
        } else {
          c.data[n] = typeof v === 'number' ? v : toNumber(v);
        }
      }
      n++;
      return true;
    }, (pr) => {
      const pct = Math.floor(pr * 100);
      if (onProgress && pct !== lastPct) { lastPct = pct; onProgress(pr); }
    });
    fields.forEach((f) => { cols[f].len = n; });

    // Rates -> percentage (x100). Detect files that already hold percentages.
    const rateFields = ['cgstRate', 'sgstRate', 'utgstRate', 'igstRate'].filter((f) => cols[f]);
    let maxRate = 0;
    rateFields.forEach((f) => { const d = cols[f].data; for (let i = 0; i < n; i++) { const v = d[i]; if (v > maxRate) maxRate = v; } });
    const rateFactor = maxRate <= 1 ? 100 : 1;
    rateFields.forEach((f) => {
      const d = cols[f].data;
      for (let i = 0; i < n; i++) { const v = d[i]; if (!Number.isNaN(v)) d[i] = Math.round(v * rateFactor * 1e6) / 1e6; }
    });
    return { n, cols, dateText, skipped, rateFactor, profileKey, mapping, sheetName: sheet.name };
  }

  /* ------------------------------------------------------------------ *
   * Aggregations
   * ------------------------------------------------------------------ */
  function filterIndex(ds, gstin) {
    const n = ds.n;
    if (!gstin || gstin === '(All)' || !ds.cols.sellerGstin) return null;
    const g = ds.cols.sellerGstin.data, out = [];
    for (let i = 0; i < n; i++) if ((g[i] || '') === gstin) out.push(i);
    return Int32Array.from(out);
  }
  function forRows(ds, idx, fn) {
    if (idx) for (let k = 0; k < idx.length; k++) fn(idx[k]);
    else for (let i = 0; i < ds.n; i++) fn(i);
  }
  function gstinList(ds, idx) {
    if (!ds.cols.sellerGstin) return [];
    const s = new Set(), d = ds.cols.sellerGstin.data;
    forRows(ds, idx, (i) => { if (d[i]) s.add(d[i]); });
    return Array.from(s).sort();
  }

  const textCmp = (a, b) => { const A = a.toUpperCase(), B = b.toUpperCase(); return A < B ? -1 : A > B ? 1 : 0; };
  // Excel pivot ordering: numbers, then text, blanks last
  function itemCmp(a, b) {
    if (a.blank !== b.blank) return a.blank ? 1 : -1;
    if (a.isNum !== b.isNum) return a.isNum ? -1 : 1;
    if (a.isNum) return a.num - b.num;
    return textCmp(a.text, b.text);
  }
  // Natural document-number order: IN-1, IN-2 … IN-10
  function natKey(s) {
    const m = /^(.*?)(\d+)$/.exec(s);
    return m ? { p: m[1].toUpperCase(), n: parseInt(m[2], 10), s: s.toUpperCase() } : { p: s.toUpperCase(), n: -1, s: s.toUpperCase() };
  }
  function natCmp(a, b) { // a, b = natKey
    if (a.p !== b.p) return a.p < b.p ? -1 : 1;
    if (a.n !== b.n) return a.n - b.n;
    return a.s < b.s ? -1 : a.s > b.s ? 1 : 0;
  }

  const isRefund = (t) => t != null && /refund|return/i.test(t);
  const isCancel = (t) => t != null && /cancel/i.test(t);

  function totalTax(ds, i) {
    if (ds.cols.totalTaxAmount) { const v = ds.cols.totalTaxAmount.data[i]; return v !== v ? 0 : v; }
    const a = ds.cols.invoiceAmount.data[i], g = ds.cols.taxExclusiveGross.data[i];
    return r6((a !== a ? 0 : a) - (g !== g ? 0 : g));
  }
  /* Net quantity: Shipment +, Refund −, Cancel 0 (a cancelled order never shipped) */
  function netQty(ds, i) {
    const q = ds.cols.quantity.data[i];
    if (q !== q) return NaN;
    const t = ds.cols.transactionType ? ds.cols.transactionType.data[i] : null;
    if (t != null && t !== '') {
      if (isRefund(t)) return -Math.abs(q);
      if (isCancel(t)) return 0;
      return q;
    }
    const g = ds.cols.taxExclusiveGross.data[i];
    return g < 0 ? -Math.abs(q) : q;
  }

  /* Neumaier compensated sums – exact totals even over millions of rows */
  class Acc {
    constructor(n) { this.s = new Float64Array(n || 3); this.c = new Float64Array(n || 3); }
    add(k, x) { const s = this.s[k], t = s + x; this.c[k] += Math.abs(s) >= Math.abs(x) ? (s - t) + x : (x - t) + s; this.s[k] = t; }
    v(k) { return r6(this.s[k] + this.c[k]); }
  }

  function hasUtgst(ds) { const d = ds.cols.utgstRate.data; for (let i = 0; i < ds.n; i++) if (d[i] > 0) return true; return false; }

  /* Pivot: first field × rates → net qty, gross, total tax */
  function pivot(ds, idx, firstField, firstNumeric) {
    const c = ds.cols;
    const rateFields = hasUtgst(ds) ? ['cgstRate', 'sgstRate', 'utgstRate', 'igstRate'] : ['cgstRate', 'sgstRate', 'igstRate'];
    const groups = new Map(), labelOf = new Map();
    const first = c[firstField] ? c[firstField].data : null;
    const g = c.taxExclusiveGross.data;
    const T = new Acc(3);
    forRows(ds, idx, (i) => {
      const raw = first ? first[i] : null;
      const label = raw == null || raw === '' ? null : String(raw);
      const k1 = label == null ? '\u0000' : label.toUpperCase();
      if (label != null && !labelOf.has(k1)) labelOf.set(k1, label);
      let key = k1;
      const rates = new Array(rateFields.length);
      for (let r = 0; r < rateFields.length; r++) { const v = c[rateFields[r]].data[i]; rates[r] = v; key += '|' + (v !== v ? '' : v); }
      let gr = groups.get(key);
      if (!gr) { gr = { k1, rates, acc: new Acc(3) }; groups.set(key, gr); }
      const q = netQty(ds, i), gv = g[i], tv = totalTax(ds, i);
      const qq = q === q ? q : 0, gg = gv === gv ? gv : 0;
      gr.acc.add(0, qq); gr.acc.add(1, gg); gr.acc.add(2, tv);
      T.add(0, qq); T.add(1, gg); T.add(2, tv);
    });
    // drop groups that only hold cancelled orders (net quantity, value and tax all zero, no tax rate)
    const rows = Array.from(groups.values()).filter((r) => r.acc.v(0) !== 0 || r.acc.v(1) !== 0 || r.acc.v(2) !== 0 || r.rates.some((v) => v > 0));
    rows.forEach((r) => {
      r.label = r.k1 === '\u0000' ? null : labelOf.get(r.k1);
      r.item = mkItem(r.label, firstNumeric);
      r.rateItems = r.rates.map((v) => ({ blank: v !== v, isNum: v === v, num: v, text: '' }));
    });
    rows.sort((a, b) => {
      let d = itemCmp(a.item, b.item); if (d) return d;
      for (let k = 0; k < a.rateItems.length; k++) { d = itemCmp(a.rateItems[k], b.rateItems[k]); if (d) return d; }
      return 0;
    });
    return {
      rateFields,
      rows: rows.map((r) => ({ label: r.label, labelIsNum: r.item.isNum, labelNum: r.item.num, rates: r.rates, qty: r.acc.v(0), gross: r.acc.v(1), tax: r.acc.v(2) })),
      total: { qty: T.v(0), gross: T.v(1), tax: T.v(2) }
    };
  }
  function mkItem(label, numericAllowed) {
    if (label == null) return { blank: true, isNum: false, num: 0, text: '' };
    if (numericAllowed && /^\d+(\.\d+)?$/.test(label)) return { blank: false, isNum: true, num: +label, text: label };
    return { blank: false, isNum: false, num: 0, text: label };
  }

  /* ---- Document summary (GSTR-1 Table 13) ---- */
  const TYPE_ORDER = (t) => (/shipment/i.test(t) ? 0 : /replace/i.test(t) ? 1 : /refund|return/i.test(t) ? 2 : /cancel/i.test(t) ? 3 : 4);
  function docSummary(ds, idx) {
    const c = ds.cols;
    const inv = c.invoiceNumber.data, tt = c.transactionType ? c.transactionType.data : null;
    const dt = c.invoiceDate.data, gs = c.sellerGstin ? c.sellerGstin.data : null;
    const cnCol = c.creditNoteNo ? c.creditNoteNo.data : null;
    const invoices = new Map();
    const notes = new Map();
    let blankCancel = 0, blankOther = 0;
    forRows(ds, idx, (i) => {
      const iv = inv[i] == null || inv[i] === '' ? null : String(inv[i]);
      const ty = tt ? (tt[i] == null || tt[i] === '' ? null : String(tt[i])) : null;
      const g = gs ? (gs[i] || '') : '';
      if (cnCol && cnCol[i]) {
        const K = cnCol[i].toUpperCase();
        if (!notes.has(K)) notes.set(K, { name: cnCol[i], gstin: g });
      }
      if (iv == null) { if (isCancel(ty)) blankCancel++; else blankOther++; return; }
      const K = iv.toUpperCase();
      let st = invoices.get(K);
      if (!st) { st = { name: iv, gstin: g, date: NaN, types: [], cancel: false, other: false, refund: false, cns: [] }; invoices.set(K, st); }
      const d = dt[i]; if (d === d && !(st.date <= d)) st.date = d;
      if (ty != null && st.types.indexOf(ty) === -1) st.types.push(ty);
      if (isCancel(ty)) st.cancel = true; else st.other = true;
      if (isRefund(ty)) st.refund = true;
      if (cnCol && cnCol[i] && st.cns.indexOf(cnCol[i]) === -1) st.cns.push(cnCol[i]);
    });
    const list = Array.from(invoices.values());
    list.forEach((s) => { s.key = natKey(s.name); s.types.sort((a, b) => TYPE_ORDER(a) - TYPE_ORDER(b) || textCmp(a, b)); });
    list.sort((a, b) => natCmp(a.key, b.key));
    const rows = list.map((s) => ({
      inv: s.name, date: s.date, type: s.types.join(', '),
      status: s.cancel && !s.other ? 'Cancelled' : s.refund ? 'Refunded' : 'Issued',
      cn: s.cns.join(', '), gstin: s.gstin
    }));
    const choices = ['(All)'].concat(Array.from(new Set(list.map((s) => s.gstin).concat(Array.from(notes.values()).map((n) => n.gstin)).filter(Boolean))).sort());
    const boxes = {};
    if (choices.length === 2) { // one GSTIN: (All) is the same set of documents
      boxes['(All)'] = boxes[choices[1]] = seriesRows(list, 'Invoices for outward supply', (s) => s.cancel && !s.other)
        .concat(seriesRows(Array.from(notes.values()), 'Credit Note', () => false));
    } else choices.forEach((ch) => {
      const pick = (s) => ch === '(All)' || s.gstin === ch;
      boxes[ch] = seriesRows(list.filter(pick), 'Invoices for outward supply', (s) => s.cancel && !s.other)
        .concat(seriesRows(Array.from(notes.values()).filter(pick), 'Credit Note', () => false));
    });
    return { rows, blankCancel, blankOther, choices, boxes, invoiceCount: list.length, noteCount: notes.size, hasTxn: !!tt, hasCn: !!cnCol };
  }
  /* Groups document numbers into series (prefix + running number) */
  function seriesRows(docs, nature, isCancelled) {
    const series = new Map(), other = [];
    docs.forEach((d) => {
      const m = /^(.*?)(\d+)$/.exec(d.name);
      if (!m || m[2].length > 15) { other.push(d); return; }   // >15 digits cannot be counted exactly
      const P = m[1].toUpperCase();
      let s = series.get(P);
      if (!s) { s = { prefix: m[1], min: Infinity, max: -Infinity, minName: '', maxName: '', nums: new Map() }; series.set(P, s); }
      const num = parseInt(m[2], 10);
      if (num < s.min) { s.min = num; s.minName = d.name; }
      if (num > s.max) { s.max = num; s.maxName = d.name; }
      const c = isCancelled(d), prev = s.nums.get(num);
      s.nums.set(num, prev === undefined ? c : prev && c);
    });
    const out = [];
    Array.from(series.values()).sort((a, b) => textCmp(a.prefix, b.prefix)).forEach((s) => {
      const total = s.max - s.min + 1;
      let cancelledUsed = 0;
      s.nums.forEach((v) => { if (v) cancelledUsed++; });
      const missing = total - s.nums.size;             // numbers never used in the series
      const cancelled = missing + cancelledUsed;
      out.push({ nature, series: s.prefix || '(numeric)', min: s.minName, max: s.maxName, total, cancelled, final: total - cancelled });
    });
    if (other.length) {
      other.sort((a, b) => natCmp(natKey(a.name), natKey(b.name)));
      const cancelled = other.filter(isCancelled).length;
      out.push({ nature, series: '(other)', min: other[0].name, max: other[other.length - 1].name, total: other.length, cancelled, final: other.length - cancelled });
    }
    return out;
  }

  /* ---- B2B: GSTR-1 Table 4A (invoices) and 9B (credit notes) ---- */
  function splitTax(ds, i, tax) {
    const c = ds.cols;
    const cg = c.cgstRate.data[i] || 0, sg = c.sgstRate.data[i] || 0, ug = c.utgstRate.data[i] || 0, ig = c.igstRate.data[i] || 0;
    const r = cg + sg + ug + ig;
    if (!r) return [0, 0, 0, r];
    return [tax * ig / r, tax * cg / r, tax * (sg + ug) / r, r];
  }
  function b2bLists(ds, idx) {
    const c = ds.cols;
    const inv = c.invoiceNumber.data, tt = c.transactionType ? c.transactionType.data : null;
    const gs = c.sellerGstin ? c.sellerGstin.data : null, cg = c.customerGstin ? c.customerGstin.data : null, bn = c.buyerName ? c.buyerName.data : null;
    const dt = c.invoiceDate.data, st = c.shipToState.data, amt = c.invoiceAmount.data, gross = c.taxExclusiveGross.data;
    const cnNo = c.creditNoteNo ? c.creditNoteNo.data : null, cnDt = c.creditNoteDate ? c.creditNoteDate.data : null;
    const invMap = new Map(), invValue = new Map(), cnMap = new Map(), cnValue = new Map();
    const T = new Acc(5), CT = new Acc(5);
    forRows(ds, idx, (i) => {
      const ty = tt ? tt[i] : null;
      if (isCancel(ty)) return;
      const iv = inv[i] ? String(inv[i]) : '';
      const tax = totalTax(ds, i), [ig, cgs, sgs, rate] = splitTax(ds, i, tax);
      const a = amt[i] === amt[i] ? amt[i] : 0, g = gross[i] === gross[i] ? gross[i] : 0;
      const refund = isRefund(ty) || (!tt && g < 0);
      if (!refund) {
        const key = iv.toUpperCase() + '|' + rate;
        let r = invMap.get(key);
        if (!r) { r = { seller: gs ? gs[i] || '' : '', gstin: cg ? cg[i] || '' : '', name: bn ? bn[i] || '' : '', inv: iv, date: dt[i], pos: placeOfSupply(st[i]), rate: r6(rate), acc: new Acc(4) }; invMap.set(key, r); }
        r.acc.add(0, g); r.acc.add(1, ig); r.acc.add(2, cgs); r.acc.add(3, sgs);
        invValue.set(iv.toUpperCase(), (invValue.get(iv.toUpperCase()) || 0) + a);
        T.add(0, g); T.add(1, ig); T.add(2, cgs); T.add(3, sgs);
      } else {
        const note = cnNo && cnNo[i] ? String(cnNo[i]) : iv;
        const key = note.toUpperCase() + '|' + rate;
        let r = cnMap.get(key);
        if (!r) {
          const nd = cnDt && cnDt[i] === cnDt[i] ? cnDt[i] : dt[i];
          r = { seller: gs ? gs[i] || '' : '', gstin: cg ? cg[i] || '' : '', name: bn ? bn[i] || '' : '', note, noteDate: nd, inv: iv, invDate: dt[i], pos: placeOfSupply(st[i]), rate: r6(rate), acc: new Acc(4) };
          cnMap.set(key, r);
        }
        r.acc.add(0, Math.abs(g)); r.acc.add(1, Math.abs(ig)); r.acc.add(2, Math.abs(cgs)); r.acc.add(3, Math.abs(sgs));
        cnValue.set(note.toUpperCase(), (cnValue.get(note.toUpperCase()) || 0) + Math.abs(a));
        CT.add(0, Math.abs(g)); CT.add(1, Math.abs(ig)); CT.add(2, Math.abs(cgs)); CT.add(3, Math.abs(sgs));
      }
    });
    const fin = (m, valMap, keyName) => {
      const arr = Array.from(m.values());
      arr.forEach((r) => { r.k = natKey(r[keyName]); r.value = r6(valMap.get(r[keyName].toUpperCase()) || 0); r.taxable = r.acc.v(0); r.igst = r.acc.v(1); r.cgst = r.acc.v(2); r.sgst = r.acc.v(3); delete r.acc; });
      arr.sort((a, b) => natCmp(a.k, b.k) || a.rate - b.rate);
      arr.forEach((r) => delete r.k);
      return arr;
    };
    return {
      invoices: fin(invMap, invValue, 'inv'), invTotal: { taxable: T.v(0), igst: T.v(1), cgst: T.v(2), sgst: T.v(3), value: r6(Array.from(invValue.values()).reduce((s, v) => s + v, 0)) },
      notes: fin(cnMap, cnValue, 'note'), noteTotal: { taxable: CT.v(0), igst: CT.v(1), cgst: CT.v(2), sgst: CT.v(3), value: r6(Array.from(cnValue.values()).reduce((s, v) => s + v, 0)) }
    };
  }

  function kpis(ds, idx) {
    const c = ds.cols;
    let rows = 0;
    const A = new Acc(5);
    const states = new Set(), invs = new Set();
    const G = c.taxExclusiveGross.data, AM = c.invoiceAmount.data;
    const tc = ['tcsCgstAmount', 'tcsSgstAmount', 'tcsUtgstAmount', 'tcsIgstAmount'].map((f) => c[f].data);
    const ST = c.shipToState.data, IV = c.invoiceNumber.data;
    let lastState = null, lastInv = null;
    forRows(ds, idx, (i) => {
      rows++;
      const q = netQty(ds, i), g = G[i], a = AM[i];
      let tcs = 0;
      for (let k = 0; k < 4; k++) { const v = tc[k][i]; if (v === v) tcs += v; }
      A.add(0, q === q ? q : 0); A.add(1, g === g ? g : 0); A.add(2, totalTax(ds, i)); A.add(3, a === a ? a : 0); A.add(4, tcs);
      const st = ST[i]; if (st && st !== lastState) { states.add(st.toUpperCase()); lastState = st; }
      const iv = IV[i]; if (iv && iv !== lastInv) { invs.add(iv.toUpperCase()); lastInv = iv; }
    });
    return { rows, qty: A.v(0), gross: A.v(1), tax: A.v(2), amount: A.v(3), tcs: A.v(4), states: states.size, invoices: invs.size };
  }

  function analyze(ds, gstin) {
    const t0 = now();
    const idx = filterIndex(ds, gstin);
    const res = {
      gstin: gstin || '(All)',
      profileKey: ds.profileKey,
      kpis: kpis(ds, idx),
      state: pivot(ds, idx, 'shipToState', false),
      hsn: ds.cols.hsn ? pivot(ds, idx, 'hsn', true) : null,
      doc: docSummary(ds, idx),
      b2b: ds.profileKey === 'B2B' ? b2bLists(ds, idx) : null,
      choices: ['(All)'].concat(gstinList(ds, idx)),
      idx
    };
    res.ms = now() - t0;
    return res;
  }

  /* ---- Raw sheet columns ---- */
  function rawSpec(ds) {
    const p = PROFILES[ds.profileKey], c = ds.cols;
    const keys = ['sellerGstin', 'invoiceNumber', 'invoiceDate', 'transactionType'];
    if (p.key === 'B2B') keys.push('customerGstin', 'buyerName');
    keys.push('quantity', 'netQuantity', 'sku', 'hsn', 'shipToState');
    if (p.key === 'B2B') { if (c.billToState) keys.push('billToState'); if (c.customerShipGstin) keys.push('customerShipGstin'); }
    keys.push('invoiceAmount', 'taxExclusiveGross', 'totalTax', 'cgstRate', 'sgstRate', 'utgstRate', 'igstRate',
      'tcsCgstAmount', 'tcsSgstAmount', 'tcsUtgstAmount', 'tcsIgstAmount');
    if (c.creditNoteNo) keys.push('creditNoteNo');
    if (c.creditNoteDate) keys.push('creditNoteDate');
    return keys.map((k) => {
      if (k === 'netQuantity') return { key: k, label: 'Net Quantity', kind: 'int', get: (i) => netQty(ds, i) };
      if (k === 'totalTax') return { key: k, label: 'Total Tax Amount', kind: 'num', get: (i) => totalTax(ds, i) };
      const f = FIELDS[k], col = c[k];
      const label = f.kind === 'rate' ? f.label + ' (%)' : f.label;
      const kind = k === 'hsn' ? 'hsn' : f.kind;
      return { key: k, label, kind, data: col ? col.data : null };
    });
  }
  const hsnVal = (v) => (v != null && /^\d{1,15}$/.test(v) ? +v : v);

  /* Small preview of the raw sheet (first rows) */
  function rawPreview(ds, idx, limit) {
    const spec = rawSpec(ds);
    const rows = [];
    const total = idx ? idx.length : ds.n;
    for (let k = 0; k < Math.min(limit, total); k++) {
      const i = idx ? idx[k] : k;
      rows.push(spec.map((s) => {
        let v = s.get ? s.get(i) : s.data ? s.data[i] : null;
        if (s.kind === 'date' && v !== v && s.key === 'invoiceDate' && ds.dateText[i]) return ds.dateText[i];
        return (typeof v === 'number' && v !== v) ? null : v;
      }));
    }
    return { headers: spec.map((s) => s.label), kinds: spec.map((s) => s.kind), rows, total };
  }

  /* ------------------------------------------------------------------ *
   * XLSX writer (streaming, styled)
   * ------------------------------------------------------------------ */
  const S = { // style ids (cellXfs index)
    def: 0, head: 1, txt: 2, txtB: 3, int: 4, intB: 5, num: 6, numB: 7, rate: 8, rateB: 9, date: 10, dateB: 11,
    totLbl: 12, totInt: 13, totNum: 14, filtLbl: 15, filtVal: 16, boxHead: 17, boxTxt: 18, boxInt: 19, note: 20,
    lbl: 21, lblB: 22, totBlank: 23, title: 24, boxIntHi: 25, hint: 26, gen: 27, genB: 28
  };
  function stylesXml() {
    const C = { navy: 'FF1F3864', band: 'FFF3F6FC', total: 'FFD9E2F3', filt: 'FFDEEAF6', box: 'FFE2EFDA', line: 'FFD0D7E5', text: 'FF1F2937', grey: 'FF6B7280' };
    const font = (o) => `<font>${o.b ? '<b/>' : ''}${o.i ? '<i/>' : ''}<sz val="${o.sz || 11}"/><color rgb="${o.c || C.text}"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>`;
    const fonts = [font({}), font({ b: 1, c: 'FFFFFFFF' }), font({ b: 1 }), font({ i: 1, sz: 10, c: C.grey }), font({ b: 1, c: 'FF1F3864' }), font({ b: 1, c: 'FF375623' }), font({ b: 1, c: 'FF4F46E5' }), font({ i: 1, sz: 10, c: 'FF4F46E5' })];
    const fill = (c) => `<fill><patternFill patternType="solid"><fgColor rgb="${c}"/><bgColor indexed="64"/></patternFill></fill>`;
    const fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>',
      fill(C.navy), fill(C.band), fill(C.total), fill(C.filt), fill(C.box), fill('FFFFF7D6')];
    const side = (t, c, s) => `<${t} style="${s || 'thin'}"><color rgb="${c}"/></${t}>`;
    const borders = [
      '<border><left/><right/><top/><bottom/><diagonal/></border>',
      `<border>${side('left', C.line)}${side('right', C.line)}${side('top', C.line)}${side('bottom', C.line)}<diagonal/></border>`,
      `<border>${side('left', C.line)}${side('right', C.line)}${side('top', C.navy, 'medium')}${side('bottom', C.navy, 'medium')}<diagonal/></border>`,
      `<border>${side('left', 'FFA9C08C')}${side('right', 'FFA9C08C')}${side('top', 'FFA9C08C')}${side('bottom', 'FFA9C08C')}<diagonal/></border>`,
      `<border>${side('left', 'FF4F46E5', 'medium')}${side('right', 'FF4F46E5', 'medium')}${side('top', 'FF4F46E5', 'medium')}${side('bottom', 'FF4F46E5', 'medium')}<diagonal/></border>`
    ];
    const xf = (fontId, fillId, border, fmt, align) =>
      `<xf numFmtId="${fmt}" fontId="${fontId}" fillId="${fillId}" borderId="${border}" xfId="0"${fmt ? ' applyNumberFormat="1"' : ''} applyFont="1" applyFill="1" applyBorder="1"${align ? ' applyAlignment="1"><alignment ' + align + '/></xf>' : '/>'}`;
    const vc = 'vertical="center"', L = 'horizontal="left" ' + vc, R = 'horizontal="right" ' + vc, Cn = 'horizontal="center" ' + vc;
    const xfs = [
      xf(0, 0, 0, 0, ''),                          // 0 def
      xf(1, 2, 1, 0, Cn + ' wrapText="1"'),        // 1 head
      xf(0, 0, 1, 49, L), xf(0, 3, 1, 49, L),      // 2,3 txt
      xf(0, 0, 1, 3, R), xf(0, 3, 1, 3, R),        // 4,5 int
      xf(0, 0, 1, 4, R), xf(0, 3, 1, 4, R),        // 6,7 num
      xf(0, 0, 1, 165, Cn), xf(0, 3, 1, 165, Cn),  // 8,9 rate
      xf(0, 0, 1, 164, Cn), xf(0, 3, 1, 164, Cn),  // 10,11 date (date only)
      xf(4, 4, 2, 0, L), xf(4, 4, 2, 3, R), xf(4, 4, 2, 4, R), // 12-14 totals
      xf(2, 5, 1, 0, L),                           // 15 filter label
      xf(6, 7, 4, 49, Cn),                         // 16 filter value (dropdown)
      xf(5, 6, 3, 0, Cn + ' wrapText="1"'),        // 17 box head
      xf(0, 0, 3, 49, Cn), xf(0, 0, 3, 3, Cn),     // 18,19 box values
      xf(3, 0, 0, 0, L),                           // 20 note
      xf(2, 0, 1, 0, L), xf(2, 3, 1, 0, L),        // 21,22 bold row label
      xf(4, 4, 2, 0, Cn),                          // 23 total blank
      xf(4, 0, 0, 0, L),                           // 24 title
      xf(5, 0, 3, 3, Cn),                          // 25 box highlight
      xf(7, 0, 0, 0, L),                           // 26 hint
      xf(0, 0, 1, 0, L), xf(0, 3, 1, 0, L)         // 27,28 general (numbers as typed, e.g. HSN)
    ];
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<numFmts count="2"><numFmt numFmtId="164" formatCode="dd\\-mm\\-yyyy"/><numFmt numFmtId="165" formatCode="0.00##"/></numFmts>' +
      `<fonts count="${fonts.length}">${fonts.join('')}</fonts>` +
      `<fills count="${fills.length}">${fills.join('')}</fills>` +
      `<borders count="${borders.length}">${borders.join('')}</borders>` +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      `<cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs>` +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
      '<dxfs count="1"><dxf><font><color rgb="FFB4BCCB"/></font></dxf></dxfs><tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>' +
      '</styleSheet>';
  }

  /* ---- width helpers (Calibri 11: ~1 width unit per character) ---- */
  const intDigits = (a) => (a < 1 ? 1 : Math.floor(Math.log10(a)) + 1);
  const groupedLen = (a) => { const d = intDigits(a); return d + Math.floor((d - 1) / 3); };
  const widthOfNumber = (v, k) => {
    const a = Math.abs(v), neg = v < 0 ? 1 : 0;
    if (k === 'd') return 11;
    if (k === 'i') return groupedLen(a) + neg;
    if (k === 'r') return intDigits(a) + 3 + neg;
    if (k === 'g') return String(v).length;
    return groupedLen(a) + 3 + neg; // #,##0.00
  };

  /* ---- CRC32 (slicing-by-8) ---- */
  const CRC_T = (() => {
    const t = new Int32Array(256 * 8);
    for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c; }
    for (let n = 0; n < 256; n++) { let c = t[n]; for (let k = 1; k < 8; k++) { c = t[c & 255] ^ (c >>> 8); t[k * 256 + n] = c; } }
    return t;
  })();
  function crc32(crc, b) {
    let c = ~crc, i = 0;
    const n = b.length, T = CRC_T, L = n - 8;
    for (; i <= L; i += 8) {
      c ^= b[i] | (b[i + 1] << 8) | (b[i + 2] << 16) | (b[i + 3] << 24);
      c = T[1792 + (c & 255)] ^ T[1536 + ((c >>> 8) & 255)] ^ T[1280 + ((c >>> 16) & 255)] ^ T[1024 + (c >>> 24)] ^
        T[768 + b[i + 4]] ^ T[512 + b[i + 5]] ^ T[256 + b[i + 6]] ^ T[b[i + 7]];
    }
    for (; i < n; i++) c = T[(c ^ b[i]) & 255] ^ (c >>> 8);
    return ~c;
  }

  const HAS_NATIVE_DEFLATE = (() => {
    try { return typeof CompressionStream !== 'undefined' && !!new CompressionStream('deflate-raw'); } catch (e) { return false; }
  })();

  /* ---- Minimal ZIP writer: deflate (native when possible) + central directory ---- */
  class ZipWriter {
    constructor() { this.out = []; this.offset = 0; this.cd = []; this.enc = new TextEncoder(); }
    async addFile(name, producer, level) {
      const nameB = this.enc.encode(name);
      const comp = []; let csize = 0, usize = 0, crc = 0;
      let write, finish;
      if (HAS_NATIVE_DEFLATE && !api.forceJsDeflate) {
        const cs = new CompressionStream('deflate-raw');
        const w = cs.writable.getWriter(), r = cs.readable.getReader();
        const pump = (async () => { for (;;) { const { done, value } = await r.read(); if (done) break; comp.push(value); csize += value.length; } })();
        write = (u8) => w.write(u8);
        finish = async () => { await w.close(); await pump; };
      } else {
        const d = new fflate.Deflate({ level: level || 6 }, (chunk) => { comp.push(chunk); csize += chunk.length; });
        write = (u8) => { d.push(u8, false); };
        finish = async () => { d.push(new Uint8Array(0), true); };
      }
      await producer(async (u8) => { if (!u8.length) return; crc = crc32(crc, u8); usize += u8.length; await write(u8); });
      await finish();
      const lh = new Uint8Array(30 + nameB.length), dv = new DataView(lh.buffer);
      const t = new Date();
      const dosTime = (t.getHours() << 11) | (t.getMinutes() << 5) | (t.getSeconds() >> 1);
      const dosDate = ((t.getFullYear() - 1980) << 9) | ((t.getMonth() + 1) << 5) | t.getDate();
      dv.setUint32(0, 0x04034b50, true); dv.setUint16(4, 20, true); dv.setUint16(6, 0x0800, true); dv.setUint16(8, 8, true);
      dv.setUint16(10, dosTime, true); dv.setUint16(12, dosDate, true);
      dv.setUint32(14, crc >>> 0, true); dv.setUint32(18, csize, true); dv.setUint32(22, usize, true);
      dv.setUint16(26, nameB.length, true); dv.setUint16(28, 0, true); lh.set(nameB, 30);
      this.cd.push({ nameB, crc: crc >>> 0, csize, usize, off: this.offset, dosTime, dosDate });
      this.out.push(lh); for (const c of comp) this.out.push(c);
      this.offset += lh.length + csize;
    }
    addText(name, text) { const u8 = this.enc.encode(text); return this.addFile(name, async (emit) => { await emit(u8); }, 6); }
    finish() {
      let size = 0; const start = this.offset;
      for (const e of this.cd) {
        const h = new Uint8Array(46 + e.nameB.length), dv = new DataView(h.buffer);
        dv.setUint32(0, 0x02014b50, true); dv.setUint16(4, 20, true); dv.setUint16(6, 20, true); dv.setUint16(8, 0x0800, true); dv.setUint16(10, 8, true);
        dv.setUint16(12, e.dosTime, true); dv.setUint16(14, e.dosDate, true);
        dv.setUint32(16, e.crc, true); dv.setUint32(20, e.csize, true); dv.setUint32(24, e.usize, true);
        dv.setUint16(28, e.nameB.length, true); dv.setUint32(42, e.off, true); h.set(e.nameB, 46);
        this.out.push(h); size += h.length;
      }
      const end = new Uint8Array(22), dv = new DataView(end.buffer);
      dv.setUint32(0, 0x06054b50, true); dv.setUint16(8, this.cd.length, true); dv.setUint16(10, this.cd.length, true);
      dv.setUint32(12, size, true); dv.setUint32(16, start, true);
      this.out.push(end);
      return this.out;
    }
  }

  /* ---- Shared string table ---- */
  class SST {
    constructor() { this.map = new Map(); this.list = []; this.count = 0; }
    id(s) { if (s.length > 32767) s = s.slice(0, 32767); this.count++; let i = this.map.get(s); if (i === undefined) { i = this.list.length; this.map.set(s, i); this.list.push(s); } return i; }
    async write(emit, enc) {
      let parts = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="' + this.count + '" uniqueCount="' + this.list.length + '">'];
      let size = 0;
      for (const s of this.list) {
        const sp = s.length && (s.charCodeAt(0) <= 32 || s.charCodeAt(s.length - 1) <= 32);
        const x = sp ? '<si><t xml:space="preserve">' + escapeXml(s) + '</t></si>' : '<si><t>' + escapeXml(s) + '</t></si>';
        parts.push(x); size += x.length;
        if (size > (1 << 20)) { await emit(enc.encode(parts.join(''))); parts = []; size = 0; }
      }
      parts.push('</sst>');
      await emit(enc.encode(parts.join('')));
    }
  }

  function sheetHead(opt, widths, maxCol, rows) {
    const h = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'];
    h.push('<sheetPr' + (opt.autoFilter ? ' filterMode="0"' : '') + '><tabColor rgb="' + opt.tab + '"/><pageSetUpPr fitToPage="1"/></sheetPr>');
    h.push('<dimension ref="A1:' + colLetter(Math.max(maxCol, 1) - 1) + Math.max(rows, 1) + '"/>');
    h.push('<sheetViews><sheetView ' + (opt.selected ? 'tabSelected="1" ' : '') + 'showGridLines="0" zoomScale="100" workbookViewId="0">');
    if (opt.freezeRow) {
      const tl = 'A' + (opt.freezeRow + 1);
      if (opt.active) // active cell lives in the frozen top pane (e.g. the GSTIN dropdown in B1)
        h.push('<pane ySplit="' + opt.freezeRow + '" topLeftCell="' + tl + '" activePane="topLeft" state="frozen"/><selection activeCell="' + opt.active + '" sqref="' + opt.active + '"/><selection pane="bottomLeft" activeCell="' + tl + '" sqref="' + tl + '"/>');
      else
        h.push('<pane ySplit="' + opt.freezeRow + '" topLeftCell="' + tl + '" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="' + tl + '" sqref="' + tl + '"/>');
    } else h.push('<selection activeCell="A1" sqref="A1"/>');
    h.push('</sheetView></sheetViews><sheetFormatPr defaultRowHeight="18" customHeight="1"/><cols>');
    for (let i = 0; i < maxCol; i++) {
      const w = Math.min(Math.max((widths[i] || 0) + 2.5, 6), opt.maxWidth || 70);
      h.push('<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w.toFixed(2) + '" customWidth="1"/>');
    }
    h.push('</cols><sheetData>');
    return h.join('');
  }
  function sheetTail(opt) {
    let tail = '</sheetData>';
    if (opt.autoFilter) tail += '<autoFilter ref="' + opt.autoFilter + '"/>';
    if (opt.cf) opt.cf.forEach((c, k) => {
      tail += '<conditionalFormatting sqref="' + c.ref + '"><cfRule type="expression" dxfId="0" priority="' + (k + 1) + '"><formula>' + escapeXml(c.formula) + '</formula></cfRule></conditionalFormatting>';
    });
    if (opt.validation) {
      tail += '<dataValidations count="1"><dataValidation type="list" allowBlank="0" showInputMessage="1" showErrorMessage="1" errorTitle="Seller GSTIN" error="Please pick a value from the list." promptTitle="Seller GSTIN" prompt="Choose (All) or one GSTIN – every number on this sheet updates." sqref="' + opt.validation.cell + '"><formula1>' + opt.validation.list + '</formula1></dataValidation></dataValidations>';
    }
    tail += '<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/>';
    tail += '<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/>';
    tail += '<headerFooter><oddFooter>&amp;L&amp;8' + escapeXml((opt.footer || '').replace(/&/g, '&&')) + '&amp;R&amp;8Page &amp;P of &amp;N</oddFooter></headerFooter>';
    return tail + '</worksheet>';
  }

  /* Small sheets are built in memory with cell references.
   * A cell is [value, style, kind]; value may be {f: formula, v: cachedValue}. */
  class SheetBuilder {
    constructor(sst) { this.sst = sst; this.parts = []; this.widths = []; this.rowN = 0; this.maxCol = 0; }
    w(ci, len) { if ((this.widths[ci] || 0) < len) this.widths[ci] = len; if (ci + 1 > this.maxCol) this.maxCol = ci + 1; }
    blank() { this.rowN++; }
    row(cells, opts) {
      const r = ++this.rowN, o = opts || {};
      let x = '<row r="' + r + '"' + (o.ht ? ' ht="' + o.ht + '" customHeight="1"' : '') + '>';
      for (let ci = 0; ci < cells.length; ci++) {
        const cell = cells[ci]; if (!cell) continue;
        let v = cell[0]; const st = cell[1], k = cell[2], ref = colLetter(ci) + r;
        if (ci + 1 > this.maxCol) this.maxCol = ci + 1;
        if (v && typeof v === 'object' && v.f.length > 8000) v = v.v; // too long for Excel: keep the value
        if (v && typeof v === 'object') { // formula
          const cv = v.v;
          if (typeof cv === 'number') {
            x += '<c r="' + ref + '" s="' + st + '"><f>' + escapeXml(v.f) + '</f><v>' + cv + '</v></c>';
            if (!o.noWidth) this.w(ci, widthOfNumber(cv, k));
          } else {
            const s = cv == null ? '' : String(cv);
            x += '<c r="' + ref + '" s="' + st + '" t="str"><f>' + escapeXml(v.f) + '</f><v>' + escapeXml(s) + '</v></c>';
            if (!o.noWidth) this.w(ci, s.length);
          }
          continue;
        }
        if (v == null || v === '' || (typeof v === 'number' && v !== v)) { x += '<c r="' + ref + '" s="' + st + '"/>'; continue; }
        if (typeof v === 'number') {
          x += '<c r="' + ref + '" s="' + st + '"><v>' + v + '</v></c>';
          if (!o.noWidth) this.w(ci, widthOfNumber(v, k));
        } else {
          const s = String(v);
          x += '<c r="' + ref + '" s="' + st + '" t="s"><v>' + this.sst.id(s) + '</v></c>';
          if (!o.noWidth) this.w(ci, o.bold ? s.length * 1.1 : s.length);
        }
      }
      this.parts.push(x + '</row>');
    }
    xml(opt) { return sheetHead(opt, this.widths, this.maxCol, this.rowN) + this.parts.join('') + sheetTail(opt); }
  }

  /* Raw data sheet: widths from a cheap pre-pass, then rows streamed straight into the compressor */
  async function writeRawSheet(ds, idx, spec, sst, emit, opt, onProgress) {
    const F = spec.length;
    const total = idx ? idx.length : ds.n;
    const val = (s, i) => (s.get ? s.get(i) : s.data ? s.data[i] : null);
    // pre-pass for column widths
    const widths = spec.map((s) => s.label.length * 1.1 + 2.5); // + filter button
    for (let c = 0; c < F; c++) {
      const s = spec[c];
      if (!s.get && !s.data) continue;
      if (s.kind === 'text' || s.kind === 'hsn') {
        let m = 0;
        for (let k = 0; k < total; k++) { const v = val(s, idx ? idx[k] : k); if (v && v.length > m) m = v.length; }
        widths[c] = Math.max(widths[c], m);
      } else if (s.kind === 'date') {
        widths[c] = Math.max(widths[c], 11);
        if (s.key === 'invoiceDate') for (const key in ds.dateText) { const t = ds.dateText[key]; if (t && t.length > widths[c]) widths[c] = t.length; }
      } else {
        let mx = 0, neg = false, frac = false;
        for (let k = 0; k < total; k++) { const v = val(s, idx ? idx[k] : k); if (v !== v || v == null) continue; const a = v < 0 ? (neg = true, -v) : v; if (a > mx) mx = a; if (s.kind === 'int' && !frac && a % 1) frac = true; }
        const kk = s.kind === 'int' ? (frac ? 'n' : 'i') : s.kind === 'rate' ? 'r' : 'n';
        widths[c] = Math.max(widths[c], widthOfNumber(neg ? -mx : mx, kk));
      }
    }
    const rows = total + 1, lastCol = colLetter(F - 1);
    opt.autoFilter = 'A1:' + lastCol + rows;
    const enc = new TextEncoder();
    let parts = [sheetHead(opt, widths, F, rows)], size = 0;
    let hx = '<row r="1" ht="32" customHeight="1">';
    spec.forEach((s, c) => { hx += '<c r="' + colLetter(c) + '1" s="' + S.head + '" t="s"><v>' + sst.id(s.label) + '</v></c>'; });
    parts.push(hx + '</row>');
    const pre = spec.map((s) => {
      const st = s.kind === 'text' ? [S.txt, S.txtB] : s.kind === 'hsn' ? [S.gen, S.genB] : s.kind === 'date' ? [S.date, S.dateB] : s.kind === 'int' ? [S.int, S.intB] : s.kind === 'rate' ? [S.rate, S.rateB] : [S.num, S.numB];
      return ['<c s="' + st[0] + '"', '<c s="' + st[1] + '"'];
    });
    const step = Math.max(1, Math.floor(total / 40));
    for (let k = 0; k < total; k++) {
      const i = idx ? idx[k] : k, band = k & 1;
      let x = '<row r="' + (k + 2) + '">';
      for (let c = 0; c < F; c++) {
        const s = spec[c], open = pre[c][band];
        let v = val(s, i);
        if (s.kind === 'hsn') v = hsnVal(v);
        if (typeof v === 'string') {
          x += v === '' ? open + '/>' : open + ' t="s"><v>' + sst.id(v) + '</v></c>';
        } else if (v == null || v !== v) {
          if (s.key === 'invoiceDate' && ds.dateText[i]) x += open + ' t="s"><v>' + sst.id(ds.dateText[i]) + '</v></c>';
          else x += open + '/>';
        } else x += open + '><v>' + v + '</v></c>';
      }
      parts.push(x + '</row>'); size += x.length;
      if (size > (1 << 20)) {
        await emit(enc.encode(parts.join(''))); parts = []; size = 0;
        if (onProgress && k % step < 2000) onProgress(k / total);
      }
    }
    parts.push(sheetTail(opt));
    await emit(enc.encode(parts.join('')));
    return { cols: F, rows, lastCol };
  }

  /* ---- formula helpers ---- */
  const qSheet = (n) => "'" + n.replace(/'/g, "''") + "'";
  function critText(label) { // exact, case-insensitive match; wildcards escaped
    return '"=' + String(label).replace(/[~*?]/g, '~$&').replace(/"/g, '""') + '"';
  }
  function critNum(v) { return v !== v || v == null ? '""' : String(v); }

  function filterRow(sh, gstin) {
    sh.row([['Seller GSTIN', S.filtLbl, 's'], [gstin, S.filtVal, 's'], ['◄ Click the GSTIN cell and pick from the dropdown – every number below updates.', S.hint, 's']], { ht: 24, bold: true, noWidth: true });
    sh.w(0, 14); sh.w(1, Math.max(18, String(gstin).length + 4));
  }

  /* Pivot-style sheet with live SUMIFS formulas driven by the GSTIN dropdown */
  function buildPivotSheet(pv, firstHeader, firstKey, numericLabel, sst, ref, gstin) {
    const sh = new SheetBuilder(sst);
    const rateLabels = { cgstRate: 'CGST Rate (%)', sgstRate: 'SGST Rate (%)', utgstRate: 'UTGST Rate (%)', igstRate: 'IGST Rate (%)' };
    const heads = [firstHeader].concat(pv.rateFields.map((f) => rateLabels[f]), ['Net Quantity', 'Tax Exclusive Gross', 'Total Tax Amount']);
    filterRow(sh, gstin);
    sh.blank();
    sh.row(heads.map((h) => [h, S.head, 's']), { ht: 34, bold: true });
    heads.forEach((h, i) => sh.w(i, h.length * 1.05 + 2));
    const R = (key) => ref.sheet + '!$' + ref.col[key] + '$2:$' + ref.col[key] + '$' + ref.last;
    const sumifs = (valKey, crit, withG) => 'SUMIFS(' + R(valKey) + crit + (withG ? ',' + R('sellerGstin') + ',$B$1' : '') + ')';
    const valKeys = ['netQuantity', 'taxExclusiveGross', 'totalTax'];
    let band = 0, prev = null;
    const first = 4, nRows = pv.rows.length;
    pv.rows.forEach((r) => {
      const key = r.label == null ? '\u0000' : String(r.label).toUpperCase();
      if (prev !== null && key !== prev) band ^= 1;
      prev = key;
      const lab = r.label == null ? '(blank)' : (numericLabel && r.labelIsNum ? r.labelNum : r.label);
      let crit = ',' + R(firstKey) + ',' + (r.label == null ? '""' : (numericLabel && r.labelIsNum ? String(r.labelNum) : critText(r.label)));
      pv.rateFields.forEach((f, k) => { crit += ',' + R(f) + ',' + critNum(r.rates[k]); });
      const cells = [[lab, band ? S.lblB : S.lbl, typeof lab === 'number' ? 'g' : 's']];
      r.rates.forEach((v) => cells.push([v !== v ? null : v, band ? S.rateB : S.rate, 'r']));
      const cached = [r.qty, r.gross, r.tax];
      valKeys.forEach((vk, k) => {
        cells.push([{ f: 'IF($B$1="(All)",' + sumifs(vk, crit, false) + ',' + sumifs(vk, crit, true) + ')', v: cached[k] }, k === 0 ? (band ? S.intB : S.int) : (band ? S.numB : S.num), k === 0 ? 'i' : 'n']);
      });
      sh.row(cells, { bold: true });
    });
    const last = first + nRows - 1, qc = 1 + pv.rateFields.length;
    const tot = [['Grand Total', S.totLbl, 's']];
    pv.rateFields.forEach(() => tot.push([null, S.totBlank, null]));
    [pv.total.qty, pv.total.gross, pv.total.tax].forEach((v, k) => {
      const L = colLetter(qc + k);
      tot.push([nRows ? { f: 'SUBTOTAL(109,' + L + first + ':' + L + last + ')', v } : 0, k === 0 ? S.totInt : S.totNum, k === 0 ? 'i' : 'n']);
    });
    sh.row(tot, { ht: 24, bold: true });
    sh.row([]);
    sh.row([['Net Quantity = Shipment quantity − Refund quantity (cancelled orders count 0). Use the filter buttons in row 3 to narrow the table – the Grand Total follows the filter.', S.note, 's']], { noWidth: true });
    sh.filterRef = 'A3:' + colLetter(heads.length - 1) + Math.max(last, 3);
    if (nRows) {
      const q = colLetter(qc), g = colLetter(qc + 1), t = colLetter(qc + 2);
      sh.cf = [{ ref: 'A' + first + ':' + t + last, formula: 'AND($' + q + first + '=0,$' + g + first + '=0,$' + t + first + '=0)' }];
    }
    return sh;
  }

  /* Doc Summary: invoice list (one row per invoice) + GSTR-1 Table 13 box driven by the dropdown */
  function buildDocSheet(doc, sst, gstin, listsRef) {
    const sh = new SheetBuilder(sst);
    const heads = ['Invoice Number', 'Invoice Date', 'Transaction Type', 'Status', 'Credit Note No', 'Seller GSTIN'];
    const box = 7; // column H
    const boxHeads = ['Nature of Document', 'Sr. No. From', 'Sr. No. To', 'Total Number', 'Cancelled', 'Net Issued'];
    filterRow(sh, gstin);
    sh.blank();
    const K = listsRef.boxRows;
    const cur = doc.boxes['(All)'] || [];
    const lines = [];
    for (let n = 1; n <= K; n++) {
      const rowVals = cur[n - 1];
      const cached = rowVals ? [rowVals.nature + (rowVals.series && rowVals.series !== '(numeric)' && countSeries(cur, rowVals.nature) > 1 ? ' (' + rowVals.series + ')' : ''), rowVals.min, rowVals.max, rowVals.total, rowVals.cancelled, rowVals.final] : ['', '', '', '', '', ''];
      lines.push(cached.map((cv, k) => {
        const colL = listsRef.cols[k];
        const f = 'IFERROR(INDEX(Lists!$' + colL + '$2:$' + colL + '$' + listsRef.last + ',MATCH($B$1&"|' + n + '",Lists!$C$2:$C$' + listsRef.last + ',0)),"")';
        return [{ f, v: cv === '' ? '' : cv }, k === 5 ? S.boxIntHi : k >= 3 ? S.boxInt : S.boxTxt, k >= 3 ? 'i' : 's'];
      }));
    }
    const notes = [
      'Cancelled = numbers in the series that were fully cancelled, plus any numbers missing from the series.',
      'Credit Notes come from the "Credit Note No" column (refunds).'
    ];
    if (doc.blankCancel) notes.push('Orders cancelled before an invoice number was issued (not part of the series): ' + doc.blankCancel);
    const data = doc.rows;
    const listFirst = 4, listLast = listFirst + data.length - 1;
    const nRows = Math.max(data.length + 1, K + 1 + notes.length + 1);
    let band = 0;
    for (let k = 0; k <= nRows; k++) {
      const cells = [];
      if (k === 0) heads.forEach((h, i) => { cells[i] = [h, S.head, 's']; });
      else if (k <= data.length) {
        const d = data[k - 1];
        band = (k - 1) & 1;
        cells[0] = [d.inv, band ? S.lblB : S.lbl, 's'];
        cells[1] = [d.date, band ? S.dateB : S.date, 'd'];
        cells[2] = [doc.hasTxn ? d.type : '', band ? S.txtB : S.txt, 's'];
        cells[3] = [d.status, band ? S.txtB : S.txt, 's'];
        cells[4] = [d.cn, band ? S.txtB : S.txt, 's'];
        cells[5] = [d.gstin, band ? S.txtB : S.txt, 's'];
      } else if (k === data.length + 1) {
        cells[0] = ['Total invoices', S.totLbl, 's'];
        cells[1] = [data.length ? { f: 'SUBTOTAL(103,A' + listFirst + ':A' + listLast + ')', v: data.length } : 0, S.totInt, 'i'];
        for (let i = 2; i < heads.length; i++) cells[i] = [null, S.totBlank, null];
      }
      // box on the right, header on the list header row
      if (k === 0) boxHeads.forEach((h, i) => { cells[box + i] = [h, S.boxHead, 's']; });
      else if (k <= K) lines[k - 1].forEach((c, i) => { cells[box + i] = c; });
      sh.row(cells, k === 0 ? { ht: 34, bold: true } : { bold: true });
      const ni = k - K - 2;
      if (ni >= 0 && ni < notes.length) {
        const last = sh.parts.pop();
        sh.parts.push(last.replace('</row>', '<c r="' + colLetter(box) + sh.rowN + '" s="' + S.note + '" t="s"><v>' + sst.id(notes[ni]) + '</v></c></row>'));
      }
    }
    heads.forEach((h, i) => sh.w(i, h.length * 1.1 + 3));
    sh.widths[6] = 2;
    sh.w(box, 28);
    for (let i = 1; i < boxHeads.length; i++) sh.w(box + i, 14);
    sh.maxCol = Math.max(sh.maxCol, box + boxHeads.length);
    sh.filterRef = 'A3:F' + Math.max(listLast, 3);
    if (data.length) sh.cf = [{ ref: 'A' + listFirst + ':F' + listLast, formula: 'AND($B$1<>"(All)",$F' + listFirst + '<>$B$1)' }];
    return sh;
  }
  function countSeries(rows, nature) { return rows.filter((r) => r.nature === nature).length; }

  /* B2B list sheets (GSTR-1 4A invoices / 9B credit notes) */
  function buildListSheet(sst, title, heads, rows, rowCells, totals, note) {
    const sh = new SheetBuilder(sst);
    sh.row([[title, S.title, 's']], { ht: 24, noWidth: true });
    sh.row([['Use the filter buttons in row 3 (Seller GSTIN, Recipient GSTIN, Rate …) – the totals row follows the filter.', S.hint, 's']], { noWidth: true });
    sh.row(heads.map((h) => [h, S.head, 's']), { ht: 34, bold: true });
    heads.forEach((h, i) => sh.w(i, h.length * 1.05 + 3));
    rows.forEach((r, k) => sh.row(rowCells(r, k & 1)));
    const first = 4, last = 3 + rows.length;
    const tot = heads.map((h, i) => {
      if (i === 0) return ['Total', S.totLbl, 's'];
      if (totals[i] !== undefined && rows.length) { const L = colLetter(i); return [{ f: 'SUBTOTAL(109,' + L + first + ':' + L + last + ')', v: totals[i] }, S.totNum, 'n']; }
      return [null, S.totBlank, null];
    });
    sh.row(tot, { ht: 24, bold: true });
    if (!rows.length) sh.row([['No records in this report.', S.note, 's']], { noWidth: true });
    if (note) { sh.row([]); sh.row([[note, S.note, 's']], { noWidth: true }); }
    sh.filterRef = 'A3:' + colLetter(heads.length - 1) + Math.max(last, 3);
    return sh;
  }
  function buildB2BInvoiceSheet(b, sst) {
    const heads = ['Seller GSTIN', 'GSTIN/UIN of Recipient', 'Receiver Name', 'Invoice Number', 'Invoice Date', 'Invoice Value', 'Place of Supply', 'Reverse Charge', 'Invoice Type', 'Rate (%)', 'Taxable Value', 'IGST Amount', 'CGST Amount', 'SGST/UTGST Amount'];
    return buildListSheet(sst, 'B2B Invoices – GSTR-1 Table 4A (invoice & rate-wise)', heads, b.invoices, (r, bd) => [
      [r.seller, bd ? S.txtB : S.txt, 's'], [r.gstin, bd ? S.lblB : S.lbl, 's'], [r.name, bd ? S.txtB : S.txt, 's'], [r.inv, bd ? S.txtB : S.txt, 's'],
      [r.date, bd ? S.dateB : S.date, 'd'], [r.value, bd ? S.numB : S.num, 'n'], [r.pos, bd ? S.txtB : S.txt, 's'], ['N', bd ? S.txtB : S.txt, 's'],
      ['Regular B2B', bd ? S.txtB : S.txt, 's'], [r.rate, bd ? S.rateB : S.rate, 'r'], [r.taxable, bd ? S.numB : S.num, 'n'],
      [r.igst, bd ? S.numB : S.num, 'n'], [r.cgst, bd ? S.numB : S.num, 'n'], [r.sgst, bd ? S.numB : S.num, 'n']
    ], { 10: b.invTotal.taxable, 11: b.invTotal.igst, 12: b.invTotal.cgst, 13: b.invTotal.sgst },
    'Shipments only – refunds are reported as credit notes and cancelled orders are excluded. Invoice Value is the full invoice value, repeated on each rate line as GSTR-1 requires. Tax is split by rate from Total Tax Amount.');
  }
  function buildB2BNoteSheet(b, sst) {
    const heads = ['Seller GSTIN', 'GSTIN/UIN of Recipient', 'Receiver Name', 'Note Number', 'Note Date', 'Note Type', 'Original Invoice No', 'Original Invoice Date', 'Place of Supply', 'Note Value', 'Rate (%)', 'Taxable Value', 'IGST Amount', 'CGST Amount', 'SGST/UTGST Amount'];
    return buildListSheet(sst, 'B2B Credit Notes – GSTR-1 Table 9B (CDNR)', heads, b.notes, (r, bd) => [
      [r.seller, bd ? S.txtB : S.txt, 's'], [r.gstin, bd ? S.lblB : S.lbl, 's'], [r.name, bd ? S.txtB : S.txt, 's'], [r.note, bd ? S.txtB : S.txt, 's'],
      [r.noteDate, bd ? S.dateB : S.date, 'd'], ['C', bd ? S.txtB : S.txt, 's'], [r.inv, bd ? S.txtB : S.txt, 's'], [r.invDate, bd ? S.dateB : S.date, 'd'],
      [r.pos, bd ? S.txtB : S.txt, 's'], [r.value, bd ? S.numB : S.num, 'n'], [r.rate, bd ? S.rateB : S.rate, 'r'], [r.taxable, bd ? S.numB : S.num, 'n'],
      [r.igst, bd ? S.numB : S.num, 'n'], [r.cgst, bd ? S.numB : S.num, 'n'], [r.sgst, bd ? S.numB : S.num, 'n']
    ], { 11: b.noteTotal.taxable, 12: b.noteTotal.igst, 13: b.noteTotal.cgst, 14: b.noteTotal.sgst },
    'Refund rows shown as positive credit-note values. Note Number comes from "Credit Note No" (or the invoice number when it is blank).');
  }

  function buildMessageSheet(msg, sst) {
    const sh = new SheetBuilder(sst);
    sh.row([[msg, S.note, 's']], { noWidth: true });
    sh.widths[0] = 90;
    return sh;
  }

  /* Hidden helper sheet: GSTIN list for the dropdown + Doc Summary lookup table */
  function buildListsSheet(sst, choices, doc) {
    const sh = new SheetBuilder(sst);
    const rows = [];
    let K = 1;
    choices.forEach((ch) => {
      const b = doc.boxes[ch] || [];
      K = Math.max(K, b.length);
      b.forEach((r, n) => rows.push([ch + '|' + (n + 1), r.nature + (r.series && r.series !== '(numeric)' && countSeries(b, r.nature) > 1 ? ' (' + r.series + ')' : ''), r.min, r.max, r.total, r.cancelled, r.final]));
    });
    const n = Math.max(choices.length, rows.length + 1);
    for (let i = 0; i < n; i++) {
      const cells = [];
      if (i < choices.length) cells[0] = [choices[i], S.def, 's'];
      if (i === 0) ['Key', 'Nature', 'From', 'To', 'Total', 'Cancelled', 'Net'].forEach((h, k) => { cells[2 + k] = [h, S.def, 's']; });
      else if (i - 1 < rows.length) rows[i - 1].forEach((v, k) => { cells[2 + k] = [v, S.def, typeof v === 'number' ? 'i' : 's']; });
      sh.row(cells, { noWidth: true });
    }
    return { sh, boxRows: K, last: Math.max(2, rows.length + 1), cols: ['D', 'E', 'F', 'G', 'H', 'I'], choicesCount: choices.length };
  }

  async function buildWorkbook(ds, an, opts, onProgress) {
    const t0 = now();
    const profile = PROFILES[ds.profileKey];
    const names = profile.sheetNames;
    const gstin = '(All)';
    const total = an.idx ? an.idx.length : ds.n;
    if (total > 1048575) throw new Error('This report has ' + total.toLocaleString('en-IN') + ' rows, but an Excel sheet holds at most 1,048,575. Please split the report by date and convert each part.');
    const zip = new ZipWriter();
    const sst = new SST();
    const level = total > 200000 ? 1 : total > 50000 ? 3 : 6;
    const footer = 'Generated by MTR Studio · Created & Designed by Praveen Kumar';
    const spec = rawSpec(ds);
    const col = {}; spec.forEach((s, i) => { col[s.key] = colLetter(i); });
    const ref = { sheet: qSheet(names[0]), col, last: Math.max(total + 1, 2) };
    let raw;
    await zip.addFile('xl/worksheets/sheet1.xml', async (emit) => {
      raw = await writeRawSheet(ds, an.idx, spec, sst, emit, { tab: 'FF1F3864', selected: true, freezeRow: 1, footer, maxWidth: 60 }, (p) => onProgress && onProgress(p * 0.9));
    }, level);

    const lists = buildListsSheet(sst, an.choices, an.doc);
    const val = { cell: 'B1', list: 'GSTIN_List' };
    const sheets = []; // [name, xml, filterRef]
    const pv = (p, header, key, numeric, tab) => {
      const sh = buildPivotSheet(p, header, key, numeric, sst, ref, gstin);
      return [sh.xml({ tab, freezeRow: 3, footer, maxWidth: 45, autoFilter: sh.filterRef, validation: val, active: 'B1', cf: sh.cf }), sh.filterRef];
    };
    const B2B = profile.key === 'B2B';
    if (!B2B) {
      sheets.push(pv(an.state, 'Ship To State', 'shipToState', false, 'FF2F75B5'));
    } else {
      const inv = buildB2BInvoiceSheet(an.b2b, sst);
      sheets.push([inv.xml({ tab: 'FF2F75B5', freezeRow: 3, footer, maxWidth: 45, autoFilter: inv.filterRef }), inv.filterRef]);
      const cn = buildB2BNoteSheet(an.b2b, sst);
      sheets.push([cn.xml({ tab: 'FFC0504D', freezeRow: 3, footer, maxWidth: 45, autoFilter: cn.filterRef }), cn.filterRef]);
    }
    if (an.hsn) sheets.push(pv(an.hsn, 'HSN / SAC', 'hsn', true, 'FF548235'));
    else sheets.push([buildMessageSheet('HSN Summary needs the "HSN / SAC" column. Map it on the website and download again.', sst).xml({ tab: 'FF548235', footer }), null]);
    const dsh = buildDocSheet(an.doc, sst, gstin, lists);
    sheets.push([dsh.xml({ tab: 'FFBF8F00', freezeRow: 3, footer, maxWidth: 45, autoFilter: dsh.filterRef, validation: val, active: 'B1', cf: dsh.cf }), dsh.filterRef]);
    for (let i = 0; i < sheets.length; i++) await zip.addText('xl/worksheets/sheet' + (i + 2) + '.xml', sheets[i][0]);
    const listsIdx = sheets.length + 2;
    await zip.addText('xl/worksheets/sheet' + listsIdx + '.xml', lists.sh.xml({ tab: 'FF9CA3AF', footer }));
    if (onProgress) onProgress(0.93);

    const enc = new TextEncoder();
    await zip.addFile('xl/sharedStrings.xml', (emit) => sst.write(emit, enc), level);
    const allNames = names.concat(['Lists']);
    const nSheets = allNames.length;
    const sheetsXml = allNames.map((n, i) => '<sheet name="' + escapeXml(n) + '" sheetId="' + (i + 1) + '"' + (n === 'Lists' ? ' state="hidden"' : '') + ' r:id="rId' + (i + 1) + '"/>').join('');
    const filterRefs = [['A1:' + raw.lastCol + raw.rows]].concat(sheets.map((s) => s[1]));
    const fdb = filterRefs.map((r, i) => {
      if (!r) return '';
      const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(String(r));
      return '<definedName name="_xlnm._FilterDatabase" localSheetId="' + i + '" hidden="1">' + escapeXml(qSheet(allNames[i])) + '!$' + m[1] + '$' + m[2] + ':$' + m[3] + '$' + m[4] + '</definedName>';
    }).join('');
    const definedNames = '<definedNames>' + fdb + '<definedName name="GSTIN_List">Lists!$A$1:$A$' + lists.choicesCount + '</definedName></definedNames>';
    const range = []; for (let i = 1; i <= nSheets; i++) range.push(i);
    await zip.addText('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      range.map((i) => '<Override PartName="/xl/worksheets/sheet' + i + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>').join('') +
      '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>');
    await zip.addText('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>');
    const iso = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
    await zip.addText('docProps/core.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>Amazon ' + profile.key + ' GST Report</dc:title><dc:creator>Praveen Kumar</dc:creator><cp:lastModifiedBy>MTR Studio</cp:lastModifiedBy><dcterms:created xsi:type="dcterms:W3CDTF">' + iso + '</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">' + iso + '</dcterms:modified></cp:coreProperties>');
    await zip.addText('docProps/app.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Excel</Application><Company>MTR Studio by Praveen Kumar</Company></Properties>');
    await zip.addText('xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><workbookPr defaultThemeVersion="164011"/><bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" windowHeight="15000" activeTab="0"/></bookViews><sheets>' + sheetsXml + '</sheets>' +
      definedNames + '<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>');
    await zip.addText('xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      range.map((i) => '<Relationship Id="rId' + i + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + i + '.xml"/>').join('') +
      '<Relationship Id="rId' + (nSheets + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId' + (nSheets + 2) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>');
    await zip.addText('xl/styles.xml', stylesXml());
    const parts = zip.finish();
    if (onProgress) onProgress(1);
    return { parts, ms: now() - t0, rows: total };
  }

  return Object.assign(api, {
    FIELDS, PROFILES, openFile, detect, validate, extract, analyze, rawPreview, gstinList, buildWorkbook, placeOfSupply,
    _internal: { colIndex, colLetter, parseDateString, csvVal, richText }
  });
});
