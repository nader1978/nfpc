/* ============================================================
   📦 JDE Inbound & Outbound Calculation Model
   Reads the JDE "Inventory Journal" (R41550, CSV / Excel) and shows, per WAREHOUSE and per TRANSACTION EXPLANATION, the
   quantity in / out / net — converted to Kg (solids) and Ltr (liquids) with the sizes of Items UOM Master Data (UOMMD).
   • Warehouse = WHs_tbl row whose JDE_Code (comma separated Branch/Plant codes) contains the file's Branch/Plant; its WHs_Desc is the name shown.
   • Piece size: UOMMD size ("1ltr", "180ml", "4 kg", "450 gm", "5 GL" …); an item missing in the master falls back to the size written in its JDE description (marked "description").
   • Pieces: primary quantity of the journal, converted with the master's pcs/UOM when the primary UOM is a carton / pack / dozen …
   ============================================================ */
(function () {
  const Q = s => document.querySelector(s), esc = s => escapeHtml(String(s == null ? '' : s));
  const J = window.JDECALC = { allowedWh: () => allowedWh(), file: '', meta: null, lines: [], whs: null, whsErr: '', f: { wh: '', q: '', ex: '', from: '', to: '', per: 'week', met: 'netKg' }, sel: null, tab: 'ov', busy: false, msg: '', all: [], files: [], saved: '', mIdx: {} };
  const num = v => { if (typeof v === 'number') return v; const t = String(v == null ? '' : v).replace(/[, ]/g, '').replace(/^\((.*)\)$/, '-$1'); const n = parseFloat(t); return isFinite(n) ? n : 0; };
  const fmt = (n, d) => (n == null || !isFinite(n)) ? '' : Number(n).toLocaleString('en-US', { minimumFractionDigits: 0, maximumFractionDigits: d == null ? 2 : d });
  const DRE = /^\d{1,2}\/\d{1,2}\/(\d{2}|\d{4})$/;

  /* ---------- CSV ---------- */
  function csv(t) {
    const out = []; let r = [], c = '', q = false;
    for (let i = 0; i < t.length; i++) {
      const ch = t[i];
      if (q) { if (ch === '"') { if (t[i + 1] === '"') { c += '"'; i++; } else q = false; } else c += ch; }
      else if (ch === '"') q = true;
      else if (ch === ',') { r.push(c); c = ''; }
      else if (ch === '\n') { r.push(c); out.push(r); r = []; c = ''; }
      else if (ch !== '\r') c += ch;
    }
    if (c !== '' || r.length) { r.push(c); out.push(r); }
    return out;
  }

  /* ---------- size of one piece → { kg } or { l } ---------- */
  function sizeOf(txt) {
    const s = String(txt || '').toLowerCase().replace(/,/g, '.');
    const m = s.match(/(\d+(?:\.\d+)?)\s*(ml|cl|ltrs?|liters?|litres?|lt|l|gallons?|gal|gl|kgs?|kilos?|kg|gms?|grams?|gr|g)(?![a-wyz])/);
    if (!m) return null; const n = parseFloat(m[1]), u = m[2];
    if (u === 'ml') return { l: n / 1000 }; if (u === 'cl') return { l: n / 100 };
    if (/^(gallons?|gal|gl)$/.test(u)) return { l: n * 3.785 };
    if (/^(ltrs?|liters?|litres?|lt|l)$/.test(u)) return { l: n };
    if (/^(kgs?|kilos?|kg)$/.test(u)) return { kg: n };
    return { kg: n / 1000 };
  }
  function masterRow(code) { try { return window.UOMMD ? UOMMD.get(code) : null; } catch (e) { return null; } }
  /* pieces in ONE unit of `um` for the item (null = unknown) */
  function pcsPer(um, m) {
    um = String(um || '').toUpperCase();
    if (um === 'PC' || um === 'EA' || um === 'BT' || um === 'PCS') return 1;
    if (um === 'DZ') return 12;
    if (m) { if (String(m.uom || '').toUpperCase() === um && m.pcsUom) return m.pcsUom; if (um === 'CT' && m.pcsCt) return m.pcsCt; if ((um === 'PK' || um === 'OT' || um === 'TR' || um === 'BG') && m.pcsIn) return m.pcsIn; }
    return null;
  }

  const toIso = d => { const m = String(d || '').match(/^(\d{1,2})\/(\d{1,2})\/(\d{2}|\d{4})$/); return m ? (m[3].length === 2 ? '20' + m[3] : m[3]) + '-' + m[2].padStart(2, '0') + '-' + m[1].padStart(2, '0') : ''; };
  /* ---------- parse the journal ---------- */
  function parse(rows) {
    const col = { it: 0, ds: 3, doc: 6, dt: 7, ex: 8, q: 10, um: 12, pq: 16, pu: 18, dty: -1 };
    const meta = { from: '', to: '', bps: new Set(), report: '', secs: new Map() }; let bp = '', cur = '', desc = '', n = 0, dty = ''; const L = [];
    const nx = (r, i) => { for (let k = i + 1; k < r.length; k++) if (String(r[k]).trim() !== '') return String(r[k]).trim(); return ''; };
    for (let ri = 0; ri < rows.length; ri++) {
      const r = rows[ri].map(x => x == null ? '' : x), t = r.map(x => String(x).trim());
      if (!t.some(Boolean)) continue;
      if (/^R\d{4,}/.test(t[0]) && !meta.report) meta.report = t[0];
      const fi = t.findIndex(x => /^from$/i.test(x)), ti = t.findIndex(x => /^to$/i.test(x)); if (fi >= 0 && !meta.from) { meta.from = nx(r, fi); meta.to = ti >= 0 ? nx(r, ti) : ''; }
      { const di = t.findIndex(x => /^document\s*type$/i.test(x)); if (di >= 0 && !t.some(x => /^transaction explanation/i.test(x))) { const v = nx(r, di); if (v) dty = v.toUpperCase(); continue; } }   /* report parameter “Document Type: IT” */
      const bi = t.findIndex(x => /^branch\s*\/?\s*plant$/i.test(x)); if (bi >= 0) { bp = nx(r, bi).replace(/^0+(?=\d)/, '') || bp; if (bp) { meta.bps.add(bp); if (fi >= 0) { const a = toIso(nx(r, fi)), b = ti >= 0 ? toIso(nx(r, ti)) : '', o = meta.secs.get(bp) || { from: a, to: b }; if (a && (!o.from || a < o.from)) o.from = a; if (b && b > o.to) o.to = b; meta.secs.set(bp, o); } } continue; }
      if (t.some(x => /^transaction explanation/i.test(x))) { const f = re => t.findIndex(x => re.test(x)); const c = { it: f(/^item number$/i), ds: f(/^description$/i), doc: f(/^document number/i), dt: f(/^trans\.? date/i), ex: f(/^transaction explanation/i), q: f(/^transaction quantity/i), um: f(/^trans\.? um/i), pq: f(/^primary\s+quantity/i), pu: f(/^uom$/i), dty: f(/^(doc(ument)?\.?\s*type|doc\s*ty|dct)$/i) }; Object.keys(c).forEach(k => { if (c[k] >= 0) col[k] = c[k]; }); continue; }
      const d = t[col.dt];
      if (DRE.test(d)) {
        if (t[col.it] && !/^item number/i.test(t[col.it])) { cur = t[col.it]; desc = t[col.ds] || desc; }
        n++; const q = num(r[col.q]), pq = r[col.pq] === '' ? q : num(r[col.pq]);
        L.push({ bp, dty: (col.dty >= 0 && t[col.dty] ? t[col.dty].toUpperCase() : dty), item: cur, desc, doc: t[col.doc], date: d, iso: toIso(d), ex: t[col.ex], q, um: t[col.um].toUpperCase(), pq, pu: (t[col.pu] || t[col.um]).toUpperCase() });
      } else if (t[col.it] && !/^(item number|document type|from|page)/i.test(t[col.it]) && t[col.ds]) { cur = t[col.it]; desc = t[col.ds]; }
    }
    /* "SALES ISSU" is a truncated "SALES ISSUE": join a short name to the longest name that starts with it */
    const nm = new Map(); L.forEach(l => { const k = l.ex.replace(/\s+/g, ' ').trim().toUpperCase(); l.exk = k; nm.set(k, (nm.get(k) || 0) + 1); });
    const keys = [...nm.keys()]; const to = {}; keys.forEach(k => { const longer = keys.filter(o => o !== k && o.startsWith(k) && k.length >= 6).sort((a, b) => nm.get(b) - nm.get(a))[0]; to[k] = longer || k; });
    L.forEach(l => { l.exk = to[l.exk] || l.exk; if (!l.exk) l.exk = '(no explanation)'; });
    return { meta, lines: L };
  }

  /* many journal lines of the same item / day / explanation are added up (their count is kept in n) */
  function aggregate(L) { const M = new Map(); L.forEach(l => { const ex = String(l.ex || '').replace(/\s+/g, ' ').trim().toUpperCase(), k = [l.bp, l.item, l.iso, ex, l.pu, l.pq < 0 ? '-' : '+', l.dty || ''].join('|'); let o = M.get(k); if (!o) { o = { bp: l.bp, dty: l.dty || '', item: l.item, desc: l.desc, iso: l.iso, ex, pu: l.pu, pq: 0, n: 0 }; M.set(k, o); } o.pq += l.pq; o.n++; }); return [...M.values()].map(o => (o.pq = Math.round(o.pq * 1000) / 1000, o)); }
  /* ---------- warehouses (WHs_tbl · JDE_Code) ---------- */
  async function loadWhs(force) {
    if (J.whs && !force) return; J.whsErr = '';
    try {
      const tok = getGlobalAccessToken(), site = getGlobalSiteUrl(); if (!tok || !site) { J.whs = []; J.whsErr = 'Not connected to SharePoint — warehouse names cannot be read.'; return; }
      const ids = await resolveIds(site, 'WHs_tbl', tok), its = await fetchAllItems(ids.siteId, ids.listId, tok);
      J.whs = its.map(it => { const f = it.fields || {}, k = (...res) => { for (const re of res) { const n = Object.keys(f).find(x => re.test(x)); if (n && f[n] != null && String(f[n]).trim() !== '') return String(f[n]).trim(); } return ''; };
        const nm = v => { const n = parseFloat(String(v).replace(/[%,\s]/g, '')); return isFinite(n) ? n : null; }, otr = k(/^whs?_?ot.*(prc|pct|perc)/i, /ot.*(prc|perc|pct|%)/i), otn = nm(otr);
        return { id: k(/^whs_?id$/i), name: k(/^whs_?desc/i, /^title$/i), pt: nm(k(/prod.*(trg|target)/i)), otT: otn == null ? null : (/%/.test(otr) || otn > 1 ? otn / 100 : otn), codes: k(/^jde_?code$/i).split(/[,;\s]+/).map(x => x.replace(/^0+(?=\d)/, '')).filter(Boolean) }; });
    } catch (e) { J.whs = J.whs || []; J.whsErr = 'WHs_tbl could not be read: ' + (e.message || e); }
  }
  function whOf(bp) { const w = (J.whs || []).find(x => x.codes.includes(bp)); return w ? { key: w.id || bp, name: w.name || w.id, id: w.id, ok: true } : { key: 'BP:' + (bp || '?'), name: 'Branch/Plant ' + (bp || '?') + ' — not in WHs_tbl JDE_Code', id: '', ok: false }; }

  /* warehouses a user may see: admins / Location ID 0 = all (null); everyone else only the WHs_tbl warehouses that match his Location ID(s) (WHs_ID or name) */
  function allowedWh() {
    try {
      if (typeof locScoped !== 'function' || !locScoped()) return null;
      const ids = new Set(); (typeof locIds === 'function' ? locIds(currentUser) : []).forEach(x => { ids.add(String(x).toLowerCase()); ids.add(String(+x || x).toLowerCase()); });
      const nm = new Set(); [currentUser.whName, typeof locWhName === 'function' ? locWhName(currentUser) : ''].forEach(t => String(t || '').split(/\s*[\/,;]\s*/).forEach(x => { x = x.trim().toLowerCase(); if (x) nm.add(x); }));
      const out = new Set(); (J.whs || []).forEach(w => { const a = String(w.id || '').trim().toLowerCase(), b = String(+w.id || w.id || '').toLowerCase(); if ((a && ids.has(a)) || (b && ids.has(b)) || nm.has(String(w.name || '').trim().toLowerCase())) out.add(w.name || w.id); });
      return out;
    } catch (e) { return null; }
  }
  /* ---------- calculation ---------- */
  function calc() {
    const AW = allowedWh();
    const items = new Map(); J.items = items; const rows = new Map(); J.sum = rows; const ic = new Map(), wc = new Map(), pc = new Map();
    J.lines.forEach(l => {
      let c = ic.get(l.item); if (!c) { const m = masterRow(l.item); let sz = m ? sizeOf(m.size) : null, basis = sz ? 'master' : ''; if (!sz) { const d = sizeOf(l.desc); if (d) { sz = d; basis = 'description'; } } c = { m, sz, basis, txt: sz ? (sz.kg != null ? fmt(sz.kg, 4) + ' kg' : fmt(sz.l, 4) + ' L') : '' }; ic.set(l.item, c); }
      const pk2 = l.item + '|' + l.pu; let pp = pc.get(pk2); if (pp === undefined) { pp = pcsPer(l.pu, c.m); pc.set(pk2, pp); }
      let w = wc.get(l.bp); if (!w) { w = whOf(l.bp); wc.set(l.bp, w); }
      const sz = c.sz, basis = c.basis, pcs = pp == null ? null : l.pq * pp, key = w.key + '|' + l.exk, ik = key + '|' + l.item, nn = l.n || 1;
      let kg = null, lt = null; if (sz && pcs != null) { if (sz.kg != null) kg = pcs * sz.kg; else lt = pcs * sz.l; }
      l.kg = kg; l.lt = lt; l.pcs = pcs; l.basis = basis; l.wh = w;
      l.inF = (!AW || AW.has(w.name)) && (!J.f.from || l.iso >= J.f.from) && (!J.f.to || l.iso <= J.f.to) && (!J.f.wh || w.key === J.f.wh) && (!J.f.ex || l.exk === J.f.ex) && (!J.f.dty || (l.dty || '') === J.f.dty); if (!l.inF) return;
      const add = (mp, k, init) => { let o = mp.get(k); if (!o) { o = Object.assign({ n: 0, inKg: 0, outKg: 0, inL: 0, outL: 0, inP: 0, outP: 0, bad: 0, wh: w, ex: l.exk }, init); mp.set(k, o); } return o; };
      [add(rows, key), add(items, ik, { item: l.item, desc: l.desc, basis, size: c.txt, um: l.pu })].forEach(o => {
        o.n += nn; if (pcs != null) (pcs >= 0 ? o.inP += pcs : o.outP += -pcs);
        if (kg != null) (kg >= 0 ? o.inKg += kg : o.outKg += -kg); if (lt != null) (lt >= 0 ? o.inL += lt : o.outL += -lt);
        if (kg == null && lt == null) o.bad += nn;
      });
    });
    J.fl = J.lines.filter(l => l.inF); J.nFl = J.fl.reduce((a, l) => a + (l.n || 1), 0); J.nAll = J.lines.reduce((a, l) => a + (l.n || 1), 0);
  }

  /* ---------- screen ---------- */
  function css() { return `<style>#view-jdecalc .jc-per{float:right;display:inline-flex;gap:0;margin-left:8px}#view-jdecalc .jc-per button{padding:2px 9px!important;font-size:11px!important;font-weight:600!important;border:1px solid #cbd5e1!important;background:#fff!important;color:#334155!important;border-radius:0!important;cursor:pointer;min-height:0!important;line-height:1.4!important;box-shadow:none!important}#view-jdecalc .jc-per button:first-child{border-radius:6px 0 0 6px!important}#view-jdecalc .jc-per button:last-child{border-radius:0 6px 6px 0!important}#view-jdecalc .jc-per button.on{background:#2563eb!important;color:#fff!important;border-color:#2563eb!important}#view-jdecalc .tbl-expand-bar,#view-jdecalc .hc-bar,#view-jdecalc .ct-bar,#view-jdecalc .tbl-expand-inline{display:none!important}#view-jdecalc .otr-bar0{display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin:6px 0}#view-jdecalc .otr-bar0 select,#view-jdecalc .otr-bar0 input{width:auto;margin:0}#view-jdecalc .otr-ck{display:flex;gap:5px;align-items:center;font-size:13px}#view-jdecalc .otr-ck input{width:auto}#view-jdecalc .otr-kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:10px;margin:10px 0}#view-jdecalc .otr-k{border:1px solid var(--border);border-radius:12px;padding:8px 14px}#view-jdecalc .otr-k span{font-size:12px;color:var(--gray-600);display:block}#view-jdecalc .otr-k b{font-size:21px}#view-jdecalc .otr-k small{display:block;font-size:11px;color:var(--gray-600)}#view-jdecalc .otr-wrap{overflow:auto;max-height:70vh;border:1px solid var(--border);border-radius:12px}#view-jdecalc table.otr-t{border-collapse:collapse;font-size:12.5px;width:100%}#view-jdecalc .otr-t th{background:var(--brand-light,#eef2fb);padding:7px 6px;text-align:left;white-space:nowrap;position:sticky;top:0;z-index:2}#view-jdecalc .otr-t td{padding:5px 6px;border-top:1px solid var(--border)}#view-jdecalc .otr-t .n{text-align:right;white-space:nowrap;font-variant-numeric:tabular-nums}#view-jdecalc tr.otr-g td{background:var(--gray-50,#f8fafc);border-top:2px solid var(--border)}#view-jdecalc tfoot td{border-top:2px solid var(--border);background:var(--gray-50,#f8fafc)}#view-jdecalc .otr-hint{font-size:12px;color:var(--gray-600);padding:6px 2px}#view-jdecalc .otr-bar{position:relative;height:16px;border-radius:8px;background:var(--gray-100,#eef1f6);overflow:hidden;min-width:110px}#view-jdecalc .otr-bar i{position:absolute;left:0;top:0;bottom:0;border-radius:8px}#view-jdecalc .otr-bar span{position:relative;font-size:11px;font-weight:700;padding-left:6px;line-height:16px}#view-jdecalc .otr-p{display:inline-block;border-radius:999px;padding:1px 9px;font-size:11px;font-weight:700}#view-jdecalc .otr-p.g{background:#dcfce7;color:#166534}#view-jdecalc .otr-p.o{background:#fef3c7;color:#92400e}#view-jdecalc .otr-p.r{background:#fee2e2;color:#991b1b}#view-jdecalc .otr-k b{overflow-wrap:anywhere;word-break:break-word;line-height:1.2}#view-jdecalc .otr-k small{overflow-wrap:anywhere;white-space:normal}#view-jdecalc .otr-k{min-width:0}#view-jdecalc .jc-g2{display:grid;grid-template-columns:repeat(auto-fit,minmax(440px,1fr));gap:12px}#view-jdecalc .jc-ch{border:1px solid var(--border);border-radius:12px;padding:10px 12px;margin:10px 0;background:var(--card-bg,#fff)}#view-jdecalc .jc-ct{font-weight:700;font-size:13.5px;margin-bottom:4px}#view-jdecalc .jc-ct small{font-weight:400;color:var(--gray-600)}#view-jdecalc .jc-lg{display:flex;gap:14px;flex-wrap:wrap;font-size:12px;margin:2px 0 4px}#view-jdecalc .jc-lg i{display:inline-block;width:11px;height:11px;border-radius:3px;margin-right:5px;vertical-align:-1px}#view-jdecalc svg text.ax{font-size:11px;fill:#64748b}#view-jdecalc .jc-w{background:#fff7e0;border:1px solid #f0d58a;border-radius:10px;padding:7px 12px;margin:8px 0;color:#7a5600;font-size:12.5px}#view-jdecalc td.neg{color:#b42318}#view-jdecalc td.jc-code{font-weight:700;color:#1f5fd6;cursor:pointer}#view-jdecalc td.jc-code:hover{text-decoration:underline}#view-jdecalc tr.tt td{background:var(--gray-50,#f8fafc);border-top:2px solid var(--border);font-weight:800}#view-jdecalc tr.cl{cursor:pointer}#view-jdecalc tr.cl:hover td{background:#f4f8ff}#view-jdecalc tr.sel td{background:#e3eeff}#view-jdecalc h4{margin:14px 0 6px;font-size:14px}#view-jdecalc .jc-sub{color:var(--gray-600);font-size:12px;margin:4px 0}#view-jdecalc .otr-t th.n,#view-jdecalc .otr-t td.n{text-align:right}</style>`; }

  function whList() { const m = new Map(); J.lines.forEach(l => l.wh && m.set(l.wh.key, l.wh.name)); return [...m]; }
  function dtList() { return [...new Set(J.lines.map(l => l.dty || ''))].sort(); }
  function exList() { return [...new Set(J.lines.map(l => l.exk))].sort(); }
  function sumRows() { const q = J.f.q.toLowerCase(); return [...J.sum.values()].filter(o => (!J.f.wh || o.wh.key === J.f.wh) && (!q || (o.ex + ' ' + o.wh.name).toLowerCase().includes(q))).sort((a, b) => a.wh.name.localeCompare(b.wh.name) || b.n - a.n); }
  const sa = o => ' data-sc="' + esc(JSON.stringify(o)) + '"', dm = (v, m) => m && Math.abs(v || 0) > 1e-9 ? ' data-m="' + m + '"' : '';
  const c = (v, neg, m) => `<td class="n${neg && v ? ' neg' : ''}"${dm(v, m)}>${v ? fmt(v) : ''}</td>`;
  function tot(list) { const t = { n: 0, inKg: 0, outKg: 0, inL: 0, outL: 0, inP: 0, outP: 0, bad: 0 }; list.forEach(o => Object.keys(t).forEach(k => t[k] += o[k] || 0)); return t; }
  function rowHtml(o, cls, label, sc) { const nk = o.inKg - o.outKg, nl = o.inL - o.outL, np = o.inP - o.outP; return `<tr${cls ? ` class="${cls}"` : ''}${sc ? sa(sc) : ''}>${label}<td class="n"${dm(o.n, 'n')}>${fmt(o.n, 0)}</td>${c(o.inKg, 0, 'inKg')}${c(o.outKg, 1, 'outKg')}<td class="n"${dm(nk, 'netKg')}>${fmt(nk)}</td>${c(o.inL, 0, 'inL')}${c(o.outL, 1, 'outL')}<td class="n"${dm(nl, 'netL')}>${fmt(nl)}</td><td class="n"${dm(np, 'pcs')}>${fmt(np, 0)}</td><td class="n${o.bad ? ' neg' : ''}"${dm(o.bad, 'bad')}>${o.bad ? fmt(o.bad, 0) : ''}</td></tr>`; }
  const HEAD = '<th class="n">Lines</th><th class="n">In · Kg</th><th class="n">Out · Kg</th><th class="n">Net · Kg</th><th class="n">In · Ltr</th><th class="n">Out · Ltr</th><th class="n">Net · Ltr</th><th class="n">Net pieces</th><th class="n">Not converted</th>';

  const fd = i => i ? i.slice(8) + '/' + i.slice(5, 7) + '/' + i.slice(0, 4) : '';
  const MET = [['netKg', 'Net · Kg'], ['inKg', 'In · Kg'], ['outKg', 'Out · Kg'], ['netL', 'Net · Ltr'], ['inL', 'In · Ltr'], ['outL', 'Out · Ltr'], ['pcs', 'Net · pieces'], ['n', 'Lines'], ['allKg', 'ALL · Kg (In / Out / Net)'], ['allL', 'ALL · Ltr (In / Out / Net)']];
  const mv = (l, m) => { const k = l.kg || 0, t = l.lt || 0; return m === 'netKg' ? k : m === 'inKg' ? (k > 0 ? k : 0) : m === 'outKg' ? (k < 0 ? -k : 0) : m === 'netL' ? t : m === 'inL' ? (t > 0 ? t : 0) : m === 'outL' ? (t < 0 ? -t : 0) : m === 'pcs' ? (l.pcs || 0) : (l.n || 1); };
  const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  function pk(iso) { if (!iso) return '0000'; if (J.f.per === 'month') return iso.slice(0, 7); if (J.f.per === 'week') { const d = new Date(iso + 'T00:00:00Z'), w = (d.getUTCDay() + 6) % 7; d.setUTCDate(d.getUTCDate() - w); return d.toISOString().slice(0, 10); } return iso; }
  function pl(k) { if (k === '0000') return '(no date)'; if (k.length === 7) return MON[+k.slice(5) - 1] + ' ' + k.slice(0, 4); const d = k.slice(8) + '/' + k.slice(5, 7); if (J.f.per === 'week') { const e = new Date(k + 'T00:00:00Z'); e.setUTCDate(e.getUTCDate() + 6); return 'Wk ' + d + ' – ' + String(e.getUTCDate()).padStart(2, '0') + '/' + String(e.getUTCMonth() + 1).padStart(2, '0'); } return d + '/' + k.slice(0, 4); }
  function aggBy(kf, list) { const M = new Map(); (list || J.fl).forEach(l => { const k = kf(l); let o = M.get(k); if (!o) { o = { n: 0, inKg: 0, outKg: 0, inL: 0, outL: 0, inP: 0, outP: 0, bad: 0 }; M.set(k, o); } o.n += l.n || 1; if (l.pcs != null) (l.pcs >= 0 ? o.inP += l.pcs : o.outP -= l.pcs); if (l.kg != null) (l.kg >= 0 ? o.inKg += l.kg : o.outKg -= l.kg); if (l.lt != null) (l.lt >= 0 ? o.inL += l.lt : o.outL -= l.lt); if (l.kg == null && l.lt == null) o.bad += l.n || 1; }); return M; }
  /* pivot: rows × columns of the metric chosen; shaded by size */
  function pivot(rf, cf, met) { const R = new Map(), C = new Map(), V = new Map(); J.fl.forEach(l => { const r = rf(l), c = cf(l), v = mv(l, met); R.set(r, 1); C.set(c, 1); const k = r + '\u0001' + c; V.set(k, (V.get(k) || 0) + v); }); return { R: [...R.keys()].sort(), C: [...C.keys()].sort(), V }; }
  /* ---------- charts (inline SVG) ---------- */
  /* Day / Week / Month switch placed in the title of every time chart (also used by Warehouse Productivity) */
  J.perTog = (who, cur) => `<span class="jc-per" data-cper="${who}">${[['day', 'Daily'], ['week', 'Weekly'], ['month', 'Monthly']].map(([k, l]) => `<button type="button" data-cp="${k}"${k === cur ? ' class="on"' : ''}>${l}</button>`).join('')}</span>`;
  const CC = { in: '#16a34a', out: '#dc2626', net: '#2563eb', pal: ['#2563eb', '#16a34a', '#d97706', '#7c3aed', '#0d9488', '#dc2626', '#64748b'] };
  const kfmt = v => { const a = Math.abs(v); return a >= 1e6 ? (v / 1e6).toFixed(a >= 1e7 ? 0 : 1) + 'M' : a >= 1e3 ? (v / 1e3).toFixed(a >= 1e4 ? 0 : 1).replace(/\.0$/, '') + 'k' : String(Math.round(v * 10) / 10); };
  function ticks(mn, mx) { if (mx === mn) mx = mn + 1; const raw = (mx - mn) / 5, pw = Math.pow(10, Math.floor(Math.log10(raw))), f = raw / pw, st = (f <= 1 ? 1 : f <= 2 ? 2 : f <= 5 ? 5 : 10) * pw, y0 = Math.floor(mn / st) * st, y1 = Math.ceil(mx / st) * st, t = []; for (let v = y0; v <= y1 + st / 2; v += st) t.push(+v.toFixed(6)); return { y0, y1, t }; }
  const legend = ser => `<div class="jc-lg">${ser.map(x => `<span><i style="background:${x.color}${x.t === 'line' ? ';height:3px;border-radius:2px;margin-top:5px' : ''}"></i>${esc(x.name)}</span>`).join('')}</div>`;
  /* columns / lines over categories; series: [{name,color,vals,t:'bar'|'line'}] */
  function vchart(ttl, labels, ser, unit, scs) {
    const n = labels.length; if (!n || !ser.length) return '';
    const W = 920, H = 300, L = 58, Rr = 12, T = 12, B = 62; let mn = 0, mx = 0; ser.forEach(x => x.vals.forEach(v => { if (v < mn) mn = v; if (v > mx) mx = v; }));
    if (mn < 0 && -mn < mx * .04) mn = 0; const tk = ticks(mn, mx), y = v => Math.min(H - B, Math.max(T, T + (H - T - B) * (1 - (v - tk.y0) / (tk.y1 - tk.y0)))), band = (W - L - Rr) / n, bars = ser.filter(x => x.t !== 'line'), bw = Math.max(2, Math.min(30, band * .8 / Math.max(1, bars.length)));
    let g = tk.t.map(v => `<line x1="${L}" x2="${W - Rr}" y1="${y(v)}" y2="${y(v)}" stroke="${v === 0 ? '#94a3b8' : '#e2e8f0'}" stroke-width="${v === 0 ? 1.4 : 1}"/><text x="${L - 6}" y="${y(v) + 4}" text-anchor="end" class="ax">${kfmt(v)}</text>`).join('');
    const step = Math.ceil(n / 16); labels.forEach((lb, i) => { if (i % step) return; const cx = L + band * i + band / 2; g += `<text transform="translate(${cx},${H - B + 12}) rotate(-35)" text-anchor="end" class="ax">${esc(lb)}</text>`; });
    bars.forEach((x, k) => x.vals.forEach((v, i) => { const cx = L + band * i + band / 2 - bars.length * bw / 2 + k * bw, y1 = y(Math.max(v, 0)), y2 = y(Math.min(v, 0)); g += `<rect x="${cx.toFixed(1)}" y="${y1.toFixed(1)}" width="${(bw - 1).toFixed(1)}" height="${Math.max(0.5, y2 - y1).toFixed(1)}" rx="2" fill="${x.color}"${(x.scs || scs) ? sa((x.scs || scs)[i]) + ' data-m="' + (x.m || '') + '"' : ''}><title>${esc(labels[i])} · ${esc(x.name)}: ${fmt(v)} ${unit || ''}</title></rect>`; }));
    ser.filter(x => x.t === 'line').forEach(x => { const pts = x.vals.map((v, i) => [L + band * i + band / 2, y(v)]); g += `<polyline points="${pts.map(q => q.map(z => z.toFixed(1)).join(',')).join(' ')}" fill="none" stroke="${x.color}" stroke-width="2.4" stroke-linejoin="round"/>` + pts.map((q, i) => `<circle cx="${q[0].toFixed(1)}" cy="${q[1].toFixed(1)}" r="3.2" fill="#fff" stroke="${x.color}" stroke-width="2"${(x.scs || scs) ? sa((x.scs || scs)[i]) + ' data-m="' + (x.m || '') + '"' : ''}><title>${esc(labels[i])} · ${esc(x.name)}: ${fmt(x.vals[i])} ${unit || ''}</title></circle>`).join(''); });
    return `<div class="jc-ch"><div class="jc-ct">${J.perTog('j', J.f.per)}${ttl}${unit ? ` <small>(${unit})</small>` : ''}</div>${legend(ser)}<svg viewBox="0 0 ${W} ${H}" width="100%" role="img" aria-label="${esc(ttl)}">${g}</svg></div>`;
  }
  /* diverging horizontal bars: In to the right, Out to the left */
  function hchart(ttl, labels, ins, outs, unit, scs, mi, mo) {
    if (!labels.length) return ''; const rh = 26, W = 920, L = 230, Rr = 60, H = labels.length * rh + 30; let mx = 0; ins.concat(outs).forEach(v => { if (v > mx) mx = v; }); if (!mx) mx = 1;
    const hasOut = outs.some(v => v > 0), hasIn = ins.some(v => v > 0), lw = (W - L - Rr - 52), x0 = L + 52 + (hasOut ? (hasIn ? lw * .5 : lw) : 0), sc = (hasIn && hasOut ? lw / 2 : lw) / mx;
    let g = `<line x1="${x0}" x2="${x0}" y1="6" y2="${H - 22}" stroke="#94a3b8"/>`;
    labels.forEach((lb, i) => { const yy = 10 + i * rh; g += `<text x="${L - 8}" y="${yy + 14}" text-anchor="end" class="ax" style="font-size:12px">${esc(lb.length > 34 ? lb.slice(0, 33) + '…' : lb)}</text>`;
      if (ins[i] > 0) g += `<rect x="${x0}" y="${yy + 2}" width="${Math.max(1, ins[i] * sc).toFixed(1)}" height="${rh - 8}" rx="3" fill="${CC.in}"${scs ? sa(scs[i]) + ' data-m="' + (mi || '') + '"' : ''}><title>${esc(lb)} · In: ${fmt(ins[i])} ${unit}</title></rect><text x="${(x0 + ins[i] * sc + 4).toFixed(1)}" y="${yy + 15}" class="ax">${kfmt(ins[i])}</text>`;
      if (outs[i] > 0) g += `<rect x="${(x0 - outs[i] * sc).toFixed(1)}" y="${yy + 2}" width="${Math.max(1, outs[i] * sc).toFixed(1)}" height="${rh - 8}" rx="3" fill="${CC.out}"${scs ? sa(scs[i]) + ' data-m="' + (mo || '') + '"' : ''}><title>${esc(lb)} · Out: ${fmt(outs[i])} ${unit}</title></rect><text x="${(x0 - outs[i] * sc - 4).toFixed(1)}" y="${yy + 15}" text-anchor="end" class="ax">${kfmt(outs[i])}</text>`; });
    return `<div class="jc-ch"><div class="jc-ct">${ttl} <small>(${unit})</small></div>${legend([{ name: 'In', color: CC.in }, { name: 'Out', color: CC.out }])}<svg viewBox="0 0 ${W} ${H}" width="100%" role="img" aria-label="${esc(ttl)}">${g}</svg></div>`;
  }
  const perList = () => [...aggBy(l => pk(l.iso) + '\t' + pl(pk(l.iso)))].sort((a, b) => a[0].localeCompare(b[0]));
  function ovCharts() {
    const P = perList(), lb = P.map(x => x[0].split('\t')[1]), E = [...aggBy(l => l.exk + '\t' + l.exk)].sort((a, b) => (b[1].inKg + b[1].outKg + b[1].inL + b[1].outL) - (a[1].inKg + a[1].outKg + a[1].inL + a[1].outL)), W = [...aggBy(l => l.wh.key + '\t' + l.wh.name)];
    const ps = P.map(x => ({ p: x[0].split('\t')[0] })), trio = (k, nm) => [{ name: 'In', color: CC.in, m: 'in' + k, vals: P.map(x => x[1]['in' + k]) }, { name: 'Out', color: CC.out, m: 'out' + k, vals: P.map(x => x[1]['out' + k]) }, { name: 'Net', color: CC.net, t: 'line', m: 'net' + k, vals: P.map(x => x[1]['in' + k] - x[1]['out' + k]) }];
    const ex = k => E.filter(x => x[1]['in' + k] + x[1]['out' + k] > 0).slice(0, 10);
    let h = `<div class="jc-g2">${vchart('In / Out / Net per ' + J.f.per + ' — Kg', lb, trio('Kg'), 'kg', ps)}${vchart('In / Out / Net per ' + J.f.per + ' — Ltr', lb, trio('L'), 'ltr', ps)}</div>`;
    h += `<div class="jc-g2">${hchart('By Transaction Explanation — Kg', ex('Kg').map(x => x[0].split('\t')[1]), ex('Kg').map(x => x[1].inKg), ex('Kg').map(x => x[1].outKg), 'kg', ex('Kg').map(x => ({ e: x[0].split('\t')[0] })), 'inKg', 'outKg')}${hchart('By Transaction Explanation — Ltr', ex('L').map(x => x[0].split('\t')[1]), ex('L').map(x => x[1].inL), ex('L').map(x => x[1].outL), 'ltr', ex('L').map(x => ({ e: x[0].split('\t')[0] })), 'inL', 'outL')}</div>`;
    if (W.length > 1) h += `<div class="jc-g2">${vchart('Per warehouse — Kg', W.map(x => x[0].split('\t')[1]), [{ name: 'In', color: CC.in, m: 'inKg', vals: W.map(x => x[1].inKg) }, { name: 'Out', color: CC.out, m: 'outKg', vals: W.map(x => x[1].outKg) }], 'kg', W.map(x => ({ w: x[0].split('\t')[0] })))}${vchart('Per warehouse — Ltr', W.map(x => x[0].split('\t')[1]), [{ name: 'In', color: CC.in, m: 'inL', vals: W.map(x => x[1].inL) }, { name: 'Out', color: CC.out, m: 'outL', vals: W.map(x => x[1].outL) }], 'ltr', W.map(x => ({ w: x[0].split('\t')[0] })))}</div>`;
    return h;
  }
  function pivotHtml(rf, rname, cf, rowsAreP, colsAreP) {
    const all = /^all/.test(J.f.met), isK = J.f.met === 'allKg', mets = all ? (isK ? [['inKg', 'In'], ['outKg', 'Out'], ['netKg', 'Net']] : [['inL', 'In'], ['outL', 'Out'], ['netL', 'Net']]) : [[J.f.met, '']];
    const PV = mets.map(m => { const P = pivot(rf, cf, m[0]); let mx = 0, rt = {}, ct = {}; P.V.forEach((v, k) => { if (Math.abs(v) > mx) mx = Math.abs(v); const [r, c] = k.split('\u0001'); rt[r] = (rt[r] || 0) + v; ct[c] = (ct[c] || 0) + v; }); return { m, P, mx, rt, ct, G: Object.values(rt).reduce((a, b) => a + b, 0) }; }), P0 = PV[0].P, d = /^(n|pcs)$/.test(J.f.met) ? 0 : 1;
    if (!P0.R.length) return '<div class="jc-sub" style="padding:14px">No lines in this selection.</div>';
    const lab = k => esc(k.split('\t')[1]), tint = (m, v, mx) => { const a = mx ? Math.min(.55, Math.abs(v) / mx * .6 + .06) : 0, c = !all ? (v < 0 ? '220,38,38' : '31,95,214') : m[1] === 'In' ? '22,163,74' : m[1] === 'Out' ? '220,38,38' : (v < 0 ? '220,38,38' : '31,95,214'); return `rgba(${c},${a.toFixed(2)})`; };
    const kk = k => k == null ? null : k.split('\t')[0], psc = (r, c) => { const R = kk(r), C = kk(c), t = J.tab; return t === 'whp' ? Object.assign({}, R && { w: R }, C && { p: C }) : t === 'pwh' ? Object.assign({}, R && { p: R }, C && { w: C }) : Object.assign({}, R && { e: R }, C && { p: C }); };
    const cell = (m, v, mx, sc) => v ? `<td class="n${v < 0 && J.f.met !== 'n' ? ' neg' : ''}" data-m="${m[0]}"${sa(sc)} style="background:${tint(m, v, mx)}">${fmt(v, d)}</td>` : '<td class="n"></td>';
    const body = P0.R.map(r => PV.map((q, qi) => `<tr>${qi === 0 ? `<td rowspan="${PV.length}">${lab(r)}</td>` : ''}${all ? `<td><b>${q.m[1]}</b></td>` : ''}${P0.C.map(c => cell(q.m, q.P.V.get(r + '\u0001' + c) || 0, q.mx, psc(r, c))).join('')}<td class="n"${q.rt[r] ? ` data-m="${q.m[0]}"${sa(psc(r, null))}` : ''}><b>${fmt(q.rt[r] || 0, d)}</b></td></tr>`).join('')).join('');
    const foot = PV.map((q, qi) => `<tr class="tt"><td>${qi === 0 ? 'Total' : ''}</td>${all ? `<td>${q.m[1]}</td>` : ''}${P0.C.map(c => `<td class="n"${q.ct[c] ? ` data-m="${q.m[0]}"${sa(psc(null, c))}` : ''}>${fmt(q.ct[c] || 0, d)}</td>`).join('')}<td class="n"${q.G ? ` data-m="${q.m[0]}"${sa({})}` : ''}>${fmt(q.G, d)}</td></tr>`).join('');
    /* chart: period on the x-axis */
    let ch = '', unit = /L$|Ltr/.test(J.f.met) || J.f.met === 'allL' || /^(net|in|out)L$/.test(J.f.met) ? 'ltr' : /Kg$/.test(J.f.met) ? 'kg' : J.f.met === 'pcs' ? 'pcs' : 'lines', ttl = esc((MET.find(x => x[0] === J.f.met) || [])[1]);
    if (all) { const lb = (rowsAreP ? P0.R : P0.C).map(k => k.split('\t')[1]); if (J.tab === 'pwh' ? 0 : 1) { const q = k => PV[k].ct, X = P0.C; ch = vchart('Total per period — ' + (isK ? 'Kg' : 'Ltr'), X.map(c => c.split('\t')[1]), [{ name: 'In', color: CC.in, m: PV[0].m[0], vals: X.map(c => PV[0].ct[c] || 0) }, { name: 'Out', color: CC.out, m: PV[1].m[0], vals: X.map(c => PV[1].ct[c] || 0) }, { name: 'Net', color: CC.net, t: 'line', m: PV[2].m[0], vals: X.map(c => PV[2].ct[c] || 0) }], unit, X.map(c => ({ p: kk(c) }))); } else { const X = P0.R; ch = vchart('Total per period — ' + (isK ? 'Kg' : 'Ltr'), X.map(c => c.split('\t')[1]), [{ name: 'In', color: CC.in, m: PV[0].m[0], vals: X.map(c => PV[0].rt[c] || 0) }, { name: 'Out', color: CC.out, m: PV[1].m[0], vals: X.map(c => PV[1].rt[c] || 0) }, { name: 'Net', color: CC.net, t: 'line', m: PV[2].m[0], vals: X.map(c => PV[2].rt[c] || 0) }], unit, X.map(c => ({ p: kk(c) }))); } }
    else { const q = PV[0], X = rowsAreP ? P0.R : P0.C, S = rowsAreP ? P0.C : P0.R, val = (x, sx) => q.P.V.get(rowsAreP ? x + '\u0001' + sx : sx + '\u0001' + x) || 0;
      const tot2 = S.map(sx => [sx, X.reduce((a, x) => a + Math.abs(val(x, sx)), 0)]).sort((a, b) => b[1] - a[1]), top = tot2.slice(0, 6).map(x => x[0]), rest = tot2.slice(6).map(x => x[0]);
      const sdim = J.tab === 'exp' ? 'e' : 'w', ser = top.map((sx, i) => ({ name: sx.split('\t')[1], color: CC.pal[i], m: J.f.met, scs: X.map(x => ({ p: kk(x), [sdim]: kk(sx) })), vals: X.map(x => val(x, sx)), t: X.length > 12 && S.length > 1 ? 'line' : 'bar' })); if (rest.length) ser.push({ name: 'Others', color: CC.pal[6], vals: X.map(x => rest.reduce((a, sx) => a + val(x, sx), 0)), t: ser[0] && ser[0].t });
      ch = vchart(ttl + ' per ' + J.f.per + (S.length > 1 ? ' — by ' + (rowsAreP ? 'warehouse' : J.tab === 'exp' ? 'Transaction Explanation' : 'warehouse') : ''), X.map(x => x.split('\t')[1]), ser, unit); }
    return ch + `<div class="jc-sub" style="margin:4px 0">${ttl} · ${rname} × ${rowsAreP ? 'Warehouse' : 'Period'} — “Show” can be ALL (In / Out / Net), Kg or Ltr, pieces or lines</div><div class="otr-wrap"><table class="otr-t"><thead><tr><th>${rname}</th>${all ? '<th>Measure</th>' : ''}${P0.C.map(c => `<th class="n">${lab(c)}</th>`).join('')}<th class="n">Total</th></tr></thead><tbody>${body}${foot}</tbody></table></div>`;
  }
  function view() {
    const m = J.meta;
    let h = `<div class="card jc"><div class="card-header"><div class="card-title">⚖ JDE Inbound &amp; Outbound Calculation Model <span class="text-sm" style="font-weight:400;">— Inventory Journal (R41550) · quantity in / out per warehouse and Transaction Explanation · converted to Kg / Ltr with Items UOM Master Data</span></div>
<div class="btn-row"><button class="primary small" type="button" data-jc="open" title="Add a JDE Inventory Journal file — its lines are stored and added to the data already stored">📂 Open JDE Inventory Journal</button><button class="secondary small" type="button" data-jc="whs" title="Re-read the warehouses (JDE_Code) from WHs_tbl and the stored data from SharePoint">🔄 Reload</button></div></div><div class="status-msg" style="font-size:12px;margin-bottom:6px">${esc(J.msg)}</div>`;
    if (J.whsErr) h += `<div class="jc-w">${esc(J.whsErr)}</div>`;
    if (!J.lines.length) return h + `<div class="jc-sub" style="padding:18px">${J.busy ? '⏳ Reading the stored data…' : 'No data stored yet. Open the JDE <b>Inventory Journal</b> report (CSV / Excel) — it is stored here and every file you add later is joined to it. The warehouse is found from its <b>Branch/Plant</b> in the <b>JDE_Code</b> column of WHs_tbl.'}</div></div>`;
    const rows = sumRows(), T = tot(rows), bps = [...m.bps].map(b => { const w = whOf(b); return b + ' → ' + (w.ok ? w.name : 'not found'); }).join(' · ');
    const noM = new Set(J.lines.filter(l => !l.basis).map(l => l.item)).size, byD = new Set(J.lines.filter(l => l.basis === 'description').map(l => l.item)).size;
    const FI = (l, x) => window.rpUI ? rpUI.fi(l, x) : `<label>${l} ${x}</label>`, SEL = (k, opts, cur) => `<select data-jf="${k}">${opts.map(o => `<option value="${esc(o[0])}"${cur === o[0] ? ' selected' : ''}>${esc(o[1])}</option>`).join('')}</select>`;
    h += `<div class="rp-f">${FI('From', `<input type="date" data-jf="from" value="${esc(J.f.from)}">`)}${FI('To', `<input type="date" data-jf="to" value="${esc(J.f.to)}">`)}${FI('Warehouse', SEL('wh', [['', 'All warehouses']].concat(whList()), J.f.wh))}${FI('Transaction Explanation', SEL('ex', [['', 'All']].concat(exList().map(x => [x, x])), J.f.ex))}${FI('Document type', SEL('dty', [['', 'All']].concat(dtList().map(x => [x, x || '(not recorded)'])), J.f.dty || ''))}${FI('Period by', SEL('per', [['day', 'Day'], ['week', 'Week'], ['month', 'Month']], J.f.per))}${/^(whp|pwh|exp)$/.test(J.tab) ? FI('Show', SEL('met', MET, J.f.met)) : ''}
<span class="rp-sp"></span>${window.rpUI ? rpUI.grp('<button class="secondary small" type="button" data-jc="m0">This month</button><button class="secondary small" type="button" data-jc="m1">Last month</button><button class="secondary small" type="button" data-jc="rng">All stored</button>') : ''}</div>
<div class="otr-hint">${fmt(J.nFl, 0)} of ${fmt(J.nAll, 0)} stored lines in the selection · stored period ${esc(m.from)} – ${esc(m.to)} · document type: <b>${esc(dtList().map(x => x || 'not recorded').join(', '))}</b></div>`;
    const K = (t, v, sb, c, m) => `<div class="otr-k" style="border-left:4px solid ${c}"${m ? sa({}) + ' data-m="' + m + '"' : ''}><span>${t}</span><b>${v}</b>${sb ? `<small>${sb}</small>` : ''}</div>`;
    h += `<div class="otr-kpis">${K('Period shown', esc(fd(J.f.from) || m.from) + ' – ' + esc(fd(J.f.to) || m.to), 'stored: ' + esc(m.from) + ' – ' + esc(m.to), '#2563eb')}${K('Journal lines', fmt(J.nFl, 0), 'of ' + fmt(J.nAll, 0) + ' stored', '#16a34a', 'n')}${K('Branch/Plant → warehouse', m.bps.size + ' plant' + (m.bps.size > 1 ? 's' : '') + ' → ' + new Set([...m.bps].map(b => whOf(b).name)).size + ' warehouse' + (new Set([...m.bps].map(b => whOf(b).name)).size > 1 ? 's' : ''), '<span class="jc-clamp" title="' + esc(bps) + '">' + esc(bps) + '</span>', '#0d9488')}${K('Net quantity', fmt(T.inKg - T.outKg) + ' kg', fmt(T.inL - T.outL) + ' ltr · in minus out of the lines shown', '#d97706', 'netKg')}${K('Not converted', fmt(T.bad, 0), 'lines without a size / unit', T.bad ? '#dc2626' : '#7c3aed', 'bad')}</div>`;
    if (noM) h += `<div class="jc-w">⚠ ${noM} item(s) have no size in Items UOM Master Data nor in the JDE description — their lines are not converted (tab “Not converted”) — double-click an item code to add it to Items UOM Master Data. ${byD ? byD + ' item(s) use the size written in the JDE description.' : ''}</div>`;
    else if (byD) h += `<div class="jc-w">ℹ ${byD} item(s) are not in Items UOM Master Data — the size written in their JDE description is used (tab “Items”, basis “description”).</div>`;
    const TB = [['ov', '🏁 Overview'], ['whp', '🏭 Warehouse × Period'], ['pwh', '📅 Period × Warehouse'], ['exp', '🧮 Explanation × Period'], ['sum', '🧾 By Transaction Explanation'], ['dty', '🗂 By Document Type'], ['items', '📦 Items'], ['bad', '⚠ Not converted'], ['st', '🗂 Stored data']];
    h += `<div class="rp-tabbar"><div class="pl-tabs">${TB.map(t => `<button type="button" class="${J.tab === t[0] ? 'active on' : ''}" data-jc="tab" data-v="${t[0]}">${t[1]}</button>`).join('')}</div><span class="rp-sp"></span><button class="secondary small" type="button" data-jc="print" title="Print the table shown">🖨 Print</button><button class="secondary small" type="button" data-jc="xl" title="Excel file with the summaries and pivots">📊 Excel</button><button class="secondary small ct-open" type="button" data-ct-for="#jcBody" title="Show / hide and re-arrange the columns">▦ Columns</button></div><div id="jcBody">`;
    if (J.tab === 'ov') {
      const byW = aggBy(l => l.wh.key + '\t' + l.wh.name), byP = aggBy(l => pk(l.iso) + '\t' + pl(pk(l.iso))), byE = aggBy(l => l.exk + '\t' + l.exk);
      const blk = (ttl, M, sortP, sk) => `<h4 style="margin:12px 0 6px">${ttl}</h4><div class="otr-wrap"><table class="otr-t"><thead><tr><th>${ttl.replace(/^.. /, '').replace(/^Per /, '')}</th>${HEAD}</tr></thead><tbody>${[...M].sort((a, b) => sortP ? a[0].localeCompare(b[0]) : (b[1].n - a[1].n)).map(([k, o]) => rowHtml(o, '', `<td>${esc(k.split('\t')[1])}</td>`, { [sk]: k.split('\t')[0] })).join('')}${rowHtml(tot([...M.values()]), 'tt', '<td>Total</td>', {})}</tbody></table></div>`;
      h += ovCharts() + blk('🏭 Per warehouse', byW, 0, 'w') + blk('📅 Per period (' + J.f.per + ')', byP, 1, 'p') + blk('🗂 Per Document Type', aggBy(l => (l.dty || '') + '\t' + (l.dty || '(not recorded — re-open the file)')), 0, 'd') + blk('🧮 Per Transaction Explanation', byE, 0, 'e');
    } else if (/^(whp|pwh|exp)$/.test(J.tab)) {
      const dims = { whp: [l => l.wh.key + '\t' + l.wh.name, 'Warehouse', l => pk(l.iso) + '\t' + pl(pk(l.iso)), 1], pwh: [l => pk(l.iso) + '\t' + pl(pk(l.iso)), 'Period', l => l.wh.key + '\t' + l.wh.name, 0], exp: [l => l.exk + '\t' + l.exk, 'Transaction Explanation', l => pk(l.iso) + '\t' + pl(pk(l.iso)), 1] }[J.tab];
      h += pivotHtml(dims[0], dims[1], dims[2], J.tab === 'pwh', J.tab === 'whp' || J.tab === 'exp');
    } else if (J.tab === 'sum') {
      h += `<div class="otr-wrap"><table class="otr-t"><thead><tr><th>Warehouse</th><th>Transaction Explanation</th>${HEAD}</tr></thead><tbody>${rows.map(o => rowHtml(o, J.sel === o.wh.key + '|' + o.ex ? 'cl sel' : 'cl', `<td>${esc(o.wh.name)}</td><td>${esc(o.ex)}</td>`, { w: o.wh.key, e: o.ex }).replace('<tr class="', `<tr data-jx="${esc(o.wh.key + '|' + o.ex)}" class="`)).join('')}${rowHtml(T, 'tt', '<td colspan="2">Total</td>', {})}</tbody></table></div><div class="jc-sub">Double-click any figure for the journal lines behind it · In = positive quantity (receipts, returns), Out = negative quantity (issues, transfers out). Click a row to list its items.</div>`;
      if (J.sel) { const li = [...J.items.values()].filter(o => o.wh.key + '|' + o.ex === J.sel).sort((a, b) => (b.inKg + b.outKg + b.inL + b.outL) - (a.inKg + a.outKg + a.inL + a.outL)); h += `<h4 style="margin:14px 0 6px">${esc(J.sel.split('|').slice(1).join('|'))} — items</h4>` + itemsTable(li); }
    } else if (J.tab === 'dty') {
      const M = aggBy(l => (l.dty || '') + '\t' + l.exk), nb = J.lines.filter(l => !l.dty).length, R = [...M].sort((a, b) => (!a[0].split('\t')[0] - !b[0].split('\t')[0]) || a[0].localeCompare(b[0])).map(([k, o]) => ({ o, d: k.split('\t')[0], e: k.split('\t')[1] }));
      if (nb) h += `<div class="otr-hint" style="background:#fef2f2;border:1px solid #fecaca;color:#991b1b;padding:8px 12px;border-radius:8px"><b>${fmt(nb, 0)} of ${fmt(J.lines.length, 0)} lines (${fmt(nb * 100 / Math.max(1, J.lines.length), 0)}%) have no document type</b> — they were stored before the document type was read (their type is not kept in the stored data). Press <b>📂 Open JDE Inventory Journal</b> and select the same R41550 files again (you can select <b>several files at once</b>): each file replaces the lines stored for its dates and adds the type. Until then those lines show “(not recorded)” and a Document type filter cannot separate them.</div>`;
      h += `<div class="otr-wrap"><table class="otr-t"><thead><tr><th>Document type</th><th>Transaction Explanation</th>${HEAD}</tr></thead><tbody>${R.map(x => rowHtml(x.o, 'cl', `<td><b>${esc(x.d || '(not recorded)')}</b></td><td>${esc(x.e)}</td>`, { d: x.d, e: x.e })).join('')}${rowHtml(T, 'tt', '<td colspan="2">Total</td>', {})}</tbody></table></div><div class="jc-sub">The document type (the entry type of the JDE journal, e.g. <b>IT</b>) is read from the report's “Document Type” line (or a Doc Type column) and stored with every line. Files stored before this version have none — open the file again to add it. Double-click any figure for the lines behind it.</div>`;
    } else if (J.tab === 'items') {
      h += itemsTable([...J.items.values()].sort((a, b) => a.wh.name.localeCompare(b.wh.name) || a.ex.localeCompare(b.ex) || a.item.localeCompare(b.item)), 1500);
    } else if (J.tab === 'st') {
      h += `<div class="otr-hint">Every file you open is stored — one SharePoint file per month (ORBIT_Data/jde-journal). Opening a file again replaces what is stored for the same Branch/Plant and dates, so nothing is doubled. Many identical journal lines of one item / day / explanation are added up.</div><div class="otr-wrap"><table class="otr-t"><thead><tr><th>File</th><th>Added on</th><th class="n">Lines in file</th><th class="n">Rows stored</th><th class="n">Rows replaced</th><th>Branch/Plant</th><th>Period</th><th></th></tr></thead><tbody>${J.files.map((f, fi) => `<tr><td>${esc(f.name)}</td><td>${esc((f.at || '').replace('T', ' ').slice(0, 16))}</td><td class="n">${fmt(f.n, 0)}</td><td class="n">${fmt(f.rows != null ? f.rows : f.added, 0)}</td><td class="n">${fmt(f.replaced || 0, 0)}</td><td>${esc(f.bps || '')}</td><td>${esc(f.from)} – ${esc(f.to)}</td><td style="white-space:nowrap"><button class="secondary small" type="button" data-jc="delf" data-v="${fi}" style="color:#b42318" title="Delete only this file and the rows it supplied">🗑 Delete</button></td></tr>`).join('') || '<tr><td colspan="8" style="padding:12px">—</td></tr>'}</tbody></table></div><div class="rp-f" style="margin-top:10px"><button class="secondary small" type="button" data-jc="save" title="Save the stored data to SharePoint again">☁ Save to SharePoint now</button><button class="secondary small" type="button" data-jc="clear" style="color:#b42318">🗑 Clear all stored data</button></div>`;
    } else {
      const m2 = new Map(); J.fl.filter(l => l.kg == null && l.lt == null).forEach(l => { const o = m2.get(l.item) || { item: l.item, desc: l.desc, n: 0, q: 0, why: !l.basis ? 'no size in master / description' : l.pcs == null ? 'unit ' + l.pu + ' not convertible to pieces' : '' }; o.n += l.n || 1; o.q += l.pq; m2.set(l.item, o); });
      h += `<div class="otr-wrap"><table class="otr-t"><thead><tr><th>Item</th><th>Description</th><th class="n">Lines</th><th class="n">Primary qty</th><th>Reason</th></tr></thead><tbody>${[...m2.values()].map(o => `<tr>${codeTd(o.item, o.desc)}<td>${esc(o.desc)}</td><td class="n" data-m="bad"${sa({ it: o.item })}>${o.n}</td><td class="n">${fmt(o.q)}</td><td>${esc(o.why)}</td></tr>`).join('') || '<tr><td colspan="5" style="padding:14px">Every line was converted ✔</td></tr>'}</tbody></table></div>`;
    }
    return h + '</div></div>';
  }
  const codeTd = (c, d) => `<td class="jc-code" data-code="${esc(c)}" data-desc="${esc(d)}" title="Double-click to add / update this item in Items UOM Master Data">${esc(c)}</td>`;
  function itemsTable(list, lim) {
    const L = list.slice(0, lim || 400);
    return `<div class="otr-wrap"><table class="otr-t"><thead><tr><th>Warehouse</th><th>Transaction Explanation</th><th>Item</th><th>Description</th><th>Size / pc</th><th>Basis</th>${HEAD}</tr></thead><tbody>${L.map(o => rowHtml(o, '', `<td>${esc(o.wh.name)}</td><td>${esc(o.ex)}</td>${codeTd(o.item, o.desc)}<td>${esc(o.desc)}</td><td>${esc(o.size)}</td><td${o.basis === 'description' ? ' style="color:#b45309"' : ''}>${esc(o.basis || '—')}</td>`, { w: o.wh.key, e: o.ex, it: o.item })).join('')}</tbody></table></div>${list.length > L.length ? `<div class="jc-sub">First ${L.length} of ${list.length} — narrow with the search, or use Excel.</div>` : ''}`;
  }
  function draw() { const v = Q('#view-jdecalc'); if (!v) return; let rt = v.querySelector('#jcRoot'); if (!rt) { rt = document.createElement('div'); rt.id = 'jcRoot'; v.appendChild(rt); } rt.innerHTML = css() + view(); }

  /* ---------- file ---------- */
  function pick() { return new Promise(res => { const f = document.createElement('input'); f.type = 'file'; f.multiple = true; f.accept = '.csv,.xlsx,.xls,.xlsm'; f.style.display = 'none'; document.body.appendChild(f); f.addEventListener('change', () => { const x = [...f.files]; f.remove(); res(x.length ? x : null); }); f.addEventListener('cancel', () => { f.remove(); res(null); }); f.click(); }); }
  async function readFile(file) {
    let rows; if (/\.csv$/i.test(file.name)) rows = csv((await file.text()).replace(/^\uFEFF/, ''));
    else { const wb = XLSX.read(await file.arrayBuffer(), { type: 'array', cellDates: false }); rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, raw: false, defval: '' }); }
    return rows;
  }
  /* ---------- stored data: this device (IndexedDB) + SharePoint document library (one small gzip file per month + an index) ---------- */
  const SPD = 'ORBIT_Data/jde-journal/', SPOLD = 'ORBIT_Data/jde-journal.json.gz', IDBN = (typeof LS_BASE !== 'undefined' ? LS_BASE : 'orbit') + '_jde';
  const idb = () => new Promise((res, rej) => { const r = indexedDB.open(IDBN, 1); r.onupgradeneeded = () => r.result.createObjectStore('k'); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); });
  const idbGet = async k => { try { const d = await idb(); return await new Promise(res => { const t = d.transaction('k').objectStore('k').get(k); t.onsuccess = () => res(t.result); t.onerror = () => res(null); }); } catch (e) { return null; } };
  const idbSet = async (k, v) => { try { const d = await idb(); await new Promise(res => { const t = d.transaction('k', 'readwrite'); t.objectStore('k').put(v, k); t.oncomplete = () => res(); t.onerror = () => res(); }); } catch (e) { } };
  const idbDel = async k => { try { const d = await idb(); await new Promise(res => { const t = d.transaction('k', 'readwrite'); t.objectStore('k').delete(k); t.oncomplete = () => res(); t.onerror = () => res(); }); } catch (e) { } };
  async function gz(str) { if (typeof CompressionStream === 'undefined') return new Blob([str]); return new Response(new Blob([str]).stream().pipeThrough(new CompressionStream('gzip'))).blob(); }
  async function gunz(buf) { const u = new Uint8Array(buf); if (u[0] === 0x1f && u[1] === 0x8b) return new Response(new Blob([buf]).stream().pipeThrough(new DecompressionStream('gzip'))).text(); return new TextDecoder().decode(u); }
  const GR = 'https://graph.microsoft.com/v1.0/sites/';
  async function spPut(path, blob) { const { siteId, token } = await plSp(); if (blob.size > 3900000) throw new Error(path.split('/').pop() + ' is over 4 MB'); const r = await fetchWithRetry(`${GR}${siteId}/drive/root:/${path}:/content?@microsoft.graph.conflictBehavior=replace`, { method: 'PUT', headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/octet-stream' }, body: blob }, 'save JDE journal'); if (!r.ok) throw new Error('SharePoint HTTP ' + r.status); }
  async function spGet(path) { const { siteId, token } = await plSp(), r = await fetchWithRetry(`${GR}${siteId}/drive/root:/${path}:/content`, { headers: { Authorization: `Bearer ${token}` } }, 'load JDE journal'); if (r.status === 404) return null; if (!r.ok) throw new Error('SharePoint HTTP ' + r.status); return gunz(await r.arrayBuffer()); }
  async function spDel(path) { try { const { siteId, token } = await plSp(); await fetchWithRetry(`${GR}${siteId}/drive/root:/${path}`, { method: 'DELETE', headers: { Authorization: `Bearer ${token}` } }, 'delete JDE journal'); } catch (e) { } }
  const mOf = iso => (iso || '0000-00').slice(0, 7), desc0 = () => { const d = {}; J.all.forEach(l => { if (l.desc) d[l.item] = l.desc; }); return d; };
  const rowArr = l => [l.bp, l.item, l.iso, l.ex, l.pq, l.pu, l.n || 1, l.dty || ''], unrow = (r, d) => ({ bp: r[0], item: r[1], desc: (d || {})[r[1]] || '', iso: r[2], ex: r[3], pq: r[4], pu: r[5], n: r[6] || 1, dty: r[7] || '' });
  const shardRows = m => J.all.filter(l => mOf(l.iso) === m).map(rowArr);
  /* save the months in `months` (+ the index); other users' months in the index are kept */
  async function persist(months, drop) {
    J.saved = new Date().toISOString(); const ms = months && months.length ? months : [...new Set(J.all.map(l => mOf(l.iso)))]; let idx = { v: 2, saved: J.saved, files: J.files, desc: desc0(), months: Object.assign({}, J.mIdx) }, err = '';
    for (const m of ms) { const rows = shardRows(m); idx.months[m] = { saved: J.saved, n: rows.length }; if (!rows.length) delete idx.months[m]; await idbSet('m:' + m, { saved: J.saved, rows }); if (!rows.length) await idbDel('m:' + m); }
    J.mIdx = idx.months; await idbSet('idx', idx);
    try {
      for (const m of ms) { const rows = shardRows(m); if (rows.length) await spPut(SPD + m + '.json.gz', await gz(JSON.stringify({ v: 2, m, saved: J.saved, rows }))); else await spDel(SPD + m + '.json.gz'); }
      try { const cur = JSON.parse(await spGet(SPD + 'index.json') || 'null'); if (cur && cur.months) { Object.keys(cur.months).forEach(k => { if (!ms.includes(k) && (!idx.months[k] || String(cur.months[k].saved) > String(idx.months[k].saved))) idx.months[k] = cur.months[k]; }); const seen = new Set(idx.files.map(f => f.name + f.at)); (cur.files || []).forEach(f => { if (!seen.has(f.name + f.at) && !(drop || []).includes(f.name + f.at)) idx.files.push(f); }); idx.desc = Object.assign({}, cur.desc || {}, idx.desc); } } catch (e) { }
      await spPut(SPD + 'index.json', new Blob([JSON.stringify(idx)])); J.mIdx = idx.months; J.files = idx.files;
    } catch (e) { err = e.message || String(e); }
    J.msg = J.msg.replace(/ · saved.*$/, '') + (err ? ' · saved on this device; ⚠ not saved to SharePoint (' + err + ')' : ' · saved to SharePoint for every user'); draw();
  }
  function normEx(L) { const nm = new Map(); L.forEach(l => { const k = String(l.ex || '').replace(/\s+/g, ' ').trim().toUpperCase(); l.exk = k; nm.set(k, (nm.get(k) || 0) + 1); }); const keys = [...nm.keys()], to = {}; keys.forEach(k => { const lg = keys.filter(o => o !== k && o.startsWith(k) && k.length >= 6).sort((a, b) => nm.get(b) - nm.get(a))[0]; to[k] = lg || k; }); L.forEach(l => { l.exk = to[l.exk] || l.exk || '(no explanation)'; }); }
  function setAll() {
    normEx(J.all); J.lines = J.all; const bps = new Set(J.all.map(l => l.bp).filter(Boolean)); let a = '9', b = '0'; J.all.forEach(l => { if (l.iso) { if (l.iso < a) a = l.iso; if (l.iso > b) b = l.iso; } });
    J.meta = { from: b < a ? '' : fd(a), to: b < a ? '' : fd(b), bps, report: 'R41550' }; J.file = J.files.length + ' file(s)'; J.minIso = b < a ? '' : a; J.maxIso = b < a ? '' : b;
  }
  function wholeRange() { J.f.from = J.minIso || ''; J.f.to = J.maxIso || ''; const d = J.minIso && J.maxIso ? (new Date(J.maxIso) - new Date(J.minIso)) / 864e5 : 0; J.f.per = d > 120 ? 'month' : d > 35 ? 'week' : J.f.per; }
  /* load: this device first, then every month that is newer on SharePoint; the old single-file format is converted once */
  async function loadStored(force) {
    if (J.loadedS && !force) return; J.loadedS = true; J.busy = true; J.msg = '⏳ Reading the stored data…'; draw();
    try {
      await loadWhs(force); try { if (window.UOMMD && UOMMD.load) await UOMMD.load(true); } catch (e) { }
      let idx = await idbGet('idx'), spIdx = null, desc = Object.assign({}, idx && idx.desc || {}), sh = {};
      try { spIdx = JSON.parse(await spGet(SPD + 'index.json') || 'null'); } catch (e) { J.whsErr = J.whsErr || ('Stored data on SharePoint could not be read: ' + (e.message || e)); }
      const months = {}; Object.keys(idx && idx.months || {}).forEach(m => months[m] = { loc: idx.months[m] }); Object.keys(spIdx && spIdx.months || {}).forEach(m => { months[m] = months[m] || {}; months[m].sp = spIdx.months[m]; });
      const ks = Object.keys(months).sort(); let done = 0;
      await Promise.all(ks.map(async m => { const o = months[m]; let sd = null; const lc = await idbGet('m:' + m);
        if (lc && lc.rows && (!o.sp || String(lc.saved) >= String(o.sp.saved)) && !force) sd = lc; else if (o.sp) { try { const j = JSON.parse(await spGet(SPD + m + '.json.gz') || 'null'); if (j && j.rows) { sd = j; await idbSet('m:' + m, { saved: j.saved, rows: j.rows }); } } catch (e) { sd = lc; } } else sd = lc;
        if (sd) sh[m] = sd.rows; done++; J.msg = '⏳ Reading the stored data… ' + done + ' / ' + ks.length + ' months'; }));
      if (spIdx) { desc = Object.assign({}, desc, spIdx.desc || {}); J.files = spIdx.files || (idx && idx.files) || []; await idbSet('idx', Object.assign({}, spIdx, { desc })); J.mIdx = spIdx.months || {}; } else if (idx) { J.files = idx.files || []; J.mIdx = idx.months || {}; }
      J.all = []; ks.forEach(m => (sh[m] || []).forEach(r => J.all.push(unrow(r, desc))));
      if (!J.all.length) { /* old single-file format (builds 929-930): convert it */
        let old = await idbGet('data'); if (!(old && old.rows && old.rows.length)) { try { old = JSON.parse(await spGet(SPOLD) || 'null'); } catch (e) { old = null; } }
        if (old && old.rows && old.rows.length) { const L = old.rows.map(r => ({ bp: r[0], item: r[1], desc: (old.desc || {})[r[1]] || '', iso: r[3], ex: r[4], pq: r[7], pu: r[8] })); J.all = aggregate(L); J.files = old.files || []; setAll(); wholeRange(); calc(); J.msg = '✔ converting the earlier stored data…'; J.busy = false; draw(); await persist(); J.loadedS = true; return; }
      }
      setAll(); wholeRange(); if (J.all.length) { calc(); J.msg = '✔ ' + fmt(J.nAll, 0) + ' journal lines stored (' + fmt(J.all.length, 0) + ' rows) · ' + ks.length + ' month(s) · ' + J.files.length + ' file(s)'; } else J.msg = '';
    } catch (e) { J.msg = 'Stored data could not be read: ' + (e.message || e); }
    J.busy = false; draw();
  }
  /* delete ONE stored file: removes the rows of its Branch/Plants and dates, except the dates a later file has replaced */
  function delFile(i) {
    const f = J.files[i]; if (!f) return; const iso = x => String(x || '').split('/').reverse().join('-'), bl = g => String(g.bps || '').split(',').map(x => x.trim()).filter(Boolean), within = (g, l) => bl(g).includes(l.bp) && l.iso >= iso(g.from) && l.iso <= iso(g.to);
    const mine = J.all.filter(l => within(f, l) && !J.files.filter(g => g !== f && String(g.at) > String(f.at)).some(g => within(g, l)));
    spAsk('Delete the file “' + f.name + '” (' + f.from + ' – ' + f.to + ')?\n' + fmt(mine.length, 0) + ' stored rows of it will be removed (dates that a later file replaced are not touched). The other files stay.', 'Delete file').then(ok => {
      if (!ok) return; const set = new Set(mine), hit = new Set(mine.map(l => mOf(l.iso)));
      J.all = J.all.filter(l => !set.has(l)); J.files.splice(i, 1); J.sel = null;
      if (J.all.length) { setAll(); wholeRange(); calc(); } else { J.lines = []; J.fl = []; J.meta = null; J.file = '0 file(s)'; }
      J.msg = '🗑 “' + f.name + '” deleted · ' + fmt(mine.length, 0) + ' rows removed · ' + fmt(J.all.length, 0) + ' rows stored'; draw(); persist([...hit], [f.name + f.at]); }); }
  /* a file replaces what is stored for the same Branch/Plant and dates, so the same month can be loaded again safely */
  async function open(file) { const fl = file ? (Array.isArray(file) ? file : [file]) : await pick(); if (!fl) return; for (const f of fl) await openOne(f); if (fl.length > 1) { J.msg = '✔ ' + fl.length + ' files opened and stored · ' + J.msg.replace(/^✔ /, ''); draw(); } }
  async function openOne(file) {
    if (!file) return; J.msg = '⏳ Reading ' + file.name + '…'; draw(); await new Promise(r => setTimeout(r, 30));
    try {
      const P = parse(await readFile(file)); if (!P.lines.length) { J.msg = 'No journal lines found in ' + file.name + ' (expected the R41550 Inventory Journal).'; draw(); return; }
      try { if (window.UOMMD && UOMMD.load) await UOMMD.load(true); } catch (e) { }
      await loadWhs(); const secs = [...P.meta.secs].map(([bp, o]) => { const is = P.lines.filter(l => l.bp === bp).map(l => l.iso).sort(); return { bp, from: o.from || is[0] || '', to: o.to || is[is.length - 1] || '' }; });
      const newRows = aggregate(P.lines), before = J.all.length, hit = new Set(), keep = [];
      J.all.forEach(l => { const sc = secs.find(x => x.bp === l.bp && l.iso >= x.from && l.iso <= x.to); if (sc) hit.add(mOf(l.iso)); else keep.push(l); });
      const removed = before - keep.length; newRows.forEach(r => hit.add(mOf(r.iso))); J.all = keep.concat(newRows);
      const is = P.lines.map(l => l.iso).filter(Boolean).sort(); J.files.push({ name: file.name, at: new Date().toISOString(), n: P.lines.length, rows: newRows.length, replaced: removed, bps: [...P.meta.bps].join(', '), from: fd(is[0]), to: fd(is[is.length - 1]) }); setAll();
      J.sel = null; J.tab = 'ov'; J.f = { wh: '', q: '', ex: '', from: is[0], to: is[is.length - 1], per: 'week', met: 'netKg' }; const sp = (new Date(is[is.length - 1]) - new Date(is[0])) / 864e5; if (sp > 120) J.f.per = 'month'; else if (sp <= 35) J.f.per = 'day'; calc();
      J.msg = '✔ ' + fmt(P.lines.length, 0) + ' lines read (' + fmt(newRows.length, 0) + ' rows) from ' + P.meta.bps.size + ' Branch/Plant' + (P.meta.bps.size > 1 ? 's' : '') + (removed ? ' · replaced ' + fmt(removed, 0) + ' rows stored earlier for the same dates' : '') + ' · ' + fmt(J.all.length, 0) + ' rows stored in total'; draw(); await persist([...hit]);
    } catch (e) { J.msg = 'The file could not be read: ' + (e.message || e); draw(); }
  }

  /* ---------- Excel ---------- */
  async function xl() {
    if (!J.lines.length) return; const S = sumRows(), hd = ['Warehouse', 'Transaction Explanation', 'Lines', 'In Kg', 'Out Kg', 'Net Kg', 'In Ltr', 'Out Ltr', 'Net Ltr', 'Net pieces', 'Not converted'];
    const rr = o => [o.wh.name, o.ex, o.n, +o.inKg.toFixed(2), +o.outKg.toFixed(2), +(o.inKg - o.outKg).toFixed(2), +o.inL.toFixed(2), +o.outL.toFixed(2), +(o.inL - o.outL).toFixed(2), +(o.inP - o.outP).toFixed(0), o.bad];
    const A = [['JDE Inbound & Outbound Calculation — ' + J.file], ['Period', (J.meta.from || '') + ' – ' + (J.meta.to || '')], [], hd].concat(S.map(rr)); const T = tot(S); A.push(['Total', '', T.n, +T.inKg.toFixed(2), +T.outKg.toFixed(2), +(T.inKg - T.outKg).toFixed(2), +T.inL.toFixed(2), +T.outL.toFixed(2), +(T.inL - T.outL).toFixed(2), +(T.inP - T.outP).toFixed(0), T.bad]);
    const I = [['Warehouse', 'Transaction Explanation', 'Item', 'Description', 'Size / pc', 'Basis'].concat(hd.slice(2))].concat([...J.items.values()].filter(o => !J.f.wh || o.wh.key === J.f.wh).sort((a, b) => a.wh.name.localeCompare(b.wh.name) || a.ex.localeCompare(b.ex) || a.item.localeCompare(b.item)).map(o => [o.wh.name, o.ex, o.item, o.desc, o.size, o.basis || 'none'].concat(rr(o).slice(2))));
    const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(A), 'By explanation'); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(I), 'Items');
    const PH = ['Lines', 'In Kg', 'Out Kg', 'Net Kg', 'In Ltr', 'Out Ltr', 'Net Ltr', 'Net pieces'], pr = o => [o.n, +o.inKg.toFixed(2), +o.outKg.toFixed(2), +(o.inKg - o.outKg).toFixed(2), +o.inL.toFixed(2), +o.outL.toFixed(2), +(o.inL - o.outL).toFixed(2), +(o.inP - o.outP).toFixed(0)];
    const ag = (nm, kf, sheet) => { const M = aggBy(kf); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([[nm].concat(PH)].concat([...M].sort((a, b) => a[0].localeCompare(b[0])).map(([k, o]) => [k.split('\t')[1]].concat(pr(o))))), sheet); };
    ag('Document type', l => (l.dty || '') + '\t' + (l.dty || '(not recorded)'), 'Per document type'); ag('Document type · Explanation', l => (l.dty || '') + ' · ' + l.exk + '\t' + (l.dty || 'n/a') + ' · ' + l.exk, 'Doc type per explanation');
    ag('Warehouse', l => l.wh.key + '\t' + l.wh.name, 'Per warehouse'); ag('Period (' + J.f.per + ')', l => pk(l.iso) + '\t' + pl(pk(l.iso)), 'Per period'); ag('Warehouse · Period', l => l.wh.name + ' · ' + pl(pk(l.iso)) + '\t' + l.wh.name + ' · ' + pl(pk(l.iso)), 'Warehouse per period');
    [['netKg', 'Net Kg'], ['inKg', 'In Kg'], ['outKg', 'Out Kg'], ['netL', 'Net Ltr'], ['inL', 'In Ltr'], ['outL', 'Out Ltr']].forEach(([m, nm]) => { const P = pivot(l => l.wh.key + '\t' + l.wh.name, l => pk(l.iso) + '\t' + pl(pk(l.iso)), m); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Warehouse \\ Period'].concat(P.C.map(c => c.split('\t')[1]), ['Total'])].concat(P.R.map(r => { const v = P.C.map(c => +(P.V.get(r + '\u0001' + c) || 0).toFixed(2)); return [r.split('\t')[1]].concat(v, [+v.reduce((a, b) => a + b, 0).toFixed(2)]); }))), 'WH x Period ' + nm); });
    XLSX.writeFile(wb, 'JDE_inbound_outbound_' + (J.meta.from || '').replace(/\//g, '-') + '_' + (J.meta.to || '').replace(/\//g, '-') + '.xlsx');
  }

  function print() { const b = Q('#view-jdecalc #jcBody'); if (!b) return; const w = window.open('', '_blank'); if (!w) return sectionToast('Allow pop-ups to print.', 'warn');
    w.document.write('<html><head><title>JDE Inbound & Outbound Calculation</title><style>body{font:12px Arial,sans-serif}table{border-collapse:collapse;width:100%;margin-bottom:14px}th,td{border:1px solid #bbb;padding:3px 6px;white-space:nowrap}th{background:#eef3fb}.n{text-align:right}h4{margin:10px 0 4px}</style></head><body><h3>JDE Inbound &amp; Outbound Calculation — ' + esc(fd(J.f.from)) + ' – ' + esc(fd(J.f.to)) + '</h3>' + b.innerHTML + '</body></html>'); w.document.close(); w.focus(); setTimeout(() => w.print(), 300); }

  /* ---------- double-click on any figure → the journal lines behind it (with e-mail / WhatsApp / print / Excel) ---------- */
  const MLAB = { n: 'Journal lines', inKg: 'In · Kg', outKg: 'Out · Kg', netKg: 'Net · Kg', inL: 'In · Ltr', outL: 'Out · Ltr', netL: 'Net · Ltr', pcs: 'Net · pieces', bad: 'Lines not converted' };
  const MF = { n: () => true, inKg: l => l.kg > 0, outKg: l => l.kg < 0, netKg: l => l.kg != null, inL: l => l.lt > 0, outL: l => l.lt < 0, netL: l => l.lt != null, pcs: l => l.pcs != null, bad: l => l.kg == null && l.lt == null };
  const mval = (l, m) => m === 'bad' ? (l.kg == null && l.lt == null ? (l.n || 1) : 0) : mv(l, m);
  const lsc = (l, s) => (s.d === undefined || (l.dty || '') === s.d) && (!s.w || l.wh.key === s.w) && (!s.e || l.exk === s.e) && (!s.p || pk(l.iso) === s.p) && (!s.it || l.item === s.it);
  const HN = ['Lines', 'In · Kg', 'Out · Kg', 'Net · Kg', 'In · Ltr', 'Out · Ltr', 'Net · Ltr', 'Net pieces', 'Not converted'], arow = o => [o.n, o.inKg, o.outKg, o.inKg - o.outKg, o.inL, o.outL, o.inL - o.outL, o.inP - o.outP, o.bad || ''];
  function jdOpen(sc, m) {
    const L = J.fl.filter(l => lsc(l, sc) && (MF[m] || MF.n)(l)); if (!L.length) { sectionToast('No journal lines behind this figure.', 'warn'); return; }
    const val = L.reduce((a, l) => a + mval(l, m), 0), unit = /Kg$/.test(m) ? ' kg' : /L$/.test(m) ? ' ltr' : m === 'pcs' ? ' pcs' : '', T = tot([...aggBy(() => 'x', L).values()]);
    const w0 = L[0].wh.name, parts = [sc.w ? w0 : 'All warehouses', sc.d !== undefined ? 'Doc type ' + (sc.d || 'n/a') : '', sc.e || '', sc.p ? pl(sc.p) : '', sc.it ? sc.it + ' ' + (L[0].desc || '') : ''].filter(Boolean), lab = parts.join(' · ');
    const how = { n: `the number of journal lines below (${fmt(L.length, 0)} aggregated rows).`, inKg: 'the sum of the positive (inbound) lines converted to Kg.', outKg: 'the sum of the negative (outbound) lines converted to Kg.', netKg: `inbound ${fmt(T.inKg)} kg − outbound ${fmt(T.outKg)} kg.`, inL: 'the sum of the positive (inbound) lines converted to Ltr.', outL: 'the sum of the negative (outbound) lines converted to Ltr.', netL: `inbound ${fmt(T.inL)} ltr − outbound ${fmt(T.outL)} ltr.`, pcs: `pieces in ${fmt(T.inP, 0)} − pieces out ${fmt(T.outP, 0)}.`, bad: 'lines whose item has no size / unit — not converted to Kg / Ltr (fix the item with a double-click on its code in the Items or Not converted tab).' }[m] || '';
    const grpS = (title, lh, kf, lim) => { const E = [...aggBy(kf, L)].map(([k, o]) => [k, o]).sort((a, b) => (b[1].inKg + b[1].outKg + b[1].inL + b[1].outL + b[1].n / 1e6) - (a[1].inKg + a[1].outKg + a[1].inL + a[1].outL + a[1].n / 1e6)); return { t: title, head: lh.concat(HN), nums: HN.map((x, i) => lh.length + i), lim, rows: E.map(([k, o]) => k.split('\t').slice(0, lh.length).concat(arow(o))), foot: ['Total'].concat(lh.slice(1).map(() => ''), arow(T)) }; };
    const days = new Set(L.map(l => l.iso)).size, whs = new Set(L.map(l => l.wh.key)).size, S = [];
    if (days > 1) { const g = grpS('By day', ['Date'], l => l.iso + '\t' + 'x'); g.rows.sort((a, b) => a[0] < b[0] ? -1 : 1); g.rows.forEach(r => r[0] = fd(r[0])); S.push(g); }
    if (whs > 1) S.push(grpS('By warehouse', ['Warehouse'], l => l.wh.name + '\tx'));
    if (new Set(L.map(l => l.dty || '')).size >= 1) S.push(grpS('By document type', ['Document type'], l => (l.dty || '(not recorded)') + '\tx'));
    S.push(grpS('By Transaction Explanation', ['Transaction explanation'], l => l.exk + '\tx'));
    const szm = new Map(); (J.items || new Map()).forEach(z => szm.set(z.item, z.size)); const itg = grpS('By item', ['Item', 'Description', 'Size / pc'], l => l.item + '\t' + (l.desc || '') + '\t' + (szm.get(l.item) || ''), 400); itg.t = 'By item (' + fmt(itg.rows.length, 0) + ')'; S.push(itg);
    const raw = L.slice().sort((a, b) => a.iso < b.iso ? 1 : a.iso > b.iso ? -1 : a.wh.name.localeCompare(b.wh.name) || a.item.localeCompare(b.item));
    S.push({ t: 'Journal lines (' + fmt(raw.length, 0) + ' aggregated rows)', head: ['Date', 'Branch/Plant', 'Warehouse', 'Doc type', 'Transaction explanation', 'Item', 'Description', 'Primary qty', 'Unit', 'Lines', 'Pieces', 'Kg', 'Ltr', 'Size basis'], nums: [7, 9, 10, 11, 12], dec: [0, 0, 0, 0, 0, 0, 0, 2, 0, 0, 0, 2, 2], lim: 1000,
      rows: raw.map(l => [fd(l.iso), l.bp, l.wh.name, l.dty || '', l.exk, l.item, l.desc || '', l.pq, l.pu, l.n || 1, l.pcs == null ? '' : l.pcs, l.kg == null ? '' : l.kg, l.lt == null ? '' : l.lt, l.basis || '—']),
      foot: ['Total', '', '', '', '', '', '', '', '', raw.reduce((a, l) => a + (l.n || 1), 0), raw.reduce((a, l) => a + (l.pcs || 0), 0), raw.reduce((a, l) => a + (l.kg || 0), 0), raw.reduce((a, l) => a + (l.lt || 0), 0), ''] });
    jdWin({ title: (MLAB[m] || 'Figure') + ' — ' + lab, lab, sub: `JDE Inventory Journal · ${fd(J.f.from) || J.meta.from} – ${fd(J.f.to) || J.meta.to}${J.f.wh ? '' : ''}`, big: fmt(val, m === 'n' || m === 'pcs' || m === 'bad' ? 0 : 2) + unit, how, kpis: [['Lines', fmt(T.n, 0)], ['In · Kg', fmt(T.inKg)], ['Out · Kg', fmt(T.outKg)], ['Net · Kg', fmt(T.inKg - T.outKg)], ['In · Ltr', fmt(T.inL)], ['Out · Ltr', fmt(T.outL)], ['Net · Ltr', fmt(T.inL - T.outL)], ['Net pieces', fmt(T.inP - T.outP, 0)], ['Not converted', fmt(T.bad, 0)]], sections: S, file: 'JDE_source_' + (MLAB[m] || 'figure') + '_' + lab });
  }
  const cellF = (v, d) => typeof v === 'number' ? fmt(v, d == null ? 1 : d) : v;
  function jdSecHtml(sec, lim, inl) {
    const nums = new Set(sec.nums || []), dec = sec.dec || [], more = sec.rows.length > lim, TD = 'padding:3px 7px;border-top:1px solid #e2e8f0;white-space:nowrap;font-size:12px', TH_ = 'padding:4px 7px;background:#eef3fb;color:#1e3a5f;text-align:left;font-size:12px;white-space:nowrap', st = (css, i, extra) => inl ? ` style="${css}${nums.has(i) ? ';text-align:right' : ''}${extra || ''}"` : (nums.has(i) ? ' class="n"' : '');
    const t = `<table${inl ? ' cellpadding="0" cellspacing="0" style="border-collapse:collapse;width:100%;font-family:Segoe UI,Arial,sans-serif;margin:4px 0 10px"' : ' class="jdd-t"'}><thead><tr>${sec.head.map((h, i) => `<th${st(TH_, i)}>${esc(h)}</th>`).join('')}</tr></thead><tbody>${sec.rows.slice(0, lim).map(r => `<tr>${r.map((v, i) => `<td${st(TD, i)}>${esc(cellF(v, dec[i]))}</td>`).join('')}</tr>`).join('')}</tbody><tfoot><tr>${sec.foot.map((v, i) => `<td${st(TD, i, ';background:#dbe7f7;color:#1e3a5f;font-weight:700;border-top:2px solid #94a3b8')}>${esc(cellF(v, dec[i]))}</td>`).join('')}</tr></tfoot></table>`;
    return `<h4${inl ? ' style="font-family:Segoe UI,Arial,sans-serif;font-size:13px;color:#1e3a5f;margin:14px 0 2px"' : ''}>${esc(sec.t)}${more ? ` <span style="font-weight:400;color:#64748b">(first ${fmt(lim, 0)} of ${fmt(sec.rows.length, 0)}${inl ? ' — the Excel file has everything' : ''})</span>` : ''}</h4><div${inl ? '' : ' class="jdd-w"'}>${t}</div>`;
  }
  const jdDoc = (c, inl, lim) => `<div style="font-family:Segoe UI,Arial,sans-serif;color:#0f172a"><div style="background:#1e3a5f;color:#fff;padding:12px 16px;border-radius:8px 8px 0 0"><div style="font-size:16px;font-weight:700">${esc(c.title)}</div><div style="font-size:12px;opacity:.85">${esc(c.app || 'JDE Inbound & Outbound Calculation')} · source data · ${esc(c.sub)}</div></div><div style="padding:10px 4px"><div style="font-size:26px;font-weight:700;color:#1e3a5f">${esc(c.big)}</div><div style="font-size:12px;color:#475569">= ${esc(c.how)}</div><p style="font-size:12px;margin:8px 0">${c.kpis.map(k => esc(k[0]) + ' <b>' + esc(k[1]) + '</b>').join(' · ')}</p>${c.sections.map(x => jdSecHtml(x, lim, true)).join('')}</div></div>`;
  function jdWb(c) { const wb = XLSX.utils.book_new(); c.sections.forEach((x, i) => XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([x.head].concat(x.rows.map(r => r.map(v => typeof v === 'number' ? +v.toFixed(3) : v)), [x.foot.map(v => typeof v === 'number' ? +v.toFixed(3) : v)])), (String(i + 1) + ' ' + x.t).replace(/[\\\/?*\[\]:]/g, ' ').slice(0, 31))); return wb; }
  const jdFile = c => c.file.replace(/[^A-Za-z0-9_\-]+/g, '_').slice(0, 120) + '.xlsx';
  const jdText = c => `*${c.title}*\n${c.sub}\n\n*${c.big}*\n= ${c.how}\n\n${c.kpis.map(k => k[0] + ' ' + k[1]).join('\n')}` + (c.sections[0] ? '\n\n' + c.sections[0].t + ':\n' + c.sections[0].rows.slice(0, 6).map(r => '• ' + r.filter(x => x !== '').slice(0, 4).map(x => cellF(x, 0)).join(' · ')).join('\n') : '');
  function jdPanel(title, inner, onOk, labels) {
    const old = Q('#jdD2'); if (old) old.remove(); const o = document.createElement('div'); o.id = 'jdD2'; o.style.cssText = 'position:fixed;inset:0;z-index:100001;background:rgba(15,23,42,.5);display:flex;align-items:center;justify-content:center;padding:18px';
    o.innerHTML = `<div style="background:#fff;color:#0f172a;border-radius:12px;max-width:560px;width:100%;box-shadow:0 20px 60px rgba(0,0,0,.4);overflow:hidden;font-size:13px"><div style="padding:12px 16px;background:linear-gradient(135deg,#1e3a5f,#2b6a8f);color:#fff;font-weight:700">${title}</div><div style="padding:14px 16px;display:grid;gap:8px">${inner}<div class="jd2m" style="min-height:18px;font-size:12px"></div></div><div style="padding:10px 16px;border-top:1px solid #e2e8f0;display:flex;gap:8px;justify-content:flex-end"><button type="button" data-k="no" style="border:1px solid #cbd5e1;background:#f8fafc;border-radius:8px;padding:6px 12px;cursor:pointer;color:#0f172a">Cancel</button>${labels.map((l, i) => `<button type="button" data-k="ok${i}" style="border:0;background:#1e3a5f;color:#fff;border-radius:8px;padding:6px 14px;cursor:pointer;font-weight:600">${l}</button>`).join('')}</div></div>`;
    const say = (t, bad) => { const e = o.querySelector('.jd2m'); e.style.color = bad ? '#b91c1c' : '#166534'; e.textContent = t; };
    o.addEventListener('click', async e => { const b = e.target.closest('[data-k]'); if (e.target === o || (b && b.dataset.k === 'no')) { o.remove(); return; } if (b && b.dataset.k.startsWith('ok')) { b.disabled = true; try { await onOk(+b.dataset.k.slice(2), o, say); } catch (x) { say('✘ ' + (x.message || x), true); } b.disabled = false; } });
    document.body.appendChild(o);
  }
  const FLD = 'width:100%;box-sizing:border-box;padding:6px 8px;border:1px solid #cbd5e1;border-radius:6px;color:#0f172a;background:#fff;font:inherit', LSR = 'orbit_jdecalc_share', lsr = () => { try { return JSON.parse(localStorage.getItem(LSR) || '{}') || {}; } catch (e) { return {}; } }, lss = o => { try { localStorage.setItem(LSR, JSON.stringify(Object.assign(lsr(), o))); } catch (e) { } };
  function jdMail(c) {
    const sv = lsr(); jdPanel('✉ Send this by e-mail', `<label>To<input id="jdTo" style="${FLD}" value="${esc(sv.to || '')}" placeholder="name@company.com; …"></label><label>Cc<input id="jdCc" style="${FLD}" value="${esc(sv.cc || '')}"></label><label>Subject<input id="jdSb" style="${FLD}" value="${esc((c.app || 'JDE Inbound & Outbound') + ' — ' + c.title)}"></label><label>Message<textarea id="jdMg" rows="3" style="${FLD}" placeholder="Optional note…"></textarea></label><label style="display:flex;gap:6px;align-items:center"><input type="checkbox" id="jdAt" checked> Attach the Excel file with the full source data</label>`,
      async (k, o, say) => { const g = q => o.querySelector(q).value.trim(), to = g('#jdTo'), cc = g('#jdCc'), sb = g('#jdSb'), note = g('#jdMg'), at = o.querySelector('#jdAt').checked; lss({ to, cc });
        const html = (note ? `<p style="font-family:Segoe UI,Arial,sans-serif;font-size:13px">${esc(note).replace(/\n/g, '<br>')}</p>` : '') + jdDoc(c, true, 300); let attachment = null; if (at) attachment = { fileName: jdFile(c), dataB64: XLSX.write(jdWb(c), { type: 'base64', bookType: 'xlsx' }) };
        if (k === 0) { say('⏳ Sending…'); const how = await mailSend_send({ to, cc, subject: sb, html, attachment }); say('✔ E-mail ' + how + '.'); try { addActivity('email', 'JDE calculation source sent: ' + sb); } catch (e) { } }
        else { if (at) XLSX.writeFile(jdWb(c), jdFile(c)); window.location.href = 'mailto:' + encodeURIComponent(to).replace(/%3B/gi, ';').replace(/%2C/gi, ',') + '?subject=' + encodeURIComponent(sb) + (cc ? '&cc=' + encodeURIComponent(cc) : '') + '&body=' + encodeURIComponent((note ? note + '\n\n' : '') + jdText(c).replace(/\*/g, '') + (at ? '\n\n(Attach the downloaded Excel file ' + jdFile(c) + ')' : '')); say('✔ Your mail program was opened' + (at ? ' — the Excel file was downloaded, attach it.' : '.')); } }, ['🚀 Send now', '📝 Open in Outlook / mail app']);
  }
  function jdWa(c) {
    const sv = lsr(); jdPanel('💬 Send this on WhatsApp', `<label>Mobile number <span style="color:#64748b">(optional — leave empty to choose the chat in WhatsApp)</span><input id="jdPh" style="${FLD}" value="${esc(sv.ph || '')}" placeholder="+971 5x xxx xxxx"></label><label>Message<textarea id="jdTx" rows="11" style="${FLD}">${esc(jdText(c))}</textarea></label><label style="display:flex;gap:6px;align-items:center"><input type="checkbox" id="jdXl"> Also download the Excel file (attach it in the chat with 📎)</label>`,
      async (k, o, say) => { const ph = o.querySelector('#jdPh').value.trim(), tx = o.querySelector('#jdTx').value; let n = ''; if (ph) { n = (window.ORBWA && ORBWA.normPhone) ? ORBWA.normPhone(ph) : ph.replace(/\D/g, ''); if (!n) throw new Error('That mobile number is not valid.'); } lss({ ph }); const x = o.querySelector('#jdXl').checked; if (x) XLSX.writeFile(jdWb(c), jdFile(c));
        window.open('https://wa.me/' + n + '?text=' + encodeURIComponent(tx), '_blank', 'noopener'); say('✔ WhatsApp opened — press Send' + (x ? ' and attach the downloaded Excel file.' : '.')); try { addActivity('whatsapp', 'JDE calculation source → WhatsApp (' + c.lab + ')'); } catch (e) { } }, ['💬 Open WhatsApp']);
  }
  function jdPrint(c) { const w = window.open('', '_blank'); if (!w) return sectionToast('Allow pop-ups to print.', 'warn'); w.document.write('<html><head><title>' + esc(c.title) + '</title><style>body{margin:14px;font-family:Segoe UI,Arial,sans-serif}tr{page-break-inside:avoid}thead{display:table-header-group}tfoot{display:table-footer-group}</style></head><body>' + jdDoc(c, true, 5000) + '</body></html>'); w.document.close(); w.focus(); setTimeout(() => w.print(), 400); }
  function jdWin(c) {
    if (!Q('#jddCss')) { const st = document.createElement('style'); st.id = 'jddCss'; st.textContent = `#jdD{position:fixed;inset:0;z-index:100000;background:rgba(15,23,42,.55);display:flex;align-items:center;justify-content:center;padding:18px}#jdD .jdd-b{background:#fff;color:#0f172a;border-radius:14px;max-width:1180px;width:100%;max-height:92vh;display:flex;flex-direction:column;box-shadow:0 20px 60px rgba(0,0,0,.4);overflow:hidden}#jdD .jdd-h{padding:14px 18px;background:linear-gradient(135deg,#1e3a5f,#2b6a8f);color:#fff;display:flex;align-items:flex-start;gap:12px}#jdD .jdd-h h3{margin:0;font-size:16px;color:#fff}#jdD .jdd-h small{display:block;opacity:.85;margin-top:3px;font-size:12px}#jdD .jdd-x{margin-left:auto;background:rgba(255,255,255,.18);border:0;color:#fff;border-radius:8px;padding:6px 12px;cursor:pointer;font-weight:600}#jdD .jdd-c{padding:14px 18px;overflow:auto}#jdD h4{margin:16px 0 6px;font-size:13px;color:#1e3a5f}#jdD .jdd-big{font-size:26px;font-weight:700;color:#1e3a5f}#jdD .jdd-k{display:flex;flex-wrap:wrap;gap:8px;margin:10px 0}#jdD .jdd-k span{background:#eef3fb;border-radius:8px;padding:6px 10px;font-size:12px}#jdD .jdd-k b{display:block;font-size:14px}#jdD .jdd-w{max-height:300px;overflow:auto;border:1px solid #dbe3ef;border-radius:8px}#jdD .jdd-t{border-collapse:collapse;width:100%;font-size:12px}#jdD .jdd-t th{position:sticky;top:0;background:#eef3fb;color:#1e3a5f;text-align:left;padding:5px 8px;white-space:nowrap}#jdD .jdd-t td{padding:4px 8px;border-top:1px solid #e8edf5;white-space:nowrap;color:#0f172a}#jdD .jdd-t .n{text-align:right}#jdD .jdd-t tfoot td{position:sticky;bottom:0;background:#dbe7f7;color:#1e3a5f;font-weight:700;border-top:2px solid #94a3b8}#jdD .jdd-f{padding:10px 18px;border-top:1px solid #e2e8f0;display:flex;gap:8px;justify-content:flex-end}#jdD .jdd-f button{border:1px solid #cbd5e1;background:#f8fafc;border-radius:8px;padding:6px 12px;cursor:pointer;color:#0f172a}#view-jdecalc [data-m]{cursor:pointer}#view-jdecalc td[data-m]:hover,#view-jdecalc .otr-k[data-m]:hover{outline:2px solid rgba(37,99,235,.55);outline-offset:-2px}#view-jdecalc td[data-m]:hover{color:#1d4ed8;text-decoration:underline}#view-jdecalc svg [data-m]:hover{filter:brightness(1.15);stroke:#1d4ed8;stroke-width:1.5}`; document.head.appendChild(st); }
    const old = Q('#jdD'); if (old) old.remove(); const o = document.createElement('div'); o.id = 'jdD';
    o.innerHTML = `<div class="jdd-b"><div class="jdd-h"><div><h3>${esc(c.title)}</h3><small>Source data of this figure · ${esc(c.sub)}</small></div><button class="jdd-x" type="button" data-x="1">✕ Close</button></div><div class="jdd-c"><div class="jdd-big">${esc(c.big)}</div><div class="text-sm" style="color:#475569">= ${esc(c.how)}</div><div class="jdd-k">${c.kpis.map(k => `<span>${esc(k[0])}<b>${esc(k[1])}</b></span>`).join('')}</div>${c.sections.map((x, i) => jdSecHtml(x, x.lim || 600, false).replace('<h4>', '<h4>' + (i + 1) + ' · ')).join('')}</div><div class="jdd-f"><button type="button" data-x="em">✉ E-mail</button><button type="button" data-x="wa">💬 WhatsApp</button><button type="button" data-x="pr">🖨 Print</button><button type="button" data-x="xl">📊 Excel</button><button type="button" data-x="1">Close</button></div></div>`;
    o.addEventListener('click', e => { const x = e.target.closest('[data-x]'), k = x && x.dataset.x; if (e.target === o || k === '1') o.remove(); else if (k === 'xl') XLSX.writeFile(jdWb(c), jdFile(c)); else if (k === 'pr') jdPrint(c); else if (k === 'em') jdMail(c); else if (k === 'wa') jdWa(c); });
    document.addEventListener('keydown', function k1(e) { if (e.key === 'Escape') { o.remove(); document.removeEventListener('keydown', k1); } }); document.body.appendChild(o);
  }

  window.DDWIN = { open: jdWin };
  function init() {
    const v = Q('#view-jdecalc'); if (!v || v._i) return; v._i = 1;
    v.addEventListener('click', e => { const t = e.target.closest('[data-jc]'), r = e.target.closest('tr[data-jx]');
      if (t) { const a = t.dataset.jc; if (a === 'open') open(); else if (a === 'xl') xl(); else if (a === 'rng') { wholeRange(); calc(); draw(); } else if (a === 'm0' || a === 'm1') { const n = new Date(), y = n.getFullYear(), mo = n.getMonth() - (a === 'm1' ? 1 : 0), d1 = new Date(y, mo, 1), d2 = new Date(y, mo + 1, 0), z = x => x.getFullYear() + '-' + String(x.getMonth() + 1).padStart(2, '0') + '-' + String(x.getDate()).padStart(2, '0'); J.f.from = z(d1); J.f.to = z(d2); calc(); draw(); }
        else if (a === 'print') print(); else if (a === 'save') { J.msg = '⏳ Saving…'; draw(); persist(); } else if (a === 'clear') { spAsk('Clear ALL stored JDE journal data (this device and SharePoint)?', 'Clear stored data').then(ok => { if (!ok) return; const ms = Object.keys(J.mIdx || {}); J.all = []; J.files = []; J.lines = []; J.fl = []; J.meta = null; J.mIdx = {}; J.msg = 'Stored data cleared.'; ms.forEach(m => idbDel('m:' + m)); idbDel('idx'); idbDel('data'); Promise.all(ms.map(m => spDel(SPD + m + '.json.gz'))).then(() => spPut(SPD + 'index.json', new Blob([JSON.stringify({ v: 2, saved: new Date().toISOString(), files: [], desc: {}, months: {} })]))).catch(() => { }); draw(); }); } else if (a === 'delf') delFile(+t.dataset.v); else if (a === 'tab') { J.tab = t.dataset.v; draw(); } else if (a === 'whs') { J.whs = null; loadStored(true).then(() => { if (J.lines.length) calc(); draw(); }); } }
      else if (r) { J.sel = J.sel === r.dataset.jx ? null : r.dataset.jx; draw(); } });
    v.addEventListener('dblclick', e => { if (!e.target.closest('td.jc-code')) { const d = e.target.closest('[data-m]'); const h = d && d.dataset.m && d.closest('[data-sc]'); if (h) { let sc = {}; try { sc = JSON.parse(h.dataset.sc || '{}'); } catch (x) { } try { window.getSelection().removeAllRanges(); } catch (x) { } jdOpen(sc, d.dataset.m); return; } } const t = e.target.closest('td.jc-code'); if (!t) return; if (!window.UOMMD || !UOMMD.card) return sectionToast('Items UOM Master Data is not loaded.', 'warn');
      const dm = (t.dataset.desc || '').match(/\d+(?:[.,]\d+)?\s*(?:ml|cl|ltrs?|lt|l|gal|gl|kg|gms?|gr|g)(?![a-wyz])/i);
      UOMMD.card(t.dataset.code, { desc: t.dataset.desc, size: dm ? dm[0].replace(/\s+/g, '') : '', done: () => { J.calc(); J.msg = '✔ ' + t.dataset.code + ' saved in Items UOM Master Data — the quantities are recalculated'; draw(); } }); });
    v.addEventListener('click', e => { const b = e.target.closest && e.target.closest('.jc-per[data-cper="j"] [data-cp]'); if (!b) return; J.f.per = b.dataset.cp; J.sel = null; draw(); });
    v.addEventListener('change', e => { const k = e.target.dataset.jf; if (!k || k === 'q') return; J.f[k] = e.target.value; J.sel = null; if (k !== 'per' && k !== 'met') calc(); draw(); });
    v.addEventListener('input', e => { if (e.target.dataset.jf === 'q') { J.f.q = e.target.value.trim(); clearTimeout(J.tm); J.tm = setTimeout(draw, 250); } });
  }
  J.vchart = vchart; J.hchart = hchart; J.css = css; J.CC = CC; J.kfmt = kfmt; J.fmt = fmt; J.load = loadStored; J.pl = (iso, per) => { const o = J.f.per; J.f.per = per; const r = pl(pk(iso)); J.f.per = o; return r; }; J.pk = (iso, per) => { const o = J.f.per; J.f.per = per; const r = pk(iso); J.f.per = o; return r; };
  J.parse = parse; J.csv = csv; J.sizeOf = sizeOf; J.open = open; J.calc = calc; J.draw = draw; J.loadWhs = loadWhs;
  const nav = Q('.nav-item[data-view="jdecalc"]'); if (nav) nav.addEventListener('click', () => { init(); draw(); loadStored(); });
  try { VIEW_META.jdecalc = { title: 'JDE Inbound & Outbound Calculation Model', sub: 'Inventory Journal quantities per warehouse and Transaction Explanation, converted to Kg / Ltr' }; } catch (e) { }
})();
