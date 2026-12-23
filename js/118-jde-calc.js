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
  const J = window.JDECALC = { file: '', meta: null, lines: [], whs: null, whsErr: '', f: { wh: '', q: '', ex: '', from: '', to: '', per: 'week', met: 'netKg' }, sel: null, tab: 'ov', busy: false, msg: '' };
  const num = v => { if (typeof v === 'number') return v; const t = String(v == null ? '' : v).replace(/[, ]/g, '').replace(/^\((.*)\)$/, '-$1'); const n = parseFloat(t); return isFinite(n) ? n : 0; };
  const fmt = (n, d) => (n == null || !isFinite(n)) ? '' : Number(n).toLocaleString('en-US', { minimumFractionDigits: 0, maximumFractionDigits: d == null ? 2 : d });
  const DRE = /^\d{1,2}\/\d{1,2}\/\d{4}$/;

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

  const toIso = d => { const m = String(d || '').match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/); return m ? m[3] + '-' + m[2].padStart(2, '0') + '-' + m[1].padStart(2, '0') : ''; };
  /* ---------- parse the journal ---------- */
  function parse(rows) {
    const col = { it: 0, ds: 3, doc: 6, dt: 7, ex: 8, q: 10, um: 12, pq: 16, pu: 18 };
    const meta = { from: '', to: '', bps: new Set(), report: '' }; let bp = '', cur = '', desc = '', n = 0; const L = [];
    const nx = (r, i) => { for (let k = i + 1; k < r.length; k++) if (String(r[k]).trim() !== '') return String(r[k]).trim(); return ''; };
    for (let ri = 0; ri < rows.length; ri++) {
      const r = rows[ri].map(x => x == null ? '' : x), t = r.map(x => String(x).trim());
      if (!t.some(Boolean)) continue;
      if (/^R\d{4,}/.test(t[0]) && !meta.report) meta.report = t[0];
      const fi = t.findIndex(x => /^from$/i.test(x)), ti = t.findIndex(x => /^to$/i.test(x)); if (fi >= 0 && !meta.from) { meta.from = nx(r, fi); meta.to = ti >= 0 ? nx(r, ti) : ''; }
      const bi = t.findIndex(x => /^branch\s*\/?\s*plant$/i.test(x)); if (bi >= 0) { bp = nx(r, bi).replace(/^0+(?=\d)/, '') || bp; if (bp) meta.bps.add(bp); continue; }
      if (t.some(x => /^transaction explanation/i.test(x))) { const f = re => t.findIndex(x => re.test(x)); const c = { it: f(/^item number$/i), ds: f(/^description$/i), doc: f(/^document number/i), dt: f(/^trans\.? date/i), ex: f(/^transaction explanation/i), q: f(/^transaction quantity/i), um: f(/^trans\.? um/i), pq: f(/^primary quantity/i), pu: f(/^uom$/i) }; Object.keys(c).forEach(k => { if (c[k] >= 0) col[k] = c[k]; }); continue; }
      const d = t[col.dt];
      if (DRE.test(d)) {
        if (t[col.it] && !/^item number/i.test(t[col.it])) { cur = t[col.it]; desc = t[col.ds] || desc; }
        n++; const q = num(r[col.q]), pq = r[col.pq] === '' ? q : num(r[col.pq]);
        L.push({ bp, item: cur, desc, doc: t[col.doc], date: d, iso: toIso(d), ex: t[col.ex], q, um: t[col.um].toUpperCase(), pq, pu: (t[col.pu] || t[col.um]).toUpperCase() });
      } else if (t[col.it] && !/^(item number|document type|from|page)/i.test(t[col.it]) && t[col.ds]) { cur = t[col.it]; desc = t[col.ds]; }
    }
    /* "SALES ISSU" is a truncated "SALES ISSUE": join a short name to the longest name that starts with it */
    const nm = new Map(); L.forEach(l => { const k = l.ex.replace(/\s+/g, ' ').trim().toUpperCase(); l.exk = k; nm.set(k, (nm.get(k) || 0) + 1); });
    const keys = [...nm.keys()]; const to = {}; keys.forEach(k => { const longer = keys.filter(o => o !== k && o.startsWith(k) && k.length >= 6).sort((a, b) => nm.get(b) - nm.get(a))[0]; to[k] = longer || k; });
    L.forEach(l => { l.exk = to[l.exk] || l.exk; if (!l.exk) l.exk = '(no explanation)'; });
    return { meta, lines: L };
  }

  /* ---------- warehouses (WHs_tbl · JDE_Code) ---------- */
  async function loadWhs(force) {
    if (J.whs && !force) return; J.whsErr = '';
    try {
      const tok = getGlobalAccessToken(), site = getGlobalSiteUrl(); if (!tok || !site) { J.whs = []; J.whsErr = 'Not connected to SharePoint — warehouse names cannot be read.'; return; }
      const ids = await resolveIds(site, 'WHs_tbl', tok), its = await fetchAllItems(ids.siteId, ids.listId, tok);
      J.whs = its.map(it => { const f = it.fields || {}, k = (...res) => { for (const re of res) { const n = Object.keys(f).find(x => re.test(x)); if (n && f[n] != null && String(f[n]).trim() !== '') return String(f[n]).trim(); } return ''; };
        return { id: k(/^whs_?id$/i), name: k(/^whs_?desc/i, /^title$/i), codes: k(/^jde_?code$/i).split(/[,;\s]+/).map(x => x.replace(/^0+(?=\d)/, '')).filter(Boolean) }; });
    } catch (e) { J.whs = J.whs || []; J.whsErr = 'WHs_tbl could not be read: ' + (e.message || e); }
  }
  function whOf(bp) { const w = (J.whs || []).find(x => x.codes.includes(bp)); return w ? { key: w.id || bp, name: w.name || w.id, id: w.id, ok: true } : { key: 'BP:' + (bp || '?'), name: 'Branch/Plant ' + (bp || '?') + ' — not in WHs_tbl JDE_Code', id: '', ok: false }; }

  /* ---------- calculation ---------- */
  function calc() {
    const items = new Map(); J.items = items; const rows = new Map(); J.sum = rows;
    J.lines.forEach(l => {
      const m = masterRow(l.item); let sz = m ? sizeOf(m.size) : null, basis = sz ? 'master' : '';
      if (!sz) { const d = sizeOf(l.desc); if (d) { sz = d; basis = 'description'; } }
      const pp = pcsPer(l.pu, m), pcs = pp == null ? null : l.pq * pp;
      const w = whOf(l.bp), key = w.key + '|' + l.exk, ik = key + '|' + l.item;
      let kg = null, lt = null; if (sz && pcs != null) { if (sz.kg != null) kg = pcs * sz.kg; else lt = pcs * sz.l; }
      l.kg = kg; l.lt = lt; l.pcs = pcs; l.basis = basis; l.wh = w;
      l.inF = (!J.f.from || l.iso >= J.f.from) && (!J.f.to || l.iso <= J.f.to) && (!J.f.wh || w.key === J.f.wh) && (!J.f.ex || l.exk === J.f.ex); if (!l.inF) return;
      const add = (mp, k, init) => { let o = mp.get(k); if (!o) { o = Object.assign({ n: 0, inKg: 0, outKg: 0, inL: 0, outL: 0, inP: 0, outP: 0, bad: 0, wh: w, ex: l.exk }, init); mp.set(k, o); } return o; };
      [add(rows, key), add(items, ik, { item: l.item, desc: l.desc, basis, size: sz ? (sz.kg != null ? fmt(sz.kg, 4) + ' kg' : fmt(sz.l, 4) + ' L') : '', um: l.pu })].forEach(o => {
        o.n++; if (pcs != null) (pcs >= 0 ? o.inP += pcs : o.outP += -pcs);
        if (kg != null) (kg >= 0 ? o.inKg += kg : o.outKg += -kg); if (lt != null) (lt >= 0 ? o.inL += lt : o.outL += -lt);
        if (kg == null && lt == null) o.bad++;
      });
    });
    J.fl = J.lines.filter(l => l.inF);
  }

  /* ---------- screen ---------- */
  function css() { return `<style>#view-jdecalc .jc{font-size:13px;color:#1b2533;max-width:1500px;margin:0 auto;padding:4px 2px 24px}
#view-jdecalc .jc-h1{font-size:22px;font-weight:800;color:#14274e}#view-jdecalc .jc-sub{color:#64748b;font-size:12.5px}
#view-jdecalc .jc-bar{display:flex;gap:10px;flex-wrap:wrap;align-items:center;margin:12px 0}
#view-jdecalc .jc-btn{height:36px;border:1px solid #c5cfe0;border-radius:8px;padding:0 14px;background:#fff;font:inherit;font-weight:600;cursor:pointer;color:#1f3b73}#view-jdecalc .jc-btn.p{background:#1f5fd6;color:#fff;border-color:#1f5fd6}
#view-jdecalc .jc-in{height:36px;border:1px solid #c5cfe0;border-radius:8px;padding:0 10px;background:#fff;font:inherit;width:auto;margin:0}
#view-jdecalc .jc-k{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:10px;margin-bottom:12px}#view-jdecalc .jc-k div{background:#fff;border:1px solid #dfe6f2;border-radius:12px;padding:9px 12px}#view-jdecalc .jc-k b{display:block;font-size:19px;color:#14274e}#view-jdecalc .jc-k span{font-size:11.5px;color:#64748b}
#view-jdecalc .jc-tw{overflow:auto;border:1px solid #dfe6f2;border-radius:12px;background:#fff;max-height:62vh;margin-bottom:12px}#view-jdecalc table{border-collapse:collapse;width:100%}
#view-jdecalc th{background:#eef3fb;color:#1f3b73;text-align:left;padding:8px 10px;position:sticky;top:0;white-space:nowrap;font-size:12px}#view-jdecalc td{padding:7px 10px;border-top:1px solid #edf1f8;white-space:nowrap}
#view-jdecalc td.n,#view-jdecalc th.n{text-align:right;font-variant-numeric:tabular-nums}#view-jdecalc tr.cl{cursor:pointer}#view-jdecalc tr.cl:hover td{background:#f4f8ff}#view-jdecalc tr.sel td{background:#e3eeff}#view-jdecalc tr.tt td{background:#eef3fb;font-weight:800;border-top:2px solid #9db4dd}
#view-jdecalc .jc-lb{display:flex;flex-direction:column;gap:2px;font-size:11px;font-weight:600;color:#64748b}#view-jdecalc .jc-lb .jc-in{min-width:130px}#view-jdecalc td.neg{color:#b42318}#view-jdecalc .jc-w{background:#fff7e0;border:1px solid #f0d58a;border-radius:10px;padding:8px 12px;margin-bottom:10px;color:#7a5600}#view-jdecalc .neg{color:#b42318}#view-jdecalc .jc-tabs{display:inline-flex;gap:8px;flex-wrap:wrap}#view-jdecalc .jc-tabs button{border:1px solid #c5cfe0;background:#fff;border-radius:999px;padding:6px 14px;font:inherit;font-size:12.5px;font-weight:600;cursor:pointer;color:#1f3b73}#view-jdecalc .jc-tabs button.on{background:#1f5fd6;color:#fff;border-color:#1f5fd6}#view-jdecalc td.jc-code{font-weight:700;color:#1f5fd6;cursor:pointer}#view-jdecalc td.jc-code:hover{text-decoration:underline}#view-jdecalc .tbl-expand-bar,#view-jdecalc .hc-bar{display:none!important}#view-jdecalc .jc.card{padding-bottom:16px}</style>`; }

  function whList() { const m = new Map(); J.lines.forEach(l => l.wh && m.set(l.wh.key, l.wh.name)); return [...m]; }
  function exList() { return [...new Set(J.lines.map(l => l.exk))].sort(); }
  function sumRows() { const q = J.f.q.toLowerCase(); return [...J.sum.values()].filter(o => (!J.f.wh || o.wh.key === J.f.wh) && (!q || (o.ex + ' ' + o.wh.name).toLowerCase().includes(q))).sort((a, b) => a.wh.name.localeCompare(b.wh.name) || b.n - a.n); }
  const c = (v, neg) => `<td class="n${neg && v ? ' neg' : ''}">${v ? fmt(v) : ''}</td>`;
  function tot(list) { const t = { n: 0, inKg: 0, outKg: 0, inL: 0, outL: 0, inP: 0, outP: 0, bad: 0 }; list.forEach(o => Object.keys(t).forEach(k => t[k] += o[k] || 0)); return t; }
  function rowHtml(o, cls, label) { return `<tr${cls ? ` class="${cls}"` : ''}>${label}<td class="n">${fmt(o.n, 0)}</td>${c(o.inKg)}${c(o.outKg, 1)}<td class="n">${fmt(o.inKg - o.outKg)}</td>${c(o.inL)}${c(o.outL, 1)}<td class="n">${fmt(o.inL - o.outL)}</td><td class="n">${fmt(o.inP - o.outP, 0)}</td><td class="n${o.bad ? ' neg' : ''}">${o.bad ? fmt(o.bad, 0) : ''}</td></tr>`; }
  const HEAD = '<th class="n">Lines</th><th class="n">In · Kg</th><th class="n">Out · Kg</th><th class="n">Net · Kg</th><th class="n">In · Ltr</th><th class="n">Out · Ltr</th><th class="n">Net · Ltr</th><th class="n">Net pieces</th><th class="n">Not converted</th>';

  const fd = i => i ? i.slice(8) + '/' + i.slice(5, 7) + '/' + i.slice(0, 4) : '';
  const MET = [['netKg', 'Net · Kg'], ['inKg', 'In · Kg'], ['outKg', 'Out · Kg'], ['netL', 'Net · Ltr'], ['inL', 'In · Ltr'], ['outL', 'Out · Ltr'], ['pcs', 'Net · pieces'], ['n', 'Lines']];
  const mv = (l, m) => { const k = l.kg || 0, t = l.lt || 0; return m === 'netKg' ? k : m === 'inKg' ? (k > 0 ? k : 0) : m === 'outKg' ? (k < 0 ? -k : 0) : m === 'netL' ? t : m === 'inL' ? (t > 0 ? t : 0) : m === 'outL' ? (t < 0 ? -t : 0) : m === 'pcs' ? (l.pcs || 0) : 1; };
  const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  function pk(iso) { if (!iso) return '0000'; if (J.f.per === 'month') return iso.slice(0, 7); if (J.f.per === 'week') { const d = new Date(iso + 'T00:00:00Z'), w = (d.getUTCDay() + 6) % 7; d.setUTCDate(d.getUTCDate() - w); return d.toISOString().slice(0, 10); } return iso; }
  function pl(k) { if (k === '0000') return '(no date)'; if (k.length === 7) return MON[+k.slice(5) - 1] + ' ' + k.slice(0, 4); const d = k.slice(8) + '/' + k.slice(5, 7); if (J.f.per === 'week') { const e = new Date(k + 'T00:00:00Z'); e.setUTCDate(e.getUTCDate() + 6); return 'Wk ' + d + ' – ' + String(e.getUTCDate()).padStart(2, '0') + '/' + String(e.getUTCMonth() + 1).padStart(2, '0'); } return d + '/' + k.slice(0, 4); }
  function aggBy(kf) { const M = new Map(); J.fl.forEach(l => { const k = kf(l); let o = M.get(k); if (!o) { o = { n: 0, inKg: 0, outKg: 0, inL: 0, outL: 0, inP: 0, outP: 0, bad: 0 }; M.set(k, o); } o.n++; if (l.pcs != null) (l.pcs >= 0 ? o.inP += l.pcs : o.outP -= l.pcs); if (l.kg != null) (l.kg >= 0 ? o.inKg += l.kg : o.outKg -= l.kg); if (l.lt != null) (l.lt >= 0 ? o.inL += l.lt : o.outL -= l.lt); if (l.kg == null && l.lt == null) o.bad++; }); return M; }
  /* pivot: rows × columns of the metric chosen; shaded by size */
  function pivot(rf, cf, met) { const R = new Map(), C = new Map(), V = new Map(); J.fl.forEach(l => { const r = rf(l), c = cf(l), v = mv(l, met); R.set(r, 1); C.set(c, 1); const k = r + '\u0001' + c; V.set(k, (V.get(k) || 0) + v); }); return { R: [...R.keys()].sort(), C: [...C.keys()].sort(), V }; }
  function pivotHtml(rf, rname, cf, rowsAreP, colsAreP) {
    const P = pivot(rf, cf, J.f.met), d = J.f.met === 'n' || J.f.met === 'pcs' ? 0 : 1; let mx = 0; P.V.forEach(v => { if (Math.abs(v) > mx) mx = Math.abs(v); });
    const rt = {}, ct = {}; P.V.forEach((v, k) => { const [r, c] = k.split('\u0001'); rt[r] = (rt[r] || 0) + v; ct[c] = (ct[c] || 0) + v; });
    const cell = v => { if (!v) return '<td class="n"></td>'; const a = mx ? Math.min(.55, Math.abs(v) / mx * .6 + .06) : 0; return `<td class="n${v < 0 && J.f.met !== 'n' ? ' neg' : ''}" style="background:${v < 0 ? 'rgba(220,38,38,' : 'rgba(31,95,214,'}${a.toFixed(2)})">${fmt(v, d)}</td>`; };
    const lab = k => esc(k.split('\t')[1]), G = Object.values(rt).reduce((a, b) => a + b, 0);
    if (!P.R.length) return '<div class="jc-sub" style="padding:14px">No lines in this selection.</div>';
    return `<div class="jc-sub" style="margin:4px 0">${esc((MET.find(x => x[0] === J.f.met) || [])[1])} · ${rname} × ${rowsAreP ? 'Warehouse' : 'Period'} — change “Show” to see In / Out / Net, Kg / Ltr, pieces or lines</div><div class="jc-tw"><table><thead><tr><th>${rname}</th>${P.C.map(c => `<th class="n">${lab(c)}</th>`).join('')}<th class="n">Total</th></tr></thead><tbody>${P.R.map(r => `<tr><td>${lab(r)}</td>${P.C.map(c => cell(P.V.get(r + '\u0001' + c) || 0)).join('')}<td class="n"><b>${fmt(rt[r] || 0, d)}</b></td></tr>`).join('')}<tr class="tt"><td>Total</td>${P.C.map(c => `<td class="n">${fmt(ct[c] || 0, d)}</td>`).join('')}<td class="n">${fmt(G, d)}</td></tr></tbody></table></div>`;
  }
  function view() {
    const m = J.meta;
    let h = `<div class="card jc"><div class="card-header"><div class="card-title">⚖ JDE Inbound &amp; Outbound Calculation Model <span class="text-sm" style="font-weight:400;">— Inventory Journal (R41550) · quantity in / out per warehouse and Transaction Explanation · converted to Kg / Ltr with Items UOM Master Data</span></div>
<div class="btn-row"><button class="primary small" type="button" data-jc="open">📂 Open JDE Inventory Journal</button>${J.lines.length ? `<button class="secondary small" type="button" data-jc="xl">⬇ Excel</button>` : ''}<button class="secondary small" type="button" data-jc="whs" title="Re-read the warehouses (JDE_Code) from WHs_tbl">🔄 Reload</button></div></div><div class="status-msg" style="font-size:12px;margin-bottom:6px">${esc(J.msg)}</div>`;
    if (J.whsErr) h += `<div class="jc-w">${esc(J.whsErr)}</div>`;
    if (!J.lines.length) return h + `<div class="jc-sub" style="padding:18px">Open the JDE <b>Inventory Journal</b> report (CSV / Excel). The warehouse is found from its <b>Branch/Plant</b> in the <b>JDE_Code</b> column of WHs_tbl.</div></div>`;
    const rows = sumRows(), T = tot(rows), bps = [...m.bps].map(b => { const w = whOf(b); return b + ' → ' + (w.ok ? w.name : 'not found'); }).join(' · ');
    const noM = new Set(J.lines.filter(l => !l.basis).map(l => l.item)).size, byD = new Set(J.lines.filter(l => l.basis === 'description').map(l => l.item)).size;
    h += `<div class="jc-k"><div><b>${esc(fd(J.f.from) || m.from)} – ${esc(fd(J.f.to) || m.to)}</b><span>Period shown · file ${esc(m.from)} – ${esc(m.to)}</span></div><div><b>${fmt(J.fl.length, 0)}</b><span>Journal lines (of ${fmt(J.lines.length, 0)})</span></div><div><b>${esc(bps || '—')}</b><span>Branch/Plant → warehouse</span></div><div><b>${fmt(T.inKg - T.outKg)} kg · ${fmt(T.inL - T.outL)} L</b><span>Net of the lines shown</span></div></div>`;
    if (noM) h += `<div class="jc-w">⚠ ${noM} item(s) have no size in Items UOM Master Data nor in the JDE description — their lines are not converted (column “Not converted”) — double-click an item code to add it to Items UOM Master Data. ${byD ? byD + ' item(s) use the size written in the JDE description (tab “Items”, basis “description”).' : ''}</div>`;
    else if (byD) h += `<div class="jc-w">ℹ ${byD} item(s) are not in Items UOM Master Data — the size written in their JDE description is used (tab “Items”, basis “description”).</div>`;
    const TB = [['ov', '🏁 Overview'], ['whp', '🏭 Warehouse × Period'], ['pwh', '📅 Period × Warehouse'], ['exp', '🧮 Explanation × Period'], ['sum', '🧾 By Transaction Explanation'], ['items', '📦 Items'], ['bad', '⚠ Not converted']];
    h += `<div class="jc-bar"><div class="jc-tabs">${TB.map(t => `<button type="button" data-jc="tab" data-v="${t[0]}" class="${J.tab === t[0] ? 'on' : ''}">${t[1]}</button>`).join('')}</div></div>
<div class="jc-bar"><label class="jc-lb">From<input type="date" class="jc-in" data-jf="from" value="${esc(J.f.from)}"></label><label class="jc-lb">To<input type="date" class="jc-in" data-jf="to" value="${esc(J.f.to)}"></label>
<label class="jc-lb">Warehouse<select class="jc-in" data-jf="wh"><option value="">All warehouses</option>${whList().map(([k, n]) => `<option value="${esc(k)}"${J.f.wh === k ? ' selected' : ''}>${esc(n)}</option>`).join('')}</select></label>
<label class="jc-lb">Transaction Explanation<select class="jc-in" data-jf="ex"><option value="">All</option>${exList().map(x => `<option value="${esc(x)}"${J.f.ex === x ? ' selected' : ''}>${esc(x)}</option>`).join('')}</select></label>
<label class="jc-lb">Period by<select class="jc-in" data-jf="per">${[['day', 'Day'], ['week', 'Week'], ['month', 'Month']].map(x => `<option value="${x[0]}"${J.f.per === x[0] ? ' selected' : ''}>${x[1]}</option>`).join('')}</select></label>
${/^(whp|pwh|exp)$/.test(J.tab) ? `<label class="jc-lb">Show<select class="jc-in" data-jf="met">${MET.map(x => `<option value="${x[0]}"${J.f.met === x[0] ? ' selected' : ''}>${x[1]}</option>`).join('')}</select></label>` : ''}
<button type="button" class="jc-btn" data-jc="rng" title="Whole period of the file">↺ Whole file period</button><span class="jc-sub">${fmt(J.fl.length, 0)} of ${fmt(J.lines.length, 0)} lines</span></div>`;
    if (J.tab === 'ov') {
      const byW = aggBy(l => l.wh.key + '\t' + l.wh.name), byP = aggBy(l => pk(l.iso) + '\t' + pl(pk(l.iso))), byE = aggBy(l => l.exk + '\t' + l.exk);
      const blk = (ttl, M, sortP) => `<h4 style="margin:12px 0 6px">${ttl}</h4><div class="jc-tw"><table><thead><tr><th>${ttl.replace(/^.. /, '').replace(/^Per /, '')}</th>${HEAD}</tr></thead><tbody>${[...M].sort((a, b) => sortP ? a[0].localeCompare(b[0]) : (b[1].n - a[1].n)).map(([k, o]) => rowHtml(o, '', `<td>${esc(k.split('\t')[1])}</td>`)).join('')}${rowHtml(tot([...M.values()]), 'tt', '<td>Total</td>')}</tbody></table></div>`;
      h += blk('🏭 Per warehouse', byW) + blk('📅 Per period (' + J.f.per + ')', byP, 1) + blk('🧮 Per Transaction Explanation', byE);
    } else if (/^(whp|pwh|exp)$/.test(J.tab)) {
      const dims = { whp: [l => l.wh.key + '\t' + l.wh.name, 'Warehouse', l => pk(l.iso) + '\t' + pl(pk(l.iso)), 1], pwh: [l => pk(l.iso) + '\t' + pl(pk(l.iso)), 'Period', l => l.wh.key + '\t' + l.wh.name, 0], exp: [l => l.exk + '\t' + l.exk, 'Transaction Explanation', l => pk(l.iso) + '\t' + pl(pk(l.iso)), 1] }[J.tab];
      h += pivotHtml(dims[0], dims[1], dims[2], J.tab === 'pwh', J.tab === 'whp' || J.tab === 'exp');
    } else if (J.tab === 'sum') {
      h += `<div class="jc-tw"><table><thead><tr><th>Warehouse</th><th>Transaction Explanation</th>${HEAD}</tr></thead><tbody>${rows.map(o => rowHtml(o, J.sel === o.wh.key + '|' + o.ex ? 'cl sel' : 'cl', `<td>${esc(o.wh.name)}</td><td>${esc(o.ex)}</td>`).replace('<tr class="', `<tr data-jx="${esc(o.wh.key + '|' + o.ex)}" class="`)).join('')}${rowHtml(T, 'tt', '<td colspan="2">Total</td>')}</tbody></table></div><div class="jc-sub">In = positive quantity (receipts, returns), Out = negative quantity (issues, transfers out). Click a row to list its items.</div>`;
      if (J.sel) { const li = [...J.items.values()].filter(o => o.wh.key + '|' + o.ex === J.sel).sort((a, b) => (b.inKg + b.outKg + b.inL + b.outL) - (a.inKg + a.outKg + a.inL + a.outL)); h += `<h4 style="margin:14px 0 6px">${esc(J.sel.split('|').slice(1).join('|'))} — items</h4>` + itemsTable(li); }
    } else if (J.tab === 'items') {
      h += itemsTable([...J.items.values()].sort((a, b) => a.wh.name.localeCompare(b.wh.name) || a.ex.localeCompare(b.ex) || a.item.localeCompare(b.item)), 1500);
    } else {
      const m2 = new Map(); J.fl.filter(l => l.kg == null && l.lt == null).forEach(l => { const o = m2.get(l.item) || { item: l.item, desc: l.desc, n: 0, q: 0, why: !l.basis ? 'no size in master / description' : l.pcs == null ? 'unit ' + l.pu + ' not convertible to pieces' : '' }; o.n++; o.q += l.pq; m2.set(l.item, o); });
      h += `<div class="jc-tw"><table><thead><tr><th>Item</th><th>Description</th><th class="n">Lines</th><th class="n">Primary qty</th><th>Reason</th></tr></thead><tbody>${[...m2.values()].map(o => `<tr>${codeTd(o.item, o.desc)}<td>${esc(o.desc)}</td><td class="n">${o.n}</td><td class="n">${fmt(o.q)}</td><td>${esc(o.why)}</td></tr>`).join('') || '<tr><td colspan="5" style="padding:14px">Every line was converted ✔</td></tr>'}</tbody></table></div>`;
    }
    return h + '</div>';
  }
  const codeTd = (c, d) => `<td class="jc-code" data-code="${esc(c)}" data-desc="${esc(d)}" title="Double-click to add / update this item in Items UOM Master Data">${esc(c)}</td>`;
  function itemsTable(list, lim) {
    const L = list.slice(0, lim || 400);
    return `<div class="jc-tw"><table><thead><tr><th>Warehouse</th><th>Transaction Explanation</th><th>Item</th><th>Description</th><th>Size / pc</th><th>Basis</th>${HEAD}</tr></thead><tbody>${L.map(o => rowHtml(o, '', `<td>${esc(o.wh.name)}</td><td>${esc(o.ex)}</td>${codeTd(o.item, o.desc)}<td>${esc(o.desc)}</td><td>${esc(o.size)}</td><td${o.basis === 'description' ? ' style="color:#b45309"' : ''}>${esc(o.basis || '—')}</td>`)).join('')}</tbody></table></div>${list.length > L.length ? `<div class="jc-sub">First ${L.length} of ${list.length} — narrow with the search, or use Excel.</div>` : ''}`;
  }
  function draw() { const v = Q('#view-jdecalc'); if (!v) return; const keep = document.activeElement && document.activeElement.dataset && document.activeElement.dataset.jf === 'q'; v.innerHTML = css() + view(); if (keep) { const i = v.querySelector('[data-jf=q]'); if (i) { i.focus(); i.setSelectionRange(i.value.length, i.value.length); } } }

  /* ---------- file ---------- */
  function pick() { return new Promise(res => { const f = document.createElement('input'); f.type = 'file'; f.accept = '.csv,.xlsx,.xls,.xlsm'; f.style.display = 'none'; document.body.appendChild(f); f.addEventListener('change', () => { const x = f.files[0]; f.remove(); res(x || null); }); f.addEventListener('cancel', () => { f.remove(); res(null); }); f.click(); }); }
  async function readFile(file) {
    let rows; if (/\.csv$/i.test(file.name)) rows = csv((await file.text()).replace(/^\uFEFF/, ''));
    else { const wb = XLSX.read(await file.arrayBuffer(), { type: 'array', cellDates: false }); rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, raw: false, defval: '' }); }
    return rows;
  }
  async function open(file) {
    file = file || await pick(); if (!file) return; J.msg = '⏳ Reading ' + file.name + '…'; draw();
    try {
      const P = parse(await readFile(file)); if (!P.lines.length) { J.msg = 'No journal lines found in ' + file.name + ' (expected the R41550 Inventory Journal).'; draw(); return; }
      try { if (window.UOMMD && UOMMD.load) await UOMMD.load(true); } catch (e) { }
      await loadWhs(); J.file = file.name; J.meta = P.meta; J.lines = P.lines; J.sel = null; J.tab = 'ov'; J.f = { wh: '', q: '', ex: '', from: toIso(P.meta.from), to: toIso(P.meta.to), per: 'week', met: 'netKg' }; calc(); J.msg = '✔ ' + fmt(P.lines.length, 0) + ' lines read';
    } catch (e) { J.msg = 'The file could not be read: ' + (e.message || e); }
    draw();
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
    ag('Warehouse', l => l.wh.key + '\t' + l.wh.name, 'Per warehouse'); ag('Period (' + J.f.per + ')', l => pk(l.iso) + '\t' + pl(pk(l.iso)), 'Per period'); ag('Warehouse · Period', l => l.wh.name + ' · ' + pl(pk(l.iso)) + '\t' + l.wh.name + ' · ' + pl(pk(l.iso)), 'Warehouse per period');
    [['netKg', 'Net Kg'], ['inKg', 'In Kg'], ['outKg', 'Out Kg'], ['netL', 'Net Ltr'], ['inL', 'In Ltr'], ['outL', 'Out Ltr']].forEach(([m, nm]) => { const P = pivot(l => l.wh.key + '\t' + l.wh.name, l => pk(l.iso) + '\t' + pl(pk(l.iso)), m); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Warehouse \\ Period'].concat(P.C.map(c => c.split('\t')[1]), ['Total'])].concat(P.R.map(r => { const v = P.C.map(c => +(P.V.get(r + '\u0001' + c) || 0).toFixed(2)); return [r.split('\t')[1]].concat(v, [+v.reduce((a, b) => a + b, 0).toFixed(2)]); }))), 'WH x Period ' + nm); });
    XLSX.writeFile(wb, 'JDE_inbound_outbound_' + (J.meta.from || '').replace(/\//g, '-') + '_' + (J.meta.to || '').replace(/\//g, '-') + '.xlsx');
  }

  function init() {
    const v = Q('#view-jdecalc'); if (!v || v._i) return; v._i = 1;
    v.addEventListener('click', e => { const t = e.target.closest('[data-jc]'), r = e.target.closest('tr[data-jx]');
      if (t) { const a = t.dataset.jc; if (a === 'open') open(); else if (a === 'xl') xl(); else if (a === 'rng') { J.f.from = toIso(J.meta.from); J.f.to = toIso(J.meta.to); calc(); draw(); } else if (a === 'tab') { J.tab = t.dataset.v; draw(); } else if (a === 'whs') { J.whs = null; loadWhs(true).then(() => { if (J.lines.length) calc(); draw(); }); } }
      else if (r) { J.sel = J.sel === r.dataset.jx ? null : r.dataset.jx; draw(); } });
    v.addEventListener('dblclick', e => { const t = e.target.closest('td.jc-code'); if (!t) return; if (!window.UOMMD || !UOMMD.card) return sectionToast('Items UOM Master Data is not loaded.', 'warn');
      const dm = (t.dataset.desc || '').match(/\d+(?:[.,]\d+)?\s*(?:ml|cl|ltrs?|lt|l|gal|gl|kg|gms?|gr|g)(?![a-wyz])/i);
      UOMMD.card(t.dataset.code, { desc: t.dataset.desc, size: dm ? dm[0].replace(/\s+/g, '') : '', done: () => { J.calc(); J.msg = '✔ ' + t.dataset.code + ' saved in Items UOM Master Data — the quantities are recalculated'; draw(); } }); });
    v.addEventListener('change', e => { const k = e.target.dataset.jf; if (!k || k === 'q') return; J.f[k] = e.target.value; J.sel = null; if (k !== 'per' && k !== 'met') calc(); draw(); });
    v.addEventListener('input', e => { if (e.target.dataset.jf === 'q') { J.f.q = e.target.value.trim(); clearTimeout(J.tm); J.tm = setTimeout(draw, 250); } });
  }
  J.parse = parse; J.csv = csv; J.sizeOf = sizeOf; J.open = open; J.calc = calc; J.draw = draw; J.loadWhs = loadWhs;
  const nav = Q('.nav-item[data-view="jdecalc"]'); if (nav) nav.addEventListener('click', () => { init(); draw(); loadWhs(); });
  try { VIEW_META.jdecalc = { title: 'JDE Inbound & Outbound Calculation Model', sub: 'Inventory Journal quantities per warehouse and Transaction Explanation, converted to Kg / Ltr' }; } catch (e) { }
})();
