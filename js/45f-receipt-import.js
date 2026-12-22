/* ---------- 📥 Import receiving file (trailer / PO / JDE "Trailer Before Receiving" export) → the posting table of
   WHs Movements (FEFO) · Stock Movement Entry · RMPM Warehouse.  The user maps the columns once (remembered per page),
   checks a preview, then the lines go into the page's table to complete the missing information before ✅ Post to Inventory. ---------- */
(function () {
  const esc = escapeHtml, Q = s => document.querySelector(s);
  const num = v => { const n = Number(String(v == null ? '' : v).replace(/[,\s]/g, '')); return isFinite(n) ? n : 0; };
  const pad = n => String(n).padStart(2, '0');
  const day = v => { if (v == null || v === '') return ''; if (v instanceof Date && !isNaN(v)) { const x = new Date(v.getTime() + 12 * 3600e3); return x.getUTCFullYear() + '-' + pad(x.getUTCMonth() + 1) + '-' + pad(x.getUTCDate()); }
    if (typeof v === 'number' && v > 30000 && v < 80000) return day(new Date(Math.round((v - 25569) * 864e5))); const t = String(v).trim(); let m = t.match(/^(\d{4})-(\d\d)-(\d\d)/); if (m) return m[0];
    m = t.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2,4})$/); if (m) return (m[3].length === 2 ? '20' + m[3] : m[3]) + '-' + pad(+m[2]) + '-' + pad(+m[1]); return ''; };
  const str = v => v == null ? '' : v instanceof Date ? day(v) : String(v).trim();
  /* field · label · required · match patterns (first pattern that hits a free column wins) */
  const FLD = [
    ['sku', 'Item / SKU code', 1, [/^2nd item/, /^sku/, /item\s*code|^item$|material|product\s*code|^code$/, /item\s*(no|number)/]],
    ['dtls', 'Description', 0, [/^description$/, /^desc|item\s*name|description/]],
    ['qty', 'Quantity', 1, [/^quantity$/, /^qty|qty\s*(rcvd|received)|^units$|received/, /quantity|qty/]],
    ['uom', 'UoM', 0, [/^trans\s*uom$/, /^uom$|^um$|unit of measure|^unit$/, /uom/]],
    ['batch', 'Batch / lot', 0, [/^lot\s*\/\s*serial$/, /^lot\s*serial/, /^batch|^lot(\s*(no|number|code))?$/]],
    ['slot', 'Supplier lot', 0, [/supplier\s*lot|vendor\s*lot/]],
    ['prod', 'Production date', 0, [/prod|mfg|manuf|^dop/, /lot\s*effective/]],
    ['exp', 'Expiry date', 0, [/lot\s*expir|expir|best\s*before|^exp|^bb/]],
    ['loc', 'Rack / location', 0, [/^location$/, /rack|^bin|location\s*code|store/]],
    ['pal', 'Pallets', 0, [/pallet|^plt/]],
    ['ref', 'Order / PO no.', 0, [/^order\s*number$/, /po\s*(no|number)|order\s*(no|number)|^po$/]],
    ['sup', 'Supplier', 0, [/^supplier$/, /supplier(\s*(name|no|number))?$|vendor/]],
    ['trl', 'Trailer / container', 0, [/container|trailer|truck|vehicle/]],
    ['rem', 'Remarks', 0, [/remark|note|comment/]]];
  const MK = k => LS_BASE + '_rcvimp_' + k;
  const HDRRE = FLD.reduce((a, f) => a.concat(f[3]), []).concat([/^business unit/, /quantity on hand/, /lot serial/, /^um$/, /^sec\s*um/]);
  function headerOf(A) { const txt = v => v != null && !(v instanceof Date) && typeof v !== 'number' && String(v).trim() !== '';
    /* title lines above the table (JDE "Stock List Report": company, report no., page) are skipped: the header row is the first one where at least 3 cells look like column names */
    for (let i = 0; i < Math.min(25, A.length); i++) { const r = A[i] || []; const n = r.filter(v => txt(v) && HDRRE.some(re => re.test(String(v).trim().toLowerCase()))).length; if (n >= 3) { const cols = []; r.forEach((v, c) => { if (!txt(v)) return; const smp = A.slice(i + 1).map(x => (x || [])[c]).map(str).filter(Boolean).slice(0, 3); cols.push({ c, name: String(v).trim(), smp }); }); return { h: i, cols }; } }
    for (let i = 0; i < Math.min(25, A.length); i++) { const r = A[i] || []; if (r.filter(txt).length >= 2 && !r.some(v => v instanceof Date)) {
      const cols = []; r.forEach((v, c) => { if (!txt(v)) return; const smp = A.slice(i + 1).map(x => (x || [])[c]).map(str).filter(Boolean).slice(0, 3); cols.push({ c, name: String(v).trim(), smp }); }); return { h: i, cols }; } }
    return null; }
  function pick(file) { return new Promise(res => { const f = document.createElement('input'); f.type = 'file'; f.accept = '.xlsx,.xls,.xlsm,.csv,.pdf'; f.style.display = 'none'; document.body.appendChild(f);
    f.addEventListener('change', () => { const x = f.files && f.files[0]; f.remove(); res(x || null); }); f.click(); }); }

  /* ---------- 📄 PDF load / movement sheet (e.g. "Movement Details" printed by the van-sales system): the text of such PDFs is drawn
     as shapes, so the page is rendered, the table grid is found and every cell is read with OCR (pdf.js + tesseract.js, loaded once).
     The result goes through the same column mapping / preview as an Excel file — check the quantities there. ---------- */
  const PDFX = (function () {
    const CDN = { pdf: 'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.min.js', pdfw: 'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.worker.min.js', tess: 'https://cdn.jsdelivr.net/npm/tesseract.js@5/dist/tesseract.min.js' };
    const lib = (src, test) => new Promise((res, rej) => { if (test()) return res(); const sc = document.createElement('script'); sc.src = src; sc.onload = () => res(); sc.onerror = () => rej(new Error('could not load ' + src.split('/').slice(-1)[0] + ' — check the internet connection')); document.head.appendChild(sc); });
    const prog = (t) => { let b = document.getElementById('pdfxBox'); if (!b) { b = document.createElement('div'); b.id = 'pdfxBox'; b.style.cssText = 'position:fixed;left:50%;top:18px;transform:translateX(-50%);z-index:100090;background:#1e3a8a;color:#fff;padding:10px 20px;border-radius:12px;font:600 13px system-ui;box-shadow:0 8px 30px rgba(0,0,0,.35)'; document.body.appendChild(b); } if (t == null) b.remove(); else b.textContent = t; };
    const grp = a => { const g = []; a.forEach(v => { if (g.length && v - g[g.length - 1][g[g.length - 1].length - 1] <= 2) g[g.length - 1].push(v); else g.push([v]); }); return g.map(x => Math.round(x.reduce((p, c) => p + c, 0) / x.length)); };
    function crop(cv, x0, y0, x1, y1, pad) { const w = Math.max(1, x1 - x0), h = Math.max(1, y1 - y0), c = document.createElement('canvas'); c.width = w + pad * 2; c.height = h + pad * 2; const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height); g.drawImage(cv, x0, y0, w, h, pad, pad, w, h); return c; }
    async function toWb(file) {
      try {
        prog('📄 Loading the PDF reader…'); await lib(CDN.pdf, () => window.pdfjsLib); pdfjsLib.GlobalWorkerOptions.workerSrc = CDN.pdfw; await lib(CDN.tess, () => window.Tesseract);
        const pdf = await pdfjsLib.getDocument({ data: new Uint8Array(await file.arrayBuffer()) }).promise;
        prog('📄 Starting the text reader…'); const wD = await Tesseract.createWorker('eng'), wT = await Tesseract.createWorker('eng');
        await wD.setParameters({ tessedit_char_whitelist: '0123456789', tessedit_pageseg_mode: '7' });
        const ocr = async (w, cv, psm) => { if (psm) await w.setParameters({ tessedit_pageseg_mode: String(psm) }); const r = await w.recognize(cv); return String(r.data.text || '').replace(/\s+/g, ' ').trim(); };
        const rows = [], H = { ref: '', route: '', sman: '', date: '' };
        for (let p = 1; p <= pdf.numPages; p++) {
          prog(`📄 Page ${p}/${pdf.numPages}: drawing…`); const pg = await pdf.getPage(p), vp = pg.getViewport({ scale: 300 / 72 }), cv = document.createElement('canvas'); cv.width = Math.round(vp.width); cv.height = Math.round(vp.height); const cx = cv.getContext('2d'); cx.fillStyle = '#fff'; cx.fillRect(0, 0, cv.width, cv.height); await pg.render({ canvasContext: cx, viewport: vp }).promise;
          const W = cv.width, Hh = cv.height, d = cx.getImageData(0, 0, W, Hh).data, dark = (x, y) => d[(y * W + x) * 4] < 140;
          const hy = []; for (let y = 0; y < Hh; y++) { let n = 0; for (let x = 0; x < W; x += 2) if (dark(x, y)) n++; if (n * 2 > W * 0.6) hy.push(y); }
          const ys = grp(hy); if (ys.length < 3) continue; const top = ys[0], bot = ys[ys.length - 1], vx = []; for (let x = 0; x < W; x++) { let n = 0; for (let y = top; y < bot; y += 2) if (dark(x, y)) n++; if (n * 2 > (bot - top) * 0.7) vx.push(x); }
          const xs = grp(vx); if (xs.length < 9) continue;
          if (!H.ref) { const t = await ocr(wT, crop(cv, 0, Math.round(Hh * 0.08), W, top - 2, 10), 6), m = (re) => { const r = t.match(re); return r ? r[1].trim() : ''; }; H.ref = m(/Movement\s*Code\s*:?\s*([A-Za-z0-9]+)/i); H.route = m(/Route\s*:?\s*\[?([A-Za-z0-9-]+)\]?/i); H.sman = m(/Salesman\s*:?\s*\[?\d*\]?\s*([A-Za-z .'-]+?)(?:\s+Movement|\s*$)/i); H.date = m(/Movement\s*Date\s*:?\s*([0-9\/.-]+)/i); }
          for (let r = 1; r < ys.length - 1; r++) {
            prog(`📄 Page ${p}/${pdf.numPages}: reading row ${r}/${ys.length - 2}…`); const cell = (c, w, psm) => ocr(w, crop(cv, xs[c] + 5, ys[r] + 5, xs[c + 1] - 4, ys[r + 1] - 4, 20), psm);
            const item = await cell(0, wT, 6), m = item.match(/[\[\(\{|]\s*([A-Za-z0-9]{3,8})\s*[\]\)\}|]\s*(.*)$/) || item.match(/^\W*([A-Z]\d{3,5}[A-Z]?)\s*(.*)$/); if (!m) continue;
            const pu = (await cell(1, wT, 7)).toUpperCase().replace(/[^A-Z]/g, ''), su = (await cell(2, wT, 7)).toUpperCase().replace(/[^A-Z]/g, '').replace(/^0T$/, 'OT'), n = [];
            for (let c = 3; c < Math.min(9, xs.length - 1); c++) n.push(Number(await cell(c, wD, 7)) || 0);
            rows.push({ sku: m[1].toUpperCase(), dtls: m[2].trim(), pu, su, conv: n[0], ppr: n[1], spr: n[2], pq: n[3], sq: n[4], smp: n[5] });
          }
        }
        await wD.terminate(); await wT.terminate(); prog(null);
        if (!rows.length) throw new Error('no table rows were found in this PDF');
        const trk = [H.route && 'Route ' + H.route, H.sman].filter(Boolean).join(' · ');
        window.__pdfLoad = { ref: H.ref, route: H.route, sman: H.sman, date: H.date, file: file.name, by: new Map(rows.map(r => [r.sku, r])) };
        const A = [['SKU', 'Description', 'Quantity', 'UoM', 'Secondary qty', 'Secondary UoM', 'Conversion', 'Primary qty', 'Order Number', 'Truck / route']].concat(rows.map(r => [r.sku, r.dtls, r.pq + r.sq * r.conv, 'PC', r.sq, r.su, r.conv, r.pq, H.ref, trk]));
        const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(A), 'PDF'); return wb;
      } catch (e) { prog(null); throw e; }
    }
    return { toWb };
  })();
  /* cfg: { key, page, use:[field keys the page fills], note, apply(rows, H, mode) → message } */
  async function open(cfg) {
    if (typeof XLSX === 'undefined') return sectionToast('The Excel library is not loaded.', 'error');
    const file = await pick(); if (!file) return; let wb; try { wb = /\.pdf$/i.test(file.name) ? await PDFX.toWb(file) : XLSX.read(await file.arrayBuffer(), { type: 'array', cellDates: true }); } catch (e) { return sectionToast('The file could not be read: ' + e.message, 'error'); }
    const SH = wb.SheetNames.map(n => { const A = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: null }), k = headerOf(A); return k ? Object.assign({ name: n, A }, k) : null; }).filter(Boolean);
    if (!SH.length) return sectionToast('No header row found in this file.', 'warn');
    let si = Math.max(0, SH.findIndex(s => s.A.length - s.h > 1)); const F = FLD.filter(f => cfg.use.includes(f[0]));
    let saved = {}; try { saved = JSON.parse(localStorage.getItem(MK(cfg.key)) || '{}'); } catch (e) {}
    let map = {}; const auto = () => { const S = SH[si], names = S.cols.map(c => c.name), low = s => s.toLowerCase(), used = new Set(); map = {};
      F.forEach(([k]) => { if (saved[k] && names.includes(saved[k])) { map[k] = saved[k]; used.add(saved[k]); } });
      F.forEach(([k, , , P]) => { if (map[k] != null) return; map[k] = ''; for (const re of P) { const n = names.find(x => !used.has(x) && re.test(low(x))); if (n) { map[k] = n; used.add(n); break; } } }); };
    auto();
    let incGR = false; const isJde = () => { const n = SH[si].cols.map(c => c.name.toLowerCase()); return n.some(x => /^2nd item/.test(x)) && n.some(x => /^quantity on hand/.test(x)); };
    const rowsOf = () => { const S = SH[si], ci = k => { const c = S.cols.find(x => x.name === map[k]); return c ? c.c : -1; }, C = {}; F.forEach(([k]) => { C[k] = ci(k); }); const out = [], skip = { noItem: 0, noQty: 0, gr: 0, grAll: 0 }, jde = isJde();
      if (C.sku < 0 || C.qty < 0) return { out, skip };
      S.A.slice(S.h + 1).forEach(r => { r = r || []; if (!r.some(v => v != null && String(v).trim() !== '')) return; const g = k => C[k] >= 0 ? r[C[k]] : null, sku = str(g('sku'));
        if (/^total/i.test(sku) || /^total/i.test(str(g('dtls')))) return; if (!sku) { skip.noItem++; return; } const q = num(g('qty')); if (!(q > 0)) { skip.noQty++; return; }
        const o = { sku, qty: q }; F.forEach(([k]) => { if (k === 'sku' || k === 'qty') return; o[k] = k === 'prod' || k === 'exp' ? day(g(k)) : k === 'pal' ? num(g(k)) : str(g(k)); }); if (o.loc) o.loc = o.loc.toUpperCase();
          /* JDE stock list: the Location column holds a stock status (GOODRETURN), not a rack — it is never used as the rack; the good-return lines are left out unless ticked */
          if (jde) { const lcol = S.cols.find(x => /^location$/i.test(x.name)), lv = lcol ? str(r[lcol.c]) : (o.loc || ''), gr = /good\s*return/i.test(lv); if (gr) { skip.grAll++; if (!incGR) { skip.gr++; return; } o.rem = o.rem || 'GOODRETURN'; } o.loc = ''; }
          out.push(o); });
      return { out, skip }; };
    const old = Q('#rcvImpBox'); if (old) old.remove();
    const d = document.createElement('div'); d.id = 'rcvImpBox'; d.dataset.nohc = '1';
    d.style.cssText = 'position:fixed;inset:0;z-index:100060;background:rgba(10,20,40,.55)';
    if (!document.getElementById('riCss')) { const cs = document.createElement('style'); cs.id = 'riCss'; cs.textContent = '#rcvImpBox.ri-max .ri-box{left:0!important;top:0!important;width:100vw!important;height:100vh!important;max-height:100vh!important;border-radius:0!important;resize:none!important}#rcvImpBox.ri-min{background:transparent!important;pointer-events:none}#rcvImpBox.ri-min .ri-box{pointer-events:auto;left:12px!important;top:auto!important;bottom:12px!important;width:360px!important;height:auto!important;min-height:0!important;min-width:0!important;resize:none!important}#rcvImpBox.ri-min .ri-bd,#rcvImpBox.ri-min .ri-ft,#rcvImpBox.ri-min .ri-sub{display:none!important}#rcvImpBox .ri-hd button{all:unset;cursor:pointer;width:34px;height:30px;display:inline-flex;align-items:center;justify-content:center;border-radius:6px;font-size:15px;color:#fff}#rcvImpBox .ri-hd button:hover{background:rgba(255,255,255,.25)}#rcvImpBox .ri-hd button[data-ri=x]:hover{background:#e81123}'; document.head.appendChild(cs); }
    const W = { l: '', t: '', w: '', h: '' };
    const rel = cfg.kind === 'release' || /release/i.test(cfg.title || ''), HC = rel ? '#b45309' : 'var(--brand,#1e40af)', TT = cfg.title || (rel ? 'Import release file' : 'Import receiving file');
    const draw = () => { const ob = d.querySelector('.ri-box'); if (ob) { W.l = ob.style.left; W.t = ob.style.top; W.w = ob.style.width; W.h = ob.style.height; } const S = SH[si], R = rowsOf(), miss = F.filter(f => f[2] && !map[f[0]]).map(f => f[1]), tq = R.out.reduce((a, r) => a + r.qty, 0), first = k => (R.out.find(r => r[k]) || {})[k] || '';
      const pv = F.filter(f => map[f[0]]);
      d.innerHTML = `<div class="ri-box" style="position:absolute;background:var(--card,#fff);color:var(--gray-800,#222);border-radius:14px;max-width:100vw;max-height:94vh;min-width:520px;min-height:200px;display:flex;flex-direction:column;box-shadow:0 30px 80px rgba(0,0,0,.45);overflow:hidden;resize:both;border:3px solid ${HC}">
      <div class="ri-hd" style="padding:10px 10px 10px 16px;background:${HC};color:#fff;cursor:move;display:flex;align-items:center;gap:10px;flex:none;user-select:none"><div style="flex:1;min-width:0"><h3 style="margin:0;color:#fff;font-size:16px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis">${rel ? '📤' : '📥'} ${esc(TT)} → ${esc(cfg.page)}</h3><div class="ri-sub" style="font-size:12px;opacity:.92;white-space:nowrap;overflow:hidden;text-overflow:ellipsis"><b>${esc(file.name)}</b> · ${rel ? 'release / picking list' : 'receiving'} file — drag this bar to move, drag the corner to resize</div></div>
        <span style="background:rgba(255,255,255,.22);border-radius:999px;padding:3px 12px;font-size:12px;font-weight:800;letter-spacing:.5px">${rel ? 'RELEASE' : 'RECEIVE'}</span>
        <button type="button" data-ri="min" title="Minimise">—</button><button type="button" data-ri="max" title="Maximise / restore">▢</button><button type="button" data-ri="x" title="Close">✕</button></div>
      <div class="ri-bd" style="overflow:auto;padding:12px 18px;flex:1;min-height:0"><div style="font-size:12px;color:var(--gray-600);margin-bottom:8px">ORBIT matched the columns${rel ? '' : ' (JDE receiving export, trailer / PO list…)'} — change any of them, check the preview, then put the lines in the ${rel ? 'release table' : 'posting table'}. Your choice is remembered for the next file.</div>
        ${SH.length > 1 ? `<div style="margin-bottom:10px;font-size:13px">Sheet: <select data-ri="sh" style="display:inline-block;width:auto;margin:0">${SH.map((s, i) => `<option value="${i}" ${i === si ? 'selected' : ''}>${esc(s.name)}</option>`).join('')}</select></div>` : ''}
        <div style="display:grid;grid-template-columns:repeat(auto-fill,minmax(310px,1fr));gap:8px 14px">${F.map(([k, l, req]) => { const c = S.cols.find(x => x.name === map[k]); return `<label style="display:flex;flex-direction:column;gap:3px;font-size:12px"><span><b>${esc(l)}</b>${req ? ' <span style="color:#dc2626">*</span>' : ''}</span><select data-rk="${k}" style="margin:0;${req && !map[k] ? 'border-color:#dc2626' : ''}"><option value="">— not in the file —</option>${S.cols.map(x => `<option ${map[k] === x.name ? 'selected' : ''}>${esc(x.name)}</option>`).join('')}</select><span style="color:var(--gray-600);min-height:15px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis">${c && c.smp.length ? esc(c.smp.join(' · ')) : map[k] ? '(empty in the file)' : ''}</span></label>`; }).join('')}</div>
        <div style="margin-top:12px;font-size:12px;font-weight:700">Preview (${R.out.length} line(s))</div>
        <div style="overflow:auto;border:1px solid var(--border);border-radius:10px;margin-top:4px;max-height:300px"><table style="width:100%;border-collapse:collapse;font-size:12px"><thead><tr>${pv.map(f => `<th style="text-align:left;padding:6px;background:var(--brand-light,#eef2fb);white-space:nowrap;position:sticky;top:0">${esc(f[1])}</th>`).join('')}</tr></thead>
        <tbody>${R.out.slice(0, 50).map(r => `<tr>${pv.map(([k]) => `<td style="padding:4px 6px;border-top:1px solid var(--border);${k === 'qty' || k === 'pal' ? 'text-align:right' : ''}">${esc(k === 'qty' ? r.qty.toLocaleString() : r[k] || '')}</td>`).join('')}</tr>`).join('') || `<tr><td style="padding:14px;color:var(--gray-600)">No lines — map the item and quantity columns.</td></tr>`}</tbody></table></div>
        <div style="font-size:12px;color:var(--gray-600);margin-top:8px">${esc(cfg.note || '')}</div>
      </div>
      <div class="ri-ft" style="padding:12px 18px;border-top:1px solid var(--border);display:flex;gap:12px;align-items:center;flex-wrap:wrap;flex:none">
        ${isJde() ? `<label style="font-size:12px;display:flex;gap:5px;align-items:center" title="JDE Stock List: lines whose Location is GOODRETURN (good-return stock)"><input type="checkbox" data-ri="gr" ${incGR ? 'checked' : ''} style="width:auto;margin:0"> Include GOODRETURN lines (${R.skip.grAll})</label>` : ''}<span style="font-size:13px;flex:1">${miss.length ? '<b style="color:#dc2626">Map: ' + esc(miss.join(', ')) + '</b>' : `<b>${R.out.length}</b> line(s) · <b>${tq.toLocaleString()}</b> units${first('ref') ? ' · order ' + esc(first('ref')) : ''}${R.skip.noItem + R.skip.noQty ? ' · ' + (R.skip.noItem + R.skip.noQty) + ' row(s) without item / quantity skipped' : ''}${R.skip.gr ? ' · ' + R.skip.gr + ' GOODRETURN line(s) left out' : ''}`}</span>
        <label style="font-size:12px;display:flex;gap:5px;align-items:center"><input type="radio" name="rcvImpM" value="rep" checked style="width:auto;margin:0"> Replace the lines</label><label style="font-size:12px;display:flex;gap:5px;align-items:center"><input type="radio" name="rcvImpM" value="add" style="width:auto;margin:0"> Add to them</label>
        <button class="ghost" type="button" data-ri="x">Cancel</button><button class="success" type="button" data-ri="go" ${miss.length || !R.out.length ? 'disabled' : ''} style="${rel ? 'background:#b45309;border-color:#b45309;color:#fff' : ''}">⬇ Put ${R.out.length} line(s) in the ${rel ? 'release table' : 'posting table'}</button></div></div>`;
      const nb = d.querySelector('.ri-box'); if (W.w) nb.style.width = W.w; else nb.style.width = Math.min(1080, innerWidth - 24) + 'px'; if (W.h) nb.style.height = W.h;
      if (W.l === '') { nb.style.left = Math.max(0, Math.round((innerWidth - parseInt(nb.style.width, 10)) / 2)) + 'px'; nb.style.top = Math.max(8, Math.round((innerHeight - nb.offsetHeight) / 2)) + 'px'; } else { nb.style.left = W.l; nb.style.top = W.t; } };
    draw(); document.body.appendChild(d); { const nb = d.querySelector('.ri-box'); if (nb) { nb.style.top = Math.max(8, Math.round((innerHeight - nb.offsetHeight) / 2)) + 'px'; W.l = nb.style.left; W.t = nb.style.top; } }
    d.addEventListener('pointerdown', e => { const hd = e.target.closest && e.target.closest('.ri-hd'); if (!hd || e.button || e.target.closest('button') || d.classList.contains('ri-max') || d.classList.contains('ri-min')) return; const b = d.querySelector('.ri-box'), r = b.getBoundingClientRect(), dx = e.clientX - r.left, dy = e.clientY - r.top; hd.setPointerCapture(e.pointerId);
      const mv = ev => { b.style.left = Math.max(-r.width + 80, Math.min(innerWidth - 80, ev.clientX - dx)) + 'px'; b.style.top = Math.max(0, Math.min(innerHeight - 40, ev.clientY - dy)) + 'px'; }, up = () => { hd.removeEventListener('pointermove', mv); hd.removeEventListener('pointerup', up); }; hd.addEventListener('pointermove', mv); hd.addEventListener('pointerup', up); });
    d.addEventListener('dblclick', e => { if (e.target.closest && e.target.closest('.ri-hd') && !e.target.closest('button')) { d.classList.remove('ri-min'); d.classList.toggle('ri-max'); } });
    d.addEventListener('change', e => { const t = e.target; if (t.dataset.rk) { map[t.dataset.rk] = t.value; saved[t.dataset.rk] = t.value; draw(); } else if (t.dataset.ri === 'sh') { si = +t.value; auto(); draw(); } else if (t.dataset.ri === 'gr') { incGR = t.checked; draw(); } });
    d.addEventListener('click', e => { const b = e.target.closest('[data-ri]'); if (!b || b.tagName === 'SELECT') return; if (b.dataset.ri === 'x') return d.remove(); if (b.dataset.ri === 'min') { d.classList.remove('ri-max'); d.classList.toggle('ri-min'); return; } if (b.dataset.ri === 'max') { d.classList.remove('ri-min'); d.classList.toggle('ri-max'); return; } if (b.dataset.ri !== 'go') return;
      try { localStorage.setItem(MK(cfg.key), JSON.stringify(map)); } catch (x) {}
      const R = rowsOf(), H = { file: file.name, ref: '', sup: '', trl: '' }; ['ref', 'sup', 'trl'].forEach(k => { H[k] = (R.out.find(r => r[k]) || {})[k] || ''; });
      const mode = (d.querySelector('input[name=rcvImpM]:checked') || {}).value || 'rep'; d.remove();
      let m = ''; try { m = cfg.apply(R.out, H, mode) || ''; } catch (x) { return sectionToast('Import failed: ' + x.message, 'error'); }
      if (m) sectionToast(m.text || m, m.kind || 'success'); try { addActivity('upload', cfg.page + ': imported ' + R.out.length + ' line(s) from ' + file.name); } catch (x) {} }); }
  /* outline the empty required cells of the imported lines so the user sees what to complete */
  function mark(rowSel, ids, fields, cls) { setTimeout(() => { ids.forEach(id => { const tr = document.querySelector(rowSel + '[data-id="' + id + '"]'); if (!tr) return; fields.forEach(f => { const el = tr.querySelector('[data-f="' + f + '"]'); if (el && !String(el.value || '').trim()) el.classList.add(cls); }); }); }, 60); }
  /* ---------- 📋 paste a column of item codes (copied from Excel) into any SKU / Item cell → one row per code, description filled.
     A 2nd copied column with numbers is taken as the quantity. Each page registers how its lines are filled. ---------- */
  const PREG = [];
  function onPaste(sel, fn) { PREG.push({ sel, fn }); }
  document.addEventListener('paste', e => { const t = e.target; if (!t || !t.matches || !t.matches('input[data-f="sku"],input[data-f="item"]')) return; const reg = PREG.find(r => t.closest(r.sel)); if (!reg) return;
    const txt = (e.clipboardData || window.clipboardData).getData('text/plain') || ''; let rows = txt.replace(/\r/g, '').split('\n').map(l => l.split('\t').map(x => x.trim())).filter(c => c[0] !== '' || c.length > 1 && c[1] !== '');
    if (rows.length && /^(sku|item|code|2nd item|material|product)/i.test(rows[0][0]) && !/^\d/.test(rows[0][0]) && (rows[0][0].split(' ').length > 1 || !/\d/.test(rows[0][0]))) rows = rows.slice(1);
    rows = rows.filter(c => c[0] !== ''); if (rows.length < 2 && !(rows[0] && rows[0].length > 1)) return;
    const tr = t.closest('tr[data-id]'); if (!tr) return; e.preventDefault(); e.stopPropagation();
    const items = rows.map(c => ({ code: c[0], qty: c.length > 1 && c[1] !== '' && isFinite(Number(c[1].replace(/[,\s]/g, ''))) ? Number(c[1].replace(/[,\s]/g, '')) : null }));
    try { const r = reg.fn(+tr.dataset.id, items) || {}; sectionToast('📋 ' + items.length + ' item(s) pasted into ' + items.length + ' row(s)' + (r.unk && r.unk.length ? ' — ' + r.unk.length + ' code(s) not found in the item list: ' + r.unk.slice(0, 6).join(', ') + (r.unk.length > 6 ? ' …' : '') : '') + '.', r.unk && r.unk.length ? 'warn' : 'success'); } catch (x) { sectionToast('Paste failed: ' + x.message, 'error'); } }, true);
  /* put the codes from the pasted row down: the next rows are reused when their item is empty, otherwise new rows are inserted */
  function place(lines, id, items, mk, empty, set) { let pos = lines.findIndex(L => L.id === id); if (pos < 0) pos = lines.length - 1; const out = [];
    items.forEach((it, k) => { let L; if (k === 0) L = lines[pos]; else { pos++; if (pos < lines.length && empty(lines[pos])) L = lines[pos]; else { L = mk(); lines.splice(pos, 0, L); } } set(L, it); out.push(L); }); return out; }
  /* description of an item code from what ORBIT knows (stock history of WHs Movements, UOM list) */
  function descOf(code) { try { const w = window.WMVX; if (w) { const m = w.master && w.master(code); if (m && m.dtls) return m.dtls; const u = w.uomUpp && w.uomUpp(code); if (u && u.desc) return u.desc; } } catch (e) {} return ''; }
  window.RCVIMP = { pdf: PDFX, open, mark, onPaste, place, descOf, BTN: '📥 Import receiving file', POST: '✅ Post to Inventory' };
})();
