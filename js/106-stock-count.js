/* ============================================================
   📋 STOCK COUNT — physical count (mobile "Rack count by batch" → Store_Inspections_RowDtls_tbl, purpose "Stock Count")
   compared with the balance of the movement ledger (SKUs_Movements_Batch_tbl) rack by rack, SKU by SKU, batch by batch.
   · Count date picker · basis: ledger balance AS OF the count date (default) or the live balance
   · Variance = counted − ledger (pieces). Status: Match / Over / Short / Not in ledger / Not counted
   · Administrators only: tick the lines and 🛠 Apply adjustment → one ledger movement per line (Qty_Rcvd for an over, Qty_Rlsd for a short),
     dated on the count date, reference SCADJ-<date>-<rack>, with the reason. Because the adjustment is a normal ledger row it is
     included in the balance on the next compare → the variance becomes 0 and the line cannot be posted twice.
   ============================================================ */
(function () {
  'use strict';
  const Q = s => document.querySelector(s), esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const LIST = 'Store_Inspections_RowDtls_tbl', LEDGER = 'SKUs_Movements_Batch_tbl', ADJ = 'Stock Count Adjustment';
  const pad = n => String(n).padStart(2, '0'), ymd = d => d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
  const num = v => { const n = Number(String(v == null ? '' : v).replace(/[,\s]/g, '')); return isFinite(n) ? n : 0; };
  const fmt = n => (Math.round(n * 100) / 100).toLocaleString();
  const nz = x => String(x || '').toLowerCase().replace(/_x0020_/g, '').replace(/[^a-z0-9]/g, '');
  const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const dmy = s => { if (!s) return ''; const [y, m, d] = String(s).split('-'); return d + ' ' + MON[+m - 1] + ' ' + y; };
  const pdt = v => { if (v == null || v === '') return ''; if (v instanceof Date) return isNaN(v) ? '' : ymd(v); const s = String(v).trim(); let m = s.match(/^(\d{4})-(\d{2})-(\d{2})/); if (m) return m[1] + '-' + m[2] + '-' + m[3];
    m = s.match(/^(\d{1,2})[\/\-. ](\d{1,2}|[A-Za-z]{3})[\/\-. ](\d{4})/); if (m) { const mo = /^\d+$/.test(m[2]) ? +m[2] : MON.findIndex(x => x.toLowerCase() === m[2].toLowerCase()) + 1; return m[3] + '-' + pad(mo) + '-' + pad(+m[1]); } const d = new Date(s); return isNaN(d) ? '' : ymd(d); };
  const S = { cnt: [], loaded: false, loading: false, err: '', rows: [], sel: new Set(), tab: 'cmp', f: { date: '', whs: '', loc: '', st: 'var', q: '', live: false, unc: false, from: ymd(new Date(Date.now() - 45 * 864e5)) }, log: [] };
  const say = (t, w) => { S.msg = t; S.warn = !!w; const e = Q('#stcStatus'); if (e) { e.textContent = t; e.style.color = w ? '#b45309' : ''; } const m = Q('#stcPm'); if (m) m.textContent = t; };
  const prog = (step, t) => { S.step = step; say(t); const p = Q('#stcPg'); if (p) { p.style.width = Math.round(step / 4 * 100) + '%'; p.parentElement.nextElementSibling && (p.parentElement.nextElementSibling.innerHTML = stepsHtml()); } };
  const STEPS = ['Counts (' + LIST + ')', 'Rack master', 'Movement ledger (' + LEDGER + ')', 'Comparing'];
  const stepsHtml = () => STEPS.map((x, i) => `<span class="${S.step > i ? 'd' : S.step === i ? 'a' : ''}">${S.step > i ? '✔' : S.step === i ? '⏳' : '○'} ${esc(x)}</span>`).join('');
  const loadingHtml = () => `<div class="stc-ld"><div class="stc-ld-t">📋 Stock Count — preparing the comparison</div><div class="stc-bar"><i id="stcPg" style="width:${Math.round((S.step || 0) / 4 * 100)}%"></i></div><div class="stc-steps">${stepsHtml()}</div><div id="stcPm" class="stc-ld-m">${esc(S.msg || 'Starting…')}</div><div class="stc-ld-h">The ledger is large, so the first read can take a minute. It is kept in memory afterwards — Reload only re-reads when you press it.</div></div>`;

  /* ---------- counts ---------- */
  function parse(it) {
    const f = it.fields || {}, K = {}; Object.keys(f).forEach(k => { K[nz(k)] = f[k]; });
    const g = (...ks) => { for (const k of ks) if (K[k] != null && K[k] !== '') return K[k]; return ''; };
    const purp = String(g('inspectionpurpose')).trim(); if (!/stock\s*count/i.test(purp)) return null;
    const rack = String(g('rackcode', 'title')).trim(); if (!rack) return null;
    let date = pdt(g('transdate')); if (!date && it.createdDateTime) date = ymd(new Date(it.createdDateTime));
    const sku = String(g('itemcode')).trim(), uom = String(g('uomdesc')).trim();
    return { id: it.id, date, rack, rk: rack.toUpperCase(), whs: String(g('whsdesc')).trim(), loc: String(g('locationdesc')).trim(), area: String(g('areadesc')).trim(), sku, desc: String(g('itemdesc')).trim(), uom, batch: String(g('batchcode')).trim(),
      qty: num(g('actualutilization')), prod: pdt(g('proddate')), exp: pdt(g('expirydate')), rem: String(g('remarks')).trim(), by: String(g('username')).trim(), ts: String(g('trnstimestamp')).trim(), empty: !sku };
  }
  async function load(force) {
    if (S.loading) return; S.loading = true; S.err = ''; say('Reading the stock counts…'); render();
    try { const token = getGlobalAccessToken(), site = getGlobalSiteUrl(); if (!token || !site) throw new Error('sign in first (no token / Site URL)');
      const master = srkLoad(force).catch(() => {}), led = window.WMVX ? WMVX.load(!!force) : Promise.resolve();
      prog(0, 'Reading the stock counts…'); const ids = await resolveIds(site, LIST, token), w = await fetchWindowItems(ids.siteId, ids.listId, token, 'TransDate', S.f.from, n => say('Reading the stock counts (from ' + S.f.from + ')… ' + n + ' rows'));
      S.cnt = w.items.map(parse).filter(Boolean); prog(1, S.cnt.length + ' count lines read · reading the rack master…'); await master;
      prog(2, 'Reading the movement ledger… (first time only)'); const t0 = Date.now(), tk = setInterval(() => { const m = Q('#stcPm'); if (m && S.step === 2) m.textContent = 'Reading the movement ledger… ' + Math.round((Date.now() - t0) / 1000) + ' s' + (window.WMVX && WMVX.S.hist && WMVX.S.hist.all ? ' · ' + WMVX.S.hist.all.length + ' rows already in memory' : ''); }, 1000); try { await led; } catch (e) {} for (let i = 0; i < 480 && window.WMVX && WMVX.S.loading; i++) await new Promise(r => setTimeout(r, 500)); clearInterval(tk); prog(3, 'Comparing counts with the ledger…');
      if (!(window.WMVX && WMVX.S.hist && WMVX.S.hist.all)) throw new Error('the movement ledger (' + LEDGER + ') is not loaded — open WHs Movements once or press Reload');
      S.rows.length = 0; S.loaded = true; const ds = dates(); if (!S.f.date || !ds.includes(S.f.date)) S.f.date = ds[0] || '';
      say('✔ ' + S.cnt.length + ' count line(s) · ' + ds.length + ' count day(s) · ledger ' + WMVX.S.hist.all.length + ' movement(s) · ' + new Date().toLocaleTimeString());
    } catch (e) { S.err = e.message; say('⚠ ' + e.message, 1); } finally { S.loading = false; } compare(); render();
  }
  const dates = () => [...new Set(S.cnt.map(r => r.date).filter(Boolean))].sort().reverse();

  /* ---------- compare ---------- */
  function compare() {
    S.rows = []; if (!S.loaded || !S.f.date) return; const H = WMVX.S.hist, d0 = S.f.date, up = new Map();
    const canon = c => { c = String(c || '').trim(); if (!c) return ''; let k = null; try { k = typeof srkFind === 'function' ? srkFind(c) : null; } catch (e) {} return (k ? k.code : c).toUpperCase(); };
    const cnt = S.cnt.filter(r => r.date === d0); cnt.forEach(r => { r.rk = canon(r.rack) || r.rk; }); const racks = new Set(cnt.map(r => r.rk)), LM = { rows: 0, hit: 0 }, K = (rk, s, b) => rk + '␟' + s + '␟' + b, M = new Map();
    const get = (rk, s, b, base) => { const k = K(rk, s, b); let o = M.get(k); if (!o) M.set(k, o = Object.assign({ key: k, rk, sku: s, batch: b, desc: '', uom: '', qty: 0, cpc: 0, led: 0, prod: '', exp: '', by: '', whs: '', loc: '', cl: [], ml: [], unk: false, adj: 0 }, base || {})); return o; };
    cnt.forEach(r => { const rkI = typeof srkFind === 'function' ? srkFind(r.rack) : null; if (r.empty) { return; }
      let f = 1; if (r.uom && window.UOMC) { const x = UOMC.factor(r.sku, r.uom, null); if (x > 0) f = x; else if (!/^(pc|pcs|piece|pieces|unit|units|ea|each)$/i.test(r.uom)) { f = 1; } }
      const unk = !!(r.uom && window.UOMC && !(UOMC.factor(r.sku, r.uom, null) > 0) && !/^(pc|pcs|piece|pieces|unit|units|ea|each)$/i.test(r.uom));
      const o = get(r.rk, r.sku, r.batch); o.qty += r.qty; o.cpc += r.qty * f; if (unk) o.unk = true; o.uom = o.uom || r.uom; o.desc = o.desc || r.desc; o.prod = o.prod || r.prod; o.exp = o.exp || r.exp; o.by = o.by || r.by; o.whs = o.whs || r.whs || (rkI && rkI.whs) || ''; o.loc = o.loc || r.loc || (rkI && rkI.loc) || ''; o.cl.push(r); });
    cnt.forEach(r => { if (r.empty) { const rkI = typeof srkFind === 'function' ? srkFind(r.rack) : null; up.set(r.rk, { whs: r.whs || (rkI && rkI.whs) || '', loc: r.loc || (rkI && rkI.loc) || '', by: r.by }); } });
    const rack = new Set([...racks]);
    /* the ledger balance of the counted racks (as of the count date, or live) */
    (H.all || []).forEach(r => { const s = String(r.SKU_Code || '').trim(); if (!s) return; let lc = ''; LM.rows++; try { lc = canon(WMVX.resolveLoc(r).lc); } catch (e) {} if (!lc || !rack.has(lc)) { const alt = canon(r.Storage_Location); if (alt && rack.has(alt) && !String(r.Location_Code || '').trim()) lc = alt; else return; } LM.hit++; const dt = pdt(r.Trans_Date); if (!S.f.live && dt && dt > d0) return;
      const b = String(r.Batch_Code == null ? '' : r.Batch_Code).trim(), q = num(r.Qty_Rcvd) - num(r.Qty_Rlsd), o = get(lc, s, b); o.led += q; o.ml.push(r); if (!o.desc) o.desc = String(r.SKU_Dtls || '').trim(); if (!o.prod) o.prod = pdt(r.Prod_Date); if (!o.exp) o.exp = pdt(r.Expiry_Date); if (/stock count adj/i.test(String(r.Trans_Type || ''))) o.adj += q; });
    M.forEach(o => { o.var = Math.round((o.cpc - o.led) * 1000) / 1000; const ai = up.get(o.rk) || {}; if (!o.whs) o.whs = ai.whs || ''; if (!o.loc) o.loc = ai.loc || ''; if (!o.whs || !o.loc) { const k = typeof srkFind === 'function' ? srkFind(o.rk) : null; if (k) { o.whs = o.whs || k.whs || ''; o.loc = o.loc || k.loc || ''; } }
      const u = H.sku.get(o.sku); o.upp = u && u.upp > 0 ? u.upp : 0; if (!o.desc && u) o.desc = u.dtls || '';
      o.st = Math.abs(o.var) < 0.0005 ? 'ok' : o.led <= 0.0005 && o.cpc > 0 ? 'new' : o.cpc <= 0.0005 && o.led > 0 ? 'miss' : o.var > 0 ? 'over' : 'short'; if (o.led < -0.0005 && o.cpc > 0 && o.st !== 'ok') o.st = o.var > 0 ? 'over' : 'short'; });
    S.rows = [...M.values()].filter(o => Math.abs(o.cpc) > 1e-9 || Math.abs(o.led) > 1e-9 || o.cl.length).sort((a, b) => a.rk.localeCompare(b.rk, undefined, { numeric: true }) || a.sku.localeCompare(b.sku) || a.batch.localeCompare(b.batch));
    S.racks = racks.size; S.lm = LM; S.uncounted = [];
    S.sel = new Set([...S.sel].filter(k => S.rows.some(r => r.key === k)));
    /* adjustment history from the ledger */
    S.log = (H.all || []).filter(r => /stock count adj/i.test(String(r.Trans_Type || '')) || /^SCADJ-/i.test(String(r.Ref_Nr || ''))).map(r => ({ d: pdt(r.Trans_Date), sku: String(r.SKU_Code || '').trim(), desc: String(r.SKU_Dtls || '').trim(), batch: String(r.Batch_Code || '').trim(), rack: String(r.Location_Code || r.Storage_Location || '').trim(), q: num(r.Qty_Rcvd) - num(r.Qty_Rlsd), ref: String(r.Ref_Nr || ''), by: String(r.User_Name || ''), ts: String(r.Action_TimeStamp || ''), rem: String(r.Remarks || '') })).sort((a, b) => (b.d || '').localeCompare(a.d || '') || b.ref.localeCompare(a.ref));
  }
  const view = () => S.rows.filter(r => (!S.f.whs || r.whs === S.f.whs) && (!S.f.loc || r.loc === S.f.loc) && (S.f.st === 'all' || (S.f.st === 'var' ? r.st !== 'ok' : r.st === S.f.st)) && (!S.f.q || (r.rk + ' ' + r.sku + ' ' + r.desc + ' ' + r.batch).toLowerCase().includes(S.f.q.toLowerCase())));
  const ST = { ok: ['Match', '#059669', '#d1fae5'], over: ['Over', '#b45309', '#fef3c7'], short: ['Short', '#b91c1c', '#fee2e2'], new: ['Not in ledger', '#6d28d9', '#ede9fe'], miss: ['Not counted', '#be123c', '#ffe4e6'] };
  const pill = s => { const t = ST[s]; return `<span style="background:${t[2]};color:${t[1]};border-radius:10px;padding:1px 8px;font-size:11.5px;font-weight:700;white-space:nowrap">${t[0]}</span>`; };

  /* ---------- screen ---------- */
  const css = document.createElement('style'); css.textContent = `
.stc-k{display:grid!important;grid-template-columns:repeat(6,minmax(0,1fr));gap:14px;margin:12px 0;width:100%}.stc-k>div{background:var(--gray-50,#f8fafc)!important;border:1px solid var(--border,#e5e7eb);border-radius:14px;padding:16px 18px!important;min-width:0!important;width:auto!important;box-shadow:0 1px 3px rgba(15,23,42,.06);color:var(--text,#111827)!important}.stc-k>div:hover{box-shadow:0 6px 16px -8px rgba(15,23,42,.4)}.stc-k span{display:block;font-size:13px!important;color:var(--gray-600,#4b5563)!important;margin-bottom:4px}.stc-k b{font-size:30px!important;line-height:1.1;display:block}
@media(max-width:900px){.stc-k{grid-template-columns:repeat(2,minmax(0,1fr))}}
.stc-ld{max-width:760px;margin:30px auto;padding:22px;border:1px solid var(--border,#e5e7eb);border-radius:14px;background:var(--gray-50,#f8fafc)}.stc-ld-t{font-size:16px;font-weight:700;margin-bottom:12px}.stc-bar{height:12px;border-radius:8px;background:var(--border,#e5e7eb);overflow:hidden}.stc-bar i{display:block;height:100%;background:linear-gradient(90deg,#1e3a8a,#0ea5e9);border-radius:8px;transition:width .4s;background-size:200% 100%;animation:stcsh 1.4s linear infinite}@keyframes stcsh{to{background-position:-200% 0}}.stc-steps{display:grid;gap:4px;margin:12px 0;font-size:13px}.stc-steps .d{color:#059669}.stc-steps .a{font-weight:700}.stc-ld-m{font-size:12.5px;color:var(--gray-600,#4b5563)}.stc-ld-h{font-size:11.5px;color:var(--gray-500,#6b7280);margin-top:8px}
.stc-f{display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin:8px 0}.stc-f select,.stc-f input[type=search],.stc-f input[type=date]{width:auto;margin:0;min-width:120px}.stc-f label{font-size:12px;display:flex;gap:4px;align-items:center}
.stc-t{width:100%;border-collapse:collapse;font-size:12.5px}.stc-t th{position:sticky;top:0;background:var(--gray-50,#f8fafc);text-align:left;padding:6px;border-bottom:1px solid var(--border,#e5e7eb);white-space:nowrap}.stc-t td{padding:5px 6px;border-top:1px solid var(--border,#eef0f3)}.stc-t td.n,.stc-t th.n{text-align:right;font-variant-numeric:tabular-nums}.stc-t tbody tr[data-k]:hover td{background:rgba(30,58,138,.07);cursor:pointer}
.stc-w{max-height:62vh;overflow:auto;border:1px solid var(--border,#e5e7eb);border-radius:10px}.stc-tabs{display:flex;gap:6px;margin:6px 0}.stc-tabs button.on{background:var(--primary,#1e3a8a);color:#fff}
.stc-m{position:fixed;inset:0;z-index:2147482900;background:rgba(15,23,42,.5);display:flex;align-items:center;justify-content:center;padding:14px}.stc-m>div{background:var(--card,#fff);color:var(--text,#111827);border-radius:14px;box-shadow:0 20px 50px rgba(0,0,0,.3);width:min(960px,100%);max-height:92vh;overflow:auto;padding:16px}`;
  document.head.appendChild(css);
  const chip = (a, l, on) => `<button class="${on ? '' : 'secondary '}small" type="button" data-stc="${a}">${l}</button>`;
  function render() {
    const b = Q('#stcBody'); if (!b) return; const adm = typeof isAdmin === 'function' && isAdmin();
    if (S.loading && !S.loaded) { b.innerHTML = loadingHtml(); return; }
    if (!S.loaded) { b.innerHTML = `<div class="stc-ld"><div class="stc-ld-t">${S.err ? '⚠ ' + esc(S.err) : 'Press 🔄 Reload to read the stock counts and the ledger.'}</div></div>`; return; }
    const ds = dates(), R = view(), all = S.rows, whs = [...new Set(all.map(r => r.whs).filter(Boolean))].sort(), locs = [...new Set(all.filter(r => !S.f.whs || r.whs === S.f.whs).map(r => r.loc).filter(Boolean))].sort();
    const cnt = st => all.filter(r => r.st === st), sum = a => a.reduce((s, r) => s + r.var, 0);
    const kp = (t, v, c, st) => `<div ${st ? `data-stc="flt" data-st="${st}" title="Click to show these lines"` : ''} style="${st ? 'cursor:pointer' : ''}"><span>${t}</span><b style="${c ? 'color:' + c : ''}">${v}</b></div>`;
    const head = `<div class="stc-f"><label>📅 Count date <select data-stf="date">${ds.map(d => `<option value="${d}" ${d === S.f.date ? 'selected' : ''}>${dmy(d)}</option>`).join('') || '<option value="">no counts</option>'}</select></label>
      <label>🏭 <select data-stf="whs"><option value="">All warehouses</option>${whs.map(x => `<option ${x === S.f.whs ? 'selected' : ''}>${esc(x)}</option>`).join('')}</select></label>
      <label>📍 <select data-stf="loc"><option value="">All locations</option>${locs.map(x => `<option ${x === S.f.loc ? 'selected' : ''}>${esc(x)}</option>`).join('')}</select></label>
      <label>Show <select data-stf="st"><option value="var" ${S.f.st === 'var' ? 'selected' : ''}>Differences only</option><option value="all" ${S.f.st === 'all' ? 'selected' : ''}>All lines</option>${Object.keys(ST).map(k => `<option value="${k}" ${S.f.st === k ? 'selected' : ''}>${ST[k][0]}</option>`).join('')}</select></label>
      <input type="search" data-stf="q" placeholder="Search rack / SKU / batch" value="${esc(S.f.q)}">
      <label title="As of the count date = movements after the count day are ignored. Live = today's ledger balance."><input type="checkbox" data-stf="live" ${S.f.live ? 'checked' : ''}> Live balance (not as of count date)</label></div>`;
    const kpis = `<div class="stc-k">${kp('Racks counted', S.racks || 0)}${kp('Lines', all.length, '', 'all')}${kp('Match', cnt('ok').length, '#059669', 'ok')}${kp('Over', cnt('over').length + cnt('new').length, '#b45309', 'over')}${kp('Short', cnt('short').length + cnt('miss').length, '#b91c1c', 'short')}${kp('Net variance (pcs)', fmt(sum(all)), sum(all) ? '#b91c1c' : '#059669')}</div>`;
    const tabs = `<div class="stc-tabs">${chip('t-cmp', '⚖ Compare', S.tab === 'cmp')}${chip('t-sku', 'Σ By SKU', S.tab === 'sku')}${chip('t-log', '🛠 Adjustments posted', S.tab === 'log')}</div>`;
    let body = '';
    if (S.tab === 'log') body = `<div class="stc-w"><table class="stc-t"><thead><tr><th>Date</th><th>Reference</th><th>Rack</th><th>SKU</th><th>Description</th><th>Batch</th><th class="n">Qty (pcs)</th><th>By</th><th>Remarks</th></tr></thead><tbody>${S.log.map(r => `<tr><td>${dmy(r.d)}</td><td>${esc(r.ref)}</td><td>${esc(r.rack)}</td><td>${esc(r.sku)}</td><td>${esc(r.desc)}</td><td>${esc(r.batch)}</td><td class="n" style="color:${r.q < 0 ? '#b91c1c' : '#059669'}">${r.q > 0 ? '+' : ''}${fmt(r.q)}</td><td>${esc(r.by)}</td><td>${esc(r.rem)}</td></tr>`).join('') || '<tr><td colspan="9">No stock-count adjustment has been posted yet.</td></tr>'}</tbody></table></div>`;
    else if (S.tab === 'sku') { const m = new Map(); R.forEach(r => { const o = m.get(r.sku) || { sku: r.sku, desc: r.desc, c: 0, l: 0 }; o.c += r.cpc; o.l += r.led; m.set(r.sku, o); }); const L = [...m.values()].sort((a, b) => Math.abs(b.c - b.l) - Math.abs(a.c - a.l));
      body = `<div class="text-sm" style="margin:4px 0">${L.length} SKU(s) · double-click a SKU for its racks, count entries and ledger movements</div><div class="stc-w"><table class="stc-t"><thead><tr><th>SKU</th><th>Description</th><th class="n">Counted (pcs)</th><th class="n">Ledger (pcs)</th><th class="n">Variance</th></tr></thead><tbody>${L.map(o => `<tr data-k="sku:${esc(o.sku)}"><td>${esc(o.sku)}</td><td>${esc(o.desc)}</td><td class="n">${fmt(o.c)}</td><td class="n">${fmt(o.l)}</td><td class="n" style="color:${o.c - o.l ? '#b91c1c' : '#059669'};font-weight:700">${o.c - o.l > 0 ? '+' : ''}${fmt(o.c - o.l)}</td></tr>`).join('') || '<tr><td colspan="5">Nothing to show.</td></tr>'}</tbody></table></div>`; }
    else { const nsel = R.filter(r => S.sel.has(r.key)).length;
      body = `<div class="btn-row" style="margin:4px 0"><span class="text-sm">${R.length} line(s) · ledger rows matched to counted racks: ${S.lm ? S.lm.hit + ' of ' + S.lm.rows : '—'}${S.lm && !S.lm.hit ? ' ⚠ none matched — send me one ledger Location_Code and one counted Rack_Code' : ''}${S.f.live ? ' · live ledger balance' : ' · ledger balance as of ' + dmy(S.f.date)} · double-click a line for the count entries and the ledger movements</span>${chip('csv', '⬇ CSV')}${adm ? `<button class="success small" type="button" data-stc="adj" ${nsel ? '' : 'disabled'} title="Post the variance of the ticked lines to the ledger">🛠 Apply adjustment (${nsel})</button>` : '<span class="text-sm" title="Only administrators can adjust the stock">🔒 adjustment = admin only</span>'}</div>
      <div class="stc-w"><table class="stc-t"><thead><tr><th>${adm ? '<input type="checkbox" data-stc="all">' : ''}</th><th>Rack</th><th>Location</th><th>SKU</th><th>Description</th><th>Batch</th><th>Counted (as entered)</th><th class="n">Counted (pcs)</th><th class="n">Ledger (pcs)</th><th class="n">Variance (pcs)</th><th class="n">Pallets</th><th>Status</th><th>Counted by</th></tr></thead><tbody>
      ${R.map(r => `<tr data-k="${esc(r.key)}"><td>${adm && r.st !== 'ok' ? `<input type="checkbox" data-stc="sel" data-k="${esc(r.key)}" ${S.sel.has(r.key) ? 'checked' : ''}>` : ''}</td><td><b>${esc(r.rk)}</b></td><td>${esc(r.loc)}</td><td>${esc(r.sku)}</td><td>${esc(r.desc)}</td><td>${esc(r.batch)}</td><td>${r.cl.length ? fmt(r.qty) + ' ' + esc(r.uom) + (r.unk ? ' <span title="UoM not in the UOM list — counted as pieces" style="color:#b45309">⚠</span>' : '') : '—'}</td><td class="n">${fmt(r.cpc)}</td><td class="n">${fmt(r.led)}</td><td class="n" style="font-weight:700;color:${r.var ? '#b91c1c' : '#059669'}">${r.var > 0 ? '+' : ''}${fmt(r.var)}</td><td class="n">${r.upp ? fmt(r.var / r.upp) : ''}</td><td>${pill(r.st)}${r.adj ? ' <span title="a stock-count adjustment is already in this balance">🛠</span>' : ''}</td><td>${esc(r.by)}</td></tr>`).join('') || '<tr><td colspan="13">No lines for this selection.</td></tr>'}</tbody></table></div>`; }
    const act = document.activeElement, keep = act && act.dataset && act.dataset.stf === 'q' ? act.selectionStart : null;
    b.innerHTML = head + kpis + tabs + body; if (keep != null) { const i = b.querySelector('[data-stf="q"]'); if (i) { i.focus(); try { i.setSelectionRange(keep, keep); } catch (e) {} } }
  }

  /* ---------- drill-down ---------- */
  function modal(html) { let m = Q('#stcModal'); if (m) m.remove(); m = document.createElement('div'); m.id = 'stcModal'; m.className = 'stc-m'; m.innerHTML = `<div>${html}</div>`; document.body.appendChild(m); m.addEventListener('click', e => { if (e.target === m || e.target.closest('[data-stcx]')) m.remove(); }); return m; }
  function drillSku(sku) { const L = S.rows.filter(r => r.sku === sku); if (!L.length) return; const c = L.reduce((a, r) => a + r.cpc, 0), l = L.reduce((a, r) => a + r.led, 0);
    modal(`<div class="btn-row"><h3 style="margin:0 auto 0 0">${esc(sku)} · ${esc(L[0].desc)}</h3><button class="ghost small" data-stcx="1" type="button">✖ Close</button></div><div class="text-sm">Counted <b>${fmt(c)}</b> pcs − ledger <b>${fmt(l)}</b> pcs = variance <b>${fmt(c - l)}</b> · ${L.length} rack / batch line(s) · double-click a line for its count entries and ledger movements</div>
      <div class="stc-w"><table class="stc-t"><thead><tr><th>Rack</th><th>Location</th><th>Batch</th><th class="n">Counted (pcs)</th><th class="n">Ledger (pcs)</th><th class="n">Variance</th><th>Status</th></tr></thead><tbody>${L.map(r => `<tr data-kk="${esc(r.key)}" style="cursor:pointer"><td><b>${esc(r.rk)}</b></td><td>${esc(r.loc)}</td><td>${esc(r.batch)}</td><td class="n">${fmt(r.cpc)}</td><td class="n">${fmt(r.led)}</td><td class="n" style="font-weight:700;color:${r.var ? '#b91c1c' : '#059669'}">${r.var > 0 ? '+' : ''}${fmt(r.var)}</td><td>${pill(r.st)}</td></tr>`).join('')}</tbody></table></div>`).addEventListener('dblclick', e => { const tr = e.target.closest('tr[data-kk]'); if (tr) drill(tr.dataset.kk); }); }
  function drill(k) { if (k.startsWith('sku:')) return drillSku(k.slice(4)); const r = S.rows.find(x => x.key === k); if (!r) return;
    const c = r.cl.map(x => `<tr><td>${dmy(x.date)}</td><td>${esc(x.rack)}</td><td>${esc(x.batch)}</td><td class="n">${fmt(x.qty)} ${esc(x.uom)}</td><td>${esc(x.rem)}</td><td>${esc(x.by)}</td><td>${esc(x.ts)}</td></tr>`).join('') || '<tr><td colspan="7">Nothing counted for this line.</td></tr>';
    const l = r.ml.slice().sort((a, b) => (pdt(a.Trans_Date) || '').localeCompare(pdt(b.Trans_Date) || '')); let run = 0;
    const lt = l.map(x => { const q = num(x.Qty_Rcvd) - num(x.Qty_Rlsd); run += q; return `<tr><td>${dmy(pdt(x.Trans_Date))}</td><td>${esc(x.Trans_Type)}</td><td>${esc(x.Ref_Nr)}</td><td class="n" style="color:${q < 0 ? '#b91c1c' : '#059669'}">${q > 0 ? '+' : ''}${fmt(q)}</td><td class="n">${fmt(run)}</td><td>${esc(x.User_Name)}</td></tr>`; }).join('') || '<tr><td colspan="6">No ledger movement for this rack / SKU / batch.</td></tr>';
    modal(`<div class="btn-row"><h3 style="margin:0 auto 0 0">${esc(r.rk)} · ${esc(r.sku)} · ${esc(r.batch || 'no batch')}</h3><button class="ghost small" data-stcx="1" type="button">✖ Close</button></div><div class="text-sm">${esc(r.desc)} — counted ${fmt(r.cpc)} pcs · ledger ${fmt(r.led)} pcs · variance <b>${fmt(r.var)}</b></div>
      <h4>Count entries (${dmy(S.f.date)})</h4><div class="stc-w"><table class="stc-t"><thead><tr><th>Date</th><th>Rack</th><th>Batch</th><th class="n">Qty</th><th>Remarks</th><th>By</th><th>Time stamp</th></tr></thead><tbody>${c}</tbody></table></div>
      <h4>Ledger movements ${S.f.live ? '(all)' : '(up to the count date)'}</h4><div class="stc-w"><table class="stc-t"><thead><tr><th>Date</th><th>Type</th><th>Reference</th><th class="n">Qty (pcs)</th><th class="n">Running</th><th>User</th></tr></thead><tbody>${lt}</tbody></table></div>`); }

  /* ---------- adjustment (admin) ---------- */
  function adjDlg() {
    if (!(typeof isAdmin === 'function' && isAdmin())) return toast0('Only administrators can apply a stock adjustment.');
    const L = S.rows.filter(r => S.sel.has(r.key) && r.st !== 'ok'); if (!L.length) return toast0('Tick at least one line with a variance.');
    const inn = L.filter(r => r.var > 0), out = L.filter(r => r.var < 0);
    const m = modal(`<div class="btn-row"><h3 style="margin:0 auto 0 0">🛠 Apply stock adjustment</h3><button class="ghost small" data-stcx="1" type="button">✖ Close</button></div>
      <div class="text-sm" style="margin:6px 0">Each line posts <b>one movement to ${LEDGER}</b> so that the ledger balance becomes the counted quantity: an <b>over</b> is booked as <b>Qty_Rcvd</b>, a <b>short</b> as <b>Qty_Rlsd</b> (pieces, Trans_Type “${ADJ}”, reference SCADJ-date-rack). This cannot be undone from here — to reverse it enter the opposite movement.</div>
      <div class="stc-k"><div><span>Lines</span><b>${L.length}</b></div><div><span>Added to stock</span><b style="color:#059669">+${fmt(inn.reduce((s, r) => s + r.var, 0))}</b></div><div><span>Removed from stock</span><b style="color:#b91c1c">${fmt(out.reduce((s, r) => s + r.var, 0))}</b></div></div>
      <div class="stc-w" style="max-height:30vh"><table class="stc-t"><thead><tr><th>Rack</th><th>SKU</th><th>Batch</th><th class="n">Ledger</th><th class="n">Counted</th><th class="n">Adjust</th></tr></thead><tbody>${L.map(r => `<tr><td>${esc(r.rk)}</td><td>${esc(r.sku)}</td><td>${esc(r.batch)}</td><td class="n">${fmt(r.led)}</td><td class="n">${fmt(r.cpc)}</td><td class="n" style="font-weight:700;color:${r.var < 0 ? '#b91c1c' : '#059669'}">${r.var > 0 ? '+' : ''}${fmt(r.var)}</td></tr>`).join('')}</tbody></table></div>
      <div class="stc-f"><label>Posting date <input type="date" id="stcPd" value="${S.f.date}"></label><input type="text" id="stcRs" style="flex:1;min-width:240px;margin:0" placeholder="Reason / approval reference (required)"></div>
      <div id="stcAm" style="font-size:12px;min-height:16px"></div><div class="btn-row"><button class="success" type="button" id="stcGo">✅ Post ${L.length} adjustment(s)</button><button class="ghost" type="button" data-stcx="1">Cancel</button></div>`);
    m.querySelector('#stcGo').onclick = async ev => { const rs = m.querySelector('#stcRs').value.trim(), pd = m.querySelector('#stcPd').value, am = m.querySelector('#stcAm'); if (!rs) { am.textContent = '⚠ Write the reason / approval reference first.'; am.style.color = '#b45309'; return; } if (!pd) { am.textContent = '⚠ Choose the posting date.'; am.style.color = '#b45309'; return; }
      ev.target.disabled = true; const done = await post(L, rs, pd, t => { am.textContent = t; am.style.color = ''; }); if (done.err) { am.textContent = '⚠ ' + done.err + ' · posted ' + done.ok + ' of ' + L.length; am.style.color = '#b45309'; ev.target.disabled = false; return; }
      am.textContent = '✔ ' + done.ok + ' adjustment(s) posted — reloading the ledger…'; S.sel.clear(); await load(true); setTimeout(() => m.remove(), 900); }; }
  const toast0 = t => { if (typeof toast === 'function') toast(t, 'warn'); else alert(t); };
  async function post(L, reason, pd, prog) {
    let ok = 0; try { const token = getGlobalAccessToken(), site = getGlobalSiteUrl(), ids = await resolveIds(site, LEDGER, token); try { await fetchColumns(ids.siteId, ids.listId, token); } catch (e) {} const T = (window.SP_COLT || {})[ids.listId] || null, me = typeof getCurrentUserValue === 'function' ? getCurrentUserValue() : '', ts = new Date().toLocaleString('en-GB');
      for (const r of L) { const k = typeof srkFind === 'function' ? srkFind(r.rk) : null, q = Math.abs(r.var), inn = r.var > 0;
        const F = { Trans_Date: pd, SKU_Code: r.sku, SKU_Dtls: r.desc, Batch_Code: r.batch, Qty_Rcvd: inn ? q : 0, Qty_Rlsd: inn ? 0 : q, Prod_Date: r.prod || undefined, Expiry_Date: r.exp || undefined, UOM_Desc: 'PC', UOM_Base: '1', User_Name: me, Ref_Nr: 'SCADJ-' + S.f.date + '-' + r.rk, Action_TimeStamp: ts, Trans_Type: ADJ, Recevied_Trl_Nr: 'Stock count ' + S.f.date,
          Location_Code: k ? k.code : r.rk, Storage_Location: k ? k.loc || '' : r.loc, Move_Mode: 'Bulk', Remarks: 'Stock count adjustment · counted ' + S.f.date + ' · ledger ' + fmt(r.led) + ' → counted ' + fmt(r.cpc) + ' · ' + reason };
        Object.keys(F).forEach(x => { if (F[x] === undefined || F[x] === '' && x !== 'Batch_Code' && !/^Qty_/.test(x)) delete F[x]; if (T && x in F && !T[x]) delete F[x]; });
        prog('Posting ' + (ok + 1) + ' of ' + L.length + ' — ' + r.rk + ' · ' + r.sku); await createItem(ids.siteId, ids.listId, F, token); ok++; } return { ok }; }
    catch (e) { return { ok, err: e.message }; } }

  /* ---------- export ---------- */
  function csv() { const R = view(), h = ['Count date', 'Rack', 'Warehouse', 'Location', 'SKU', 'Description', 'Batch', 'Counted', 'UoM', 'Counted pcs', 'Ledger pcs', 'Variance pcs', 'Status', 'Counted by'], q = v => '"' + String(v == null ? '' : v).replace(/"/g, '""') + '"';
    const t = [h.map(q).join(',')].concat(R.map(r => [S.f.date, r.rk, r.whs, r.loc, r.sku, r.desc, r.batch, r.qty, r.uom, r.cpc, r.led, r.var, ST[r.st][0], r.by].map(q).join(','))).join('\r\n');
    const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob(['﻿' + t], { type: 'text/csv' })); a.download = 'stock_count_vs_ledger_' + S.f.date + '.csv'; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 500); }

  /* ---------- events ---------- */
  document.addEventListener('click', e => { const v = Q('#view-stc'); if (!v || !v.contains(e.target)) return; const t = e.target.closest('[data-stc]'); if (!t) return; const a = t.dataset.stc;
    if (a === 'reload') load(true); else if (a === 'csv') csv(); else if (a === 'adj') adjDlg(); else if (a === 'flt') { S.f.st = t.dataset.st; S.tab = 'cmp'; render(); } else if (a.startsWith('t-')) { S.tab = a.slice(2); render(); }
    else if (a === 'sel') { t.checked ? S.sel.add(t.dataset.k) : S.sel.delete(t.dataset.k); render(); } else if (a === 'all') { view().filter(r => r.st !== 'ok').forEach(r => t.checked ? S.sel.add(r.key) : S.sel.delete(r.key)); render(); } });
  document.addEventListener('change', e => { const t = e.target.closest && e.target.closest('[data-stf]'); if (!t || !Q('#view-stc').contains(t)) return; const k = t.dataset.stf; S.f[k] = t.type === 'checkbox' ? t.checked : t.value; if (k === 'whs') S.f.loc = ''; if (k === 'date' || k === 'live') { S.sel.clear(); compare(); } render(); });
  document.addEventListener('input', e => { const t = e.target; if (t.dataset && t.dataset.stf === 'q' && Q('#view-stc') && Q('#view-stc').contains(t)) { S.f.q = t.value; render(); } });
  document.addEventListener('dblclick', e => { const tr = e.target.closest && e.target.closest('#view-stc tr[data-k]'); if (tr && !e.target.closest('input')) { e.stopPropagation(); drill(tr.dataset.k); } }, true);

  /* ---------- mount ---------- */
  function mount() {
    if (!Q('#view-stc')) { const ref = Q('#view-fle') || Q('#view-rkc'); const d = document.createElement('div'); d.className = 'view'; d.id = 'view-stc';
      d.innerHTML = `<div class="card" id="stcCard"><div class="card-header"><div class="card-title">📋 Stock Count <span class="text-sm" style="font-weight:400;">— physical count (${LIST}) compared with the ledger balance (${LEDGER}) · administrators can apply the adjustment</span></div><div class="btn-row"><button class="secondary small" type="button" data-stc="reload" title="Re-read the counts and the ledger">🔄 Reload</button></div></div><div id="stcStatus" style="font-size:12px;margin-bottom:6px;min-height:16px;color:var(--gray-600,#4b5563)"></div><div id="stcBody"></div></div>`;
      if (ref) ref.insertAdjacentElement('afterend', d); else (Q('.view') ? Q('.view').parentNode : document.body).appendChild(d); }
    if (!Q('.nav-item[data-view="stc"]')) { const ref = Q('.nav-item[data-view="fle"]') || Q('.nav-item[data-view="rkc"]'); if (ref) { const n = document.createElement('div'); n.className = 'nav-item'; n.dataset.view = 'stc'; n.dataset.perm = 'locsign'; n.innerHTML = '<span class="icon">📋</span><span>Stock Count</span><span class="badge new">NEW</span>'; ref.insertAdjacentElement('afterend', n); } }
    try { const el = Q('.nav-item[data-view="stc"]'); if (el && typeof navOrig !== 'undefined' && navOrig && !navMeta.stc) { navMeta.stc = { el, name: 'Stock Count' }; const g = navOrig.groups.find(x => x.items.includes('fle') || x.items.includes('rkc')); if (g && !g.items.includes('stc')) { const at = g.items.indexOf(g.items.includes('fle') ? 'fle' : 'rkc'); g.items.splice(at + 1, 0, 'stc'); } navApply(true); } } catch (e) {}
    const nav = Q('.nav-item[data-view="stc"]'); if (nav && !nav._sc) { nav._sc = 1; nav.addEventListener('click', () => { if (nav.classList.contains('locked')) return; document.querySelectorAll('.nav-item').forEach(n => n.classList.remove('active')); nav.classList.add('active'); document.querySelectorAll('.view').forEach(v => v.classList.remove('active')); const v = Q('#view-stc'); if (v) v.classList.add('active'); try { Q('#topbarTitle').textContent = VIEW_META.stc.title; Q('#topbarSub').textContent = VIEW_META.stc.sub; } catch (e) { } render(); if (!S.loaded && !S.loading) load(false); }); }
    const rb = Q('#sectionRefreshBtn'); if (rb && !rb._sc) { rb._sc = 1; rb.addEventListener('click', e => { if (typeof activeViewId === 'function' && activeViewId() === 'stc') { e.stopImmediatePropagation(); load(true); } }, true); }
  }
  mount(); window.STC = { S, load, render, compare };
})();
