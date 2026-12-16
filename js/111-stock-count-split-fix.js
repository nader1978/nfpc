/* ============================================================
   🧮 STOCK COUNT — PALLET SPLIT FIX (administrators)
   Finds the stock-count adjustments where the counter entered the TOTAL pallets of a rack on EVERY pallet position
   (e.g. 5.46 pallets on P1, P2, P3, P4 instead of 1 + 1 + 1 + 1 + 1.46 over the 5 positions of the rack), shows exactly what
   would change, and — only after the review and a confirmation — corrects the rows:
     · the adjustment rows (SCADJ-<date>-<rack>) get their right quantity / pallets per position (missing positions are added, surplus rows removed)
     · the later capacity revisions on the same rack / SKU / batch (SCCAP-… outbound rows) are removed, so their effect disappears
   A backup file of every row that is changed or removed is downloaded before anything is written.  Nothing is written during the scan or the review.
   ============================================================ */
(function () {
  const LEDGER = 'SKUs_Movements_Batch_tbl', esc = s => (typeof escapeHtml === 'function' ? escapeHtml(String(s == null ? '' : s)) : String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])));
  const num = v => { const n = Number(String(v == null ? '' : v).replace(/[,\s]/g, '')); return isFinite(n) ? n : 0; }, fmt = (n, d) => (n == null || isNaN(n)) ? '' : Number(n).toLocaleString(undefined, { maximumFractionDigits: d == null ? 0 : d });
  const KEYS = ['Trans_Date', 'SKU_Code', 'SKU_Dtls', 'Batch_Code', 'Prod_Date', 'Expiry_Date', 'Qty_Rcvd', 'Qty_Rlsd', 'Qty_Bal', 'UOM_Desc', 'UOM_Base', 'User_Name', 'Ref_Nr', 'Title', 'Trans_Type', 'Recevied_Trl_Nr', 'Location_Code', 'Storage_Location', 'PLT_Rack_Nr', 'PLT_Position', 'PLT_Qty', 'PLT_Base_Nr', 'Move_Mode', 'Remarks', 'Pallets', 'Action_TimeStamp'];
  const P = { busy: false, plan: null, date: '2026-12-13', ctx: null };
  const canon = c => { c = String(c || '').trim(); if (!c) return ''; let k = null; try { k = typeof srkFind === 'function' ? srkFind(c) : null; } catch (e) { } return (k ? k.code : c).toUpperCase(); };
  const posOf = v => { const n = parseInt(String(v == null ? '' : v).replace(/\D/g, ''), 10); return n > 0 ? n : 0; };

  async function read() {
    const token = getGlobalAccessToken(), site = getGlobalSiteUrl(), ids = await resolveIds(site, (typeof utGet === 'function' && (utGet('wmv') || {}).list) || LEDGER, token);
    try { await fetchColumns(ids.siteId, ids.listId, token); } catch (e) { }
    const T = (window.SP_COLT || {})[ids.listId] || {}; let map = {}; try { map = await utEffMap('wmv'); } catch (e) { }
    const col = k => { const m = map[k]; if (m && typeof SKIP_VALUE !== 'undefined' && m === SKIP_VALUE) return null; const c = m || k; return (!Object.keys(T).length || T[c]) ? c : null; };
    const C = {}; KEYS.forEach(k => { C[k] = col(k); }); const items = await fetchAllItems(ids.siteId, ids.listId, token);
    const locIdCol = (() => { const f = (items[0] && items[0].fields) || {}; return Object.keys(f).find(k => /^location_?id$/i.test(k)) || null; })();
    const rows = items.map(it => { const f = it.fields || {}, o = { _id: String(it.id), _raw: f }; KEYS.forEach(k => { o[k] = C[k] ? f[C[k]] : undefined; }); o._rk = canon(o.Location_Code || o.Storage_Location); o._pos = posOf(o.PLT_Position); o._q = num(o.Qty_Rcvd) - num(o.Qty_Rlsd); return o; });
    try { if (window.UOMC && UOMC.ensure) await UOMC.ensure(); } catch (e) { }
    P.ctx = { token, ids, C, T, locIdCol }; return rows;
  }
  const isAdj = r => /stock count adj/i.test(String(r.Trans_Type || '')) || /^SCADJ-/i.test(String(r.Ref_Nr || ''));
  function upp(r) { let b = num(r.PLT_Base_Nr); if (!(b > 0)) { try { b = (window.UOMC && UOMC.pltOf(String(r.SKU_Code || '').trim())) || 0; } catch (e) { b = 0; } } return b > 0 ? b : 0; }
  const spread = (total, u, n) => { const a = []; if (total >= (n - 1) * u - 1e-9) { for (let i = 0; i < n - 1; i++) a.push(u); a.push(Math.round((total - (n - 1) * u) * 1000) / 1000); } else { let rem = total; for (let i = 0; i < n && rem > 0.5; i++) { const t = Math.min(u, rem); a.push(Math.round(t * 1000) / 1000); rem -= t; } } return a; };

  function scan(rows, date) {
    const ref = new RegExp('^SCADJ-' + date.replace(/[-]/g, '\\-') + '-', 'i'), G = new Map(), unknown = [];
    rows.forEach(r => { if (!isAdj(r) || !ref.test(String(r.Ref_Nr || '')) || !(num(r.Qty_Rcvd) > 0)) return; const rk = canon((/^SCADJ-\d{4}-\d{2}-\d{2}-(.+)$/i.exec(String(r.Ref_Nr)) || [])[1]) || r._rk, k = [rk, String(r.SKU_Code || '').trim(), String(r.Batch_Code || '').trim()].join('␟'); let g = G.get(k); if (!g) G.set(k, g = { rk, sku: String(r.SKU_Code || '').trim(), batch: String(r.Batch_Code || '').trim(), rows: [] }); g.rows.push(r); });
    const cases = [], seen = [];
    G.forEach(g => { g.rows.sort((a, b) => (a._pos || 999) - (b._pos || 999) || (+a._id) - (+b._id)); const n = g.rows.length, qs = g.rows.map(r => num(r.Qty_Rcvd)), mx = Math.max(...qs), mn = Math.min(...qs), u = upp(g.rows[0]);
      if (n < 2) return; if (!(u > 0)) { unknown.push(g); return; } if (mx - mn > 0.5) return; const pal = mx / u; if (!(pal > 1.05)) return;
      const k = typeof srkFind === 'function' ? srkFind(g.rk) : null, cap = k ? Math.round(+k.cap || 0) : 0, nPos = cap > 1 ? cap : n, total = mx;
      const have = g.rows.map(r => r._pos).filter(Boolean), pos = [...new Set(have)].sort((a, b) => a - b); for (let p = 1; pos.length < nPos && p < 200; p++) if (!pos.includes(p)) pos.push(p); pos.sort((a, b) => a - b); const use = pos.slice(0, Math.max(nPos, 1)), alloc = spread(total, u, use.length), ops = [];
      const byPos = new Map(); g.rows.forEach(r => { const p = r._pos || 0; (byPos.get(p) || byPos.set(p, []).get(p)).push(r); });
      use.forEach((p, i) => { const q = alloc[i]; if (q == null) return; const ex = (byPos.get(p) || []).shift(); if (ex) ops.push({ t: 'upd', r: ex, pos: p, q, old: num(ex.Qty_Rcvd) }); else ops.push({ t: 'new', tpl: g.rows[0], pos: p, q, old: 0 }); });
      byPos.forEach(a => a.forEach(r => ops.push({ t: 'del', r, pos: r._pos, q: 0, old: num(r.Qty_Rcvd), why: 'surplus row' })));
      const rev = rows.filter(r => /^SCCAP-/i.test(String(r.Ref_Nr || '')) && num(r.Qty_Rlsd) > 0 && r._rk === g.rk && String(r.SKU_Code || '').trim() === g.sku && String(r.Batch_Code || '').trim() === g.batch);
      rev.forEach(r => ops.push({ t: 'del', r, pos: r._pos, q: 0, old: -num(r.Qty_Rlsd), why: 'capacity revision (SCCAP) to remove' }));
      const before = g.rows.reduce((s, r) => s + num(r.Qty_Rcvd), 0) - rev.reduce((s, r) => s + num(r.Qty_Rlsd), 0), after = alloc.reduce((s, q) => s + q, 0);
      cases.push({ g, u, pal, nPos: use.length, total, alloc, use, ops, before, after, on: true }); });
    return { cases, unknown, groups: G.size };
  }

  function planHtml(pl) {
    const css = '<style>#stcSpl{position:fixed;inset:0;z-index:2147483100;background:rgba(15,23,42,.55);display:flex;align-items:center;justify-content:center;padding:14px}#stcSpl>div{background:var(--card,#fff);color:var(--text,#0f172a);border-radius:16px;width:min(1180px,100%);max-height:94vh;display:flex;flex-direction:column;box-shadow:0 30px 70px -20px rgba(15,23,42,.6)}#stcSpl .h{padding:14px 18px;border-bottom:1px solid var(--border,#e2e8f0);display:flex;gap:10px;align-items:center}#stcSpl .b{padding:12px 18px;overflow:auto;flex:1}#stcSpl .f{padding:12px 18px;border-top:1px solid var(--border,#e2e8f0);display:flex;gap:10px;align-items:center;flex-wrap:wrap}#stcSpl table{width:100%;border-collapse:collapse;font-size:12.5px}#stcSpl th{text-align:left;padding:6px 8px;background:#eef2fb;font-size:11.5px;white-space:nowrap}#stcSpl td{padding:5px 8px;border-top:1px solid var(--border,#e2e8f0);white-space:nowrap}#stcSpl .n{text-align:right}#stcSpl .gh td{background:#f8fafc;font-weight:700}#stcSpl .u{color:#b45309}#stcSpl .a{color:#059669}#stcSpl .d{color:#b91c1c;text-decoration:line-through}</style>';
    const C = pl.cases; let h = css + `<div><div class="h"><b style="font-size:16px">🧮 Pallet split fix — stock count ${esc(P.date)}</b><span style="flex:1"></span><button type="button" class="ghost small" data-spl="x">✖ Close</button></div><div class="b">`;
    h += `<div style="margin:0 0 10px;font-size:12.5px">Scanned <b>${fmt(pl.groups)}</b> rack / SKU / batch group(s) of the <b>SCADJ-${esc(P.date)}</b> adjustments. <b style="color:${C.length ? '#b91c1c' : '#059669'}">${C.length}</b> have the same quantity repeated on every pallet position (more than 1 pallet per position).${pl.unknown.length ? ' <span class="u">' + pl.unknown.length + ' group(s) skipped — the pallet size (units per pallet) of the SKU is unknown.</span>' : ''}<br><span style="color:#64748b">Rule: the repeated quantity is the rack total; each position gets <b>1 pallet</b>, the <b>last position gets the balance</b> (e.g. 5.46 → 1 + 1 + 1 + 1 + 1.46). The later <b>SCCAP</b> capacity revisions of the same rack / SKU / batch are removed.</span></div>`;
    if (!C.length) h += '<div style="padding:18px;text-align:center">✔ No such case found for this count date.</div>';
    C.forEach((c, ci) => { const g = c.g; h += `<table style="margin-bottom:14px"><thead><tr class="gh"><td colspan="8"><label><input type="checkbox" data-spl="on" data-ci="${ci}" ${c.on ? 'checked' : ''}> <b>${esc(g.rk)}</b> · ${esc(g.sku)} · batch ${esc(g.batch)} · ${esc(g.rows[0].SKU_Dtls || '')}</label> <span style="font-weight:400;color:#64748b"> — rack total ${fmt(c.total)} pcs = <b>${fmt(c.total / c.u, 2)} pallets</b> (${fmt(c.u)} pcs / pallet) over ${c.nPos} position(s) · ledger now ${fmt(c.before)} pcs → after ${fmt(c.after)} pcs</span></td></tr><tr><th>Action</th><th>Row #</th><th>Reference</th><th class="n">Position</th><th class="n">Now (pcs)</th><th class="n">Now (plt)</th><th class="n">→ New (pcs)</th><th class="n">→ New (plt)</th></tr></thead><tbody>`;
      c.ops.forEach(o => { const lab = o.t === 'upd' ? '<span class="u">UPDATE</span>' : o.t === 'new' ? '<span class="a">ADD</span>' : '<span class="d" style="text-decoration:none">REMOVE</span>', ref = o.r ? o.r.Ref_Nr : o.tpl.Ref_Nr, nowQ = o.old;
        h += `<tr><td>${lab}${o.why ? ' <span style="color:#64748b;font-size:11px">' + esc(o.why) + '</span>' : ''}</td><td>${o.r ? esc(o.r._id) : 'new'}</td><td>${esc(ref)}</td><td class="n">${o.pos ? 'P' + o.pos : '—'}</td><td class="n ${o.t === 'del' ? 'd' : ''}">${o.t === 'new' ? '—' : fmt(nowQ)}</td><td class="n">${o.t === 'new' ? '—' : fmt(nowQ / c.u, 2)}</td><td class="n"><b>${o.t === 'del' ? '—' : fmt(o.q)}</b></td><td class="n"><b>${o.t === 'del' ? '—' : fmt(o.q / c.u, 2)}</b></td></tr>`; });
      h += '</tbody></table>'; });
    h += '</div><div class="f"><label style="font-size:12.5px"><input type="checkbox" data-spl="ok"> I reviewed the changes above</label><span id="splMsg" style="font-size:12px;color:#64748b"></span><span style="flex:1"></span><button type="button" class="secondary small" data-spl="csv">⬇ Plan (CSV)</button><button type="button" class="ghost" data-spl="x">Cancel</button><button type="button" class="success" data-spl="go" disabled>✅ Confirm &amp; apply</button></div></div>';
    return h; }

  function csv(pl) { const q = v => '"' + String(v == null ? '' : v).replace(/"/g, '""') + '"', L = [['Rack', 'SKU', 'Batch', 'Action', 'Row', 'Reference', 'Position', 'Now pcs', 'New pcs', 'Units per pallet', 'New pallets'].join(',')]; pl.cases.filter(c => c.on).forEach(c => c.ops.forEach(o => L.push([c.g.rk, c.g.sku, c.g.batch, o.t, o.r ? o.r._id : 'new', o.r ? o.r.Ref_Nr : o.tpl.Ref_Nr, o.pos, o.old, o.t === 'del' ? '' : o.q, c.u, o.t === 'del' ? '' : Math.round(o.q / c.u * 1000) / 1000].map(q).join(',')))); dl('pallet_split_plan_' + P.date + '.csv', L.join('\r\n'), 'text/csv'); }
  function dl(name, text, type) { const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob(['﻿' + text], { type: type + ';charset=utf-8' })); a.download = name; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 500); }

  async function apply(pl, say) {
    const { token, ids, C, T, locIdCol } = P.ctx, sel = pl.cases.filter(c => c.on); if (!sel.length) throw new Error('No case is ticked.');
    const touched = sel.flatMap(c => c.ops.filter(o => o.r).map(o => ({ id: o.r._id, op: o.t, fields: o.r._raw }))); dl('pallet_split_backup_' + P.date + '_' + Date.now() + '.json', JSON.stringify({ made: new Date().toISOString(), by: typeof getCurrentUserValue === 'function' ? getCurrentUserValue() : '', list: LEDGER, rows: touched }, null, 1), 'application/json');
    const who = typeof getCurrentUserValue === 'function' ? getCurrentUserValue() : '', today = new Date().toLocaleDateString('en-GB'), note = ' · pallet split corrected ' + today + ' by ' + who + ' (rack total was repeated on every position)'; let n = 0, tot = sel.reduce((s, c) => s + c.ops.length, 0), done = { upd: 0, new: 0, del: 0 };
    for (const c of sel) { for (const o of c.ops.filter(o => o.t !== 'del')) { const plt = Math.round(o.q / c.u * 1000) / 1000;
        if (o.t === 'upd') { const f = {}; const put = (k, v) => { if (C[k]) f[C[k]] = v; }; put('Qty_Rcvd', o.q); put('Qty_Bal', o.q); put('PLT_Qty', plt); put('Remarks', (String(o.r.Remarks || '') + note).slice(0, 250)); if (o.r.PLT_Position === undefined || !o.r._pos) put('PLT_Position', o.pos); say('Updating ' + (++n) + ' / ' + tot); await updateItem(ids.siteId, ids.listId, o.r._id, f, token); done.upd++; }
        else { const t = o.tpl, f = {}, put = (k, v) => { if (C[k] && v !== undefined && v !== null && v !== '') f[C[k]] = v; }; ['Trans_Date', 'SKU_Code', 'SKU_Dtls', 'Batch_Code', 'Prod_Date', 'Expiry_Date', 'UOM_Desc', 'UOM_Base', 'User_Name', 'Ref_Nr', 'Trans_Type', 'Recevied_Trl_Nr', 'Location_Code', 'Storage_Location', 'PLT_Rack_Nr', 'Move_Mode', 'PLT_Base_Nr'].forEach(k => put(k, t[k]));
          put('Qty_Rcvd', o.q); put('Qty_Rlsd', 0); put('Qty_Bal', o.q); put('PLT_Position', o.pos); put('PLT_Qty', plt); if (C.Title && t.Title) f[C.Title] = String(t.Title) + '-P' + o.pos; put('Action_TimeStamp', new Date().toLocaleString('en-GB')); put('Remarks', ('Pallet position added by the pallet split correction' + note).slice(0, 250)); if (locIdCol && t._raw[locIdCol] != null && t._raw[locIdCol] !== '') f[locIdCol] = t._raw[locIdCol];
          say('Adding ' + (++n) + ' / ' + tot); await createItem(ids.siteId, ids.listId, f, token); done.new++; } }
      for (const o of c.ops.filter(o => o.t === 'del')) { say('Removing ' + (++n) + ' / ' + tot); await deleteItem(ids.siteId, ids.listId, o.r._id, token); done.del++; } }
    try { addActivity('upload', 'Stock count ' + P.date + ' pallet split fix: ' + done.upd + ' updated, ' + done.new + ' added, ' + done.del + ' removed'); } catch (e) { }
    return done; }

  async function open(date) {
    if (!(typeof isAdmin === 'function' && isAdmin())) return alert('Only administrators can use the pallet split fix.');
    P.date = date || P.date; let m = document.querySelector('#stcSpl'); if (m) m.remove(); m = document.createElement('div'); m.id = 'stcSpl'; m.innerHTML = '<div><div class="h"><b>🧮 Pallet split fix</b></div><div class="b" id="splBody">⏳ Reading the ledger… (nothing is changed)</div></div>'; document.body.appendChild(m);
    const draw = pl => { m.innerHTML = planHtml(pl); };
    const run = async d => { P.date = d; const r = await read(), pl = scan(r, P.date); P.plan = pl; draw(pl); };
    m.addEventListener('click', async e => { const b = e.target.closest('[data-spl]'); if (e.target === m && !P.busy) { m.remove(); return; } if (!b) return; const a = b.dataset.spl;
      if (a === 'x' && !P.busy) m.remove(); else if (a === 'on') { P.plan.cases[+b.dataset.ci].on = b.checked; } else if (a === 'ok') { const g = m.querySelector('[data-spl=go]'); if (g) g.disabled = !b.checked || !P.plan.cases.some(c => c.on) || P.busy; } else if (a === 'csv') csv(P.plan);
      else if (a === 'go') { if (P.busy) return; const msg = m.querySelector('#splMsg'), n = P.plan.cases.filter(c => c.on).length; if (!confirm('Apply the pallet split correction to ' + n + ' rack case(s)?\n\nA backup file of the changed rows is downloaded first. Removed rows cannot be restored from the app.')) return; P.busy = true; b.disabled = true;
        try { const r = await apply(P.plan, t => { msg.textContent = t; }); msg.style.color = '#059669'; msg.textContent = '✔ ' + r.upd + ' updated · ' + r.new + ' added · ' + r.del + ' removed — verifying…'; try { if (window.WMVX && WMVX.load) await WMVX.load(true); } catch (x) { } try { document.dispatchEvent(new CustomEvent('orbit-ledger-changed')); } catch (x) { } const rows = await read(), pl2 = scan(rows, P.date); P.plan = pl2; P.busy = false; draw(pl2); const mm = m.querySelector('#splMsg'); if (mm) { mm.style.color = pl2.cases.length ? '#b45309' : '#059669'; mm.textContent = pl2.cases.length ? '⚠ ' + pl2.cases.length + ' case(s) still found — review again.' : '✔ Done and verified — no case of ' + P.date + ' is left.'; } }
        catch (x) { P.busy = false; msg.style.color = '#b91c1c'; msg.textContent = '⚠ Stopped: ' + x.message + ' — re-open this window to see what is left (the backup file was already downloaded).'; } } });
    try { await run(P.date); } catch (e) { m.querySelector('#splBody').innerHTML = '⚠ ' + esc(e.message) + ' <button type="button" class="ghost small" onclick="document.querySelector(\'#stcSpl\').remove()">Close</button>'; }
  }
  window.STCSPL = { open, scan, spread };
})();
