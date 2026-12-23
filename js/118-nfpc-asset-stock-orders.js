/* ============================================================
   📦 NFPC ASSET STOCK & DRIVER ORDERS — the Power Apps (NFPC_WL_App_X) warehouse-stock screens that ORBIT did not have yet.
   Same SharePoint lists, same columns, same results as the Power App, so both can be used side by side during the move.
     📥 Receive   (Power App: scrN_Inventory_Receive_Form_Arla)   → Main_Inventory_Movements_tbl (Trans_Type 2, "Receive Stocks (+)")
     📤 Release   (Power App: scrN_Inventory_Release_Form_Arla)   → Alra_Inventory_Movements_tbl (Trans_Type 1, "Release Stocks (-)")
                  both also update Items_WHs_Location_tbl (Qty_Balance / Total_Rcvd_Qty / Total_Rlsd_Qty) and Inventory_Item_List (Bal_Qty / totals),
                  with the same signs as the Power App (receive: SKU +, warehouse −; release: SKU −, warehouse +).
                  Difference: the Power App updated the balances from the first line only; here every line updates its own item and warehouse.
     📊 Balances  (Power App: scrN_ItemsStockBalancesList_Arla)   → Items_WHs_Location_tbl by region (Regions_tbl)
     🚚 Driver orders (Power App: checker screens, order demand)  → In_Out_Bound_WHs_Orders_Chckrs_tbl grouped by driver / item for a pick date
     📒 Bulk ledger                                               → SKUs_Bulk_Movements_Batch_tbl (read-only, per SKU)
   The checkers' receive / release posting itself is ORBIT's 🧾 Stock Movement Entry and 🚚 Pick transit (same lists as the Power App).
   ============================================================ */
(function () {
  'use strict';
  const Q = s => document.querySelector(s), esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const VIEW = 'nfas', L = {
    rcvLog: 'Main_Inventory_Movements_tbl', rlsLog: 'Alra_Inventory_Movements_tbl', whs: 'Items_WHs_Location_tbl', item: 'Inventory_Item_List',
    arla: 'Aral_Items_tbl', uom: 'UOM_tbl', reg: 'Regions_tbl', ord: 'In_Out_Bound_WHs_Orders_Chckrs_tbl', bulk: 'SKUs_Bulk_Movements_Batch_tbl'
  };
  const num = v => { const n = Number(String(v == null ? '' : v).replace(/[,\s]/g, '')); return isFinite(n) ? n : 0; };
  const fmt = n => (Math.round(n * 100) / 100).toLocaleString();
  const pad = n => String(n).padStart(2, '0'), ymd = d => d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
  const day = v => { if (!v) return ''; const s = String(v); const m = s.match(/^(\d{4}-\d{2}-\d{2})T(\d{2}):/); if (m) { const d = new Date(s); return isNaN(d) ? m[1] : ymd(d); } return s.slice(0, 10); };
  const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const stamp = () => { const d = new Date(); return pad(d.getDate()) + '-' + MON[d.getMonth()] + '-' + d.getFullYear() + ' ' + pad(d.getHours()) + ':' + pad(d.getMinutes()) + ':' + pad(d.getSeconds()); };
  const user = () => { try { return getCurrentUserValue(); } catch (e) { return 'unknown'; } };
  const locId = () => { try { const a = String(currentUser && currentUser.locationId != null ? currentUser.locationId : '').split(/[,;\/\s]+/).filter(x => x && x !== '0'); return a.length ? num(a[0]) : null; } catch (e) { return null; } };
  const nat = (a, b) => String(a).localeCompare(String(b), undefined, { numeric: true });

  const S = { tab: 'rcv', busy: false, msg: '', bad: false, data: {}, ids: {},
    rcv: { date: ymd(new Date()), ref: '', lines: [], f: {} }, rls: { date: ymd(new Date()), ref: '', lines: [], f: {} },
    bal: { reg: '', q: '' }, ord: { date: ymd(new Date()), drv: '', q: '' }, blk: { q: '', from: ymd(new Date(Date.now() - 30 * 864e5)) } };
  const DK = k => 'nfas_' + k + '_' + ((currentUser && currentUser.id) || 'anon');
  const keep = () => { try { ['rcv', 'rls'].forEach(k => localStorage.setItem(DK(k), JSON.stringify({ date: S[k].date, ref: S[k].ref, lines: S[k].lines }))); } catch (e) {} };
  const restore = () => { try { ['rcv', 'rls'].forEach(k => { const o = JSON.parse(localStorage.getItem(DK(k)) || 'null'); if (o) Object.assign(S[k], o); }); } catch (e) {} };

  /* ---------- SharePoint ---------- */
  const tok = () => { const t = getGlobalAccessToken(), s = getGlobalSiteUrl(); if (!t || !s) throw new Error('Sign in with Microsoft first (no token / Site URL).'); return { t, s }; };
  async function ids(list) { if (S.ids[list]) return S.ids[list]; const { t, s } = tok(); return (S.ids[list] = await resolveIds(s, list, t)); }
  async function read(list, force) {
    if (!force && S.data[list]) return S.data[list];
    const I = await ids(list), items = await fetchAllItems(I.siteId, I.listId, tok().t, n => say('Reading ' + list + '… ' + n + ' rows'));
    return (S.data[list] = items.map(it => Object.assign({ ID: num(it.id) }, it.fields || {})));
  }
  const add = async (list, f) => { const I = await ids(list); return createItem(I.siteId, I.listId, f, tok().t); };
  const upd = async (list, id, f) => { const I = await ids(list); return updateItem(I.siteId, I.listId, id, f, tok().t); };

  function say(t, bad) { S.msg = t; S.bad = !!bad; const e = Q('#nfasMsg'); if (e) { e.textContent = t; e.className = 'status-msg ' + (bad ? 'error' : 'info'); e.style.display = t ? '' : 'none'; } }
  async function need(lists, force) { S.busy = true; render(); try { for (const l of lists) await read(l, force); say(''); } catch (e) { say('⚠ ' + e.message, 1); } finally { S.busy = false; render(); } }
  const NEEDS = { rcv: [L.arla, L.whs, L.uom, L.item], rls: [L.item, L.whs, L.uom], bal: [L.reg, L.whs], ord: [L.ord], blk: [L.bulk] };

  /* ---------- receive / release lines (same checks as the Power App: every field required) ---------- */
  const isR = k => k === 'rcv';
  const itemsFor = k => isR(k) ? (S.data[L.arla] || []).filter(r => r.Active !== false).map(r => ({ id: r.ID, code: r.Material_Code, desc: r.Material_Description }))
    : (S.data[L.item] || []).filter(r => String(r.Item_Ctgry || '') === 'Asset').map(r => ({ id: r.ID, code: r.ItemCode, desc: r.Item_Dtls }));
  const whsFor = id => (S.data[L.whs] || []).filter(r => num(r.Item_ID) === num(id));
  const uomFor = id => (S.data[L.uom] || []).filter(r => num(r.Item_ID) === num(id));
  function addLine(k) {
    const st = S[k], f = st.f, it = itemsFor(k).find(x => String(x.id) === String(f.item)), w = whsFor(f.item).find(x => String(x.ID) === String(f.whs)), u = uomFor(f.item).find(x => String(x.ID) === String(f.uom)), q = num(f.qty);
    if (!st.date || !f.type || !it || !w || !u || !(q > 0)) return say('All fields are required. Please complete them.', 1);
    const base = num(u.UOM_Base_Nr) || 1;
    st.lines.push({ rid: (crypto.randomUUID ? crypto.randomUUID() : String(Date.now()) + Math.random()), type: f.type, itemId: it.id, code: it.code, desc: it.desc, whsId: w.ID, whsDesc: w.WHs_Desc, uom: u.UOM_Desc, uomNr: base, qty: q, baseQty: base * q, ts: new Date().toISOString() });
    st.f = { type: f.type }; keep(); say(''); render();
  }
  async function post(k) {
    const st = S[k]; if (!st.lines.length) return say('There is no Records to be Posted!', 1);
    if (!st.ref.trim()) return say('Enter the reference number.', 1);
    if (!confirm((isR(k) ? 'Receive ' : 'Release ') + st.lines.length + ' line(s) and update the stock balances?')) return;
    S.busy = true; render(); let ok = 0; const errs = [];
    try {
      await read(L.item, true); await read(L.whs, true);   /* fresh balances, as the Power App read them at posting time */
      for (const ln of st.lines.slice()) {
        try {
          const sku = (S.data[L.item] || []).find(r => String(r.ItemCode) === String(ln.code)), wr = (S.data[L.whs] || []).find(r => num(r.ID) === num(ln.whsId));
          const pSku = sku ? num(sku.Bal_Qty) : 0, pWhs = wr ? num(wr.Qty_Balance) : 0, q = ln.baseQty, loc = locId();
          const f = { Title: ln.code, Item_Desc: ln.desc, Item_Code: ln.code, Entrd_QTY: ln.qty, Qty_UOM: ln.uomNr, Record_ID: st.ref.trim(), Trans_Date: st.date, Trans_TimeStamp: ln.ts,
            UOM: ln.uom, WHS_ID: ln.whsDesc, WHs_Code: ln.whsId, User_Name: user(), Prvs_Bal_SKU: pSku, Prvs_Bal_WHs: pWhs, ItemID: ln.itemId };
          if (loc != null) f.Location_ID = loc;
          if (isR(k)) Object.assign(f, { ItemRcv_Qty: q, ItemReleased_Qty: 0, Trans_Type: 2, ItemChng_Qty: q, Trans_Type_Indc: 'Receive Stocks (+)', New_Bal_SKU: pSku + q, New_Bal_WHs: pWhs - q });
          else Object.assign(f, { ItemRcv_Qty: 0, ItemReleased_Qty: q, Trans_Type: 1, ItemChng_Qty: -q, Trans_Type_Indc: 'Release Stocks (-)', New_Bal_SKU: pSku - q, New_Bal_WHs: pWhs + q });
          await add(isR(k) ? L.rcvLog : L.rlsLog, f);
          const ts = user() + ' | ' + stamp();
          if (wr) { const w = isR(k) ? { Qty_Balance: pWhs - q, Total_Rcvd_Qty: num(wr.Total_Rcvd_Qty) + q } : { Qty_Balance: pWhs + q, Total_Rlsd_Qty: num(wr.Total_Rlsd_Qty) + q }; w.Last_Action_TimeStamp = ts; await upd(L.whs, wr.ID, w); Object.assign(wr, w); }
          if (sku) { const s = isR(k) ? { Bal_Qty: pSku + q, Total_Rcvd_Qty: num(sku.Total_Rcvd_Qty) + q } : { Bal_Qty: pSku - q, Total_Rlsd_Qty: num(sku.Total_Rlsd_Qty) + q }; await upd(L.item, sku.ID, s); Object.assign(sku, s); }
          else errs.push(ln.code + ': not in Inventory_Item_List, so its SKU balance was not updated');
          st.lines.splice(st.lines.indexOf(ln), 1); ok++; keep();
        } catch (e) { errs.push(ln.code + ': ' + e.message); }
      }
      if (!st.lines.length) st.ref = ''; keep();
      say(errs.length ? '⚠ ' + ok + ' line(s) posted · ' + errs.join(' · ') : '✔ ' + ok + ' line(s) posted and the balances updated.', !!errs.length);
      try { addActivity && addActivity(isR(k) ? 'Asset receive' : 'Asset release', ok + ' line(s)'); } catch (e) {}
    } catch (e) { say('⚠ ' + e.message, 1); } finally { S.busy = false; render(); }
  }

  /* ---------- drawing ---------- */
  const opt = (v, t, sel) => `<option value="${esc(v)}"${String(v) === String(sel) ? ' selected' : ''}>${esc(t)}</option>`;
  const fg = (lab, html) => `<div class="form-group" style="margin:0;min-width:150px;flex:1">${lab ? `<label>${lab}</label>` : ''}${html}</div>`;
  const table = (head, rows, empty) => `<div style="overflow:auto;border:1px solid var(--border,#e2e8f0);border-radius:10px;margin:8px 0;max-height:60vh"><table class="nfas-t"><thead><tr>${head.map(h => `<th>${h}</th>`).join('')}</tr></thead><tbody>${rows.length ? rows.join('') : `<tr><td colspan="${head.length}" style="text-align:center;color:#64748b;padding:14px">${empty}</td></tr>`}</tbody></table></div>`;
  function entryHtml(k) {
    const st = S[k], f = st.f, its = itemsFor(k), ws = f.item ? whsFor(f.item) : [], us = f.item ? uomFor(f.item) : [];
    const sum = st.lines.reduce((a, l) => a + l.baseQty, 0);
    return `<div class="nfas-row">${fg('Transaction date', `<input type="date" data-k="${k}" data-f="date" value="${esc(st.date)}">`)}${fg('Reference no.', `<input type="text" data-k="${k}" data-f="ref" value="${esc(st.ref)}" placeholder="Ref. / DN no.">`)}</div>
      <div class="nfas-sec"><h4>${isR(k) ? '📥 Add a receipt line' : '📤 Add a release line'}</h4><div class="nfas-row">
        ${fg('Type', `<select data-k="${k}" data-l="type"><option value="">— choose —</option>${['Region', 'Dept.'].map(x => opt(x, x, f.type)).join('')}</select>`)}
        ${fg('Item', `<select data-k="${k}" data-l="item"><option value="">— choose item (${its.length}) —</option>${its.sort((a, b) => nat(a.code, b.code)).map(x => opt(x.id, x.code + ' · ' + x.desc, f.item)).join('')}</select>`)}
        ${fg('Warehouse', `<select data-k="${k}" data-l="whs" ${f.item ? '' : 'disabled'}><option value="">${f.item ? (ws.length ? '— choose —' : 'no warehouse set up for this item') : 'choose the item first'}</option>${ws.map(x => opt(x.ID, (x.WHs_Desc || 'WH ' + x.WH_ID) + ' · bal ' + fmt(num(x.Qty_Balance)), f.whs)).join('')}</select>`)}
        ${fg('UOM', `<select data-k="${k}" data-l="uom" ${f.item ? '' : 'disabled'}><option value="">${f.item ? (us.length ? '— choose —' : 'no UOM for this item') : '—'}</option>${us.map(x => opt(x.ID, x.UOM_Desc + ' (×' + (num(x.UOM_Base_Nr) || 1) + ')', f.uom)).join('')}</select>`)}
        ${fg('Quantity', `<input type="number" inputmode="decimal" min="0" step="any" data-k="${k}" data-l="qty" value="${esc(f.qty || '')}">`)}
        <button type="button" class="primary" data-a="add" data-k="${k}" style="align-self:flex-end">➕ Add</button></div></div>
      ${table(['Type', 'Item', 'Warehouse', 'Qty', 'UOM', 'Base qty', ''], st.lines.map((l, i) => `<tr><td>${esc(l.type)}</td><td><b>${esc(l.code)}</b><br><span class="nfas-h">${esc(l.desc)}</span></td><td>${esc(l.whsDesc)}</td><td class="c">${fmt(l.qty)}</td><td>${esc(l.uom)}</td><td class="c">${fmt(l.baseQty)}</td><td><button type="button" class="secondary small" data-a="del" data-k="${k}" data-i="${i}">✕</button></td></tr>`), 'No lines yet — add them above.')}
      <div class="nfas-row" style="align-items:center"><span class="nfas-h">${st.lines.length} line(s) · ${fmt(sum)} base units</span><span style="flex:1"></span>
        <button type="button" class="secondary" data-a="clear" data-k="${k}" ${st.lines.length ? '' : 'disabled'}>Clear</button>
        <button type="button" class="primary" data-a="post" data-k="${k}" ${st.lines.length && !S.busy ? '' : 'disabled'}>${isR(k) ? '✅ Post receipt' : '✅ Post release'}</button></div>`;
  }
  function balHtml() {
    const regs = (S.data[L.reg] || []).slice().sort((a, b) => nat(a.Title, b.Title)), b = S.bal, w = (S.data[L.whs] || []).filter(r => !b.reg || num(r.WH_ID) === num(b.reg));
    const q = b.q.toLowerCase(), rows = w.filter(r => !q || [r.Item_Desc, r.WHs_Desc, r.Title].join(' ').toLowerCase().includes(q)).sort((x, y) => nat(x.Item_Desc, y.Item_Desc));
    const tot = rows.reduce((a, r) => a + num(r.Qty_Balance), 0);
    return `<div class="nfas-row">${fg('Region', `<select data-f="reg"><option value="">All regions</option>${regs.map(r => opt(r.ID, r.Title || ('Region ' + r.ID), b.reg)).join('')}</select>`)}${fg('Search', `<input type="search" data-f="balq" value="${esc(b.q)}" placeholder="Item or warehouse">`)}</div>
      ${table(['Item', 'Warehouse', 'Balance', 'Received', 'Released', 'Last action'], rows.map(r => `<tr><td>${esc(r.Item_Desc || r.Title)}</td><td>${esc(r.WHs_Desc)}</td><td class="c"><b>${fmt(num(r.Qty_Balance))}</b></td><td class="c">${fmt(num(r.Total_Rcvd_Qty))}</td><td class="c">${fmt(num(r.Total_Rlsd_Qty))}</td><td class="nfas-h">${esc(r.Last_Action_TimeStamp)}</td></tr>`), 'No balances for this region.')}
      <div class="nfas-h">${rows.length} line(s) · total balance ${fmt(tot)}</div>`;
  }
  /* order list columns (imported from Excel): field_31 Scheduled Pick Date · field_55 Driver Code · field_56 Driver Name · field_7 2nd Item Number · field_8 Description 1 · field_9 Quantity · field_10 UOM · field_36 Promised Delivery Date · field_59 Trip */
  function ordHtml() {
    const o = S.ord, all = S.data[L.ord] || [], dated = all.filter(r => day(r.field_31) === o.date);
    const drv = new Map(); dated.forEach(r => { const n = String(r.field_56 || '').trim() || '(no driver)'; drv.set(n, (drv.get(n) || 0) + 1); });
    const sel = dated.filter(r => !o.drv || (String(r.field_56 || '').trim() || '(no driver)') === o.drv), g = new Map();
    sel.forEach(r => { const k = [r.field_56, r.field_7, r.field_10].join('|'); const x = g.get(k) || g.set(k, { drv: r.field_56 || '', code: r.field_55 || '', item: r.field_7 || '', desc: r.field_8 || '', uom: r.field_10 || '', del: day(r.field_36), trip: r.field_59 || '', qty: 0, n: 0 }).get(k); x.qty += num(r.field_9); x.n++; });
    const q = o.q.toLowerCase(), rows = [...g.values()].filter(x => !q || [x.item, x.desc, x.drv].join(' ').toLowerCase().includes(q)).sort((a, b) => nat(a.drv, b.drv) || nat(a.item, b.item));
    return `<div class="nfas-row">${fg('Scheduled pick date', `<input type="date" data-f="odate" value="${esc(o.date)}">`)}${fg('Driver', `<select data-f="odrv"><option value="">All drivers (${drv.size})</option>${[...drv.keys()].sort(nat).map(n => opt(n, n + ' · ' + drv.get(n) + ' line(s)', o.drv)).join('')}</select>`)}${fg('Search', `<input type="search" data-f="oq" value="${esc(o.q)}" placeholder="Item or driver">`)}</div>
      ${table(['Driver', 'Item', 'Description', 'Total qty', 'UOM', 'Delivery', 'Order lines'], rows.map(x => `<tr><td>${esc(x.drv)}<br><span class="nfas-h">${esc(x.code)}${x.trip ? ' · trip ' + esc(x.trip) : ''}</span></td><td><b>${esc(x.item)}</b></td><td>${esc(x.desc)}</td><td class="c"><b>${fmt(x.qty)}</b></td><td>${esc(x.uom)}</td><td>${esc(x.del)}</td><td class="c">${x.n}</td></tr>`), all.length ? 'No orders for this date' + (o.drv ? ' and driver' : '') + '.' : 'No orders loaded.')}
      <div class="nfas-h">✔ ${rows.length} product(s) · ${fmt(rows.reduce((a, x) => a + x.qty, 0))} units for ${esc(o.date)}. Pick and release them in 🧾 Stock Movement Entry or 🚚 Pick transit.</div>`;
  }
  function blkHtml() {
    const b = S.blk, q = b.q.toLowerCase(), rows = (S.data[L.bulk] || []).filter(r => (!b.from || day(r.Trans_Date) >= b.from) && (!q || [r.SKU_Code, r.SKU_Dtls, r.Batch_Code, r.Ref_Nr].join(' ').toLowerCase().includes(q))).sort((x, y) => (y.ID || 0) - (x.ID || 0)).slice(0, 500);
    return `<div class="nfas-row">${fg('From date', `<input type="date" data-f="bfrom" value="${esc(b.from)}">`)}${fg('Search', `<input type="search" data-f="bq" value="${esc(b.q)}" placeholder="SKU, batch or reference">`)}</div>
      ${table(['Date', 'Type', 'Ref.', 'SKU', 'Batch', 'Rcvd', 'Rlsd', 'Bal', 'UOM', 'SKU bal.', 'By'], rows.map(r => `<tr><td>${esc(day(r.Trans_Date))}</td><td>${esc(r.Trans_Type)}</td><td>${esc(r.Ref_Nr)}</td><td><b>${esc(r.SKU_Code)}</b><br><span class="nfas-h">${esc(r.SKU_Dtls)}</span></td><td>${esc(r.Batch_Code)}</td><td class="c">${fmt(num(r.Qty_Rcvd))}</td><td class="c">${fmt(num(r.Qty_Rlsd))}</td><td class="c">${fmt(num(r.Qty_Bal))}</td><td>${esc(r.UOM_Desc)}</td><td class="c">${fmt(num(r.SKU_Crnt_Bal))}</td><td class="nfas-h">${esc(r.User_Name)}<br>${esc(r.Action_TimeStamp)}</td></tr>`), 'No bulk movements in this period.')}
      <div class="nfas-h">${rows.length} movement(s)${rows.length === 500 ? ' (newest 500 — narrow the search)' : ''}</div>`;
  }
  const TABS = [['rcv', '📥 Receive'], ['rls', '📤 Release'], ['bal', '📊 Balances'], ['ord', '🚚 Driver orders'], ['blk', '📒 Bulk ledger']];
  function render() {
    const v = Q('#view-' + VIEW); if (!v) return; const box = v.querySelector('#nfasBody'); if (!box) return;
    v.querySelectorAll('[data-tab]').forEach(b => b.classList.toggle('on', b.dataset.tab === S.tab));
    const loaded = NEEDS[S.tab].every(l => S.data[l]);
    box.innerHTML = S.busy && !loaded ? '<div class="nfas-h" style="padding:18px">⏳ Reading SharePoint…</div>' : !loaded ? '<div class="nfas-h" style="padding:18px">Press 🔄 Refresh to read the data.</div>'
      : S.tab === 'bal' ? balHtml() : S.tab === 'ord' ? ordHtml() : S.tab === 'blk' ? blkHtml() : entryHtml(S.tab);
    say(S.msg, S.bad);
  }
  function open(tab) { if (tab) S.tab = tab; render(); if (!NEEDS[S.tab].every(l => S.data[l])) need(NEEDS[S.tab], false); }
  function bind(v) {
    if (v._nf) return; v._nf = 1;
    v.addEventListener('click', e => { const t = e.target.closest('button'); if (!t) return;
      if (t.dataset.tab) return open(t.dataset.tab);
      const a = t.dataset.a, k = t.dataset.k;
      if (a === 'refresh') need(NEEDS[S.tab], true);
      else if (a === 'add') addLine(k);
      else if (a === 'del') { S[k].lines.splice(+t.dataset.i, 1); keep(); render(); }
      else if (a === 'clear') { if (confirm('Clear all lines?')) { S[k].lines = []; keep(); render(); } }
      else if (a === 'post') post(k);
      else if (a === 'csv') csv(); });
    const onIn = e => { const t = e.target, k = t.dataset.k;
      if (k && t.dataset.f) { S[k][t.dataset.f] = t.value; keep(); return; }
      if (k && t.dataset.l) { const f = S[k].f; f[t.dataset.l] = t.value; if (t.dataset.l === 'item') { f.whs = ''; f.uom = ''; const ws = whsFor(t.value), us = uomFor(t.value); if (ws.length === 1) f.whs = String(ws[0].ID); if (us.length === 1) f.uom = String(us[0].ID); render(); } return; }
      const m = { reg: ['bal', 'reg'], balq: ['bal', 'q'], odate: ['ord', 'date'], odrv: ['ord', 'drv'], oq: ['ord', 'q'], bfrom: ['blk', 'from'], bq: ['blk', 'q'] }[t.dataset.f];
      if (m) { S[m[0]][m[1]] = t.value; if (t.dataset.f === 'odate') S.ord.drv = ''; if (e.type === 'change' || t.type === 'search') { const p = t.selectionStart; render(); if (t.type === 'search') { const n = v.querySelector(`[data-f="${t.dataset.f}"]`); if (n) { n.focus(); try { n.setSelectionRange(p, p); } catch (x) {} } } } } };
    v.addEventListener('change', onIn); v.addEventListener('input', e => { if (e.target.type === 'search' || e.target.dataset.l === 'qty' || e.target.dataset.f === 'ref') onIn(e); });
  }
  function csv() {
    const tb = Q('#view-' + VIEW + ' table.nfas-t'); if (!tb) return; const rows = [...tb.querySelectorAll('tr')].map(tr => [...tr.children].map(td => '"' + td.innerText.replace(/\n/g, ' ').replace(/"/g, '""') + '"').join(','));
    const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob(['\ufeff' + rows.join('\r\n')], { type: 'text/csv' })); a.download = 'NFPC_' + S.tab + '_' + ymd(new Date()) + '.csv'; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 2000);
  }

  const css = document.createElement('style'); css.textContent = `
#view-${VIEW} .nfas-tabs{display:flex;gap:6px;flex-wrap:wrap;margin:4px 0 10px}#view-${VIEW} .nfas-tabs button{border:1px solid var(--border,#e2e8f0);background:var(--card,#fff);color:inherit;border-radius:999px;padding:7px 14px;font-size:13px;cursor:pointer}
#view-${VIEW} .nfas-tabs button.on{background:var(--brand,#1f4e78);color:#fff;border-color:transparent}
#view-${VIEW} .nfas-row{display:flex;flex-wrap:wrap;gap:12px;align-items:flex-end;margin:8px 0}#view-${VIEW} .nfas-sec{border:1px solid var(--border,#e2e8f0);border-radius:12px;padding:10px 14px;margin:10px 0}#view-${VIEW} .nfas-sec h4{margin:0 0 4px;font-size:14px}
#view-${VIEW} .nfas-h{color:var(--gray-600,#64748b);font-size:12px}#view-${VIEW} table.nfas-t{width:100%;border-collapse:collapse;font-size:13px}
#view-${VIEW} .nfas-t th{background:var(--brand-light,#eef2fb);text-align:left;padding:7px 6px;font-size:12px;white-space:nowrap;position:sticky;top:0}#view-${VIEW} .nfas-t td{padding:6px;border-top:1px solid var(--border,#e2e8f0);vertical-align:top}
#view-${VIEW} .nfas-t td.c{text-align:right;white-space:nowrap;font-variant-numeric:tabular-nums}body.dark #view-${VIEW} .nfas-t th{background:#1e293b}
@media(max-width:640px){#view-${VIEW} .nfas-row .form-group{min-width:100%!important}#view-${VIEW} .nfas-t{font-size:12px}}`;
  document.head.appendChild(css);

  function mount() {
    if (!Q('#view-' + VIEW)) { const ref = Q('#view-smv'), d = document.createElement('div'); d.className = 'view'; d.id = 'view-' + VIEW;
      d.innerHTML = `<div class="card"><div class="card-header"><div class="card-title">📦 Asset Stock &amp; Driver Orders <span class="text-sm" style="font-weight:400;">— the NFPC Power App warehouse screens, on the same SharePoint lists</span></div><div class="btn-row"><button class="secondary small" type="button" data-a="refresh">🔄 Refresh</button><button class="secondary small" type="button" data-a="csv">📊 CSV</button></div></div>
        <div class="nfas-tabs">${TABS.map(t => `<button type="button" data-tab="${t[0]}">${t[1]}</button>`).join('')}</div><div id="nfasMsg" class="status-msg info" style="display:none"></div><div id="nfasBody"></div></div>`;
      if (ref) ref.insertAdjacentElement('afterend', d); else (Q('.view') ? Q('.view').parentElement : document.body).appendChild(d); }
    if (!Q('.nav-item[data-view="' + VIEW + '"]')) { const ref = Q('.nav-item[data-view="smv"]'); if (ref) { const n = document.createElement('div'); n.className = 'nav-item'; n.dataset.view = VIEW; n.dataset.perm = 'uploader'; n.innerHTML = '<span class="icon">📦</span><span>Asset Stock &amp; Orders</span><span class="badge new">NEW</span>'; ref.insertAdjacentElement('afterend', n); } }
    try { const el = Q('.nav-item[data-view="' + VIEW + '"]'); if (el && typeof navOrig !== 'undefined' && navOrig && !navMeta[VIEW]) { navMeta[VIEW] = { el, name: 'Asset Stock & Orders' }; const g = navOrig.groups.find(x => x.items.includes('smv')); if (g && !g.items.includes(VIEW)) g.items.splice(g.items.indexOf('smv') + 1, 0, VIEW); navApply(true); } } catch (e) {}
    const nav = Q('.nav-item[data-view="' + VIEW + '"]'); if (nav && !nav._fe) { nav._fe = 1; try { VIEW_META[VIEW] = { title: 'Asset Stock & Driver Orders', sub: 'Receive and release asset stock, balances by region, driver orders and the bulk ledger' }; } catch (e) {}
      nav.addEventListener('click', () => { if (nav.classList.contains('locked')) return; document.querySelectorAll('.nav-item').forEach(n => n.classList.remove('active')); nav.classList.add('active'); document.querySelectorAll('.view').forEach(x => x.classList.remove('active')); const v = Q('#view-' + VIEW); if (v) v.classList.add('active'); try { Q('#topbarTitle').textContent = VIEW_META[VIEW].title; Q('#topbarSub').textContent = VIEW_META[VIEW].sub; } catch (e) {} restore(); open(); }); }
    const v = Q('#view-' + VIEW); if (v) bind(v);
  }
  window.NFAS = { open, S, mount };
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', () => setTimeout(mount, 0)); else setTimeout(mount, 0);
})();
