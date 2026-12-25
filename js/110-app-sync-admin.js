/* ============================================================
   📲 APP SYNC SETTINGS (super administrator) — what the NFPC Warehouse Android app downloads
   • Saved in SharePoint App_Config_tbl › Title "AndroidSync" › Config_Value (JSON). The app reads it at every start-up.
   • Per list: download at start-up (yes/no) · Whole list / Newest N rows / Last N days of a date column ·
     Only the user's warehouse · order. Lists not ticked are downloaded only when a screen opens them (same rule).
   • Balance lists (stock movements, batches, rack history) must keep their whole history (or "my warehouse" only),
     otherwise the stock shown on the phone is wrong — the page warns.
   • SharePoint filters big lists (5 000+ items) only on INDEXED columns — the page shows the index status
     (the app still works without an index: it then reads the list and filters on the phone).
   ============================================================ */
(function () {
  'use strict';
  const Q = s => document.querySelector(s), esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const isSA = () => { try { return typeof isSuperAdmin === 'function' ? !!isSuperAdmin() : (typeof isAdmin === 'function' && !!isAdmin()); } catch (e) { return false; } };
  const ITEM = 'AndroidSync', LSK = 'orbit_appsync_v1';
  /* the lists the app uses (same order as the app's built-in list) */
  const DEF = ['LoginUserList', 'AppConfig_tbl', 'WHs_tbl', 'WHs_Assigment_tbl', 'WHs_Logistics_tbl', 'Regions_tbl', 'Stores_Locations_tbl', 'Items_WHs_Location_tbl', 'Task_Templates_tbl', 'Tasks_tbl',
    'Inventory_Item_List', 'UOM_tbl', 'Items_UOM_tbl', 'SKUs_Received_Batch_tbl', 'SKUs_Movements_Batch_tbl', 'Expired_Items_Receive_Header_tbl',
    'Store_Racks_Setup_tbl', 'Store_Inspection_Hdr_tbl', 'Store_Inspections_RowDtls_tbl', 'WH_Pick_Transit_tbl', 'In_Out_Bound_WHs_Orders_Chckrs_tbl',
    'Oasis_Prism_Upload_tbl', 'Milco_Bulk_Release_Data_tbl', 'GRV_Data_tbl', 'FEFO_Bulk_Lacnor_Data_tbl', 'Oasis_Truck_Returns_tbl', 'Route_Details_tbl', 'Oasis_Receive_Trucks_Hdr_tbl',
    'RMPM_Items_tbl', 'RMPM_Movements_tbl', 'RMPM_Receipts_tbl', 'RMPM_Pick_Tasks_tbl',
    'Forklift_Units_tbl', 'Trls_Units_tbl', 'Truck_List_tbl', 'Trls_Daily_Activity_tbl', 'Trls_Products_Ctgry_tbl', 'Vehicle_Mngmnt_tbl', 'Vehicles_Dtls_tbl',
    'Employees_tbl', 'Employees_RRF_History', 'OT_Approval_Hdr_tbl', 'OT_Staff_List_Data_Update_tbl', 'Mngmnt_Daily_Data_tbl', 'Btl_DC_Daily_tbl',
    'Daily_Meeting_Report_Data_tbl', 'Daily_Meeting_Report_MainCtgry_tbl', 'Daily_Meeting_Report_2ndCtgry_tbl', 'Daily_Meeting_Report_3rdCtgry_tbl',
    'Field_Visits_Observations_hdr_tbl', 'WHs_Facilities_Rqrmnt_tbl', 'Facilities_Dept_tbls', 'Facilities_Task_Ctgry_tbl', 'Facilities_Work_Scop_tbl',
    'Project_Reg_tbl', 'Project_Phases_tbl', 'Project_Updates_tbl', 'Project_Requests_tbl', 'WS_Jobs_tbl', 'WS_Part_Requests_tbl', 'WS_Spare_Parts_tbl'];
  /* stock is worked out by adding up all their records — a date range or "newest N" gives wrong balances */
  const BAL = new Set(['SKUs_Received_Batch_tbl', 'SKUs_Movements_Batch_tbl', 'RMPM_Movements_tbl', 'RMPM_Receipts_tbl', 'Store_Inspections_RowDtls_tbl', 'Store_Racks_Setup_tbl']);
  /* small set-up lists: keep whole */
  const MASTER = new Set(['LoginUserList', 'AppConfig_tbl', 'WHs_tbl', 'Regions_tbl', 'Stores_Locations_tbl', 'Inventory_Item_List', 'UOM_tbl', 'Items_UOM_tbl', 'RMPM_Items_tbl', 'Task_Templates_tbl', 'Forklift_Units_tbl', 'Trls_Units_tbl', 'Truck_List_tbl', 'Route_Details_tbl']);
  const rule0 = (n, i) => ({ n, on: true, mode: 'all', rows: 5000, dcol: '', days: 90, wh: false, whcol: '', ord: (i + 1) * 10 });
  const S = { rules: [], refreshMin: 30, at: '', by: '', siteLists: [], cols: {}, q: '', show: 'all', msg: '', busy: false, loaded: false, dirty: false };

  async function ctx() { const c = await tpCtx(); if (!c) throw new Error('sign in / Site URL is not ready'); return c; }
  async function cfgItem(c) { const its = await fetchAllItems(c.siteId, c.listId, c.token); return its.find(x => String((x.fields || {}).Title || '').trim() === ITEM); }

  async function load() {
    S.busy = true; S.msg = 'Reading…'; render();
    try {
      const c = await ctx(), it = await cfgItem(c);
      let j = null; if (it) { try { j = JSON.parse(String((it.fields || {}).Config_Value || '{}')); } catch (e) { } }
      if (j && Array.isArray(j.lists) && j.lists.length) { S.rules = j.lists.map((r, i) => Object.assign(rule0(r.n, i), r)); S.refreshMin = +j.refreshMin || 0; S.at = j.at || ''; S.by = j.by || ''; }
      else { S.rules = DEF.map(rule0); S.refreshMin = 30; S.at = ''; S.by = ''; }
      // all lists of the site, for "Add list"
      try {
        let url = `https://graph.microsoft.com/v1.0/sites/${c.siteId}/lists?$select=id,displayName,list&$top=999`, out = [];
        while (url) { const r = await fetchWithRetry(url, { headers: { Authorization: `Bearer ${c.token}` } }, 'site lists'); if (!r.ok) break; const d = await r.json(); out = out.concat(d.value || []); url = d['@odata.nextLink'] || ''; }
        S.siteLists = out.filter(l => !(l.list && l.list.hidden)).map(l => ({ id: l.id, n: l.displayName })).sort((a, b) => a.n.localeCompare(b.n));
      } catch (e) { }
      S.loaded = true; S.dirty = false; S.msg = '';
    } catch (e) { S.msg = '⚠ ' + e.message; }
    S.busy = false; render();
  }

  /* columns of a list (with the INDEXED flag) — read on demand */
  async function cols(n) {
    if (S.cols[n]) return S.cols[n];
    S.cols[n] = { loading: true, date: [], all: [] }; render();
    try {
      const c = await ctx(), sl = S.siteLists.find(l => l.n === n); let listId = sl && sl.id, siteId = c.siteId;
      if (!listId) { const r = await resolveIds(getGlobalSiteUrl(), n, c.token); listId = r.listId; siteId = r.siteId; }
      const r = await fetchWithRetry(`https://graph.microsoft.com/v1.0/sites/${siteId}/lists/${listId}/columns`, { headers: { Authorization: `Bearer ${c.token}` } }, 'columns');
      const d = await r.json(), v = (d.value || []).filter(x => !x.hidden && !/^(ContentType|Attachments|Edit|LinkTitle\w*|DocIcon|ItemChildCount|FolderChildCount|_\w+|AppAuthor|AppEditor|ComplianceAssetId)$/.test(x.name));
      S.cols[n] = { date: v.filter(x => x.dateTime).map(x => ({ n: x.name, d: x.displayName || x.name, ix: !!x.indexed })),
        all: v.map(x => ({ n: x.name, d: x.displayName || x.name, ix: !!x.indexed })) };
    } catch (e) { S.cols[n] = { err: e.message, date: [], all: [] }; }
    const r = S.rules.find(x => x.n === n);
    if (r) { const C = S.cols[n];
      if (r.mode === 'days' && !r.dcol && C.date.length) r.dcol = (C.date.find(x => /trans_?date/i.test(x.n)) || C.date.find(x => x.n === 'Created') || C.date[0]).n;
      if (r.wh && !r.whcol) { const w = C.all.find(x => /^\s*location_id\s*$/i.test(x.d) || /^location_id$/i.test(x.n)); if (w) r.whcol = w.n; } }
    render(); return S.cols[n];
  }

  async function save() {
    if (!isSA()) return;
    const bad = S.rules.filter(r => r.mode === 'days' && !r.dcol);
    if (bad.length) { S.msg = '⚠ Choose the date column for: ' + bad.map(r => r.n).join(', '); render(); return; }
    const badW = S.rules.filter(r => r.wh && !r.whcol);
    if (badW.length) { S.msg = '⚠ Choose the warehouse column for: ' + badW.map(r => r.n).join(', '); render(); return; }
    S.busy = true; S.msg = 'Saving…'; render();
    try {
      const by = (typeof getCurrentUserValue === 'function' ? getCurrentUserValue() : '') || (window.currentUser && currentUser.username) || '';
      const P = { v: 1, at: new Date().toISOString(), by, refreshMin: +S.refreshMin || 0,
        lists: S.rules.map(r => ({ n: r.n, on: !!r.on, mode: r.mode, rows: +r.rows || 0, dcol: r.dcol || '', days: +r.days || 0, wh: !!r.wh, whcol: r.whcol || '', ord: +r.ord || 0 })) };
      const val = JSON.stringify(P), c = await ctx(), ex = await cfgItem(c);
      if (ex) await updateItem(c.siteId, c.listId, ex.id, spCoerceFields(c.listId, { Config_Value: val }), c.token); else await createItem(c.siteId, c.listId, { Title: ITEM, Config_Value: val }, c.token);
      try { localStorage.setItem(LSK, val); } catch (e) { }
      S.at = P.at; S.by = by; S.dirty = false;
      S.msg = '✔ Saved — phones use the new settings at their next start-up or background refresh. Users can also tap Profile ▸ Download all data again.';
    } catch (e) { S.msg = '⚠ Could not save: ' + e.message; }
    S.busy = false; render();
  }

  const ixTag = (n, col) => { const C = S.cols[n]; if (!col || !C || C.loading) return ''; const x = (C.all || []).find(c => c.n === col); if (!x) return '<span class="as-w">column not found</span>';
    return x.ix ? '<span class="as-ok">✓ indexed</span>' : '<span class="as-w" title="List settings ▸ Indexed columns ▸ Create a new index">⚠ not indexed – filtered on the phone</span>'; };
  const sel = (r, k, opts, cur, ph) => `<select data-as="set" data-n="${esc(r.n)}" data-k="${k}"><option value="">${esc(ph)}</option>${opts.map(o => `<option value="${esc(o.n)}" ${o.n === cur ? 'selected' : ''}>${esc(o.d)}${o.ix ? ' ✓' : ''}</option>`).join('')}</select>`;

  function row(r) {
    const C = S.cols[r.n] || {}, bal = BAL.has(r.n), mas = MASTER.has(r.n), risky = bal && (r.mode !== 'all');
    const need = r.mode === 'days' || r.wh;
    if (need && !S.cols[r.n]) setTimeout(() => cols(r.n), 0);
    return `<tr class="${r.on ? '' : 'as-off'}">
      <td><input type="number" data-as="set" data-n="${esc(r.n)}" data-k="ord" value="${esc(r.ord)}" style="width:56px"></td>
      <td><label class="as-sw"><input type="checkbox" data-as="chk" data-n="${esc(r.n)}" data-k="on" ${r.on ? 'checked' : ''}> start-up</label></td>
      <td><b>${esc(r.n)}</b>${bal ? '<div class="as-tag as-bal">⚖ balance list – keep whole history</div>' : mas ? '<div class="as-tag">set-up list – keep whole</div>' : ''}${risky ? '<div class="as-w">⚠ stock on the phone will be wrong with this setting</div>' : ''}</td>
      <td><select data-as="set" data-n="${esc(r.n)}" data-k="mode"><option value="all" ${r.mode === 'all' ? 'selected' : ''}>Whole list</option><option value="rows" ${r.mode === 'rows' ? 'selected' : ''}>Newest N rows</option><option value="days" ${r.mode === 'days' ? 'selected' : ''}>Last N days</option></select></td>
      <td>${r.mode === 'rows' ? `<input type="number" min="1" data-as="set" data-n="${esc(r.n)}" data-k="rows" value="${esc(r.rows)}" style="width:86px"> rows`
        : r.mode === 'days' ? `<input type="number" min="1" data-as="set" data-n="${esc(r.n)}" data-k="days" value="${esc(r.days)}" style="width:64px"> days of ${C.loading ? '…' : C.err ? '<span class="as-w">' + esc(C.err) + '</span>' : sel(r, 'dcol', C.date || [], r.dcol, '— date column —')}<div>${ixTag(r.n, r.dcol)}</div>` : '<span class="as-mut">all records</span>'}</td>
      <td><label class="as-sw"><input type="checkbox" data-as="chk" data-n="${esc(r.n)}" data-k="wh" ${r.wh ? 'checked' : ''}> my warehouse</label>${r.wh ? `<div>${C.loading ? '…' : sel(r, 'whcol', C.all || [], r.whcol, '— warehouse column —')}</div><div>${ixTag(r.n, r.whcol)}</div>` : ''}</td>
      <td><button type="button" class="secondary" data-as="up" data-n="${esc(r.n)}" title="Move up">▲</button> <button type="button" class="secondary" data-as="dn" data-n="${esc(r.n)}" title="Move down">▼</button> <button type="button" class="secondary" data-as="del" data-n="${esc(r.n)}" title="Remove from the settings (the app then reads it whole, only when a screen opens it)">✕</button></td></tr>`;
  }

  function render() {
    const b = Q('#appsyncBody'); if (!b) return;
    if (!isSA()) { b.innerHTML = '<div style="padding:14px;color:#b91c1c">Only the super administrator can open this page.</div>'; return; }
    if (!S.loaded) { b.innerHTML = `<div style="padding:14px">${S.busy ? 'Reading…' : '<button type="button" class="success" data-as="load">Load the app sync settings</button>'}</div>`; return; }
    const rs = S.rules.slice().sort((a, z) => (+a.ord || 0) - (+z.ord || 0));
    const q = S.q.trim().toLowerCase();
    const vis = rs.filter(r => (!q || r.n.toLowerCase().includes(q)) && (S.show === 'all' || (S.show === 'on' && r.on) || (S.show === 'off' && !r.on) || (S.show === 'flt' && (r.mode !== 'all' || r.wh)) || (S.show === 'warn' && BAL.has(r.n) && r.mode !== 'all')));
    const tile = (n, l, c, f) => `<button type="button" data-as="show" data-f="${f}" style="border:1px solid ${S.show === f ? c : '#e2e8f0'};background:${S.show === f ? c + '18' : '#fff'};border-radius:12px;padding:10px 16px;min-width:130px;text-align:left;cursor:pointer"><div style="font-size:22px;font-weight:700;color:${c}">${n}</div><div style="font-size:12px;color:#475569">${l}</div></button>`;
    const nWarn = rs.filter(r => BAL.has(r.n) && r.mode !== 'all').length;
    const free = S.siteLists.filter(l => !S.rules.some(r => r.n === l.n));
    b.innerHTML = `
      <div style="display:flex;gap:10px;flex-wrap:wrap;margin-bottom:12px">${tile(rs.length, 'lists in the settings', '#334155', 'all')}${tile(rs.filter(r => r.on).length, '📲 downloaded at start-up', '#047857', 'on')}${tile(rs.filter(r => !r.on).length, 'only when a screen opens it', '#64748b', 'off')}${tile(rs.filter(r => r.mode !== 'all' || r.wh).length, '🔎 filtered (rows / days / warehouse)', '#4f46e5', 'flt')}${tile(nWarn, '⚠ balance lists not whole', nWarn ? '#b91c1c' : '#64748b', 'warn')}</div>
      <div style="border:1px solid #e2e8f0;border-radius:12px;padding:12px 16px;margin-bottom:12px;font-size:13px;color:#334155">
        The NFPC Warehouse Android app reads these settings at every start-up. <b>Start-up</b> lists are downloaded with the progress bar at the first login and refreshed in the background; the others only when a screen opens them. The rows rule applies in both cases.
        <div style="margin-top:6px;color:#64748b">⚖ Balance lists add up all records (stock, batches, rack positions) – keep them <b>Whole list</b>, use <b>my warehouse</b> to make them smaller. A date range is safe for history lists (trips, OT, daily data, inspections, tasks). SharePoint filters lists over 5 000 items only on <b>indexed</b> columns (List settings ▸ Indexed columns); without an index the phone reads the list and filters it itself.</div>
      </div>
      <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin-bottom:10px">
        <button type="button" class="success" data-as="save" ${S.busy ? 'disabled' : ''}>💾 Save settings${S.dirty ? ' •' : ''}</button>
        <button type="button" class="secondary" data-as="load" ${S.busy ? 'disabled' : ''}>⟳ Reload</button>
        <button type="button" class="secondary" data-as="defaults" ${S.busy ? 'disabled' : ''}>↺ Built-in list (all whole)</button>
        <label style="font-size:13px">Background refresh <select data-as="refresh"><option value="0" ${+S.refreshMin === 0 ? 'selected' : ''}>off</option>${[15, 30, 60, 120, 240].map(m => `<option value="${m}" ${+S.refreshMin === m ? 'selected' : ''}>every ${m} min</option>`).join('')}</select></label>
        <select data-as="add" style="min-width:240px"><option value="">＋ Add a list of the site…</option>${free.map(l => `<option value="${esc(l.n)}">${esc(l.n)}</option>`).join('')}</select>
        <input type="search" data-as="q" placeholder="Search list…" value="${esc(S.q)}" style="min-width:180px">
        <span style="font-size:12px;color:#64748b">Last saved: ${esc(S.at ? new Date(S.at).toLocaleString() : '— (built-in list in use)')}${S.by ? ' by ' + esc(S.by) : ''}</span>
      </div>
      <div class="whk-w" style="overflow:auto"><table class="whk-t" id="appsyncTbl"><thead><tr><th>Order</th><th>Download</th><th>List</th><th>Rows</th><th>Range</th><th>Warehouse</th><th></th></tr></thead><tbody>${vis.map(row).join('') || '<tr><td colspan="7" style="color:#64748b">No list matches.</td></tr>'}</tbody></table></div>`;
    const st = Q('#appsyncStatus'); if (st) st.textContent = S.msg || '';
    const qi = Q('#view-appsync input[data-as="q"]'); if (qi && S._qf) { qi.focus(); qi.setSelectionRange(qi.value.length, qi.value.length); }
  }

  const R = n => S.rules.find(r => r.n === n);
  document.addEventListener('click', e => {
    const v = Q('#view-appsync'); if (!v || !v.contains(e.target)) return; const t = e.target.closest('[data-as]'); if (!t || t.tagName === 'SELECT' || t.tagName === 'INPUT') return; const a = t.dataset.as;
    if (a === 'load') load(); else if (a === 'save') save();
    else if (a === 'show') { S.show = S.show === t.dataset.f ? 'all' : t.dataset.f; render(); }
    else if (a === 'defaults') { if (confirm('Replace the settings with the built-in list (all lists whole, at start-up)? Save afterwards to apply.')) { S.rules = DEF.map(rule0); S.refreshMin = 30; S.dirty = true; render(); } }
    else if (a === 'del') { S.rules = S.rules.filter(r => r.n !== t.dataset.n); S.dirty = true; render(); }
    else if (a === 'up' || a === 'dn') { const rs = S.rules.slice().sort((x, z) => x.ord - z.ord), i = rs.findIndex(r => r.n === t.dataset.n), j = a === 'up' ? i - 1 : i + 1; if (i < 0 || j < 0 || j >= rs.length) return; const o = rs[i].ord; rs[i].ord = rs[j].ord; rs[j].ord = o; if (rs[i].ord === rs[j].ord) rs[i].ord += a === 'up' ? -1 : 1; S.dirty = true; render(); }
  });
  document.addEventListener('change', e => {
    const v = Q('#view-appsync'); if (!v || !v.contains(e.target)) return; const t = e.target.closest('[data-as]'); if (!t) return; const a = t.dataset.as;
    if (a === 'refresh') { S.refreshMin = +t.value; S.dirty = true; render(); return; }
    if (a === 'add') { const n = t.value; if (!n || R(n)) return; S.rules.push(Object.assign(rule0(n, S.rules.length), { ord: Math.max(0, ...S.rules.map(r => +r.ord || 0)) + 10 })); S.dirty = true; render(); return; }
    const r = R(t.dataset.n); if (!r) return; const k = t.dataset.k;
    if (a === 'chk') { r[k] = t.checked; if (k === 'wh' && r.wh) cols(r.n); }
    else if (a === 'set') { r[k] = (k === 'rows' || k === 'days' || k === 'ord') ? +t.value : t.value;
      if (k === 'mode' && BAL.has(r.n) && r.mode !== 'all') S.msg = '⚠ ' + r.n + ' is a balance list – with "' + (r.mode === 'rows' ? 'Newest N rows' : 'Last N days') + '" the stock shown on the phone will be wrong. Keep "Whole list" (my warehouse is fine).';
      if (k === 'mode' && r.mode === 'days') cols(r.n); }
    S.dirty = true; render();
  });
  document.addEventListener('input', e => { const t = e.target; if (!t || t.dataset.as !== 'q' || !Q('#view-appsync') || !Q('#view-appsync').contains(t)) return; S.q = t.value; S._qf = true; render(); S._qf = false; });

  function css() { if (Q('style#appsyncCss')) return; const st = document.createElement('style'); st.id = 'appsyncCss';
    st.textContent = '#view-appsync .whk-t{width:100%;border-collapse:collapse;font-size:13px}#view-appsync .whk-t th{background:#eef2ff;color:#312e81;text-align:left;padding:8px 10px;border-bottom:1px solid #c7d2fe;font-weight:600;white-space:nowrap}#view-appsync .whk-t td{padding:7px 10px;border-bottom:1px solid #e2e8f0;vertical-align:top}#view-appsync tr.as-off td{opacity:.6}#view-appsync select,#view-appsync input[type=number],#view-appsync input[type=search]{padding:4px 6px;border:1px solid #cbd5e1;border-radius:8px;font-size:13px}#view-appsync .as-sw{display:flex;gap:6px;align-items:center;white-space:nowrap;cursor:pointer}#view-appsync .as-tag{font-size:11px;color:#64748b;margin-top:2px}#view-appsync .as-bal{color:#7c3aed;font-weight:600}#view-appsync .as-w{font-size:11px;color:#b45309}#view-appsync .as-ok{font-size:11px;color:#047857}#view-appsync .as-mut{color:#94a3b8}';
    document.head.appendChild(st); }
  function mount() {
    css();
    if (!Q('#view-appsync')) { const ref = Q('#view-updadm') || Q('#view-users'); const d = document.createElement('div'); d.className = 'view'; d.id = 'view-appsync';
      d.innerHTML = `<div class="card"><div class="card-header"><div class="card-title">📲 App sync settings <span class="text-sm" style="font-weight:400;">— what the NFPC Warehouse Android app downloads, and how much of each list</span></div></div><div id="appsyncStatus" style="font-size:12px;margin-bottom:6px;min-height:16px;color:var(--gray-600,#4b5563)"></div><div id="appsyncBody"></div></div>`;
      if (ref) ref.insertAdjacentElement('afterend', d); else (Q('.view') ? Q('.view').parentNode : document.body).appendChild(d); }
    if (!Q('.nav-item[data-view="appsync"]')) { const ref = Q('.nav-item[data-view="updadm"]') || Q('.nav-item[data-view="users"]'); if (ref) { const n = document.createElement('div'); n.className = 'nav-item'; n.dataset.view = 'appsync'; n.dataset.perm = 'users'; n.innerHTML = '<span class="icon">📲</span><span>App sync settings</span><span class="badge new">NEW</span>'; ref.insertAdjacentElement('afterend', n); } }
    try { if (typeof VIEW_META !== 'undefined' && !VIEW_META.appsync) VIEW_META.appsync = { title: 'App sync settings', sub: 'What the Android app downloads at start-up — whole list, newest rows, last days or my warehouse' }; } catch (e) { }
    try { const el = Q('.nav-item[data-view="appsync"]'); if (el && typeof navOrig !== 'undefined' && navOrig && !navMeta.appsync) { navMeta.appsync = { el, name: 'App sync settings' }; const g = navOrig.groups.find(x => x.items.includes('users')); if (g && !g.items.includes('appsync')) { const at = g.items.indexOf('updadm') >= 0 ? g.items.indexOf('updadm') : g.items.indexOf('users'); g.items.splice(at + 1, 0, 'appsync'); } navApply(true); } } catch (e) { }
    const nav = Q('.nav-item[data-view="appsync"]');
    if (nav) { nav.style.display = isSA() ? '' : 'none';
      if (!nav._as) { nav._as = 1; nav.addEventListener('click', () => { if (nav.classList.contains('locked')) return; document.querySelectorAll('.nav-item').forEach(n => n.classList.remove('active')); nav.classList.add('active'); document.querySelectorAll('.view').forEach(v => v.classList.remove('active')); const v = Q('#view-appsync'); if (v) v.classList.add('active'); try { Q('#topbarTitle').textContent = VIEW_META.appsync.title; Q('#topbarSub').textContent = VIEW_META.appsync.sub; } catch (e) { } render(); if (!S.loaded && !S.busy && isSA()) load(); }); } }
  }
  mount(); render();
  /* the menu item is shown to the super administrator only (re-checked after sign-in) */
  setInterval(() => { const nav = Q('.nav-item[data-view="appsync"]'); if (!nav) mount(); else nav.style.display = isSA() ? '' : 'none'; }, 4000);
  window.APPSYNC = { S, load, save, render };
})();
