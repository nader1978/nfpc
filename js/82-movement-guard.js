/* ============================================================
   📍 MOVEMENT GUARD — no stock movement is saved without its full location
   Applies to EVERY section that saves through ORBIT (desktop + mobile web): WHs Movements, Stock Movement Entry,
   FOC release, Pick transit, Pallet relocation, mobile put-away / move, RMPM …  — checked at the single save point
   (createItem / updateItem), so a new screen is covered automatically.
   Rules, by the columns the list has:
     · FEFO movements (Location_Code + Storage_Location + PLT_Position, e.g. SKUs_Movements_Batch_tbl):
         rack code (Location_Code), location (Storage_Location) and pallet position (PLT_Position) are required
         (PLT_Position is not required for Move_Mode = Bulk). PLT_Rack_Nr / Storage_Location are filled from the rack
         setup when only the rack code is given, and the rack code is found from Storage_Location + PLT_Rack_Nr.
     · Pick transit (Location_Code + Rack_Code + PLT_Position): all three required.
     · RMPM movements (Item_Code + Location with Qty_In / Qty_Out): the location / bin is required.
   A row that is still missing something is refused with a clear message — nothing is written.
   ============================================================ */
(function () {
  'use strict';
  const COLQ = new Map();
  const blank = v => v == null || String(v).trim() === '' || (typeof v === 'number' && !isFinite(v));
  const has = (o, k) => Object.prototype.hasOwnProperty.call(o, k);
  async function cols(siteId, listId, token) { let T = (window.SP_COLT || {})[listId]; if (T) return T; if (typeof fetchColumns !== 'function') return null; for (let i = 0; i < 2 && !T; i++) { try { await fetchColumns(siteId, listId, token); } catch (e) {} T = (window.SP_COLT || {})[listId]; } return T || null; }   /* a failed look-up is never remembered */
  async function racks() { try { if (typeof SRK !== 'undefined' && !SRK.ok && !SRK.loading && typeof srkLoad === 'function') await Promise.race([srkLoad(), new Promise(r => setTimeout(r, 12000))]); } catch (e) {} }
  const shaped = f => !!f && typeof f === 'object' && has(f, 'SKU_Code') && has(f, 'Batch_Code') && (has(f, 'Qty_Rcvd') || has(f, 'Qty_Rlsd')) && !has(f, 'Rack_Code');
  const find = c => { try { return typeof srkFind === 'function' ? srkFind(c) : null; } catch (e) { return null; } };
  const label = f => [f.SKU_Code || f.Item_Code || f.RM_Code || '', f.Batch_Code || f.Lot_No || ''].filter(Boolean).join(' / ');
  function fail(f, miss, where) { const e = new Error('📍 Not saved — ' + (label(f) ? label(f) + ': ' : '') + 'missing ' + miss.join(', ') + '. Every stock movement needs ' + where + '.'); e.movGuard = true; try { if (typeof orbAlert === 'function') orbAlert(e.message, 'error', { title: '📍 Movement not saved — location details missing' }); } catch (x) { } throw e; }
  async function checkLoc(siteId, listId, fields, token, isUpdate) {
    if (!fields || typeof fields !== 'object') return fields;
    let T = await cols(siteId, listId, token);
    if (!T) { if (!isUpdate && shaped(fields)) T = { PLT_Position: 1, Storage_Location: 1, PLT_Rack_Nr: 1, Location_Code: has(fields, 'Location_Code') ? 1 : 0 }; else return fields; }   /* columns not readable → a row that looks like a ledger row is still checked */
    const out = Object.assign({}, fields), qty = ['Qty_Rcvd', 'Qty_Rlsd', 'Qty', 'Quantity', 'Qty_In', 'Qty_Out', 'Qty_Moved'].some(k => has(out, k));
    /* ---- FEFO movements ---- */
    if (T.PLT_Position && T.Storage_Location && (T.Location_Code || T.PLT_Rack_Nr)) { const LC = !!T.Location_Code && !T.PLT_Rack_Nr;   /* the rack is identified by Storage_Location + PLT_Rack_Nr + PLT_Position — a ledger entry never holds the Location_Code (only a legacy list without a rack-no. column still does) */
      if (!isUpdate && !qty && !has(out, 'SKU_Code') && !has(out, 'Batch_Code')) return fields;   /* every new ledger row is checked */
      if (isUpdate && !['Location_Code', 'Storage_Location', 'PLT_Rack_Nr', 'PLT_Position'].some(k => has(out, k))) return fields;   /* an update that does not touch the location */
      await racks();
      if (blank(out.Location_Code)) { const s = String(out.Storage_Location || '').trim(), n = String(out.PLT_Rack_Nr || '').trim();
        if (s && find(s)) out.Location_Code = find(s).code;   /* mobile rows: the rack code is in Storage_Location */
        else if (s && n && window.WMVX && WMVX.resolveLoc) { try { const q = WMVX.resolveLoc(out); if (q && q.lc && find(q.lc)) out.Location_Code = q.lc; } catch (e) {} } }
      const rk = !blank(out.Location_Code) ? find(out.Location_Code) : null;
      const slRack = !blank(out.Storage_Location) && !!find(out.Storage_Location);   /* mobile rows keep the rack code in Storage_Location — leave them as they are */
      if (slRack && T.PLT_Rack_Nr && blank(out.PLT_Rack_Nr)) { const r2 = find(out.Storage_Location); if (r2 && r2.r3d) out.PLT_Rack_Nr = r2.r3d; }
      if (rk && !slRack) { if (blank(out.Storage_Location)) out.Storage_Location = rk.loc || ''; if (T.PLT_Rack_Nr && blank(out.PLT_Rack_Nr) && rk.r3d) out.PLT_Rack_Nr = rk.r3d; }
      if (!LC) { const code = !blank(out.Location_Code) ? out.Location_Code : ''; delete out.Location_Code;   /* the column does not exist in this list */
        if (isUpdate && !['Storage_Location', 'PLT_Rack_Nr', 'PLT_Position'].some(k => has(out, k))) return out; const m = [];
        if ((!isUpdate || has(out, 'Storage_Location')) && blank(out.Storage_Location)) m.push('location (Storage_Location)');
        if ((!isUpdate || has(out, 'PLT_Rack_Nr')) && blank(out.PLT_Rack_Nr)) m.push('rack no. (PLT_Rack_Nr)');
        if ((!isUpdate || has(out, 'PLT_Position')) && !(Number(String(out.PLT_Position == null ? '' : out.PLT_Position).replace(/\D/g, '')) > 0)) m.push('pallet position (PLT_Position)');
        if (code && typeof SRK !== 'undefined' && SRK.ok && !rk) m.push('a rack that exists in the rack setup (“' + code + '” not found)');
        if (m.length) fail(out, m, 'a location (Storage_Location), a rack no. (PLT_Rack_Nr) and a pallet position (PLT_Position)');
        if (!isUpdate && T.Location_ID && blank(out.Location_ID)) { const v = (typeof locOne === 'function' && locOne()) || (rk && rk.locId ? String(rk.locId).replace(/\.0+$/, '') : ''); if (v && v !== '0') out.Location_ID = isNaN(+v) ? v : +v; }   /* the Location ID of the entry = the location of the user who makes it */
        return out; }
      if (isUpdate) { const m = []; if (has(out, 'Location_Code') && blank(out.Location_Code)) m.push('rack code'); if (has(out, 'Storage_Location') && blank(out.Storage_Location)) m.push('location'); if (has(out, 'PLT_Rack_Nr') && T.PLT_Rack_Nr && blank(out.PLT_Rack_Nr)) m.push('rack no.'); if (has(out, 'PLT_Position') && !(Number(String(out.PLT_Position == null ? '' : out.PLT_Position).replace(/\D/g, '')) > 0)) m.push('pallet position'); if (m.length) fail(out, m, 'its rack code, location, rack no. and pallet position'); return out; }
      const m = []; if (blank(out.Location_Code)) m.push('rack code (Location_Code)'); if (blank(out.Storage_Location)) m.push('location (Storage_Location)'); if (T.PLT_Rack_Nr && blank(out.PLT_Rack_Nr)) m.push('rack no. (PLT_Rack_Nr)');
      if (!(Number(String(out.PLT_Position).replace(/\D/g, '')) > 0)) m.push('pallet position (PLT_Position)');
      if (!blank(out.Location_Code) && typeof SRK !== 'undefined' && SRK.ok && !rk) m.push('a rack code that exists in the rack setup (“' + out.Location_Code + '” not found)');
      if (m.length) fail(out, m, 'a rack code, a location, a rack no. and a pallet position');
      return out; }
    /* ---- pick transit ---- */
    if (T.Location_Code && T.Rack_Code && T.PLT_Position) {
      if (isUpdate || !qty) return fields;
      if (blank(out.Rack_Code) && !blank(out.Location_Code)) out.Rack_Code = out.Location_Code; if (blank(out.Location_Code) && !blank(out.Rack_Code)) out.Location_Code = out.Rack_Code;
      const m = []; if (blank(out.Location_Code)) m.push('location code'); if (blank(out.Rack_Code)) m.push('rack code'); if (!(Number(String(out.PLT_Position == null ? '' : out.PLT_Position).replace(/\D/g, '')) > 0)) m.push('pallet position');
      if (m.length) fail(out, m, 'a location code, a rack code and a pallet position'); return out; }
    /* ---- RMPM movements (Item_Code + Location, Qty_In / Qty_Out) ---- */
    if (T.Location && T.Item_Code && (has(out, 'Qty_In') || has(out, 'Qty_Out')) && !isUpdate) {
      const m = []; if (blank(out.Location)) m.push('location / bin (Location)'); if (T.Pallet_Pos && has(out, 'Pallet_Pos') && blank(out.Pallet_Pos)) m.push('pallet position');
      if (m.length) fail(out, m, 'its location'); return out; }
    return fields;
  }

  /* ============================================================
     ⛔ NEGATIVE STOCK GUARD (build 669) — a release that would make the running balance of its SKU + batch go below zero is refused
     (also a back-dated entry that would make any LATER running balance negative). Default for every SKU.
     An administrator can allow negative stock per SKU: Inventory_Item_List → Yes/No column "Allow_Negative_Stock" (Stock Count → ⛔ Negative stock tab).
     ============================================================ */
  const NEG = { allow: null, at: 0, ids: null };
  const nzk = x => String(x || '').toLowerCase().replace(/_x0020_/g, '').replace(/[^a-z0-9]/g, '');
  const num = v => { const n = Number(String(v == null ? '' : v).replace(/[,\s]/g, '')); return isFinite(n) ? n : 0; };
  const ymd = v => { if (v == null || v === '') return ''; if (v instanceof Date) return isNaN(v) ? '' : v.toISOString().slice(0, 10); const t = String(v).trim(), m = t.match(/^(\d{4})-(\d{2})-(\d{2})/); if (m) return m[0]; const d = new Date(t); return isNaN(d) ? '' : d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); };
  const truthy = v => v === true || /^(yes|true|1|y|allowed)$/i.test(String(v == null ? '' : v).trim());
  const fmtq = n => (Math.round(n * 100) / 100).toLocaleString();
  async function itemIds(token) { if (NEG.ids) return NEG.ids; NEG.ids = await resolveIds(getGlobalSiteUrl(), 'Inventory_Item_List', token); return NEG.ids; }
  async function allowSet(token, force) {
    if (!force && NEG.allow && Date.now() - NEG.at < 180000) return NEG.allow; const set = new Set();
    try { const ids = await itemIds(token), items = await fetchAllItems(ids.siteId, ids.listId, token);
      items.forEach(it => { const f = it.fields || {}, K = {}; Object.keys(f).forEach(k => { K[nzk(k)] = f[k]; }); if (!truthy(K.allownegativestock)) return; const c = String(K.itemcode || K.itemcode1 || K.skucode || K.sku || K.itemno || K.title || '').trim().toUpperCase(); if (c) set.add(c); }); }
    catch (e) { console.warn('[neg-stock] item list not readable', e && e.message); }
    NEG.allow = set; NEG.at = Date.now(); return set; }
  async function skuRows(siteId, listId, token, sku) {
    try { const q = String(sku).replace(/'/g, "''"), out = []; let url = `https://graph.microsoft.com/v1.0/sites/${siteId}/lists/${listId}/items?$expand=fields&$top=999&$filter=${encodeURIComponent("fields/SKU_Code eq '" + q + "'")}`;
      while (url) { const r = await fetchWithRetry(url, { headers: { Authorization: 'Bearer ' + token, Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' } }, 'neg-stock check'); if (!r.ok) throw new Error('HTTP ' + r.status); const d = await r.json(); (d.value || []).forEach(i => out.push(Object.assign({}, i.fields || {}))); url = d['@odata.nextLink'] || null; }
      try { await UOMC.ensure(); UOMC.norm(out); } catch (e) {} return out; } catch (e) { /* filter not possible (column not indexed / big list) → the ledger already in memory */ }
    try { const a = window.WMVX && WMVX.S.hist && WMVX.S.hist.all; if (a) return a.filter(r => String(r.SKU_Code || '').trim() === String(sku).trim()); } catch (e) {} return null; }
  async function negCheck(siteId, listId, T, out, token) {
    if (!(T.Qty_Rcvd && T.Qty_Rlsd && T.SKU_Code && T.Batch_Code)) return;
    const e1 = Object.assign({}, out); try { await UOMC.ensure(); UOMC.norm([e1]); } catch (e) {}
    const net = num(e1.Qty_Rcvd) - num(e1.Qty_Rlsd); if (net >= -1e-9) return;   /* receipts and zero movements are never blocked */
    const sku = String(out.SKU_Code || '').trim(); if (!sku) return;
    if ((await allowSet(token)).has(sku.toUpperCase())) return;   /* an administrator allowed negative stock for this SKU */
    const rows = await skuRows(siteId, listId, token, sku); if (!rows) { console.warn('[neg-stock] ledger not readable — entry not checked'); return; }
    const bt = String(out.Batch_Code == null ? '' : out.Batch_Code).trim().toLowerCase(), ed = ymd(out.Trans_Date) || ymd(new Date());
    const L = rows.filter(r => String(r.Batch_Code == null ? '' : r.Batch_Code).trim().toLowerCase() === bt).map(r => ({ d: ymd(r.Trans_Date), q: num(r.Qty_Rcvd) - num(r.Qty_Rlsd) })).sort((a, b) => a.d.localeCompare(b.d));
    let bal = 0; L.forEach(r => { if (r.d <= ed) bal += r.q; }); let run = bal + net, bad = run < -1e-6 ? ed : '', worst = run;
    if (!bad) L.filter(r => r.d > ed).forEach(r => { run += r.q; if (!bad && run < -1e-6) { bad = r.d; worst = run; } });
    if (bad) { const er = new Error('⛔ Not saved — ' + (label(out) || sku) + ': this entry would make the running balance negative (balance ' + fmtq(bal) + ' pcs on ' + ed + ', entry ' + fmtq(net) + ' → ' + fmtq(worst) + ' pcs' + (bad !== ed ? ' on ' + bad : '') + '). Negative stock is not allowed — correct the quantity / batch, or ask an administrator to allow negative stock for this SKU (Stock Count → ⛔ Negative stock).'); er.movGuard = true; er.negStock = true; throw er; }
  }
  async function check(siteId, listId, fields, token, isUpdate) {
    const out = await checkLoc(siteId, listId, fields, token, isUpdate);
    if (!isUpdate && out && typeof out === 'object') { const T = await cols(siteId, listId, token); if (T && T.PLT_Position && T.Storage_Location && ['Qty_Rcvd', 'Qty_Rlsd'].some(k => has(out, k))) await negCheck(siteId, listId, T, out, token); }
    return out; }

  /* ============================================================
     ⛔ LAST LINE OF DEFENCE (build 787) — checked on every request that leaves the browser, so NO code path (a screen, an import, a batch, a script) can
     put a stock-ledger row without Storage_Location, PLT_Rack_Nr and PLT_Position into the list.
     A ledger list = a list that has all three columns (or, while its columns are not known, a row that looks like a ledger row).
     ============================================================ */
  const NEEDED = ['Storage_Location', 'PLT_Rack_Nr', 'PLT_Position'];
  function ledgerOf(url) { const m = /\/lists\/([0-9a-f-]{36}|[^/?]+)\/items/i.exec(String(url || '')) || /lists\(guid'([0-9a-f-]{36})'\)\/items/i.exec(String(url || '')); const id = m ? decodeURIComponent(m[1]) : '', T = id && (window.SP_COLT || {})[id]; return { id, T, led: T ? !!(T.PLT_Position && T.Storage_Location && T.PLT_Rack_Nr) : null }; }
  function badFields(url, method, f) { if (!f || typeof f !== 'object') return ''; const L = ledgerOf(url); if (!L.id) return '';
    if (/POST/i.test(method)) { const led = L.led === null ? shaped(f) : L.led; if (!led) return ''; const m = NEEDED.filter(k => k === 'PLT_Position' ? !(Number(String(f[k] == null ? '' : f[k]).replace(/\D/g, '')) > 0) : blank(f[k])); return m.length ? label(f) + ' missing ' + m.join(', ') : ''; }
    if (/PATCH|PUT|MERGE/i.test(method)) { if (!L.led) return ''; const m = NEEDED.filter(k => has(f, k) && (k === 'PLT_Position' ? !(Number(String(f[k] == null ? '' : f[k]).replace(/\D/g, '')) > 0) : blank(f[k]))); return m.length ? 'it would blank ' + m.join(', ') : ''; }
    return ''; }
  function netCheck(url, method, bodyText) { let b; try { b = JSON.parse(bodyText); } catch (e) { return ''; }
    if (/\$batch/i.test(url) && b && Array.isArray(b.requests)) { for (const r of b.requests) { const m = String(r.method || ''), u = String(r.url || ''); if (!/\/items/i.test(u) || /^(GET|DELETE)$/i.test(m)) continue; const e = badFields(u, m, /^POST$/i.test(m) ? (r.body && r.body.fields) : r.body); if (e) return e; } return ''; }
    if (/\/items(\/\d+\/fields)?(\?|$)/i.test(url)) return badFields(url, method, /POST/i.test(method) ? b && b.fields : b);
    return ''; }
  if (!window.__movNet) { window.__movNet = 1; const f0 = window.fetch;
    window.fetch = function (input, init) { try { const url = typeof input === 'string' ? input : (input && input.url) || '', m = String((init && init.method) || (input && input.method) || 'GET').toUpperCase();
        if (m !== 'GET' && m !== 'DELETE' && /graph\.microsoft\.com|\/_api\//i.test(url) && init && typeof init.body === 'string') { const e = netCheck(url, m, init.body);
          if (e) { const msg = '📍 Not saved — ' + e + '. Every stock movement needs a location (Storage_Location), a rack no. (PLT_Rack_Nr) and a pallet position (PLT_Position).'; try { if (typeof orbAlert === 'function') orbAlert(msg, 'error', { title: '📍 Movement not saved — location details missing' }); } catch (x) {}
            return Promise.resolve(new Response(JSON.stringify({ error: { code: 'movGuard', message: msg } }), { status: 400, statusText: 'Movement guard', headers: { 'Content-Type': 'application/json' } })); } } } catch (e) {}
      return f0.apply(this, arguments); }; }
  window.MOVGUARD = { check, allowSet, reloadAllow: () => { NEG.allow = null; return allowSet(getGlobalAccessToken(), true); }, itemIds };
})();
