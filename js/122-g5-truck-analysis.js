/* ============================================================
   🚚 5 GALLON TRUCK ANALYSIS — loading, returns, balance, sales, leakers, OCS and deposit bottles for each route
   Sources (SharePoint, names can be changed on the ⚙ Setup tab):
     • Manual Load Truck  → Oasis_Receive_Trucks_Data_tbl   (Route_Code, Item_Code, QTY / Good_Qty, Action_Type Load / Final Load)  = FG LOADED
     • Truck returns      → Oasis_Truck_Returns_tbl         (Route_Code, Item_Code, Return_Type, Good_Qty, Leaking_Qty, OCB_Qty, Returned_Qty, Verified_Qty)
         Return_Type "Good return from market" = FG RETURNED (finished goods that came back full)
         every other Return_Type (Empty from market) = EMPTIES: usable (Good_Qty) · leaking (Leaking_Qty) · OCS = OCB (OCB_Qty)
   Rules:   FG sales            = FG loaded − FG good returned
            Deposit bottles     = FG sales − (usable empties + OCS + leaking empties)   (when positive; negative = extra empties)
   Second tab: upload the PRISM Excel and compare route (and item) figures of the application with it.
   ============================================================ */
(function () {
  'use strict';
  const Q = s => document.querySelector(s), esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const nf = n => Number(n || 0).toLocaleString('en-US', { maximumFractionDigits: 2 }), nrm = v => String(v == null ? '' : v).trim().toLowerCase(), up = v => String(v == null ? '' : v).trim().toUpperCase();
  const MAPK = 'orbit_g5t_map_v1', CFGK = 'orbit_g5t_cfg_v1';
  const day = t => { const d = new Date(t); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); };
  const todayS = () => day(Date.now());
  const addD = (s, n) => { const d = new Date(s + 'T00:00:00'); d.setDate(d.getDate() + n); return day(d); };
  let cfg = { loadList: 'Oasis_Receive_Trucks_Data_tbl', retList: 'Oasis_Truck_Returns_tbl', useVer: false, dep: 0, tol: 0, acc: 'Bases, Racks, Rack bases, WS', inv: 'Inventory_Item_List', g5cat: '5g' };
  try { Object.assign(cfg, JSON.parse(localStorage.getItem(CFGK) || '{}')); } catch (e) { }
  const S = { tab: 'rt', grp: 'route', from: addD(todayS(), -29), to: todayS(), route: '', q: '', loadRaw: null, retRaw: null, L: [], R: [], lc: [], rc: [], lm: {}, rm: {}, busy: false, loaded: false, msg: '', err: '', at: '', px: null, pm: {}, pcmp: 'route', pf: '', pst: '' };
  const saveCfg = () => { try { localStorage.setItem(CFGK, JSON.stringify(cfg)); } catch (e) { } };

  /* ---------- reading ---------- */
  async function readList(name, c, tag) {
    const ids = await resolveIds(getGlobalSiteUrl(), name, c.token);
    return fetchAllItems(ids.siteId, ids.listId, c.token, n => { S.msg = 'Reading ' + name + '… ' + nf(Array.isArray(n) ? n.length : n); const m = Q('#g5tMsg'); if (m) m.textContent = S.msg; });
  }
  async function load() {
    S.busy = true; S.err = ''; S.msg = 'Reading…'; render();
    try {
      const c = await tpCtx(); if (!c) throw new Error('sign in / Site URL is not ready');
      let e1 = '';
      try { S.loadRaw = await readList(cfg.loadList, c); } catch (e) { S.loadRaw = []; e1 = 'Manual Load Truck list "' + cfg.loadList + '": ' + (e.message || e); }
      S.retRaw = await readList(cfg.retList, c);
      try { S.invRaw = await readList(cfg.inv, c); } catch (e) { S.invRaw = []; }
      S.err = e1; build(); S.loaded = true; S.at = new Date().toLocaleTimeString('en-GB'); S.msg = '';
    } catch (e) { S.err = e.message || String(e); S.msg = ''; }
    S.busy = false; render();
  }
  const colsOf = items => { const k = new Set(); (items || []).slice(0, 400).forEach(it => Object.keys(it.fields || {}).forEach(x => { if (!/^(@|_|id$|ContentType|Attachments|Edit$|LinkTitle|DocIcon|ItemChildCount|FolderChildCount|AppAuthor|AppEditor|Author|Editor)/i.test(x)) k.add(x); })); return [...k]; };
  const find = (cols, res, ex) => { for (const re of res) { const c = cols.find(k => re.test(k) && !(ex || []).includes(k)); if (c) return c; } return ''; };
  function detectL(cols) { const m = {}; m.route = find(cols, [/^route_?code$/i, /route/i]); m.item = find(cols, [/^item_?code$/i, /item.*code|sku.*code|^sku/i]); m.desc = find(cols, [/^item_?desc/i, /desc/i]); m.qty = find(cols, [/^qty$/i, /^quantity$/i, /^good_?qty$/i]); m.good = find(cols, [/^good_?qty$/i]); m.bad = find(cols, [/^bad_?qty$/i]); m.oth = find(cols, [/^other_?qty$/i]); m.type = find(cols, [/^action_?type$/i, /^load_?status$/i, /action|status/i]); m.date = find(cols, [/^transc?_?date$/i, /^trans.*date$/i, /^date$/i, /date/i], cols.filter(k => /upload|stamp|time/i.test(k))); m.ref = find(cols, [/prs?i?sm.*ref/i, /ref/i]); m.truck = find(cols, [/truck/i]); return m; }
  function detectR(cols) { const m = {}; m.route = find(cols, [/^route_?code$/i, /route/i]); m.item = find(cols, [/^item_?code$/i, /item.*code|sku/i]); m.type = find(cols, [/^return_?type$/i, /return.*type|type/i]); m.good = find(cols, [/^good_?qty$/i]); m.leak = find(cols, [/^leak/i]); m.ocs = find(cols, [/^ocb/i, /^ocs/i]); m.ret = find(cols, [/^returned_?qty$/i, /^return.*qty/i]); m.ver = find(cols, [/^verified_?qty$/i]); m.date = find(cols, [/^trans_?date$/i, /^transc?_?date$/i, /^date$/i, /date/i], cols.filter(k => /upload|stamp|time|verif|prod|expir/i.test(k))); m.ld = find(cols, [/^loaded_?qty$/i, /^load.*qty/i]); m.prod = find(cols, [/^prod.*date/i, /^production/i]); m.exp = find(cols, [/^expiry/i, /^exp.*date/i]); m.trip = find(cols, [/^trip/i]); m.pl = find(cols, [/picking/i]); m.tk = find(cols, [/ticket/i]); m.drv = find(cols, [/driver/i]); m.by = find(cols, [/uploaded_?by/i]); return m; }
  const T = v => v == null || typeof v === 'object' ? '' : String(v).trim(), N = v => { if (v == null || v === '') return 0; const n = parseFloat(String(v).replace(/,/g, '')); return isNaN(n) ? 0 : n; };
  const dv = v => { const t = v ? Date.parse(v) : NaN; return isNaN(t) ? '' : day(t); };
  const dOf = (f, col, it) => { let t = col ? Date.parse(f[col]) : NaN; if (isNaN(t)) t = Date.parse((it && it.createdDateTime) || f.Created || ''); return isNaN(t) ? '' : day(t); };
  const accSet = () => cfg.acc.split(/[,;]/).map(x => nrm(x)).filter(Boolean), isAcc = (c, d) => { const a = accSet(); return a.includes(nrm(c)) || (d && a.includes(nrm(d))); };
  function cls(code, desc, kind) {
    const c = nrm(code), inf = S.inv && S.inv.get(c);
    if (isAcc(code, desc) || (inf && /asset/i.test(inf.cat))) return 'a';
    if (kind === 'empty' && (!c || !inf)) return '5';
    return inf && nrm(inf.cat) === nrm(cfg.g5cat) ? '5' : 'o';
  }
  function build() {
    S.inv = new Map(); { const ic = colsOf(S.invRaw), ci = find(ic, [/^item_?code$/i, /item.*code|sku|^title$/i]), cd = find(ic, [/^item_?desc/i, /dtls|desc|name/i]), cg = find(ic, [/^item_?c(a)?t(e)?g(o)?r?y$/i, /ctgry|categ|class|group/i]);
      (S.invRaw || []).forEach(it => { const f = it.fields || {}, k = nrm(T(f[ci])); if (k) S.inv.set(k, { cat: T(f[cg]), d: T(f[cd]) }); }); S.invN = S.inv.size; }
    let saved = {}; try { saved = JSON.parse(localStorage.getItem(MAPK) || '{}'); } catch (e) { }
    S.lc = colsOf(S.loadRaw); S.rc = colsOf(S.retRaw);
    const mix = (d, cols, sv) => Object.assign({}, d, Object.fromEntries(Object.entries(sv || {}).filter(([k, v]) => v === '' || cols.includes(v))));
    S.lm = mix(detectL(S.lc), S.lc, saved.l); S.rm = mix(detectR(S.rc), S.rc, saved.r);
    const lm = S.lm, rm = S.rm;
    S.L = (S.loadRaw || []).map(it => { const f = it.fields || {}, tp = T(f[lm.type]); let q = lm.qty ? N(f[lm.qty]) : 0; if (!q && (lm.good || lm.bad || lm.oth)) q = N(f[lm.good]) + N(f[lm.bad]) + N(f[lm.oth]); if (!q && lm.good) q = N(f[lm.good]);
      return { id: it.id, date: dOf(f, lm.date, it), route: T(f[lm.route]), item: T(f[lm.item]), desc: T(f[lm.desc]), type: tp, off: /off/i.test(tp), acc: isAcc(T(f[lm.item]), T(f[lm.desc])), cls: cls(T(f[lm.item]), T(f[lm.desc]), 'load'), qty: q, ref: T(f[lm.ref]), truck: T(f[lm.truck]) }; });
    S.R = (S.retRaw || []).map(it => { const f = it.fields || {}, tp = T(f[rm.type]), kind = /manual|load/i.test(tp) && !/off/i.test(tp) ? 'load' : /good/i.test(tp) ? 'gret' : 'empty', good = kind === 'gret'; let u = N(f[rm.good]), lk = N(f[rm.leak]), oc = N(f[rm.ocs]); const rq = N(f[rm.ret]), vq = N(f[rm.ver]);
      if (!u && !lk && !oc && rq) u = rq;
      let fg = u; if (good && cfg.useVer && vq > 0) fg = vq; const ldq = N(f[rm.ld]), lq = kind === 'load' ? (ldq > 0 ? ldq : u || rq) : 0; if (kind === 'load') { u = 0; lk = 0; oc = 0; }
      return { id: it.id, date: dOf(f, rm.date, it), route: T(f[rm.route]), item: T(f[rm.item]), type: tp, kind, lq, acc: isAcc(T(f[rm.item]), ''), cls: cls(T(f[rm.item]), '', kind), good, fg: good ? fg : 0, usable: good ? 0 : u, leak: good ? 0 : lk, ocs: good ? 0 : oc, glk: good ? lk : 0, goc: good ? oc : 0, rq, vq, prod: dv(f[rm.prod]), exp: dv(f[rm.exp]), trip: T(f[rm.trip]), pl: T(f[rm.pl]), tk: T(f[rm.tk]), drv: T(f[rm.drv]), by: T(f[rm.by]), rawGood: u }; });
    S.L.forEach(r => r.acc = r.cls === 'a'); S.R.forEach(r => r.acc = r.cls === 'a');
  }
  /* ---------- analysis ---------- */
  const inRange = r => (!S.from || !r.date || r.date >= S.from) && (!S.to || !r.date || r.date <= S.to);
  const gkey = r => S.grp === 'date' ? r.date : S.grp === 'rd' ? r.route + '|' + r.date : S.grp === 'trip' ? r.route + '|' + (r.trip || '—') : r.route;
  const mk = (route, date) => ({ route, date, ol: 0, og: 0, al: 0, ar: 0, load: 0, gret: 0, usable: 0, leak: 0, ocs: 0, off: 0, n: 0, days: new Set(), items: new Set() });
  function analyse() {
    const Ls = S.L.filter(inRange), Rs = S.R.filter(inRange), G = new Map(), IT = new Map(), EM = new Map();
    const g = r => { const k = gkey(r); let o = G.get(k); if (!o) { o = mk(S.grp === 'date' ? '(all routes)' : r.route, S.grp === 'route' ? '' : S.grp === 'trip' ? (r.trip || '—') : r.date); G.set(k, o); } o.days.add(r.date); return o; };
    const it = (r, set) => { const k = r.route + '|' + r.item; let o = IT.get(k); if (!o) { o = { route: r.route, item: r.item, desc: '', load: 0, gret: 0, off: 0 }; IT.set(k, o); } if (!o.desc) o.desc = r.desc || (S.inv.get(nrm(r.item)) || {}).d || ''; o.cls = r.cls; return o; };
    Ls.forEach(r => { const o = g(r), i = it(r); o.n++; if (r.off) { i.off += r.qty; if (r.cls === '5') o.off += r.qty; return; } i.load += r.qty; if (r.cls === '5') { o.load += r.qty; o.items.add(r.item); } else if (r.cls === 'a') o.al += r.qty; else o.ol += r.qty; });
    Rs.forEach(r => { const o = g(r); o.n++;
      if (r.cls === 'a') { const i = it(r); if (r.kind === 'load') { i.load += r.lq; o.al += r.lq; } else { const q = r.kind === 'gret' ? r.fg : r.usable + r.leak + r.ocs; i.gret += q; o.ar += q; } return; }
      if (r.cls === 'o') { const i = it(r); if (r.kind === 'load') { i.load += r.lq; o.ol += r.lq; } return; }
      if (r.kind === 'load') { o.load += r.lq; it(r).load += r.lq; o.items.add(r.item); } else if (r.good) { o.gret += r.fg; it(r).gret += r.fg; } else { o.usable += r.usable; o.leak += r.leak; o.ocs += r.ocs; const k = r.route + '|' + r.item; let e = EM.get(k); if (!e) { e = { route: r.route, item: r.item, usable: 0, leak: 0, ocs: 0 }; EM.set(k, e); } e.usable += r.usable; e.leak += r.leak; e.ocs += r.ocs; } });
    const fin = o => { o.sales = o.load - o.gret; o.emp = o.usable + o.leak + o.ocs; o.bal = o.sales - o.emp; o.dep = Math.max(0, o.bal); o.extra = Math.max(0, -o.bal); o.pct = o.load ? o.gret / o.load * 100 : 0; o.osales = o.ol - o.og; o.aout = o.al - o.ar; return o; };
    let rows = [...G.values()].map(fin); const q = nrm(S.q); if (q) rows = rows.filter(o => nrm(o.route + ' ' + o.date).includes(q)); rows.sort((a, b) => (a.route > b.route ? 1 : a.route < b.route ? -1 : (a.date > b.date ? 1 : -1)));
    const tot = fin(rows.reduce((a, o) => { ['load', 'gret', 'usable', 'leak', 'ocs', 'off', 'n', 'ol', 'og', 'al', 'ar'].forEach(k => a[k] += o[k]); return a; }, mk('TOTAL', ''))); tot.dep = rows.reduce((a, o) => a + o.dep, 0); tot.extra = rows.reduce((a, o) => a + o.extra, 0);
    return { Ls, Rs, rows, tot, items: [...IT.values()].map(o => { o.sales = o.load - o.gret; return o; }).sort((a, b) => a.route > b.route ? 1 : a.route < b.route ? -1 : a.item > b.item ? 1 : -1), emp: [...EM.values()].sort((a, b) => a.route > b.route ? 1 : a.route < b.route ? -1 : a.item > b.item ? 1 : -1) };
  }
  /* ---------- PRISM ---------- */
  const PF = [['route', 'Route'], ['item', 'Item code'], ['date', 'Date (optional)'], ['load', 'Loaded qty'], ['ret', 'Returned qty (good return)'], ['sales', 'Sales qty (optional)']];
  function pdetect(head) { const m = {}, f = res => { for (const re of res) { const c = head.find(h => re.test(h)); if (c) return c; } return ''; }; m.route = f([/^route/i, /route/i]); m.item = f([/item.*code|sku.*code|^item$|^sku$|material|product.*code/i, /item|sku|product/i]); m.date = f([/^date$/i, /date/i]); m.load = f([/load/i, /issue|dispatch/i]); m.ret = f([/return/i, /\bret\b/i]); m.sales = f([/sale|sold|net/i]); return m; }
  async function pRead(file) {
    if (typeof XLSX === 'undefined') throw new Error('The Excel reader is not loaded (no internet?) — try again.');
    const wb = XLSX.read(await file.arrayBuffer(), { type: 'array', cellDates: true }), ws = wb.Sheets[wb.SheetNames[0]], M = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: true });
    let hi = 0, best = -1; M.slice(0, 15).forEach((r, i) => { const n = r.filter(x => typeof x === 'string' && x.trim()).length; if (n > best) { best = n; hi = i; } });
    const head = M[hi].map((h, i) => String(h || '').trim() || 'Column ' + (i + 1)), rows = M.slice(hi + 1).filter(r => r.some(x => x !== '')).map(r => { const o = {}; head.forEach((h, i) => o[h] = r[i]); return o; });
    S.px = { name: file.name, sheet: wb.SheetNames[0], head, rows }; S.pm = pdetect(head); S.pf = ''; render();
  }
  const pDate = v => { if (v == null || v === '') return ''; if (v instanceof Date) return isNaN(v) ? '' : day(v); if (typeof v === 'number' && v > 20000 && v < 80000) return day((v - 25569) * 864e5 + 12 * 36e5); const t = Date.parse(v); return isNaN(t) ? '' : day(t); };
  function compare(A) {
    const P = S.px; if (!P) return null; const pm = S.pm, byItem = S.pcmp === 'item', K = (r, i) => up(r) + (byItem ? '|' + up(i) : ''), M = new Map();
    const get = (k, route, item) => { let o = M.get(k); if (!o) { o = { route, item: byItem ? item : '', aL: 0, aR: 0, pL: 0, pR: 0, pS: 0, hasP: false, hasA: false }; M.set(k, o); } return o; };
    A.Ls.forEach(r => { if (r.off || r.cls !== '5') return; const o = get(K(r.route, r.item), r.route, r.item); o.aL += r.qty; o.hasA = true; });
    A.Rs.forEach(r => { if (r.cls !== '5') return; if (r.kind === 'load') { const o = get(K(r.route, r.item), r.route, r.item); o.aL += r.lq; o.hasA = true; return; } if (!r.good) return; const o = get(K(r.route, r.item), r.route, r.item); o.aR += r.fg; o.hasA = true; });
    let used = 0, skip = 0;
    P.rows.forEach(x => { const route = T(x[pm.route]); if (!route) { skip++; return; } if (pm.date) { const d = pDate(x[pm.date]); if (d && ((S.from && d < S.from) || (S.to && d > S.to))) { skip++; return; } } const item = T(x[pm.item]); const o = get(K(route, item), route, item); o.hasP = true; used++; if (pm.load) o.pL += N(x[pm.load]); if (pm.ret) o.pR += N(x[pm.ret]); if (pm.sales) o.pS += N(x[pm.sales]); });
    const tol = N(cfg.tol), rows = [...M.values()].map(o => { const pS = pm.sales ? o.pS : (pm.load || pm.ret ? o.pL - o.pR : 0), aS = o.aL - o.aR; o.aS = aS; o.pSv = pS; o.dL = pm.load ? o.aL - o.pL : 0; o.dR = pm.ret ? o.aR - o.pR : 0; o.dS = (pm.sales || pm.load || pm.ret) ? aS - pS : 0;
      o.st = !o.hasP ? 'app' : !o.hasA ? 'prism' : (Math.abs(o.dL) > tol || Math.abs(o.dR) > tol || Math.abs(o.dS) > tol) ? 'diff' : 'ok'; return o; }).sort((a, b) => (a.route > b.route ? 1 : a.route < b.route ? -1 : a.item > b.item ? 1 : -1));
    return { rows, used, skip };
  }
  /* ---------- screen ---------- */
  const tbl = (h, rs, o = {}) => `<div style="overflow:auto;max-height:${o.mh || 520}px;border:1px solid var(--border);border-radius:10px"><table class="g5t-t"><thead><tr>${h.map(x => `<th>${x}</th>`).join('')}</tr></thead><tbody>${rs.join('') || `<tr><td colspan="${h.length}" style="text-align:center;color:#64748b;padding:18px">Nothing in this period</td></tr>`}</tbody></table></div>`;
  const kp = (l, v, s, c) => `<div class="pl-kpi" style="border-left:4px solid ${c}"><div class="lbl">${l}</div><div class="val">${v}</div><div class="sub">${s || ''}</div></div>`;
  const cl = (v, neg) => v ? `<td class="c" style="${neg && v < 0 ? 'color:#dc2626' : ''}">${nf(v)}</td>` : '<td class="c" style="color:#cbd5e1">0</td>';
  let LASTA = null;
  function render() {
    const b = Q('#g5tBody'); if (!b) return;
    if (!S.loaded) { b.innerHTML = `<div style="padding:14px">${S.err ? `<div style="color:#b91c1c;margin-bottom:8px">⚠ ${esc(S.err)}</div>` : ''}${S.busy ? `<span id="g5tMsg">${esc(S.msg || 'Reading…')}</span>` : '<button type="button" class="success" data-g5t="load">🚚 Load the truck data</button> <span class="text-sm">reads ' + esc(cfg.loadList) + ' and ' + esc(cfg.retList) + '</span>'}</div>`; return; }
    const A = analyse(), t = A.tot; LASTA = A;
    const routes = [...new Set(S.L.concat(S.R).map(r => r.route).filter(Boolean))].sort(), dv = cfg.dep > 0 ? ` · ${nf(t.dep * cfg.dep)} AED` : '';
    const tabs = [['rt', '📊 Routes'], ['it', '📦 Items'], ['em', '🫙 Empties returned'], ['ln', '🧾 Lines'], ['px', '🔁 PRISM compare'], ['st', '⚙ Setup']];
    let h = `<div class="pl-kpis" id="g5tKpis">${kp('FG loaded', nf(t.load), 'Manual Load Truck', '#2563eb')}${kp('FG good returned', nf(t.gret), nf(t.pct) + '% of loaded', '#0891b2')}${kp('FG sales', nf(t.sales), 'loaded − returned', '#059669')}${kp('Empties usable', nf(t.usable), '', '#64748b')}${kp('Leaking', nf(t.leak), 'leakers', '#dc2626')}${kp('OCS (OCB)', nf(t.ocs), '', '#d97706')}${kp('Deposit bottles', nf(t.dep), 'sales − all empties' + dv, '#7c3aed')}${kp('Extra empties', nf(t.extra), 'more empties than sales', '#475569')}${kp('Other items sales', nf(t.osales), 'loaded · returns not tracked', '#0d9488')}${kp('Racks &amp; bases out', nf(t.aout), 'with drivers · no deposit', '#b45309')}</div>
    <div class="g5t-bar"><select data-g5t="pre">${[['', 'Period…'], ['t', 'Today'], ['y', 'Yesterday'], ['7', 'Last 7 days'], ['30', 'Last 30 days'], ['m', 'This month'], ['pm', 'Last month'], ['a', 'All time']].map(([v, l]) => `<option value="${v}">${l}</option>`).join('')}</select>
    <input type="date" data-g5t="from" value="${S.from}"> <span>→</span> <input type="date" data-g5t="to" value="${S.to}">
    <select data-g5t="grp"><option value="route"${S.grp === 'route' ? ' selected' : ''}>Group: route</option><option value="rd"${S.grp === 'rd' ? ' selected' : ''}>Group: route &amp; day</option><option value="trip"${S.grp === 'trip' ? ' selected' : ''}>Group: route &amp; trip</option><option value="date"${S.grp === 'date' ? ' selected' : ''}>Group: day (all routes)</option></select>
    <input data-g5t="q" placeholder="Search route / date" value="${esc(S.q)}">
    <select data-g5t="route"><option value="">All routes</option>${routes.map(r => `<option${S.route === r ? ' selected' : ''}>${esc(r)}</option>`).join('')}</select>
    <button type="button" class="ghost small" data-g5t="load">↻ Reload</button><button type="button" class="ghost small" data-g5t="xl">⬇ Excel</button><span class="text-sm" style="color:#64748b">${S.busy ? esc(S.msg) : 'read ' + esc(S.at) + ' · ' + nf(A.Ls.length) + ' load lines · ' + nf(A.Rs.length) + ' return lines' + ('')}</span></div>
    ${S.err ? `<div style="color:#b91c1c;margin-bottom:8px">⚠ ${esc(S.err)}</div>` : ''}
    <div style="display:flex;flex-wrap:wrap;gap:6px;margin-bottom:10px">${tabs.map(([k, l]) => `<button type="button" class="${S.tab === k ? 'primary' : 'ghost'} small" data-g5t="tab" data-k="${k}">${l}</button>`).join('')}</div>`;
    const sr = S.route, rt = a => !sr || a.route === sr;
    if (S.tab === 'rt') {
      const showD = S.grp !== 'route', rows = A.rows.filter(rt);
      h += `<div class="text-sm" style="margin-bottom:6px">Deposit is worked out for <b>5G bottles</b> only (items with category “5g” in the item list). <b>Other items sales</b> (1.5L, 500mL…) = what was loaded (their returns are not tracked, no deposit). <b>Racks &amp; bases out</b> = loaded − returned (still with the driver, no deposit). Only 5G bottles and racks / bases have returns tracked. <b>FG sales</b> = FG loaded − FG good returned · <b>Balance</b> = FG sales − (usable + leaking + OCS empties) · positive balance = <b>deposit bottles</b> not brought back, negative = <b>extra empties</b>. Click a route to see its items.</div>`
        + tbl(['Route', ...(showD ? [S.grp === 'trip' ? 'Trip' : 'Date'] : []), 'FG loaded', 'FG good returned', 'Return %', 'FG sales', 'Empties usable', 'Leaking', 'OCS (OCB)', 'Empties total', 'Balance', 'Deposit bottles', 'Extra empties', ...(cfg.dep > 0 ? ['Deposit AED'] : []), 'Other items sales', 'Racks &amp; bases out'],
          rows.map(o => `<tr><td>${o.route ? `<a href="#" data-g5t="rte" data-k="${esc(o.route)}" style="color:var(--brand);font-weight:600">${esc(o.route)}</a>` : ''}</td>${showD ? `<td>${esc(o.date)}</td>` : ''}${cl(o.load)}${cl(o.gret)}<td class="c">${o.load ? nf(o.pct) + '%' : ''}</td><td class="c"><b>${nf(o.sales)}</b></td>${cl(o.usable)}${cl(o.leak)}${cl(o.ocs)}<td class="c">${nf(o.emp)}</td>${cl(o.bal, true)}<td class="c" style="${o.dep ? 'background:var(--acc-soft);font-weight:700;color:var(--brand)' : ''}">${nf(o.dep)}</td>${cl(o.extra)}${cfg.dep > 0 ? `<td class="c">${nf(o.dep * cfg.dep)}</td>` : ''}${cl(o.osales, true)}${cl(o.aout, true)}</tr>`).concat(rows.length ? [`<tr style="font-weight:800;background:var(--acc-soft)"><td>TOTAL</td>${showD ? '<td></td>' : ''}<td class="c">${nf(t.load)}</td><td class="c">${nf(t.gret)}</td><td class="c">${t.load ? nf(t.pct) + '%' : ''}</td><td class="c">${nf(t.sales)}</td><td class="c">${nf(t.usable)}</td><td class="c">${nf(t.leak)}</td><td class="c">${nf(t.ocs)}</td><td class="c">${nf(t.emp)}</td><td class="c">${nf(t.bal)}</td><td class="c">${nf(t.dep)}</td><td class="c">${nf(t.extra)}</td>${cfg.dep > 0 ? `<td class="c">${nf(t.dep * cfg.dep)}</td>` : ''}<td class="c">${nf(t.osales)}</td><td class="c">${nf(t.aout)}</td></tr>`] : []), { mh: 620 });
    } else if (S.tab === 'it') {
      const rows = A.items.filter(rt); h += `<div class="text-sm" style="margin-bottom:6px">All items by route and SKU: 5G bottles, other items and accessories (racks, bases). Sales = loaded − returned for 5G; for racks and bases it is the quantity still with the driver; other items count what was loaded only.</div>` + tbl(['Route', 'Item code', 'Description', 'Kind', 'Loaded', 'Good returned', 'Sales', 'Return %'], rows.map(o => `<tr${o.cls !== '5' ? ' style="opacity:.8"' : ''}><td>${esc(o.route)}</td><td>${esc(o.item)}</td><td>${esc(o.desc)}</td><td>${o.cls === 'a' ? 'Accessory' : o.cls === '5' ? '5G' : 'Other'}</td>${cl(o.load)}${cl(o.gret)}<td class="c"><b>${nf(o.sales)}</b></td><td class="c">${o.load ? nf(o.gret / o.load * 100) + '%' : ''}</td></tr>`), { mh: 620 });
    } else if (S.tab === 'em') {
      const rows = A.emp.filter(rt); h += `<div class="text-sm" style="margin-bottom:6px">Empties brought back by the drivers (Return_Type other than “Good return from market”) by route and item.</div>` + tbl(['Route', 'Item code', 'Usable', 'Leaking', 'OCS (OCB)', 'Total'], rows.map(o => `<tr><td>${esc(o.route)}</td><td>${esc(o.item)}</td>${cl(o.usable)}${cl(o.leak)}${cl(o.ocs)}<td class="c">${nf(o.usable + o.leak + o.ocs)}</td></tr>`), { mh: 620 });
    } else if (S.tab === 'ln') {
      const Lr = A.Ls.filter(rt).slice().reverse().slice(0, 800), Rr = A.Rs.filter(rt).slice().reverse().slice(0, 800);
      h += `<b>Manual Load Truck lines</b> <span class="text-sm">(newest ${Lr.length})</span>` + tbl(['Date', 'Route', 'Type', 'Item code', 'Description', 'Qty', 'Prism ref', 'Truck'], Lr.map(r => `<tr><td>${esc(r.date)}</td><td>${esc(r.route)}</td><td>${esc(r.type)}${r.off ? ' <i style="color:#94a3b8">(not counted)</i>' : ''}</td><td>${esc(r.item)}</td><td>${esc(r.desc)}</td><td class="c">${nf(r.qty)}</td><td>${esc(r.ref)}</td><td>${esc(r.truck)}</td></tr>`), { mh: 340 })
        + `<div style="margin-top:12px"><b>Truck load &amp; return lines</b> <span class="text-sm">(newest ${Rr.length}) · Action type “Manual load” = FG loaded, “Good return from market” = FG returned, the rest = empties</span></div>` + tbl(['Date', 'Route', 'Trip', 'Action type', 'Item code', 'Prod date', 'Expiry', 'FG loaded', 'FG good ret.', 'Usable', 'Leaking', 'OCS', 'Returned', 'Verified', 'Picking list', 'Ticket', 'By'], Rr.map(r => `<tr><td>${esc(r.date)}</td><td>${esc(r.route)}</td><td>${esc(r.trip)}</td><td>${esc(r.type)}${r.cls === 'a' ? ' <i style="color:#94a3b8">(accessory)</i>' : r.cls === 'o' ? ' <i style="color:#94a3b8">(other item)</i>' : ''}</td><td>${esc(r.item)}</td><td>${esc(r.prod)}</td><td>${esc(r.exp)}</td>${cl(r.lq)}${cl(r.fg)}${cl(r.usable)}${cl(r.leak + r.glk)}${cl(r.ocs + r.goc)}${cl(r.rq)}${cl(r.vq)}<td>${esc(r.pl)}</td><td>${esc(r.tk)}</td><td>${esc(r.by)}</td></tr>`), { mh: 340 });
    } else if (S.tab === 'px') {
      const P = S.px, opt = (k) => `<option value="">— none —</option>${(P ? P.head : []).map(c => `<option${S.pm[k] === c ? ' selected' : ''}>${esc(c)}</option>`).join('')}`;
      h += `<div class="text-sm" style="margin-bottom:8px">Upload the Excel from the <b>PRISM</b> system (route, item, loaded qty and/or returned qty). The page finds the columns by their headers — change them if needed — and compares them with the application figures of the period above (<b>${S.from || '…'} → ${S.to || '…'}</b>${S.route ? ', route ' + esc(S.route) : ''}).</div>
      <div id="g5tDrop" style="border:2px dashed var(--acc-line);border-radius:12px;padding:14px;text-align:center;background:var(--acc-soft);margin-bottom:10px"><button type="button" class="success" data-g5t="pick">📂 Choose the PRISM Excel / CSV</button> <span class="text-sm">or drop the file here</span>${P ? `<div class="text-sm" style="margin-top:6px"><b>${esc(P.name)}</b> · sheet ${esc(P.sheet)} · ${nf(P.rows.length)} rows</div>` : ''}</div>`;
      if (P) {
        const C = compare(A); let rows = C.rows.filter(rt); const cnt = k => rows.filter(o => o.st === k).length; if (S.pst) rows = rows.filter(o => o.st === S.pst);
        const sum = k => C.rows.filter(rt).reduce((a, o) => a + o[k], 0), pm = S.pm;
        h += `<div class="g5t-grid" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:8px;max-width:1000px;margin-bottom:10px">${PF.map(([k, l]) => `<div><label class="text-sm">${l}</label><select data-g5t="pmap" data-k="${k}" style="width:100%">${opt(k)}</select></div>`).join('')}</div>
        <div class="g5t-bar"><select data-g5t="pcmp"><option value="route"${S.pcmp === 'route' ? ' selected' : ''}>Compare by route</option><option value="item"${S.pcmp === 'item' ? ' selected' : ''}>Compare by route &amp; item</option></select>
        <span class="text-sm">tolerance ±</span><input type="number" min="0" step="1" data-g5t="tol" value="${cfg.tol}">
        <select data-g5t="pst"><option value="">All (${C.rows.filter(rt).length})</option><option value="diff"${S.pst === 'diff' ? ' selected' : ''}>≠ Differs (${cnt('diff')})</option><option value="ok"${S.pst === 'ok' ? ' selected' : ''}>✔ Match (${cnt('ok')})</option><option value="app"${S.pst === 'app' ? ' selected' : ''}>Only in ORBIT (${cnt('app')})</option><option value="prism"${S.pst === 'prism' ? ' selected' : ''}>Only in PRISM (${cnt('prism')})</option></select>
        <button type="button" class="ghost small" data-g5t="pxl">⬇ Excel</button><span class="text-sm">${nf(C.used)} PRISM rows used${C.skip ? ' · ' + nf(C.skip) + ' skipped (no route / outside the period)' : ''}</span></div>`
          + tbl(['Route', ...(S.pcmp === 'item' ? ['Item'] : []), 'ORBIT loaded', 'PRISM loaded', 'Diff', 'ORBIT returned', 'PRISM returned', 'Diff', 'ORBIT sales', 'PRISM sales', 'Diff', 'Status'], rows.map(o => { const stc = { ok: ['#16a34a', '✔ Match'], diff: ['#dc2626', '≠ Differs'], app: ['#d97706', 'Only in ORBIT'], prism: ['#7c3aed', 'Only in PRISM'] }[o.st], dc = v => `<td class="c" style="${v ? 'color:#dc2626;font-weight:700' : 'color:#cbd5e1'}">${v ? nf(v) : 0}</td>`;
            return `<tr><td>${esc(o.route)}</td>${S.pcmp === 'item' ? `<td>${esc(o.item)}</td>` : ''}<td class="c">${nf(o.aL)}</td><td class="c">${pm.load ? nf(o.pL) : '—'}</td>${dc(o.dL)}<td class="c">${nf(o.aR)}</td><td class="c">${pm.ret ? nf(o.pR) : '—'}</td>${dc(o.dR)}<td class="c">${nf(o.aS)}</td><td class="c">${pm.sales || pm.load || pm.ret ? nf(o.pSv) : '—'}</td>${dc(o.dS)}<td style="color:${stc[0]};font-weight:700;white-space:nowrap">${stc[1]}</td></tr>`; }).concat(rows.length ? [`<tr style="font-weight:800;background:var(--acc-soft)"><td>TOTAL</td>${S.pcmp === 'item' ? '<td></td>' : ''}<td class="c">${nf(sum('aL'))}</td><td class="c">${nf(sum('pL'))}</td><td class="c">${nf(sum('aL') - sum('pL'))}</td><td class="c">${nf(sum('aR'))}</td><td class="c">${nf(sum('pR'))}</td><td class="c">${nf(sum('aR') - sum('pR'))}</td><td class="c">${nf(sum('aS'))}</td><td class="c">${nf(sum('pSv'))}</td><td class="c">${nf(sum('aS') - sum('pSv'))}</td><td></td></tr>`] : []), { mh: 560 });
      }
    } else if (S.tab === 'st') {
      const opt = (cols, m, k) => `<option value="">— none —</option>${cols.map(c => `<option${m[k] === c ? ' selected' : ''}>${esc(c)}</option>`).join('')}`;
      const LF = [['route', 'Route'], ['item', 'Item code'], ['desc', 'Item description'], ['qty', 'Qty (total)'], ['good', 'Good qty (used when Qty is empty)'], ['type', 'Action type (Load / Offload / Final Load)'], ['date', 'Date'], ['ref', 'Prism ref'], ['truck', 'Truck']], RF = [['route', 'Route'], ['item', 'Item code'], ['type', 'Action type (Manual load / Good return / Empty)'], ['ld', 'Loaded qty (Manual load)'], ['prod', 'Production date'], ['exp', 'Expiry date'], ['trip', 'Trip no.'], ['good', 'Good qty (usable)'], ['leak', 'Leaking qty'], ['ocs', 'OCB / OCS qty'], ['ret', 'Returned qty'], ['ver', 'Verified qty'], ['date', 'Date'], ['pl', 'Picking list'], ['tk', 'Ticket'], ['by', 'Uploaded by']];
      h += `<div class="text-sm g5t-set" style="margin-bottom:8px">Lists: <b>Manual Load Truck</b> <input data-g5t="cfg" data-k="loadList" value="${esc(cfg.loadList)}"> · <b>Truck returns</b> <input data-g5t="cfg" data-k="retList" value="${esc(cfg.retList)}"> <button type="button" class="ghost small" data-g5t="load">↻ Read again</button></div>
      <div class="g5t-set" style="margin-bottom:8px"><span class="text-sm"><b>5G bottles</b> = items of the item list whose category (Item_Ctgry) is</span> <input data-g5t="cfg" data-k="g5cat" value="${esc(cfg.g5cat)}" style="width:90px!important"> <span class="text-sm">· item list</span> <input data-g5t="cfg" data-k="inv" value="${esc(cfg.inv)}"> <span class="text-sm">(${nf(S.invN || 0)} items read)</span> <button type="button" class="ghost small" data-g5t="g5apply">Apply</button></div>
      <div class="g5t-set" style="margin-bottom:8px"><span class="text-sm">Racks / bases (item codes or descriptions, comma separated — items of category Asset are included automatically)</span> <input data-g5t="acc" value="${esc(cfg.acc)}" style="width:320px!important;max-width:420px"></div><div class="g5t-set" style="margin-bottom:8px"><label class="text-sm"><input type="checkbox" data-g5t="useVer"${cfg.useVer ? ' checked' : ''}> For “Good return from market” lines use <b>Verified_Qty</b> when it is filled</label> &nbsp; <span class="text-sm">Deposit per bottle (AED, 0 = hide)</span> <input type="number" min="0" step="0.5" data-g5t="dep" value="${cfg.dep}"></div>
      <div class="text-sm" style="margin-bottom:6px"><b>Manual Load Truck columns</b> (${esc(cfg.loadList)}) — Offload lines in this list are shown but not counted</div><div class="g5t-grid" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:8px;max-width:1000px;margin-bottom:12px">${LF.map(([k, l]) => `<div><label class="text-sm">${l}</label><select data-g5t="map" data-s="l" data-k="${k}" style="width:100%">${opt(S.lc, S.lm, k)}</select></div>`).join('')}</div>
      <div class="text-sm" style="margin-bottom:6px"><b>Truck returns columns</b> (${esc(cfg.retList)}) — a Return_Type containing “good” = FG good return; anything else = empties</div><div class="g5t-grid" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:8px;max-width:1000px">${RF.map(([k, l]) => `<div><label class="text-sm">${l}</label><select data-g5t="map" data-s="r" data-k="${k}" style="width:100%">${opt(S.rc, S.rm, k)}</select></div>`).join('')}</div>`;
    }
    const kfocus = document.activeElement && document.activeElement.dataset && document.activeElement.dataset.g5t; b.innerHTML = h;
    const dz = Q('#g5tDrop'); if (dz) { dz.ondragover = e => { e.preventDefault(); dz.style.background = 'var(--acc-line)'; }; dz.ondragleave = () => dz.style.background = ''; dz.ondrop = async e => { e.preventDefault(); dz.style.background = ''; const f = e.dataTransfer.files[0]; if (f) { try { await pRead(f); } catch (x) { S.err = 'Could not read the file: ' + x.message; render(); } } }; }
  }
  function pick() { let i = Q('#g5tFile'); if (!i) { i = document.createElement('input'); i.type = 'file'; i.accept = '.xlsx,.xls,.csv'; i.id = 'g5tFile'; i.hidden = true; document.body.appendChild(i); i.addEventListener('change', async () => { const f = i.files[0]; i.value = ''; if (!f) return; try { await pRead(f); } catch (e) { S.err = 'Could not read the file: ' + e.message; render(); } }); } i.click(); }
  function xl(kind) {
    if (typeof a2Export !== 'function') return; const A = LASTA || analyse(), sr = S.route, note = S.from + ' → ' + S.to + (sr ? ' · route ' + sr : '');
    if (kind === 'px') { const C = compare(A); if (!C) return; a2Export({ title: 'PRISM vs ORBIT — 5 Gallon trucks', sheet: 'Compare', note, headers: ['Route', 'Item', 'ORBIT loaded', 'PRISM loaded', 'Diff', 'ORBIT returned', 'PRISM returned', 'Diff', 'ORBIT sales', 'PRISM sales', 'Diff', 'Status'], rows: C.rows.filter(o => !sr || o.route === sr).map(o => [o.route, o.item, o.aL, S.pm.load ? o.pL : '', o.dL, o.aR, S.pm.ret ? o.pR : '', o.dR, o.aS, o.pSv, o.dS, { ok: 'Match', diff: 'Differs', app: 'Only in ORBIT', prism: 'Only in PRISM' }[o.st]]) }); return; }
    const showD = S.grp !== 'route'; a2Export({ title: '5 Gallon truck analysis', sheet: 'Routes', note, headers: ['Route', ...(showD ? [S.grp === 'trip' ? 'Trip' : 'Date'] : []), 'FG loaded', 'FG good returned', 'FG sales', 'Empties usable', 'Leaking', 'OCS (OCB)', 'Empties total', 'Balance', 'Deposit bottles', 'Extra empties', 'Other items sales', 'Racks & bases out'], rows: A.rows.filter(o => !sr || o.route === sr).map(o => [o.route, ...(showD ? [o.date] : []), o.load, o.gret, o.sales, o.usable, o.leak, o.ocs, o.emp, o.bal, o.dep, o.extra, o.osales, o.aout]) });
  }
  const preset = v => { const t = todayS(); if (v === 't') { S.from = S.to = t; } else if (v === 'y') { S.from = S.to = addD(t, -1); } else if (v === '7') { S.from = addD(t, -6); S.to = t; } else if (v === '30') { S.from = addD(t, -29); S.to = t; } else if (v === 'm') { S.from = t.slice(0, 8) + '01'; S.to = t; } else if (v === 'pm') { const d = new Date(t.slice(0, 8) + '01T00:00:00'); d.setDate(0); S.to = day(d); S.from = S.to.slice(0, 8) + '01'; } else if (v === 'a') { S.from = ''; S.to = ''; } };
  const inV = e => { const v = Q('#view-g5t'); return v && v.contains(e.target); };
  document.addEventListener('click', e => { const t = e.target.closest && e.target.closest('[data-g5t]'); if (!t || !inV(e) || t.tagName === 'SELECT' || t.tagName === 'INPUT' && t.type !== 'checkbox') return; const a = t.dataset.g5t;
    if (a === 'load') return load(); if (a === 'tab') { S.tab = t.dataset.k; return render(); } if (a === 'xl') return xl(); if (a === 'pxl') return xl('px'); if (a === 'pick') return pick();
    if (a === 'rte') { e.preventDefault(); S.route = t.dataset.k; S.tab = 'it'; return render(); } });
  document.addEventListener('change', e => { const t = e.target; if (!t || !t.dataset || !t.dataset.g5t || !inV(e)) return; const a = t.dataset.g5t, v = t.value;
    if (a === 'pre') { preset(v); return render(); } if (a === 'from') { S.from = v; return render(); } if (a === 'to') { S.to = v; return render(); } if (a === 'grp') { S.grp = v; return render(); } if (a === 'route') { S.route = v; return render(); }
    if (a === 'pcmp') { S.pcmp = v; return render(); } if (a === 'pst') { S.pst = v; return render(); } if (a === 'tol') { cfg.tol = N(v); saveCfg(); return render(); } if (a === 'pmap') { S.pm[t.dataset.k] = v; return render(); }
    if (a === 'dep') { cfg.dep = N(v); saveCfg(); return render(); } if (a === 'useVer') { cfg.useVer = t.checked; saveCfg(); build(); return render(); }
    if (a === 'g5on') { cfg.g5on = t.checked; saveCfg(); build(); return render(); } if (a === 'g5apply') { build(); return render(); }
    if (a === 'cfg') { cfg[t.dataset.k] = v.trim(); saveCfg(); return; } if (a === 'acc') { cfg.acc = v; saveCfg(); build(); return render(); }
    if (a === 'map') { let m = {}; try { m = JSON.parse(localStorage.getItem(MAPK) || '{}'); } catch (x) { } const s = t.dataset.s; m[s] = m[s] || {}; m[s][t.dataset.k] = v; try { localStorage.setItem(MAPK, JSON.stringify(m)); } catch (x) { } build(); render(); } });
  let qt; document.addEventListener('input', e => { const t = e.target; if (!t || !t.dataset || t.dataset.g5t !== 'q' || !inV(e)) return; S.q = t.value; clearTimeout(qt); qt = setTimeout(() => { render(); const i = Q('#view-g5t [data-g5t=q]'); if (i) { i.focus(); i.setSelectionRange(i.value.length, i.value.length); } }, 250); });

  function css() { if (Q('style#g5tCss')) return; const st = document.createElement('style'); st.id = 'g5tCss'; st.textContent = '#view-g5t .g5t-t{width:100%;border-collapse:collapse;font-size:13px}#view-g5t .g5t-t th{position:sticky;top:0;background:var(--acc-soft);color:var(--brand);text-align:left;padding:8px 10px;border-bottom:1px solid var(--acc-line);font-weight:600;white-space:nowrap}#view-g5t .g5t-t td{padding:6px 10px;border-bottom:1px solid var(--border);vertical-align:top}#view-g5t .g5t-t td.c,#view-g5t .g5t-t th:not(:first-child){text-align:right}#view-g5t .g5t-t tr:hover td{background:var(--acc-soft)}'
    + '#view-g5t .g5t-k{flex:1;min-width:140px;background:var(--card);border:1px solid var(--border);border-top:3px solid var(--acc-2);border-radius:12px;padding:10px 12px}#view-g5t .g5t-kl{font-size:11px;opacity:.7}#view-g5t .g5t-kv{font-size:22px;font-weight:800;color:var(--acc-2)}'
    + '#view-g5t .g5t-bar{display:flex;flex-wrap:wrap;gap:8px;align-items:center;margin-bottom:10px}#view-g5t .g5t-bar select,#view-g5t .g5t-bar input:not([type=checkbox]),#view-g5t .g5t-set select,#view-g5t .g5t-set input:not([type=checkbox]){width:auto!important;min-width:0;max-width:260px;height:34px;padding:4px 10px;flex:0 0 auto;display:inline-block}#view-g5t .g5t-bar input[type=date]{width:150px!important}#view-g5t .g5t-bar input[data-g5t=q]{width:190px!important}#view-g5t .g5t-grid select{width:100%!important;max-width:none;height:34px}'; document.head.appendChild(st); }
  function mount() {
    css();
    if (!Q('#view-g5t')) { const ref = Q('#view-g5') || Q('#view-users'); const d = document.createElement('div'); d.className = 'view'; d.id = 'view-g5t';
      d.innerHTML = `<div class="card"><div class="card-header"><div class="card-title">🚚 5 Gallon truck analysis <span class="text-sm" style="font-weight:400;">— loading, returns, balance, sales, leakers, OCS and deposit bottles for each route, and the comparison with PRISM</span></div></div><div id="g5tBody"></div></div>`;
      if (ref) ref.insertAdjacentElement('afterend', d); else (Q('.view') ? Q('.view').parentNode : document.body).appendChild(d); }
    if (!Q('.nav-item[data-view="g5t"]')) { const ref = Q('.nav-item[data-view="g5"]') || Q('.nav-item[data-view="users"]'); if (ref) { const n = document.createElement('div'); n.className = 'nav-item'; n.dataset.view = 'g5t'; n.dataset.perm = 'g5'; n.innerHTML = '<span class="icon">🚚</span><span>5G truck analysis</span><span class="badge new">NEW</span>'; ref.insertAdjacentElement('afterend', n); } }
    try { if (typeof VIEW_META !== 'undefined' && !VIEW_META.g5t) VIEW_META.g5t = { title: '5 Gallon truck analysis', sub: 'Loading, returns, balance, sales, leakers, OCS and deposit bottles per route + PRISM comparison' }; } catch (e) { }
    try { const el = Q('.nav-item[data-view="g5t"]'); if (el && typeof navOrig !== 'undefined' && navOrig && !navMeta.g5t) { navMeta.g5t = { el, name: '5G truck analysis' }; const g = navOrig.groups.find(x => x.items.includes('g5')); if (g && !g.items.includes('g5t')) g.items.splice(g.items.indexOf('g5') + 1, 0, 'g5t'); navApply(true); } } catch (e) { }
    const nav = Q('.nav-item[data-view="g5t"]');
    if (nav && !nav._gt) { nav._gt = 1; nav.addEventListener('click', () => { if (nav.classList.contains('locked')) return; document.querySelectorAll('.nav-item').forEach(n => n.classList.remove('active')); nav.classList.add('active'); document.querySelectorAll('.view').forEach(v => v.classList.remove('active')); const v = Q('#view-g5t'); if (v) v.classList.add('active'); try { Q('#topbarTitle').textContent = VIEW_META.g5t.title; Q('#topbarSub').textContent = VIEW_META.g5t.sub; } catch (e) { } render(); if (!S.loaded && !S.busy) load(); }); }
  }
  mount(); render();
  setInterval(() => { if (!Q('.nav-item[data-view="g5t"]')) mount(); }, 4000);
  window.G5T = { S, cfg, load, build, analyse, compare, pRead, render };
})();
