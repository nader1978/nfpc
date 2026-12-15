/* ============================================================
   ⏱ OT OBSERVATIONS — a monthly hours target per warehouse, followed day by day from the daily attendance
   Baseline  = the warehouse's last-month hours from the WH Monthly KPI file (normal + overtime = total working hours).
   OT target = total hours × the location OT-rate target × (1 − margin)   (margin default 5 %, changeable per warehouse by the administrator).
   Normal target = total hours − OT target.
   Progress  = month-to-date normal / OT hours from the attendance list (same calculation as the Management report: a2Calc), up to the last uploaded day.
   Advice    = remaining hours ÷ remaining days → hours per day, and the staff needed (normal, weekday OT, week-off OT).
   The administrator publishes the targets once (SharePoint App_Config_tbl → WhOtTargets) so every warehouse in-charge sees them.
   ============================================================ */
(function () {
  'use strict';
  const Q = s => document.querySelector(s), esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const LSK = 'orbit_whot_v1', ITEM = 'WhOtTargets', DOWN = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'], MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const fN = (v, d) => v == null || !isFinite(v) ? '—' : Number(v).toLocaleString(undefined, { minimumFractionDigits: d || 0, maximumFractionDigits: d || 0 });
  const isAdm = () => { try { return typeof isAdmin === 'function' && !!isAdmin(); } catch (e) { return false; } };
  const nk = v => String(v == null ? '' : v).toLowerCase().replace(/[^a-z0-9]/g, ''), core = v => nk(v).replace(/warehouse|store|whs?$/g, '');
  const dow = d => new Date(d + 'T12:00:00Z').getUTCDay(), dim = ym => new Date(Date.UTC(+ym.slice(0, 4), +ym.slice(5), 0)).getUTCDate();
  const dstr = (ym, d) => ym + '-' + String(d).padStart(2, '0'), dmy = d => d.slice(8) + ' ' + MON[+d.slice(5, 7) - 1];
  const mlab = ym => MON[+ym.slice(5) - 1] + ' ' + ym.slice(0, 4);
  /* ---------- the published setup ---------- */
  const DEF = { adj: 5, wdCap: 3, weCap: 8, nrm: 0, we: null, wh: {}, month: '', by: '', at: '' };   /* wh[name] = { n, o, hc, rt, adj, tot, map } */
  let CFG = JSON.parse(JSON.stringify(DEF)); try { Object.assign(CFG, JSON.parse(localStorage.getItem(LSK) || '{}')); } catch (e) { }
  const S = { tab: 'my', wh: '', ym: '', msg: '', busy: false, loaded: false, err: '' };
  const saveLocal = () => { try { localStorage.setItem(LSK, JSON.stringify(CFG)); } catch (e) { } };
  async function pull() { try { const c = await tpCtx(); if (!c) return; const its = await fetchAllItems(c.siteId, c.listId, c.token), it = its.filter(x => String((x.fields || {}).Title || '').trim() === ITEM)[0]; if (!it) return; const j = JSON.parse(String((it.fields || {}).Config_Value || '')); if (j && j.wh) { CFG = Object.assign(JSON.parse(JSON.stringify(DEF)), j); saveLocal(); } } catch (e) { } }
  async function push() { saveLocal(); const c = await tpCtx(); if (!c) throw new Error('sign in / Site URL is not ready'); CFG.by = (typeof getCurrentUserValue === 'function' ? getCurrentUserValue() : '') || ''; CFG.at = new Date().toISOString().slice(0, 16).replace('T', ' ');
    const its = await fetchAllItems(c.siteId, c.listId, c.token), ex = its.filter(x => String((x.fields || {}).Title || '').trim() === ITEM)[0], val = JSON.stringify(CFG);
    if (ex) await updateItem(c.siteId, c.listId, ex.id, spCoerceFields(c.listId, { Config_Value: val }), c.token); else await createItem(c.siteId, c.listId, { Title: ITEM, Config_Value: val }, c.token); }
  /* ---------- attendance (read by itself, like the Attendance by Employees page) ---------- */
  const haveAt = () => typeof at !== 'undefined' && at.rows && at.rows.length;
  async function loadAtt(force) {
    S.err = ''; if (typeof at === 'undefined') { S.err = 'The attendance module is not available.'; return; }
    if (!haveAt() && typeof atIdbRestore === 'function') { try { await atIdbRestore(); } catch (e) { } }
    if (haveAt() && !force) return;
    try { if (getGlobalAccessToken() && getGlobalSiteUrl()) { const cfg = typeof atSpCfg === 'function' ? atSpCfg() : { mode: 'list' }; if (cfg.mode === 'file') { if (typeof atSpSync === 'function') await atSpSync(true); } else { const C = await atListCtx(); await atListLoad(C, force ? 'replace' : undefined); } } }
    catch (e) { if (!haveAt()) S.err = 'Could not read the attendance from SharePoint: ' + (e.message || e); }
    for (let i = 0; i < 120 && !haveAt() && typeof atSpSync === 'function' && atSpSync.busy; i++) await new Promise(r => setTimeout(r, 500));
    try { if (window.AEM && (force || !(AEM.E.emp && AEM.E.emp.length))) { S.msg = '⏳ Reading Employees_tbl (WHs_Link) from Attendance by Employees…'; render(); for (let i = 0; i < 120 && AEM.E.loading; i++) await new Promise(r => setTimeout(r, 500)); if (!(AEM.E.emp && AEM.E.emp.length)) await AEM.load(!!force); S.msg = ''; } } catch (e) { S.msg = '⚠ Employees_tbl not read: ' + (e.message || e); }
    if (!haveAt() && !S.err) S.err = 'No attendance data was found. Upload the daily attendance in Attendance Analytics (or check the SharePoint connection) and press Refresh.';
  }
  /* ---------- warehouse mapping: KPI name → attendance warehouse ---------- */
  /* the warehouse of an attendance row = the WHs_Link of the employee in Employees_tbl, exactly as the Attendance by Employees page links them (by file number);
     where the employee has none, the Management-report link, then the location written in the attendance */
  const aemCol = () => { const E = window.AEM && AEM.E; if (!E || !E.cols) return ''; const c = E.cols.find(c => /^whs.?_?link$/i.test(c.name) || /^whs.?_?link$/i.test(c.label)) || E.cols.find(c => /^whs?$|warehouse/i.test(c.name) || /warehouse/i.test(c.label)); return c ? c.name : ''; };
  const kF = v => { try { return atKey(v); } catch (e) { return String(v == null ? '' : v).trim().replace(/^0+/, '').toUpperCase(); } };
  const keyOf = r => { try { const E = window.AEM && AEM.E, c = aemCol(); if (E && c && E.map && E.map.size) { const o = E.map.get(kF(r.id)), w = o && o.v[c]; if (w) return String(w).trim(); } } catch (e) { }
    let w = ''; try { w = a2MngtWh(r); } catch (e) { } if (w) return w; try { return String(a2StoreRaw(r) || r.loc || r.sec || '').trim(); } catch (e) { return String(r.loc || r.sec || '').trim(); } };
  const attWhs = () => { const s = new Map(); try { const E = window.AEM && AEM.E, c = aemCol(); if (E && c) E.emp.forEach(o => { const w = o.v[c]; if (w) s.set(String(w).trim(), 1); }); } catch (e) { }
    if (haveAt()) at.rows.forEach(r => { const w = keyOf(r); if (w && w !== '(blank)') s.set(w, 1); }); return [...s.keys()].sort(); };
  const autoMap = name => { const A = attWhs(), c = core(name); return A.find(a => nk(a) === nk(name)) || A.find(a => core(a) === c) || A.find(a => c && (core(a).includes(c) || c.includes(core(a)))) || ''; };
  const whList = () => Object.keys(CFG.wh).sort((a, b) => a.localeCompare(b));
  const mapOf = n => (CFG.wh[n] && CFG.wh[n].map) || autoMap(n);
  const mine = () => { const names = whList().filter(n => mapOf(n)); if (isAdm()) return names; const vis = new Set(attWhs()); return names.filter(n => vis.has(mapOf(n))); };
  /* ---------- the month figures of one warehouse ---------- */
  const modeStd = a => { const m = new Map(); a.forEach(x => m.set(x, (m.get(x) || 0) + 1)); let b = 0, bn = 0; m.forEach((n, k) => { if (n > bn) { b = k; bn = n; } }); return b; };
  function rowsOf(name, a, b) { const w = mapOf(name); if (!w || !haveAt()) return []; return at.rows.filter(r => r.date >= a && r.date <= b && keyOf(r) === w); }
  function weekendDows(name, ym) { if (CFG.we && CFG.we.length) return CFG.we; const last = dstr(ym, dim(ym)), from = new Date(Date.parse(last + 'T12:00:00Z') - 56 * 864e5).toISOString().slice(0, 10), R = rowsOf(name, from, last), c = Array(7).fill(0), t = Array(7).fill(0);
    R.forEach(r => { let k = ''; try { k = a2Calc(r).type; } catch (e) { return; } const d = dow(r.date); if (r.st === 'Present' || r.st === 'One punch') { t[d]++; if (k === 'Week-off') c[d]++; } });
    const w = [0, 1, 2, 3, 4, 5, 6].filter(d => t[d] >= 3 && c[d] / t[d] > .4); return w.length ? w : [5]; }
  function calc(name, ym) {
    const B = CFG.wh[name] || {}, adj = B.adj != null && B.adj !== '' ? +B.adj : +CFG.adj, rt = +B.rt, N = +B.n || 0, O = +B.o || 0, tot = +B.tot > 0 ? +B.tot : N + O, R = { name, ym, adj, rt, base: { n: N, o: O, tot }, ok: false };
    if (!(tot > 0) || !(rt > 0)) { R.why = 'No baseline: import the last-month hours and the OT-rate target from the KPI file in ⚙ Setup.'; return R; }
    R.otT = tot * rt * (1 - adj / 100); R.nT = tot - R.otT; R.tot = tot; R.effRate = R.otT / tot;
    const days = dim(ym), first = dstr(ym, 1), last = dstr(ym, days), rows = rowsOf(name, first, last); R.rows = rows; R.map = mapOf(name); R.days = days;
    const we = weekendDows(name, ym); R.we = we; R.dayInfo = []; const byD = new Map();
    rows.forEach(r => { let c; try { c = a2Calc(r); } catch (e) { return; } let o = byD.get(r.date); if (!o) byD.set(r.date, o = { nh: 0, ot: 0, h: 0, n: 0, p: 0 }); o.nh += c.nh; o.ot += c.ot; o.h += c.h; if (c.h > 0) { o.n++; if (c.ot > 0) o.p++; } });
    const dates = [...byD.keys()].sort(), lastD = dates.length ? dates[dates.length - 1] : ''; R.lastD = lastD; R.hasData = !!lastD;
    const lastDay = lastD ? +lastD.slice(8) : 0; R.elapsed = lastDay; R.left = days - lastDay;
    const isWe = d => we.includes(dow(dstr(ym, d))); let nWd = 0, nWe = 0; for (let d = 1; d <= days; d++) isWe(d) ? nWe++ : nWd++;
    let remWd = 0, remWe = 0; for (let d = lastDay + 1; d <= days; d++) isWe(d) ? remWe++ : remWd++; R.nWd = nWd; R.nWe = nWe; R.remWd = remWd; R.remWe = remWe;
    /* history: how much of the OT falls on week-off days */
    let oWe = 0, oAll = 0; const hs = new Date(Date.parse(first + 'T12:00:00Z') - 31 * 864e5).toISOString().slice(0, 10); rowsOf(name, hs, last).forEach(r => { let c; try { c = a2Calc(r); } catch (e) { return; } oAll += c.ot; if (we.includes(dow(r.date))) oWe += c.ot; });
    R.weShare = oAll > 30 ? Math.min(.9, oWe / oAll) : (nWe ? .3 : 0); if (!nWe) R.weShare = 0;
    /* daily allocation of the month's OT target (weekday days share (1−weShare), week-off days share weShare) */
    const alloc = d => isWe(d) ? (nWe ? R.otT * R.weShare / nWe : 0) : (nWd ? R.otT * (1 - R.weShare) / nWd : 0);
    let cN = 0, cO = 0, cT = 0, cNt = 0;
    for (let d = 1; d <= days; d++) { const ds = dstr(ym, d), o = byD.get(ds), we1 = isWe(d), past = d <= lastDay; const a = alloc(d), nA = we1 ? 0 : (R.nT / Math.max(1, nWd)); cT += a; cNt += nA;
      if (o) { cN += o.nh; cO += o.ot; } R.dayInfo.push({ d, ds, we: we1, past, has: !!o, nh: o ? o.nh : null, ot: o ? o.ot : null, n: o ? o.n : 0, p: o ? o.p : 0, cN: past ? cN : null, cO: past ? cO : null, cT, cNt, a }); }
    R.mtdN = cN; R.mtdO = cO; R.mtdH = cN + cO; R.mtdRate = R.mtdH ? cO / R.mtdH : 0;
    const dd = lastDay ? R.dayInfo[lastDay - 1] : null; R.paceT = dd ? dd.cT : 0; R.paceN = dd ? dd.cNt : 0; R.otVs = R.mtdO - R.paceT;   /* + = above the pace */
    R.remO = Math.max(0, R.otT - R.mtdO); R.remN = Math.max(0, R.nT - R.mtdN); R.overO = Math.max(0, R.mtdO - R.otT);
    R.usedPct = R.otT ? R.mtdO / R.otT : 0; R.timePct = lastDay / days;
    const avgO = lastDay ? R.mtdO / lastDay : 0; R.proj = R.mtdO + avgO * R.left; R.projVs = R.otT ? (R.proj - R.otT) / R.otT : 0;
    /* advice for the remaining days */
    const std = modeStd(rows.map(r => { try { return a2Calc(r).nrm; } catch (e) { return 0; } }).filter(Boolean)) || +CFG.nrm || 9; R.std = std;
    const wOT = R.remO * (1 - R.weShare), eOT = R.remO * R.weShare; R.wdOT = remWd ? wOT / remWd : 0; R.weOT = remWe ? eOT / remWe : 0; if (!remWe) R.wdOT = remWd ? R.remO / remWd : 0; if (!remWd) R.weOT = remWe ? R.remO / remWe : 0;
    R.wdN = remWd ? R.remN / remWd : 0;   /* normal hours are planned on the working (non-week-off) days */
    R.sN = Math.ceil(R.wdN / std - 1e-9); R.sOw = Math.ceil(R.wdOT / (+CFG.wdCap || 3) - 1e-9); R.sOe = Math.ceil(R.weOT / (+CFG.weCap || 8) - 1e-9);
    R.sugH = R.wdN + R.wdOT; R.ok = true; return R; }
  const stat = R => !R.ok || !R.hasData ? ['', 'no data'] : R.mtdO > R.otT ? ['miss', 'Target already exceeded'] : R.otVs > R.paceT * .1 + 1 ? ['miss', 'Above the pace'] : R.otVs > 0 ? ['near', 'Slightly above the pace'] : ['ok', 'Within the pace'];
  const bdg = s => s[0] ? `<span class="wot-b wot-${s[0]}">${s[1]}</span>` : '<span class="wot-na">no data</span>';
  /* ---------- pages ---------- */
  const curYM = () => { if (S.ym) return S.ym; const ds = haveAt() ? at.rows.map(r => r.date).sort() : []; return (ds.length ? ds[ds.length - 1] : new Date().toISOString().slice(0, 10)).slice(0, 7); };
  const ymOpts = () => { const s = new Set(haveAt() ? at.rows.map(r => r.date.slice(0, 7)) : []); s.add(curYM()); return [...s].sort().reverse(); };
  function bar() { const L = mine(), ym = curYM();
    return `<div class="wot-bar"><label>Month <select data-wot="ym">${ymOpts().map(m => `<option value="${m}"${m === ym ? ' selected' : ''}>${mlab(m)}</option>`).join('')}</select></label>${S.tab === 'my' || S.tab === 'ob' || S.tab === 'st' ? `<label>Warehouse <select data-wot="wh">${L.map(n => `<option${n === S.wh ? ' selected' : ''}>${esc(n)}</option>`).join('')}</select></label>` : ''}<button type="button" class="secondary small" data-wot="refresh">🔄 Refresh attendance</button></div>`; }
  const tile = (t, v, sub, cls) => `<div class="wot-tile ${cls || ''}"><small>${t}</small><b>${v}</b><span>${sub || ''}</span></div>`;
  function myPage() {
    const n = S.wh, R = n ? calc(n, curYM()) : null; if (!R) return '<div class="wot-empty">No warehouse is set up for you yet. The administrator publishes the targets in ⚙ Setup.</div>'; if (!R.ok) return `<div class="wot-empty">${esc(R.why)}</div>`;
    const st = stat(R), td = R.lastD ? R.dayInfo[+R.lastD.slice(8) - 1] : null, nx = R.dayInfo.find(x => !x.past);
    let h = `<div class="wot-tiles">${tile('Monthly OT target', fN(R.otT) + ' h', `${fN(R.effRate * 100, 1)}% of ${fN(R.tot)} h · location target ${fN(R.rt * 100, 1)}% − ${fN(R.adj, 1)}%`)}
      ${tile('OT used so far', fN(R.mtdO) + ' h', `${fN(R.usedPct * 100, 0)}% of the target · ${fN(R.timePct * 100, 0)}% of the month`, 'wot-s-' + st[0])}
      ${tile('OT remaining', fN(R.remO) + ' h', R.overO ? `<b style="color:#dc2626">over by ${fN(R.overO)} h</b>` : `${R.left} day(s) left`, R.overO ? 'wot-s-miss' : '')}
      ${tile('Pace today', (R.otVs > 0 ? '+' : '') + fN(R.otVs) + ' h', `vs the ${fN(R.paceT)} h planned up to ${R.lastD ? dmy(R.lastD) : '—'}`, 'wot-s-' + st[0])}
      ${tile('Normal hours', fN(R.mtdN) + ' / ' + fN(R.nT), `${fN(R.remN)} h remaining`)}
      ${tile('Projected month-end OT', fN(R.proj) + ' h', `${R.projVs > 0 ? '+' : ''}${fN(R.projVs * 100, 0)}% vs target at the current daily rate`, R.projVs > .05 ? 'wot-s-miss' : R.projVs > 0 ? 'wot-s-near' : 'wot-s-ok')}</div>
      <div class="wot-note">${bdg(st)} Attendance data up to <b>${R.lastD ? dmy(R.lastD) : 'no day uploaded'}</b>. Calendar ${R.days} days · ${R.nWd} working + ${R.nWe} week-off (${R.we.map(d => DOWN[d]).join('/')}) · <b>${R.left}</b> days left (${R.remWd} working, ${R.remWe} week-off). Week-off days carry ${fN(R.weShare * 100, 0)}% of the OT (from the last 30 days).</div>
      <div class="wot-h">🧭 What to plan for the remaining ${R.left} day(s)</div>
      <div class="wot-w"><table class="wot-t"><thead><tr><th>Day type</th><th>Days left</th><th>Normal h / day</th><th>OT h / day</th><th>Total h / day</th><th>Staff needed (normal)</th><th>Staff on OT</th></tr></thead><tbody>
      <tr><td><b>Working day</b></td><td class="n">${R.remWd}</td><td class="n">${fN(R.wdN, 1)}</td><td class="n">${fN(R.wdOT, 1)}</td><td class="n"><b>${fN(R.wdN + R.wdOT, 1)}</b></td><td class="n"><b>${R.remWd ? R.sN : '—'}</b> <small>(${R.std} h shift)</small></td><td class="n"><b>${R.remWd ? R.sOw : '—'}</b> <small>(max ${CFG.wdCap} h each)</small></td></tr>
      <tr><td><b>Week-off (WE)</b></td><td class="n">${R.remWe}</td><td class="n">—</td><td class="n">${fN(R.weOT, 1)}</td><td class="n"><b>${fN(R.weOT, 1)}</b></td><td class="n">—</td><td class="n"><b>${R.remWe ? R.sOe : '—'}</b> <small>(${CFG.weCap} h each)</small></td></tr></tbody></table></div>
      <div class="wot-note">Suggestion = remaining hours ÷ remaining days, staff = hours ÷ hours per person. ${R.remO <= 0 ? '<b style="color:#dc2626">The OT target is used up — avoid further overtime or get approval for the extra hours.</b>' : ''}</div>`;
    if (nx) h += `<div class="wot-h">📌 Next day — ${dmy(nx.ds)} (${DOWN[dow(nx.ds)]}, ${nx.we ? 'week-off' : 'working day'}) target</div><div class="wot-tiles">${nx.we ? tile('OT hours', fN(R.weOT, 1) + ' h', `${R.sOe} staff × ${CFG.weCap} h`) : tile('Normal hours', fN(R.wdN, 1) + ' h', `${R.sN} staff × ${R.std} h`) + tile('OT hours', fN(R.wdOT, 1) + ' h', `${R.sOw} staff × max ${CFG.wdCap} h`)}</div>`;
    h += `<div class="wot-h">📅 Day by day — ${esc(n)} · ${mlab(R.ym)}</div><div class="wot-w"><table class="wot-t"><thead><tr><th>Date</th><th>Type</th><th>Staff worked</th><th>Normal h</th><th>OT h</th><th>OT planned that day</th><th>OT to date</th><th>OT planned to date</th><th>Status</th></tr></thead><tbody>${R.dayInfo.map(x => { const bad = x.past && x.cO != null && x.cO > x.cT + 1, over = x.has && x.ot > x.a * 1.25 + 2;
      return `<tr class="${x.we ? 'wot-we' : ''} ${!x.past ? 'wot-fut' : ''}"><td><b>${dmy(x.ds)}</b> <small>${DOWN[dow(x.ds)]}</small></td><td>${x.we ? 'WE' : 'Working'}</td><td class="n">${x.has ? x.n : (x.past ? '<span class="wot-na">no data</span>' : '')}</td><td class="n">${x.has ? fN(x.nh) : ''}</td><td class="n ${over ? 'wot-red' : ''}">${x.has ? fN(x.ot) : ''}</td><td class="n">${fN(x.a, 1)}</td><td class="n">${x.past && x.cO != null ? fN(x.cO) : ''}</td><td class="n">${fN(x.cT)}</td><td>${!x.past ? '' : bad ? '<span class="wot-b wot-miss">Above pace</span>' : x.has ? '<span class="wot-b wot-ok">OK</span>' : ''}</td></tr>`; }).join('')}</tbody></table></div>`;
    return h; }
  function allPage() {
    const ym = curYM(), L = mine().map(n => calc(n, ym)); const ok = L.filter(r => r.ok && r.hasData), cnt = k => ok.filter(r => stat(r)[0] === k).length;
    return `<div class="wot-h">🏭 All warehouses — ${mlab(ym)}: <span class="wot-b wot-ok">${cnt('ok')} within pace</span> <span class="wot-b wot-near">${cnt('near')} slightly above</span> <span class="wot-b wot-miss">${cnt('miss')} above / exceeded</span></div>
    <div class="wot-w"><table class="wot-t"><thead><tr><th>Warehouse</th><th>Baseline hours (last month)</th><th>OT target h</th><th>OT used h</th><th>% of target</th><th>% of month</th><th>Pace</th><th>Projected OT</th><th>Normal used / target</th><th>Days left (wk/WE)</th><th>OT h/day (wk / WE)</th><th>Staff normal</th><th>Staff OT (wk / WE)</th><th>Status</th></tr></thead><tbody>${L.map(R => !R.ok ? `<tr><td><b>${esc(R.name)}</b></td><td colspan="13"><span class="wot-na">${esc(R.why)}</span></td></tr>` : `<tr><td><b>${esc(R.name)}</b></td><td class="n">${fN(R.tot)}</td><td class="n">${fN(R.otT)}</td><td class="n"><b>${R.hasData ? fN(R.mtdO) : '—'}</b></td><td class="n">${R.hasData ? fN(R.usedPct * 100, 0) + '%' : '—'}</td><td class="n">${R.hasData ? fN(R.timePct * 100, 0) + '%' : '—'}</td><td class="n ${R.otVs > 0 ? 'wot-red' : ''}">${R.hasData ? (R.otVs > 0 ? '+' : '') + fN(R.otVs) : '—'}</td><td class="n ${R.projVs > .05 ? 'wot-red' : ''}">${R.hasData ? fN(R.proj) : '—'}</td><td class="n">${fN(R.mtdN)} / ${fN(R.nT)}</td><td class="n">${R.left} (${R.remWd}/${R.remWe})</td><td class="n">${fN(R.wdOT, 1)} / ${fN(R.weOT, 1)}</td><td class="n">${R.sN}</td><td class="n">${R.sOw} / ${R.sOe}</td><td>${bdg(stat(R))}</td></tr>`).join('') || '<tr><td colspan="14">Nothing is set up yet.</td></tr>'}</tbody></table></div>`; }
  function obPage() {
    const n = S.wh, R = n ? calc(n, curYM()) : null; if (!R || !R.ok) return '<div class="wot-empty">' + (R ? esc(R.why) : 'No warehouse selected.') + '</div>';
    const out = [], add = (t, c) => out.push(`<li class="${c || ''}">${t}</li>`), st = stat(R);
    if (!R.hasData) add('No attendance has been uploaded for ' + mlab(R.ym) + ' yet.', 'wot-warn');
    else { add(`Up to <b>${dmy(R.lastD)}</b> the warehouse worked <b>${fN(R.mtdH)} h</b> (${fN(R.mtdN)} normal + <b>${fN(R.mtdO)} OT</b>): OT rate <b>${fN(R.mtdRate * 100, 1)}%</b> against the target <b>${fN(R.effRate * 100, 1)}%</b> (location ${fN(R.rt * 100, 1)}% − ${fN(R.adj, 1)}%).`, st[0] === 'miss' ? 'wot-warn' : '');
      add(`OT used <b>${fN(R.usedPct * 100, 0)}%</b> of the monthly target while <b>${fN(R.timePct * 100, 0)}%</b> of the month has passed — ${R.otVs > 0 ? `<b style="color:#dc2626">${fN(R.otVs)} h above</b>` : `${fN(-R.otVs)} h below`} the planned pace.`, R.otVs > 0 ? 'wot-warn' : '');
      add(`At the current daily rate the month will close with about <b>${fN(R.proj)} OT hours</b> (${R.projVs > 0 ? '+' : ''}${fN(R.projVs * 100, 0)}% vs the ${fN(R.otT)} h target).`, R.projVs > 0 ? 'wot-warn' : '');
      if (R.overO) add(`<b style="color:#dc2626">The monthly OT target is already exceeded by ${fN(R.overO)} h</b> with ${R.left} day(s) left.`, 'wot-warn');
      const hi = R.dayInfo.filter(x => x.has && x.ot > x.a * 1.25 + 2).sort((a, b) => b.ot - a.ot).slice(0, 5); if (hi.length) add(`Days with OT well above the plan: ${hi.map(x => `${dmy(x.ds)} (${fN(x.ot)} h vs ${fN(x.a, 1)} planned)`).join(' · ')}.`, 'wot-warn');
      const wo = R.dayInfo.filter(x => x.we && x.has).reduce((s, x) => s + x.ot, 0); if (R.mtdO) add(`<b>${fN(wo / R.mtdO * 100, 0)}%</b> of this month's OT fell on week-off days (plan assumes ${fN(R.weShare * 100, 0)}%).`);
      const ppl = new Map(); R.rows.forEach(r => { let c; try { c = a2Calc(r); } catch (e) { return; } if (c.ot <= 0) return; const k = r.id; let o = ppl.get(k); if (!o) ppl.set(k, o = { name: r.name, ot: 0, d: 0 }); o.ot += c.ot; o.d++; }); const top = [...ppl.values()].sort((a, b) => b.ot - a.ot).slice(0, 5);
      if (top.length) add(`Highest OT so far: ${top.map(p => `${esc(p.name)} ${fN(p.ot)} h (${p.d} days)`).join(' · ')}.`);
      const noD = R.dayInfo.filter(x => x.past && !x.has).map(x => dmy(x.ds)); if (noD.length) add(`No attendance recorded for: ${noD.slice(0, 10).join(', ')}${noD.length > 10 ? ' …' : ''} — upload these days so the figures are complete.`, 'wot-warn');
      if (R.mtdN > R.paceN * 1.1 + 5) add(`Normal hours are above the plan (${fN(R.mtdN)} h vs ${fN(R.paceN)} h) — check whether staff is above the headcount needed.`); else if (R.mtdN < R.paceN * .9 - 5) add(`Normal hours are below the plan (${fN(R.mtdN)} h vs ${fN(R.paceN)} h) — work is being covered by overtime instead of normal hours.`, 'wot-warn'); }
    if (R.ok && R.left > 0) add(`For the remaining <b>${R.left}</b> days: about <b>${fN(R.wdN + R.wdOT, 1)} h/day</b> on working days (${R.sN} staff normal + ${R.sOw} on OT) and <b>${fN(R.weOT, 1)} OT h/day</b> on week-off days (${R.sOe} staff).`);
    return `<div class="wot-h">📝 Observations — ${esc(n)} · ${mlab(R.ym)} ${bdg(st)}</div><ul class="wot-ul">${out.join('')}</ul>`; }
  /* the staff under a warehouse: Employees_tbl (WHs_Link) + anyone who has attendance there, with the month-to-date hours */
  function staffOf(R) {
    const m = new Map(), c = aemCol(), E = window.AEM && AEM.E, nmCol = E && E.nameCol;
    if (E && c && E.emp) E.emp.forEach(o => { if (String(o.v[c] || '').trim() === R.map) m.set(o.k, { file: o.file, name: o.name || (nmCol ? o.v[nmCol] : '') || '', pos: '', d: 0, nh: 0, ot: 0, we: 0, last: '', emp: true }); });
    R.rows.forEach(r => { let cc; try { cc = a2Calc(r); } catch (e) { return; } const k = kF(r.id); let o = m.get(k); if (!o) m.set(k, o = { file: r.id, name: r.name, pos: '', d: 0, nh: 0, ot: 0, we: 0, last: '', emp: false }); if (!o.name) o.name = r.name; if (r.pos) o.pos = r.pos;
      if (cc.h > 0) { o.d++; o.nh += cc.nh; o.ot += cc.ot; if (R.we.includes(dow(r.date))) o.we += cc.ot; if (r.date > o.last) o.last = r.date; } });
    return [...m.values()].sort((a, b) => b.ot - a.ot || String(a.name).localeCompare(String(b.name))); }
  function stPage() {
    const n = S.wh, R = n ? calc(n, curYM()) : null; if (!R || !R.ok) return '<div class="wot-empty">' + (R ? esc(R.why) : 'No warehouse selected.') + '</div>';
    const L = staffOf(R), N = L.length, fair = N ? R.otT / N : 0, tot = L.reduce((a, o) => a + o.ot, 0), act = L.filter(o => o.d > 0).length;
    return `<div class="wot-tiles">${tile('Staff in the warehouse', fN(N), 'from Employees_tbl · ' + fN(act) + ' worked this month')}${tile('OT target per person', fN(fair, 1) + ' h', 'monthly OT target ÷ staff')}${tile('OT so far', fN(tot) + ' h', 'avg ' + fN(act ? tot / act : 0, 1) + ' h per working person')}${tile('Staff above their share', fN(L.filter(o => fair && o.ot > fair).length), 'already over ' + fN(fair, 1) + ' h OT', L.some(o => fair && o.ot > fair) ? 'wot-s-miss' : 'wot-s-ok')}</div>
    <div class="wot-note">Staff under <b>${esc(R.map)}</b> (WHs_Link in Employees_tbl, as in Attendance by Employees), with their hours from ${dmy(dstr(R.ym, 1))} to ${R.lastD ? dmy(R.lastD) : '—'}. Sorted by OT hours; the share column compares each person's OT with an equal share of the warehouse's monthly OT target.</div>
    <div class="wot-w"><table class="wot-t"><thead><tr><th>#</th><th>File no.</th><th>Name</th><th>Position</th><th>Days worked</th><th>Normal h</th><th>OT h</th><th>OT h / day worked</th><th>Week-off OT h</th><th>% of own share</th><th>Last day</th><th>Flag</th></tr></thead><tbody>${L.map((o, i) => { const sh = fair ? o.ot / fair : 0, avg = o.d ? o.ot / o.d : 0, flag = !o.d ? '<span class="wot-na">no attendance</span>' : sh > 1 ? '<span class="wot-b wot-miss">Above share</span>' : sh > .8 ? '<span class="wot-b wot-near">Near share</span>' : avg > (+CFG.wdCap || 3) ? '<span class="wot-b wot-near">High daily OT</span>' : '<span class="wot-b wot-ok">OK</span>';
      return `<tr><td>${i + 1}</td><td>${esc(o.file)}</td><td><b>${esc(o.name)}</b>${o.emp ? '' : ' <span class="wot-na">not in Employees_tbl</span>'}</td><td>${esc(o.pos)}</td><td class="n">${o.d}</td><td class="n">${fN(o.nh)}</td><td class="n"><b>${fN(o.ot)}</b></td><td class="n">${fN(avg, 1)}</td><td class="n">${fN(o.we)}</td><td class="n">${fair ? fN(sh * 100, 0) + '%' : '—'}</td><td>${o.last ? dmy(o.last) : ''}</td><td>${flag}</td></tr>`; }).join('') || '<tr><td colspan="12">No staff found for this warehouse.</td></tr>'}</tbody></table></div>`; }
  function setupPage() {
    if (!isAdm()) return '<div class="wot-empty">Only an administrator can change the targets. They are published for every warehouse in-charge.</div>';
    const KP = window.WHKPI, hasK = KP && KP.D && Object.keys(KP.D().k).length, ms = hasK ? KP.months() : [], names = whList();
    return (haveAt() ? '' : '<div class="wot-note" style="color:#b45309">⚠ The attendance is not loaded, so the attendance warehouses cannot be listed. <button type="button" class="secondary small" data-wot="refresh">🔄 Refresh attendance</button> or check the SharePoint connection.</div>') + `<div class="wot-note">Each warehouse gets a <b>monthly hours target</b> from its last-month KPI hours: <b>total hours × OT-rate target × (1 − margin)</b> = OT target; the rest are normal hours. The margin (default ${CFG.adj}%) and every figure can be changed. Press <b>Publish</b> to make the targets visible to the warehouse in-charges.</div>
    <div class="wot-bar"><label>Baseline month (KPI)<select data-wot="kmonth" ${hasK ? '' : 'disabled'}>${ms.slice().reverse().map(m => `<option value="${m}">${mlab(m)}</option>`).join('') || '<option>Load the KPI file first</option>'}</select></label><button type="button" class="small" data-wot="import" ${hasK ? '' : 'disabled'}>⬇ Import from KPI file</button>
      <label>Default margin %<input type="number" step="0.5" data-wot="adj" value="${CFG.adj}" style="width:80px"></label><label>Max OT h / person (working day)<input type="number" step="0.5" data-wot="wdCap" value="${CFG.wdCap}" style="width:80px"></label><label>Hours / person (week-off)<input type="number" step="0.5" data-wot="weCap" value="${CFG.weCap}" style="width:80px"></label>
      <label>Week-off days<span class="wot-dows">${DOWN.map((d, i) => `<label class="wot-ck"><input type="checkbox" data-wot="we" value="${i}" ${CFG.we && CFG.we.includes(i) ? 'checked' : ''}>${d}</label>`).join('')}</span></label><button type="button" class="success" data-wot="publish">📤 Publish for everybody</button></div>
    <div class="wot-note">Week-off days: leave all unticked to let the system learn them from the attendance (the day most staff are on week-off). ${CFG.at ? 'Last published ' + esc(CFG.at) + (CFG.by ? ' by ' + esc(CFG.by) : '') + (CFG.month ? ' · baseline ' + esc(CFG.month) : '') : 'Nothing published yet.'}</div>
    <div class="wot-w"><table class="wot-t"><thead><tr><th>Warehouse (KPI)</th><th>Attendance warehouse</th><th>Normal h (last month)</th><th>OT h (last month)</th><th>Total hours used</th><th>Headcount</th><th>Location OT-rate target %</th><th>Margin % (blank = default)</th><th>OT target h</th><th>Normal target h</th></tr></thead><tbody>${names.map(n => { const B = CFG.wh[n], R = calc(n, curYM()), A = attWhs(), m = B.map || '';
      return `<tr><td><b>${esc(n)}</b></td><td><select data-wi="map" data-n="${esc(n)}"><option value="">(auto: ${esc(autoMap(n) || 'none found')})</option>${A.map(a => `<option${a === m ? ' selected' : ''}>${esc(a)}</option>`).join('')}</select></td>${['n', 'o'].map(k => `<td><input type="number" data-wi="${k}" data-n="${esc(n)}" value="${B[k] == null ? '' : Math.round(B[k])}"></td>`).join('')}<td><input type="number" data-wi="tot" data-n="${esc(n)}" value="${B.tot || ''}" placeholder="${fN((+B.n || 0) + (+B.o || 0))}"></td><td class="n">${B.hc == null ? '—' : fN(B.hc)}</td><td><input type="number" step="0.1" data-wi="rtp" data-n="${esc(n)}" value="${B.rt ? +(B.rt * 100).toFixed(2) : ''}"></td><td><input type="number" step="0.5" data-wi="adj" data-n="${esc(n)}" value="${B.adj == null ? '' : B.adj}" placeholder="${CFG.adj}"></td><td class="n"><b>${R.ok ? fN(R.otT) : '—'}</b></td><td class="n">${R.ok ? fN(R.nT) : '—'}</td></tr>`; }).join('') || '<tr><td colspan="10">Nothing yet — load the KPI file in “WH Monthly KPI Analysis”, then press “Import from KPI file”.</td></tr>'}</tbody></table></div>`; }
  function importKpi(ym) {
    const KP = window.WHKPI; if (!KP) return; const D = KP.D(); let n = 0; ym = ym || KP.months().slice(-1)[0];
    D.order.filter(l => !/^overall/i.test(l)).forEach(l => { const v = k => KP.val(l, k, ym); const N = v('Total normal hours'), O = v('Total overtime'); if (N == null && O == null) return; const rt = KP.tgt(l, 'Overtime rate', ym), old = CFG.wh[l] || {}; CFG.wh[l] = Object.assign({}, old, { n: N || 0, o: O || 0, hc: v('Total headcount'), rt: rt || old.rt || 0 }); n++; });
    CFG.month = ym; saveLocal(); S.msg = '✔ ' + n + ' warehouses imported from the KPI file (' + mlab(ym) + '). Check the figures, then publish.'; }
  const TABS = [['my', '📅 Daily target'], ['all', '🏭 All warehouses'], ['st', '👥 Staff'], ['ob', '📝 Observations'], ['set', '⚙ Setup (admin)']];
  function render() { const b = Q('#whotBody'); if (!b) return; const L = mine(); if (!L.includes(S.wh)) S.wh = L[0] || ''; const st = Q('#whotStatus');
    const head = `<div class="wot-bar">${TABS.map(t => `<button type="button" class="wot-tab${S.tab === t[0] ? ' on' : ''}" data-wot="tab" data-t="${t[0]}">${t[1]}</button>`).join('')}</div>`;
    let body = S.busy ? '<div class="wot-empty">⏳ Reading the attendance…</div>' : S.err && !haveAt() ? `<div class="wot-empty">${esc(S.err)}</div>` : ({ my: myPage, all: allPage, st: stPage, ob: obPage, set: setupPage })[S.tab]();
    if (st) st.textContent = S.msg || ''; b.innerHTML = head + (S.tab === 'set' ? '' : bar()) + body; }
  async function init(force) { S.busy = true; render(); try { await pull(); await loadAtt(force); } catch (e) { S.err = e.message || String(e); } S.busy = false; S.loaded = true; render(); }
  document.addEventListener('click', async e => { const v = Q('#view-whot'); if (!v || !v.contains(e.target)) return; const t = e.target.closest('[data-wot]'); if (!t) return; const a = t.dataset.wot;
    if (a === 'tab') { S.tab = t.dataset.t; render(); } else if (a === 'refresh') init(true);
    else if (a === 'import') { const sel = Q('select[data-wot="kmonth"]'); importKpi(sel && sel.value); render(); }
    else if (a === 'publish') { S.msg = '⏳ publishing…'; render(); try { await push(); S.msg = '✔ Targets published — every warehouse in-charge now sees them.'; } catch (er) { S.msg = '⚠ Saved on this device only — ' + er.message; } render(); } });
  document.addEventListener('change', e => { const v = Q('#view-whot'); if (!v || !v.contains(e.target)) return; const n = e.target, a = n.dataset.wot, wi = n.dataset.wi;
    if (a) { if (a === 'ym') S.ym = n.value; else if (a === 'wh') S.wh = n.value; else if (a === 'adj') CFG.adj = +n.value || 0; else if (a === 'wdCap') CFG.wdCap = +n.value || 3; else if (a === 'weCap') CFG.weCap = +n.value || 8; else if (a === 'we') { CFG.we = [...document.querySelectorAll('#view-whot input[data-wot="we"]:checked')].map(x => +x.value); if (!CFG.we.length) CFG.we = null; } else return; saveLocal(); render(); return; }
    if (wi) { const B = CFG.wh[n.dataset.n]; if (!B) return; const v = n.value === '' ? null : +n.value; if (wi === 'map') B.map = n.value; else if (wi === 'rtp') B.rt = v == null ? 0 : v / 100; else if (wi === 'adj') B.adj = v; else B[wi] = v == null ? (wi === 'tot' ? 0 : 0) : v; saveLocal(); render(); } });
  const css = document.createElement('style'); css.textContent = `
#view-whot .wot-bar{display:flex;flex-wrap:wrap;gap:8px 14px;align-items:flex-end;margin:0 0 10px}#view-whot .wot-bar label{font-size:12px;font-weight:700;display:flex;flex-direction:column;gap:3px}#view-whot .wot-bar select,#view-whot .wot-bar input{margin:0}
#view-whot .wot-tab{border:1px solid var(--border,#d1d5db);background:var(--card,#fff);color:inherit;border-radius:999px;padding:6px 14px;font-weight:700;cursor:pointer}#view-whot .wot-tab.on{background:#4f46e5;color:#fff;border-color:#4f46e5}
#view-whot .wot-tiles{display:grid;grid-template-columns:repeat(auto-fill,minmax(210px,1fr));gap:10px;margin:0 0 10px}#view-whot .wot-tile{border:1px solid var(--border,#e5e7eb);border-left:5px solid #94a3b8;border-radius:10px;padding:8px 12px;background:var(--card,#fff);display:flex;flex-direction:column;gap:1px}
#view-whot .wot-tile small{font-size:11px;color:var(--gray-600,#64748b);font-weight:700}#view-whot .wot-tile b{font-size:22px}#view-whot .wot-tile span{font-size:11.5px;color:var(--gray-600,#64748b)}
#view-whot .wot-s-ok{border-left-color:#059669}#view-whot .wot-s-near{border-left-color:#d97706}#view-whot .wot-s-miss{border-left-color:#dc2626}
#view-whot .wot-b{display:inline-block;border-radius:999px;padding:1px 9px;font-size:11px;font-weight:800}#view-whot .wot-ok{background:#d1fae5;color:#065f46}#view-whot .wot-near{background:#fef3c7;color:#92400e}#view-whot .wot-miss{background:#fee2e2;color:#991b1b}#view-whot .wot-na{font-size:11px;color:#b45309;font-weight:700}#view-whot .wot-red{color:#dc2626;font-weight:800}
#view-whot .wot-h{font-weight:800;font-size:15px;margin:14px 0 6px}#view-whot .wot-note{font-size:12px;color:var(--gray-600,#64748b);margin:0 0 10px}
#view-whot .wot-w{overflow:auto;max-height:68vh;border:1px solid var(--border,#e5e7eb);border-radius:10px;margin:0 0 10px}#view-whot .wot-t{width:100%;border-collapse:collapse;font-size:12.5px}#view-whot .wot-t th{position:sticky;top:0;background:var(--brand-light,#eef2ff);padding:7px 8px;text-align:left;font-size:12px;z-index:1}
#view-whot .wot-t td{padding:5px 8px;border-top:1px solid var(--border,#eef0f3)}#view-whot .wot-t td.n{text-align:right;font-variant-numeric:tabular-nums}#view-whot .wot-t input{width:92px;margin:0}#view-whot .wot-t select{margin:0;max-width:210px}
#view-whot tr.wot-we td{background:rgba(99,102,241,.07)}#view-whot tr.wot-fut td{color:var(--gray-600,#64748b)}#view-whot .wot-ul{margin:0 0 10px;padding-left:20px;font-size:13px;line-height:1.55}#view-whot .wot-ul li.wot-warn{background:rgba(245,158,11,.1);border-radius:6px;padding:2px 6px}
#view-whot .wot-empty{text-align:center;padding:36px 16px;color:var(--gray-600,#64748b)}#view-whot .wot-dows{display:flex;gap:6px;font-weight:400}#view-whot .wot-ck{flex-direction:row!important;align-items:center;gap:3px!important;font-weight:400!important}`;
  document.head.appendChild(css);
  function mount() {
    const Qv = s => document.querySelector(s);
    if (!Qv('#view-whot')) { const ref = Qv('#view-whk') || Qv('#view-whtmp') || Qv('#view-mgw'); const d = document.createElement('div'); d.className = 'view'; d.id = 'view-whot';
      d.innerHTML = `<div class="card"><div class="card-header"><div class="card-title">⏱ OT Observations <span class="text-sm" style="font-weight:400;">— monthly hours target per warehouse, followed day by day from the attendance</span></div></div><div id="whotStatus" style="font-size:12px;margin-bottom:6px;min-height:16px;color:var(--gray-600,#4b5563)"></div><div id="whotBody"></div></div>`;
      if (ref) ref.insertAdjacentElement('afterend', d); else (Qv('.view') ? Qv('.view').parentNode : document.body).appendChild(d); }
    if (!Qv('.nav-item[data-view="whot"]')) { const ref = Qv('.nav-item[data-view="whk"]') || Qv('.nav-item[data-view="whtmp"]') || Qv('.nav-item[data-view="mgw"]'); if (ref) { const n = document.createElement('div'); n.className = 'nav-item'; n.dataset.view = 'whot'; n.dataset.perm = 'mgw'; n.innerHTML = '<span class="icon">⏱</span><span>OT Observations</span><span class="badge new">NEW</span>'; ref.insertAdjacentElement('afterend', n); } }
    try { if (typeof VIEW_META !== 'undefined' && !VIEW_META.whot) VIEW_META.whot = { title: 'OT Observations', sub: 'Monthly hours target per warehouse · daily progress from the attendance · staff and hours still needed' }; } catch (e) { }
    try { const el = Qv('.nav-item[data-view="whot"]'); if (el && typeof navOrig !== 'undefined' && navOrig && !navMeta.whot) { navMeta.whot = { el, name: 'OT Observations' }; const g = navOrig.groups.find(x => x.items.includes('whk') || x.items.includes('whtmp') || x.items.includes('mgw')); if (g && !g.items.includes('whot')) { const r = g.items.includes('whk') ? 'whk' : g.items.includes('whtmp') ? 'whtmp' : 'mgw'; g.items.splice(g.items.indexOf(r) + 1, 0, 'whot'); } navApply(true); } } catch (e) { }
    const nav = Qv('.nav-item[data-view="whot"]'); if (nav && !nav._wo) { nav._wo = 1; nav.addEventListener('click', () => { if (nav.classList.contains('locked')) return; document.querySelectorAll('.nav-item').forEach(n => n.classList.remove('active')); nav.classList.add('active'); document.querySelectorAll('.view').forEach(v => v.classList.remove('active')); const v = Qv('#view-whot'); if (v) v.classList.add('active'); try { Qv('#topbarTitle').textContent = VIEW_META.whot.title; Qv('#topbarSub').textContent = VIEW_META.whot.sub; } catch (e) { } init(false); }); }
  }
  mount();
  window.WHOT = { CFG: () => CFG, S, calc, render, importKpi, init, stat, rowsOf, weekendDows };
})();
