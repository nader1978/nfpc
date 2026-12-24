/* ============================================================
   🏭 Warehouse Productivity — daily working VOLUME (JDE Inventory Journal, converted to Kg / Ltr) against the LABOUR (OT Observations
   attendance: staff, normal hours, OT hours) of every warehouse, with the productivity and the related analysis.
   Reads the stored data of the "JDE Inbound & Outbound Calculation Model" (window.JDECALC) and of "WH OT Observations" (window.WHOT).
   ============================================================ */
(function () {
  const Q = s => document.querySelector(s), esc = s => escapeHtml(String(s == null ? '' : s));
  const P = window.WHPROD = { tab: 'ov', f: { from: '', to: '', per: 'week', wh: '', vol: 'kgl', dir: 'both', basis: 'tot', both: '1', ex: 'ops' }, busy: false, msg: '', D: null, sel: '' };
  const fmt = (n, d) => (n == null || !isFinite(n)) ? '' : Number(n).toLocaleString('en-US', { minimumFractionDigits: 0, maximumFractionDigits: d == null ? 1 : d });
  const LSK = 'orbit_whprod_map'; let MAP = {}; try { MAP = JSON.parse(localStorage.getItem(LSK) || '{}') || {}; } catch (e) { }
  const nk = v => String(v == null ? '' : v).toLowerCase().replace(/[^a-z0-9]/g, ''), core = v => nk(v).replace(/warehouse|store|whs?$/g, '');
  const VOL = [['kgl', 'Kg + Ltr'], ['kg', 'Kg only'], ['lt', 'Ltr only'], ['pcs', 'Pieces'], ['n', 'Journal lines']], VU = { kgl: 'kg+ltr', kg: 'kg', lt: 'ltr', pcs: 'pcs', n: 'lines' };
  const DOW = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'], dow = iso => new Date(iso + 'T12:00:00Z').getUTCDay();
  const J = () => window.JDECALC, O = () => window.WHOT;

  /* ---------- attendance warehouse names ↔ JDE warehouse names ---------- */
  /* the JDE warehouse (a store such as "ALN Lacnor") is matched to the STORE of the attendance — the store location inside a warehouse of OT Observations — not to the warehouse itself */
  let _osk = '', _osv = [];
  const otStores = () => { const f = P.f; let k = ''; try { k = otWhs().join('|') + f.from + f.to + (O().S && O().S.loaded) + (O().locVals(otWhs()[0]) || []).length; } catch (e) { } if (k && k === _osk) return _osv; const o = [], seen = new Set(); try { otWhs().forEach(w => { const m = new Map(); (O().locVals(w) || []).forEach(l => m.set(nk(l), l)); if (f.from && f.to) (O().rowsOf(w, f.from, f.to, true) || []).forEach(r => { const l = O().storeOf(w, r); if (l && l !== '(blank)' && !m.has(nk(l))) m.set(nk(l), l); }); [...m.values()].sort((x, y) => x.localeCompare(y)).forEach(l => { const key = w + '||' + l; if (!seen.has(key)) { seen.add(key); o.push({ wh: w, loc: l, key }); } }); }); } catch (e) { } _osk = k; _osv = o; return o; };
  const otWhs = () => { try { return Object.keys(O().CFG().wh || {}).sort(); } catch (e) { return []; } };
  function otFor(w) { const A = otStores(); if (Array.isArray(MAP[w]) && MAP[w].every(k => String(k).includes('||'))) return A.filter(x => MAP[w].includes(x.key)); const c = nk(w); let r = A.filter(x => nk(x.loc) === c); if (!r.length) { const cc = core(w); if (cc.length >= 3) r = A.filter(x => core(x.loc) === cc); } return r; }
  /* ---------- load ---------- */
  async function ensure(force) {
    P.busy = true; P.msg = '⏳ Reading the JDE data and the attendance…'; draw();
    try { if (J() && J().load && !(J().lines || []).length) await J().load(force); } catch (e) { }
    try { if (O() && O().init && (force || !(O().S && O().S.loaded))) await O().init(!!force); } catch (e) { }
    build(); P.busy = false; draw();
  }
  function build() {
    const j = J(); if (!j || !(j.lines || []).length) { P.D = null; P.msg = 'No JDE data is stored yet — open the JDE Inbound & Outbound Calculation Model and load the Inventory Journal.'; return; }
    j.calc(); if (!P.f.from) { P.f.from = j.minIso; P.f.to = j.maxIso; const d = (new Date(j.maxIso) - new Date(j.minIso)) / 864e5; P.f.per = d > 120 ? 'month' : d > 35 ? 'week' : 'day'; }
    compute(); P.msg = '';
  }
  /* day × warehouse records: workload from the JDE lines, labour from the attendance */
  function compute() {
    const f = P.f, j = J(), R = new Map(), key = (w, d) => w + '\u0001' + d, get = (w, d) => { const k = key(w, d); let r = R.get(k); if (!r) R.set(k, r = { w, d, vol: 0, vin: 0, vout: 0, kg: 0, lt: 0, pcs: 0, n: 0, staff: new Set(), h: 0, nh: 0, ot: 0 }); return r; }, whs = new Set();
    j.lines.forEach(l => { if (!l.wh) return; whs.add(l.wh.name); if (l.iso < f.from || l.iso > f.to) return; if (f.wh && l.wh.name !== f.wh) return; if (f.ex === 'ops' && /cost\s*change/i.test(l.exk)) return; if (f.dir === 'in' && l.pq < 0) return; if (f.dir === 'out' && l.pq > 0) return;
      const kg = Math.abs(l.kg || 0), lt = Math.abs(l.lt || 0), pc = Math.abs(l.pcs || 0), v = f.vol === 'kg' ? kg : f.vol === 'lt' ? lt : f.vol === 'pcs' ? pc : f.vol === 'n' ? (l.n || 1) : kg + lt;
      const r = get(l.wh.name, l.iso); r.vol += v; r.kg += kg; r.lt += lt; r.pcs += pc; r.n += l.n || 1; l.pq >= 0 ? r.vin += v : r.vout += v; });
    P.whs = [...whs].sort(); P.lab = { ok: false, rows: 0 };
    if (O() && O().rowsOf && O().a2c) { P.whs.forEach(w => { if (f.wh && w !== f.wh) return; otFor(w).forEach(st => { let rows = []; try { rows = (O().rowsOf(st.wh, f.from, f.to, true) || []).filter(r => nk(O().storeOf(st.wh, r)) === nk(st.loc)); } catch (e) { } rows.forEach(r => { let c; try { c = O().a2c(r); } catch (e) { return; } if (!(c && c.h > 0)) return; const x = get(w, r.date); x.staff.add(r.id); x.h += c.h; x.nh += c.nh || 0; x.ot += c.ot || 0; P.lab.rows++; }); }); }); P.lab.ok = P.lab.rows > 0; }
    P.R = [...R.values()].sort((a, b) => a.d < b.d ? -1 : a.d > b.d ? 1 : a.w.localeCompare(b.w));
  }
  const used = r => P.f.both !== '1' || (r.vol > 0 && r.h > 0), hrs = t => P.f.basis === 'nrm' ? t.nh : t.h;
  function agg(list) { const t = { days: 0, vol: 0, vin: 0, vout: 0, kg: 0, lt: 0, pcs: 0, n: 0, sd: 0, h: 0, nh: 0, ot: 0 }; list.forEach(r => { t.days++; t.vol += r.vol; t.vin += r.vin; t.vout += r.vout; t.kg += r.kg; t.lt += r.lt; t.pcs += r.pcs; t.n += r.n; t.sd += r.staff.size; t.h += r.h; t.nh += r.nh; t.ot += r.ot; });
    const H = hrs(t); t.H = H; t.ph = H > 0 ? t.vol / H : null; t.spd = t.sd > 0 ? t.vol / t.sd : null; t.lph = H > 0 ? t.n / H : null; t.pph = H > 0 ? t.pcs / H : null; t.otp = t.h > 0 ? t.ot / t.h : null; t.avg = t.days ? t.sd / t.days : 0; return t; }
  const rows = () => P.R.filter(used);
  const per = iso => J().pk(iso, P.f.per), plab = iso => J().pl(iso, P.f.per);
  const grp = (L, kf) => { const M = new Map(); L.forEach(r => { const k = kf(r); (M.get(k) || M.set(k, []).get(k)).push(r); }); return M; };

  /* ---------- charts ---------- */
  function nice(mx) { if (!(mx > 0)) return { max: 1, t: [0, 1] }; const raw = mx / 4, pw = Math.pow(10, Math.floor(Math.log10(raw))), f = raw / pw, st = (f <= 1 ? 1 : f <= 2 ? 2 : f <= 5 ? 5 : 10) * pw, t = []; for (let v = 0; v <= mx + st * .999; v += st) t.push(+v.toFixed(8)); return { max: t[t.length - 1], t }; }
  const kf = v => J().kfmt(v), legend = ser => `<div class="jc-lg">${ser.map(x => `<span><i style="background:${x.color}${x.line ? ';height:3px;border-radius:2px;margin-top:5px' : ''}"></i>${esc(x.name)}</span>`).join('')}</div>`;
  /* columns on the left axis + a line on the right axis */
  function dchart(ttl, labels, bars, line, uL, uR) {
    const n = labels.length; if (!n) return ''; const W = 920, H = 300, L = 60, Rr = 60, T = 12, B = 62, A = nice(Math.max(...bars.flatMap(b => b.vals), 0)), Bx = nice(Math.max(...line.vals.map(v => v || 0), 0)), band = (W - L - Rr) / n, bw = Math.max(2, Math.min(30, band * .8 / bars.length));
    const yL = v => T + (H - T - B) * (1 - v / A.max), yR = v => T + (H - T - B) * (1 - v / Bx.max); let g = A.t.map(v => `<line x1="${L}" x2="${W - Rr}" y1="${yL(v)}" y2="${yL(v)}" stroke="#e2e8f0"/><text x="${L - 6}" y="${yL(v) + 4}" text-anchor="end" class="ax">${kf(v)}</text>`).join('') + Bx.t.map(v => `<text x="${W - Rr + 6}" y="${yR(v) + 4}" class="ax" style="fill:${line.color}">${kf(v)}</text>`).join('');
    const step = Math.ceil(n / 16); labels.forEach((lb, i) => { if (i % step) return; g += `<text transform="translate(${L + band * i + band / 2},${H - B + 12}) rotate(-35)" text-anchor="end" class="ax">${esc(lb)}</text>`; });
    bars.forEach((b, k) => b.vals.forEach((v, i) => { const x = L + band * i + band / 2 - bars.length * bw / 2 + k * bw; g += `<rect x="${x.toFixed(1)}" y="${yL(v).toFixed(1)}" width="${(bw - 1).toFixed(1)}" height="${Math.max(0, yL(0) - yL(v)).toFixed(1)}" rx="2" fill="${b.color}"><title>${esc(labels[i])} · ${esc(b.name)}: ${fmt(v)} ${uL}</title></rect>`; }));
    const pts = line.vals.map((v, i) => v == null ? null : [L + band * i + band / 2, yR(v), v, i]).filter(Boolean); g += `<polyline points="${pts.map(q => q[0].toFixed(1) + ',' + q[1].toFixed(1)).join(' ')}" fill="none" stroke="${line.color}" stroke-width="2.4" stroke-linejoin="round"/>` + pts.map(q => `<circle cx="${q[0].toFixed(1)}" cy="${q[1].toFixed(1)}" r="3.2" fill="#fff" stroke="${line.color}" stroke-width="2"><title>${esc(labels[q[3]])} · ${esc(line.name)}: ${fmt(q[2], 2)} ${uR}</title></circle>`).join('');
    return `<div class="jc-ch"><div class="jc-ct">${ttl}</div>${legend(bars.concat([Object.assign({ line: 1 }, line)]))}<svg viewBox="0 0 ${W} ${H}" width="100%" role="img" aria-label="${esc(ttl)}">${g}</svg></div>`;
  }
  /* horizontal bars with the group average marked */
  function hbar(ttl, labels, vals, unit, avg) {
    if (!labels.length) return ''; const rh = 28, W = 920, L = 190, Rr = 70, H = labels.length * rh + 26, mx = Math.max(...vals, avg || 0, 1e-9), sc = (W - L - Rr) / mx; let g = '';
    labels.forEach((lb, i) => { const y = 8 + i * rh, v = vals[i] || 0, c = avg && v >= avg * 1.1 ? '#16a34a' : avg && v < avg * .85 ? '#d97706' : '#2563eb'; g += `<text x="${L - 8}" y="${y + 16}" text-anchor="end" class="ax" style="font-size:12px">${esc(lb)}</text><rect x="${L}" y="${y + 3}" width="${Math.max(1, v * sc).toFixed(1)}" height="${rh - 9}" rx="3" fill="${c}"><title>${esc(lb)}: ${fmt(v, 2)} ${unit}</title></rect><text x="${(L + v * sc + 5).toFixed(1)}" y="${y + 16}" class="ax">${fmt(v, 1)}</text>`; });
    if (avg) g += `<line x1="${L + avg * sc}" x2="${L + avg * sc}" y1="2" y2="${H - 22}" stroke="#334155" stroke-dasharray="4 3"/><text x="${L + avg * sc}" y="${H - 8}" text-anchor="middle" class="ax">average ${fmt(avg, 1)}</text>`;
    return `<div class="jc-ch"><div class="jc-ct">${ttl} <small>(${unit})</small></div>${legend([{ name: 'above average (+10%)', color: '#16a34a' }, { name: 'around average', color: '#2563eb' }, { name: 'below average (−15%)', color: '#d97706' }])}<svg viewBox="0 0 ${W} ${H}" width="100%" role="img">${g}</svg></div>`;
  }

  /* ---------- screens ---------- */
  const TH = (a, n) => `<th${n ? ' class="n"' : ''}>${a}</th>`, c = (v, d) => `<td class="n">${v == null || !isFinite(v) ? '' : fmt(v, d)}</td>`;
  const vu = () => VU[P.f.vol], hl = () => P.f.basis === 'nrm' ? 'normal h' : 'hours';
  function tbl(head, body, foot) { return `<div class="otr-wrap"><table class="otr-t"><thead><tr>${head}</tr></thead><tbody>${body}${foot || ''}</tbody></table></div>`; }
  const whHead = () => TH('Warehouse') + TH('Days', 1) + TH('Volume · ' + vu(), 1) + TH('In', 1) + TH('Out', 1) + TH('Lines', 1) + TH('Staff-days', 1) + TH('Avg staff / day', 1) + TH('Normal h', 1) + TH('OT h', 1) + TH('OT %', 1) + TH('Total h', 1) + TH('Volume / ' + hl(), 1) + TH('Volume / staff-day', 1) + TH('Lines / ' + hl(), 1) + TH('vs group', 1);
  const whRow = (lab, t, grpPh, cls) => `<tr${cls ? ` class="${cls}"` : ''}><td>${lab}</td>${c(t.days, 0)}${c(t.vol, 0)}${c(t.vin, 0)}${c(t.vout, 0)}${c(t.n, 0)}${c(t.sd, 0)}${c(t.avg, 1)}${c(t.nh, 0)}${c(t.ot, 0)}<td class="n">${t.otp == null ? '' : fmt(t.otp * 100, 1) + '%'}</td>${c(t.h, 0)}${c(t.ph, 1)}${c(t.spd, 1)}${c(t.lph, 2)}<td class="n">${t.ph != null && grpPh ? (t.ph / grpPh >= 1 ? '+' : '') + fmt((t.ph / grpPh - 1) * 100, 0) + '%' : ''}</td></tr>`;
  function byWh() { const L = rows(), G = agg(L), M = [...grp(L, r => r.w)].map(([w, l]) => [w, agg(l)]).sort((a, b) => (b[1].ph || 0) - (a[1].ph || 0)); return { L, G, M }; }

  function view() {
    const f = P.f; let h = `<div class="card jc"><div class="card-header"><div class="card-title">🏭 Warehouse Productivity <span class="text-sm" style="font-weight:400;">— daily working volume (JDE Inventory Journal, in Kg / Ltr) against staff, normal and OT hours (OT Observations) · productivity and related analysis</span></div>
<div class="btn-row"><button class="secondary small" type="button" data-wp="reload" title="Read the JDE data and the attendance again">🔄 Reload</button></div></div><div class="status-msg" style="font-size:12px;margin-bottom:6px">${esc(P.msg)}</div>`;
    if (!P.D && !P.R) return h + `<div class="jc-sub" style="padding:18px">${P.busy ? '⏳ Reading…' : esc(P.msg || 'No data.')}</div></div>`;
    const FI = (l, x) => window.rpUI ? rpUI.fi(l, x) : `<label>${l} ${x}</label>`, SEL = (k, o, cur) => `<select data-wf="${k}">${o.map(x => `<option value="${esc(x[0])}"${String(cur) === String(x[0]) ? ' selected' : ''}>${esc(x[1])}</option>`).join('')}</select>`;
    h += `<div class="rp-f">${FI('From', `<input type="date" data-wf="from" value="${esc(f.from)}">`)}${FI('To', `<input type="date" data-wf="to" value="${esc(f.to)}">`)}${FI('Warehouse', SEL('wh', [['', 'All warehouses']].concat((P.whs || []).map(x => [x, x])), f.wh))}${FI('Period by', SEL('per', [['day', 'Day'], ['week', 'Week'], ['month', 'Month']], f.per))}${FI('Volume', SEL('vol', VOL, f.vol))}${FI('Flow', SEL('dir', [['both', 'Inbound + outbound'], ['in', 'Inbound only'], ['out', 'Outbound only']], f.dir))}${FI('Hours', SEL('basis', [['tot', 'Total (normal + OT)'], ['nrm', 'Normal only']], f.basis))}${FI('Days', SEL('both', [['1', 'Only days with volume and labour'], ['0', 'All days']], f.both))}${FI('Journal lines', SEL('ex', [['ops', 'Without cost changes'], ['all', 'All']], f.ex))}</div>`;
    const { L, G, M } = byWh(), all = P.R.length, drop = all - L.length;
    const K = (t, v, sb, col) => `<div class="otr-k" style="border-left:4px solid ${col}"><span>${t}</span><b>${v}</b>${sb ? `<small>${sb}</small>` : ''}</div>`;
    h += `<div class="otr-hint">${fmt(L.length, 0)} warehouse-days used${drop > 0 && f.both === '1' ? ` · ${fmt(drop, 0)} left out (no volume or no attendance that day)` : ''}${P.lab && !P.lab.ok ? ' · ⚠ no attendance found for these warehouses — check the Setup tab' : ''}</div>`;
    h += `<div class="otr-kpis">${K('Volume handled', fmt(G.vol, 0) + ' ' + vu(), 'in ' + fmt(G.vin, 0) + ' · out ' + fmt(G.vout, 0), '#2563eb')}${K('Labour hours', fmt(G.h, 0) + ' h', 'normal ' + fmt(G.nh, 0) + ' · OT ' + fmt(G.ot, 0), '#16a34a')}${K('Productivity', G.ph == null ? '—' : fmt(G.ph, 1), vu() + ' per ' + hl().replace('hours', 'hour').replace('normal h', 'normal hour'), '#d97706')}${K('OT share', G.otp == null ? '—' : fmt(G.otp * 100, 1) + '%', 'of all hours', G.otp > .25 ? '#dc2626' : '#0d9488')}${K('Staff-days', fmt(G.sd, 0), 'avg ' + fmt(G.avg, 1) + ' staff / day', '#7c3aed')}${K('Lines per hour', G.lph == null ? '—' : fmt(G.lph, 2), fmt(G.n, 0) + ' journal lines', '#0891b2')}</div>`;
    const TB = [['ov', '🏁 Overview'], ['wh', '🏭 By warehouse'], ['tr', '📈 Trend'], ['dw', '📅 Weekday pattern'], ['dd', '🗓 Daily detail'], ['ob', '💡 Observations'], ['su', '⚙ Setup']];
    h += `<div class="rp-tabbar"><div class="pl-tabs">${TB.map(t => `<button type="button" class="${P.tab === t[0] ? 'active on' : ''}" data-wp="tab" data-v="${t[0]}">${t[1]}</button>`).join('')}</div><span class="rp-sp"></span><button class="secondary small" type="button" data-wp="print">🖨 Print</button><button class="secondary small" type="button" data-wp="xl">📊 Excel</button><button class="secondary small ct-open" type="button" data-ct-for="#wpBody">▦ Columns</button></div><div id="wpBody">`;
    if (P.tab === 'ov') h += ovTab(L, G, M); else if (P.tab === 'wh') h += whTab(G, M); else if (P.tab === 'tr') h += trTab(L); else if (P.tab === 'dw') h += dwTab(L); else if (P.tab === 'dd') h += ddTab(L, M); else if (P.tab === 'ob') h += obTab(L, G, M); else h += suTab();
    return h + '</div></div>';
  }
  function periodSeries(L) { const M = [...grp(L, r => per(r.d))].sort((a, b) => a[0] < b[0] ? -1 : 1); return M.map(([k, l]) => ({ k, lab: plab(l[0].d), t: agg(l) })); }
  function ovTab(L, G, M) {
    const S = periodSeries(L), lb = S.map(x => x.lab); let h = '';
    h += `<div class="jc-g2">${J().vchart ? dchart('Volume handled and productivity per ' + P.f.per, lb, [{ name: 'Volume · ' + vu(), color: '#2563eb', vals: S.map(x => x.t.vol) }], { name: 'Volume per hour', color: '#d97706', vals: S.map(x => x.t.ph) }, vu(), 'per h') : ''}${dchart('Labour hours and OT share per ' + P.f.per, lb, [{ name: 'Normal h', color: '#16a34a', vals: S.map(x => x.t.nh) }, { name: 'OT h', color: '#dc2626', vals: S.map(x => x.t.ot) }], { name: 'OT %', color: '#7c3aed', vals: S.map(x => x.t.otp == null ? null : x.t.otp * 100) }, 'h', '%')}</div>`;
    if (M.length > 1) h += `<div class="jc-g2">${hbar('Productivity by warehouse', M.map(x => x[0]), M.map(x => x[1].ph || 0), vu() + ' / ' + hl().replace('hours', 'h').replace('normal h', 'normal h'), G.ph)}${hbar('OT share by warehouse', M.map(x => x[0]), M.map(x => (x[1].otp || 0) * 100), '% of hours', G.otp ? G.otp * 100 : 0)}</div>`;
    return h + `<h4>🏭 Per warehouse</h4>` + tbl(whHead(), M.map(([w, t]) => whRow(esc(w), t, G.ph)).join(''), whRow('Total', G, G.ph, 'tt'));
  }
  function whTab(G, M) { return tbl(whHead(), M.map(([w, t]) => whRow(esc(w), t, G.ph)).join(''), whRow('Total', G, G.ph, 'tt')) + '<div class="jc-sub">Volume / hour = volume handled ÷ labour hours of the days used. “vs group” compares each warehouse with the productivity of all warehouses together.</div>'; }
  function trTab(L) {
    const S = periodSeries(L), lb = S.map(x => x.lab); let h = dchart('Volume and productivity', lb, [{ name: 'Volume · ' + vu(), color: '#2563eb', vals: S.map(x => x.t.vol) }], { name: 'Volume per hour', color: '#d97706', vals: S.map(x => x.t.ph) }, vu(), 'per h') + dchart('Staff and hours', lb, [{ name: 'Staff-days', color: '#7c3aed', vals: S.map(x => x.t.sd) }], { name: 'Total hours', color: '#16a34a', vals: S.map(x => x.t.h) }, 'staff-days', 'h');
    h += tbl(TH('Period') + TH('Days', 1) + TH('Volume · ' + vu(), 1) + TH('Lines', 1) + TH('Staff-days', 1) + TH('Normal h', 1) + TH('OT h', 1) + TH('OT %', 1) + TH('Volume / ' + hl(), 1) + TH('Volume / staff-day', 1) + TH('Change', 1), S.map((x, i) => { const p = i ? S[i - 1].t.ph : null, ch = p && x.t.ph != null ? (x.t.ph / p - 1) * 100 : null; return `<tr><td>${esc(x.lab)}</td>${c(x.t.days, 0)}${c(x.t.vol, 0)}${c(x.t.n, 0)}${c(x.t.sd, 0)}${c(x.t.nh, 0)}${c(x.t.ot, 0)}<td class="n">${x.t.otp == null ? '' : fmt(x.t.otp * 100, 1) + '%'}</td>${c(x.t.ph, 1)}${c(x.t.spd, 1)}<td class="n${ch != null && ch < 0 ? ' neg' : ''}">${ch == null ? '' : (ch >= 0 ? '+' : '') + fmt(ch, 1) + '%'}</td></tr>`; }).join(''));
    /* warehouse × period productivity (shaded) */
    const W = [...new Set(L.map(r => r.w))].sort(), ks = S.map(x => x.k); if (W.length > 1) { const cell = new Map(); let mx = 0; W.forEach(w => grp(L.filter(r => r.w === w), r => per(r.d)).forEach((l, k) => { const t = agg(l); cell.set(w + '|' + k, t.ph); if (t.ph > mx) mx = t.ph; }));
      h += `<h4>Productivity (${vu()} per ${hl().replace('hours', 'hour')}) — warehouse × period</h4>` + tbl(TH('Warehouse') + S.map(x => TH(esc(x.lab), 1)).join(''), W.map(w => `<tr><td>${esc(w)}</td>${ks.map(k => { const v = cell.get(w + '|' + k); return v == null ? '<td class="n"></td>' : `<td class="n" style="background:rgba(31,95,214,${(.08 + .5 * v / (mx || 1)).toFixed(2)})">${fmt(v, 1)}</td>`; }).join('')}</tr>`).join('')); }
    return h;
  }
  function dwTab(L) {
    const M = grp(L, r => dow(r.d)), D = [1, 2, 3, 4, 5, 6, 0].map(d => ({ d, t: agg(M.get(d) || []) })), av = (t, k) => t.days ? t[k] / t.days : 0;
    return dchart('Average per weekday — volume and productivity', D.map(x => DOW[x.d]), [{ name: 'Avg volume / day · ' + vu(), color: '#2563eb', vals: D.map(x => av(x.t, 'vol')) }], { name: 'Volume per hour', color: '#d97706', vals: D.map(x => x.t.ph) }, vu(), 'per h')
      + dchart('Average per weekday — hours', D.map(x => DOW[x.d]), [{ name: 'Normal h / day', color: '#16a34a', vals: D.map(x => av(x.t, 'nh')) }, { name: 'OT h / day', color: '#dc2626', vals: D.map(x => av(x.t, 'ot')) }], { name: 'Avg staff / day', color: '#7c3aed', vals: D.map(x => x.t.days ? x.t.avg : null) }, 'h', 'staff')
      + tbl(TH('Weekday') + TH('Days', 1) + TH('Avg volume / day', 1) + TH('Avg staff', 1) + TH('Avg normal h', 1) + TH('Avg OT h', 1) + TH('OT %', 1) + TH('Volume / ' + hl(), 1), D.map(x => `<tr><td>${DOW[x.d]}</td>${c(x.t.days, 0)}${c(av(x.t, 'vol'), 0)}${c(x.t.avg, 1)}${c(av(x.t, 'nh'), 1)}${c(av(x.t, 'ot'), 1)}<td class="n">${x.t.otp == null ? '' : fmt(x.t.otp * 100, 1) + '%'}</td>${c(x.t.ph, 1)}</tr>`).join(''));
  }
  function flags(r, wa) { const F = []; if (!(r.h > 0) && r.vol > 0) F.push('⛔ volume, no attendance'); else if (r.h > 0 && !(r.vol > 0)) F.push('💤 attendance, no volume'); else if (wa && wa.ph) { const p = r.vol / hrs(r); if (p < wa.ph * .6) F.push('🐌 low productivity'); else if (p > wa.ph * 1.4) F.push('🔥 high productivity'); } if (r.h > 0 && r.ot / r.h > .3) F.push('⏱ OT over 30%'); return F; }
  function ddTab(L, M) {
    const WA = new Map(M.map(x => [x[0], x[1]])), src = P.R.slice().sort((a, b) => a.d < b.d ? 1 : a.d > b.d ? -1 : a.w.localeCompare(b.w)), more = src.length > 1500;
    return `<div class="jc-sub">Every warehouse-day, newest first — days without volume or without attendance are shown here too.${more ? ' First 1,500 of ' + fmt(src.length, 0) + '.' : ''}</div>` + tbl(TH('Date') + TH('Day') + TH('Warehouse') + TH('Volume · ' + vu(), 1) + TH('In', 1) + TH('Out', 1) + TH('Lines', 1) + TH('Staff', 1) + TH('Normal h', 1) + TH('OT h', 1) + TH('Volume / ' + hl(), 1) + TH('Flags'), src.slice(0, 1500).map(r => `<tr><td>${esc(r.d.slice(8) + '/' + r.d.slice(5, 7) + '/' + r.d.slice(0, 4))}</td><td>${DOW[dow(r.d)]}</td><td>${esc(r.w)}</td>${c(r.vol, 0)}${c(r.vin, 0)}${c(r.vout, 0)}${c(r.n, 0)}${c(r.staff.size, 0)}${c(r.nh, 1)}${c(r.ot, 1)}${c(hrs(r) > 0 ? r.vol / hrs(r) : null, 1)}<td>${flags(r, WA.get(r.w)).join(' · ')}</td></tr>`).join(''));
  }
  const corr = (a, b) => { const n = a.length; if (n < 5) return null; const ma = a.reduce((x, y) => x + y, 0) / n, mb = b.reduce((x, y) => x + y, 0) / n; let sa = 0, sb = 0, sx = 0; for (let i = 0; i < n; i++) { sx += (a[i] - ma) * (b[i] - mb); sa += (a[i] - ma) ** 2; sb += (b[i] - mb) ** 2; } return sa > 0 && sb > 0 ? sx / Math.sqrt(sa * sb) : null; };
  function insights(L, G, M) {
    const I = [], add = (lv, t) => I.push({ lv, t }); if (!L.length) return [{ lv: 'w', t: 'No warehouse-day has both volume and attendance in this selection — widen the dates, or set “Days” to All days.' }];
    add('i', `The selection covers ${fmt(L.length, 0)} warehouse-days: ${fmt(G.vol, 0)} ${vu()} handled with ${fmt(G.h, 0)} hours (${fmt(G.nh, 0)} normal + ${fmt(G.ot, 0)} OT) — ${fmt(G.ph, 1)} ${vu()} per ${hl().replace('hours', 'hour')}.`);
    M.forEach(([w, t]) => { const l = L.filter(r => r.w === w), o = [];
      if (G.ph && t.ph) { const d = (t.ph / G.ph - 1) * 100; if (d >= 15) o.push(['g', `${fmt(d, 0)}% more productive than the group average`]); else if (d <= -15) o.push(['b', `${fmt(-d, 0)}% less productive than the group average`]); }
      if (t.otp != null && t.otp > .25) o.push(['b', `OT is ${fmt(t.otp * 100, 0)}% of all hours (${fmt(t.ot, 0)} h)`]);
      const otd = l.filter(r => r.ot > 0), nod = l.filter(r => !(r.ot > 0)); if (otd.length >= 3 && nod.length >= 3) { const a = agg(otd), b = agg(nod); if (a.ph && b.ph && a.ph < b.ph * .9) o.push(['b', `on days with OT the productivity is ${fmt((1 - a.ph / b.ph) * 100, 0)}% lower (${fmt(a.ph, 1)} vs ${fmt(b.ph, 1)}) — OT is not buying extra output`]); else if (a.ph && b.ph && a.ph > b.ph * 1.1) o.push(['g', `OT days are ${fmt((a.ph / b.ph - 1) * 100, 0)}% more productive (${fmt(a.ph, 1)} vs ${fmt(b.ph, 1)}) — OT follows real peaks`]); }
      const rr = corr(l.map(r => r.vol), l.map(r => hrs(r))); if (rr != null) { if (rr < .3) o.push(['b', `staffing hours hardly follow the workload (correlation ${fmt(rr, 2)}) — the roster is not matched to the volume`]); else if (rr > .7) o.push(['g', `staffing hours follow the workload well (correlation ${fmt(rr, 2)})`]); }
      const S2 = periodSeries(l); if (S2.length >= 3) { const a = S2[S2.length - 1].t.ph, b = S2[S2.length - 2].t.ph; if (a && b) { const d = (a / b - 1) * 100; if (Math.abs(d) >= 10) o.push([d > 0 ? 'g' : 'b', `productivity ${d > 0 ? 'up' : 'down'} ${fmt(Math.abs(d), 0)}% in ${S2[S2.length - 1].lab} against ${S2[S2.length - 2].lab}`]); } }
      const wd = [...grp(l, r => dow(r.d))].map(([d, x]) => [d, agg(x)]).filter(x => x[1].days >= 2 && x[1].ph); if (wd.length >= 4) { wd.sort((a, b) => b[1].ph - a[1].ph); o.push(['i', `best weekday ${DOW[wd[0][0]]} (${fmt(wd[0][1].ph, 1)}), slowest ${DOW[wd[wd.length - 1][0]]} (${fmt(wd[wd.length - 1][1].ph, 1)})`]); }
      const low = l.filter(r => t.ph && hrs(r) > 0 && r.vol / hrs(r) < t.ph * .6).length, hi = l.filter(r => t.ph && hrs(r) > 0 && r.vol / hrs(r) > t.ph * 1.4).length; if (low >= 3) o.push(['b', `${low} day(s) with productivity below 60% of its own average — hours were not needed on those days`]); if (hi >= 3) o.push(['w', `${hi} day(s) above 140% of its own average — peak days that may need extra hands`]);
      o.forEach(x => add(x[0], `<b>${esc(w)}</b> — ${x[1]}`)); });
    const miss = P.R.filter(r => r.vol > 0 && !(r.h > 0)), idle = P.R.filter(r => r.h > 0 && !(r.vol > 0)); if (miss.length) add('w', `${fmt(miss.length, 0)} warehouse-day(s) have JDE volume but no attendance (e.g. ${esc(miss.slice(0, 3).map(r => r.w + ' ' + r.d.slice(8) + '/' + r.d.slice(5, 7)).join(', '))}) — check the mapping in Setup or the attendance upload.`); if (idle.length) add('w', `${fmt(idle.length, 0)} warehouse-day(s) have attendance but no JDE volume (week-offs, or the journal for that day is not loaded).`);
    return I;
  }
  function obTab(L, G, M) { const I = insights(L, G, M), ic = { g: '✅', b: '⚠️', w: '🔎', i: 'ℹ️' }; return `<ul class="wot-ul" style="list-style:none;padding:0;margin:0">${I.map(x => `<li style="padding:7px 10px;margin:5px 0;border:1px solid var(--border);border-radius:10px;border-left:4px solid ${x.lv === 'g' ? '#16a34a' : x.lv === 'b' ? '#dc2626' : x.lv === 'w' ? '#d97706' : '#2563eb'}">${ic[x.lv]} ${x.t}</li>`).join('')}</ul>`; }
  function suTab() {
    const A = otStores(), ok = O() && A.length; return `<div class="jc-sub">Each JDE warehouse (a store named in WHs_tbl, e.g. ALN Lacnor) is matched to the <b>store</b> of the attendance in <b>WH OT Observations</b> (the “Store location” of its warehouse) — by store name. Change the match here when the names differ — it is kept on this device.${ok ? '' : ' ⚠ No store locations were found in OT Observations — open it once so the attendance is loaded, then press Reload.'}</div>` + tbl(TH('JDE warehouse (store)') + TH('Attendance store (OT Observations)') + TH('Status'), (P.whs || []).map(w => { const cur = otFor(w), sel = cur[0] ? cur[0].key : ''; return `<tr><td>${esc(w)}</td><td><select data-wm="${esc(w)}"><option value="">— none —</option>${A.map(x => `<option value="${esc(x.key)}"${x.key === sel ? ' selected' : ''}>${esc(x.loc)}  ·  ${esc(x.wh)}</option>`).join('')}</select></td><td>${cur.length ? '✅ matched' + (MAP[w] !== undefined ? ' (set by you)' : ' (by store name)') : '⚠ no attendance store matched'}</td></tr>`; }).join(''));
  }
  function draw() { const v = Q('#view-whprod'); if (!v) return; let rt = v.querySelector('#wpRoot'); if (!rt) { rt = document.createElement('div'); rt.id = 'wpRoot'; v.appendChild(rt); } const css = J() && J().css ? J().css().replace(/#view-jdecalc/g, '#view-whprod') : ''; rt.innerHTML = css + view(); }

  /* ---------- Excel / print ---------- */
  function xl() { const { G, M } = byWh(), L = rows(), wb = XLSX.utils.book_new(), hd = ['Warehouse', 'Days', 'Volume', 'In', 'Out', 'Lines', 'Staff-days', 'Avg staff/day', 'Normal h', 'OT h', 'OT %', 'Total h', 'Volume/hour', 'Volume/staff-day', 'Lines/hour'], rw = (n, t) => [n, t.days, +t.vol.toFixed(1), +t.vin.toFixed(1), +t.vout.toFixed(1), t.n, t.sd, +t.avg.toFixed(2), +t.nh.toFixed(1), +t.ot.toFixed(1), t.otp == null ? '' : +(t.otp * 100).toFixed(1), +t.h.toFixed(1), t.ph == null ? '' : +t.ph.toFixed(2), t.spd == null ? '' : +t.spd.toFixed(2), t.lph == null ? '' : +t.lph.toFixed(3)];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Warehouse Productivity — ' + P.f.from + ' to ' + P.f.to + ' · volume in ' + vu()], hd].concat(M.map(([w, t]) => rw(w, t)), [rw('Total', G)])), 'By warehouse');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Period'].concat(hd.slice(1))].concat(periodSeries(L).map(x => rw(x.lab, x.t)))), 'By period');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Date', 'Warehouse', 'Volume', 'In', 'Out', 'Lines', 'Staff', 'Normal h', 'OT h', 'Volume/hour']].concat(P.R.map(r => [r.d, r.w, +r.vol.toFixed(1), +r.vin.toFixed(1), +r.vout.toFixed(1), r.n, r.staff.size, +r.nh.toFixed(2), +r.ot.toFixed(2), hrs(r) > 0 ? +(r.vol / hrs(r)).toFixed(2) : '']))), 'Daily');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Observations']].concat(insights(L, G, M).map(x => [x.t.replace(/<[^>]+>/g, '')]))), 'Observations'); XLSX.writeFile(wb, 'Warehouse_productivity_' + P.f.from + '_' + P.f.to + '.xlsx'); }
  function print() { const b = Q('#view-whprod #wpBody'); if (!b) return; const w = window.open('', '_blank'); if (!w) return; w.document.write('<html><head><title>Warehouse Productivity</title><style>body{font:12px Arial}table{border-collapse:collapse;width:100%;margin-bottom:14px}th,td{border:1px solid #bbb;padding:3px 6px;white-space:nowrap}th{background:#eef3fb}.n{text-align:right}svg{max-width:100%}</style></head><body><h3>Warehouse Productivity — ' + esc(P.f.from) + ' – ' + esc(P.f.to) + '</h3>' + b.innerHTML + '</body></html>'); w.document.close(); w.focus(); setTimeout(() => w.print(), 400); }

  /* ---------- events ---------- */
  function init() {
    const v = Q('#view-whprod'); if (!v || v._i) return; v._i = 1;
    v.addEventListener('click', e => { const t = e.target.closest('[data-wp]'); if (!t) return; const a = t.dataset.wp; if (a === 'tab') { P.tab = t.dataset.v; draw(); } else if (a === 'reload') ensure(true); else if (a === 'xl') xl(); else if (a === 'print') print(); });
    v.addEventListener('change', e => { const k = e.target.dataset.wf, m = e.target.dataset.wm; if (m !== undefined) { MAP[m] = e.target.value ? [e.target.value] : []; try { localStorage.setItem(LSK, JSON.stringify(MAP)); } catch (x) { } compute(); draw(); return; } if (!k) return; P.f[k] = e.target.value; compute(); draw(); });
  }
  const nav = Q('.nav-item[data-view="whprod"]'); if (nav) nav.addEventListener('click', () => { init(); draw(); ensure(false); });
  try { VIEW_META.whprod = { title: 'Warehouse Productivity', sub: 'Daily working volume against staff, normal and OT hours — productivity and analysis' }; } catch (e) { }
})();
