/* ============================================================
   CHART OPTIONS — every chart drawn by the ORBIT chart engine (Planning, Daily plan, Attendance, List analytics, dashboards …)
   gets a small selector: Chart type (columns · bars · line · area · donut · table) and 🔢 Values (show every number on the chart).
   The choice is remembered per chart on this computer. The data is never changed — only how it is drawn.
   ============================================================ */
(function () {
  const KEY = LS_BASE + '_chartopt';
  const all = () => { try { return JSON.parse(localStorage.getItem(KEY) || '{}') || {}; } catch (e) { return {}; } };
  const put = (id, p) => { const a = all(); a[id] = p; try { localStorage.setItem(KEY, JSON.stringify(a)); } catch (e) { } };
  const esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const NAMES = { cols: '📊 Columns', barsH: '☰ Bars', line: '📈 Line', area: '◢ Area', donut: '◔ Donut', table: '▦ Table' };
  const O = {}; ['plcCols', 'plcBarsH', 'plcLine', 'plcDonut'].forEach(n => { O[n] = window[n]; });
  const FN = { cols: 'plcCols', barsH: 'plcBarsH', line: 'plcLine', area: 'plcLine', donut: 'plcDonut' };
  const fmtOf = o => o.fmt || (typeof plK === 'function' ? plK : String);
  const idOf = host => { const c = host.closest && host.closest('.pl-card, .card'); const h3 = c && c.querySelector('h3, h2'); return (c && c.dataset && c.dataset.id) || (h3 && h3.textContent.trim().slice(0, 50)) || host.id || (host.className || 'chart').toString().slice(0, 30); };
  const slotsOf = () => { try { return plT().series; } catch (e) { return ['#2a78d6', '#fab219', '#0ca30c', '#d03b3b', '#7c5cd6', '#16a6a6']; } };

  /* what each kind of chart can turn into */
  function allowed(kind, o) {
    if (kind === 'cols' || kind === 'barsH') { const one = (o.series || []).length === 1 && !o.stacked; return ['cols', 'barsH', 'line', 'area'].concat(one ? ['donut'] : [], ['table']); }
    if (kind === 'line') return ['line', 'area', 'cols', 'barsH', 'table'];
    if (kind === 'donut') return ['donut', 'barsH', 'cols', 'table']; return ['table']; }
  const norm = (kind, o) => { /* a common shape: labels + series [{name,color,vals}] */
    if (kind === 'cols') return { labels: o.cats.map(c => c.label), series: o.series.map((s, k) => ({ name: s.name, color: s.color, vals: o.cats.map(c => c.vals[k]) })), items: o.cats };
    if (kind === 'barsH') return { labels: o.rows.map(c => c.label), series: o.series.map((s, k) => ({ name: s.name, color: s.color, vals: o.rows.map(c => c.vals[k]) })), items: o.rows };
    if (kind === 'line') return { labels: o.x.slice(), series: o.series.map(s => ({ name: s.name, color: s.color, vals: s.vals })), items: o.x.map((l, i) => ({ _i: i })) };
    if (kind === 'donut') { const sl = (o.slices || []).filter(s => s.value > 0); return { labels: sl.map(s => s.label), series: [{ name: o.unit || 'Value', color: slotsOf()[0], vals: sl.map(s => s.value) }], items: sl, colors: sl.map(s => s.color) }; }
    return null; }
  function convert(kind, o, to) {
    const n = norm(kind, o); if (!n) return null; const base = { series: n.series, fmt: o.fmt, tickFmt: o.tickFmt, height: o.height }, click = it => { if (o.onClick) o.onClick(it); else if (o.onPoint && it && it._i != null) o.onPoint(it._i); };
    if (to === 'cols') return { fn: 'plcCols', o: Object.assign({}, base, { stacked: !!o.stacked && kind !== 'line', cats: n.labels.map((l, i) => Object.assign({}, n.items[i] && kind !== 'donut' ? n.items[i] : {}, { label: l, vals: n.series.map(s => s.vals[i]) })), onClick: o.onClick || o.onPoint ? c => click(n.items[n.labels.indexOf(c.label)] || c) : null }) };
    if (to === 'barsH') return { fn: 'plcBarsH', o: Object.assign({}, base, { stacked: !!o.stacked && kind !== 'line', rows: n.labels.map((l, i) => Object.assign({}, n.items[i] && kind !== 'donut' ? n.items[i] : {}, { label: l, vals: n.series.map(s => s.vals[i]) }, n.colors ? { colors: [n.colors[i]] } : {})), onClick: o.onClick || o.onPoint ? r => click(n.items[n.labels.indexOf(r.label)] || r) : null }) };
    if (to === 'line' || to === 'area') return { fn: 'plcLine', o: Object.assign({}, base, { x: n.labels, area: to === 'area', zero: true, series: n.series.map((s, k) => ({ name: s.name, color: s.color, vals: s.vals })), onPoint: o.onPoint || (o.onClick ? i => o.onClick(n.items[i]) : null) }) };
    if (to === 'donut') { const pal = slotsOf(); return { fn: 'plcDonut', o: { slices: n.labels.map((l, i) => ({ label: l, value: n.series[0].vals[i] || 0, color: (n.items[i] && n.items[i].colors && n.items[i].colors[0]) || pal[i % pal.length] })), unit: n.series[0].name, onClick: o.onClick ? s => o.onClick(n.items[n.labels.indexOf(s.label)] || s) : null } }; }
    return null; }
  function showVals(fn, o, on) {
    if (!on) return o; const f = fmtOf(o), c = Object.assign({}, o);
    if (fn === 'plcCols') { c.labelAll = true; c.labelFn = (cat, v) => f(v); }
    else if (fn === 'plcBarsH') { c.labelAll = true; c.labels = true; }
    else if (fn === 'plcLine') c.pointLabels = true; return c; }
  function table(host, kind, o) {
    const n = norm(kind, o); if (!n) return; const f = fmtOf(o), pf = typeof plF === 'function' ? plF : String; let h;
    if (kind === 'donut') { const tot = n.series[0].vals.reduce((a, b) => a + (b || 0), 0); h = `<thead><tr><th>${esc(o.unit ? 'Item' : 'Item')}</th><th class="n">${esc(n.series[0].name)}</th><th class="n">Share</th></tr></thead><tbody>${n.labels.map((l, i) => `<tr><td>${esc(l)}</td><td class="n">${esc(pf(n.series[0].vals[i]))}</td><td class="n">${tot ? (n.series[0].vals[i] / tot * 100).toFixed(1) + '%' : ''}</td></tr>`).join('')}</tbody>`; }
    else h = `<thead><tr><th></th>${n.series.map(s => `<th class="n">${esc(s.name)}</th>`).join('')}</tr></thead><tbody>${n.labels.map((l, i) => `<tr><td>${esc(l)}</td>${n.series.map(s => `<td class="n">${s.vals[i] == null ? '—' : esc(f(s.vals[i]))}</td>`).join('')}</tr>`).join('')}</tbody>`;
    host.innerHTML = `<div style="max-height:360px;overflow:auto"><table class="pl-tbl cho-tbl" style="width:100%">${h}</table></div>`; }

  function bar(host, kind, o, p) {
    const types = allowed(kind, o); if (types.length < 2 && kind !== 'x') return;
    let b = host._choBar; const card = host.closest && host.closest('.pl-card'), ch = card && card.querySelector('.pl-ch');
    if (!b || !b.isConnected) { b = document.createElement('span'); b.className = 'cho'; host._choBar = b; b.innerHTML = '<select class="cho-t" title="Chart type"></select><button type="button" class="pl-ib cho-v" title="Show every value on the chart">🔢 Values</button>';
      if (ch) { const first = ch.querySelector('button[data-a]'); ch.insertBefore(b, first || null); } else { b.classList.add('cho-solo'); host.parentNode && host.parentNode.insertBefore(b, host); }
      b.querySelector('.cho-t').addEventListener('change', e => { const q = Object.assign({}, host._choP || {}, { type: e.target.value }); put(host._choId, q); redraw(host); });
      b.querySelector('.cho-v').addEventListener('click', () => { const q = Object.assign({}, host._choP || {}); q.vals = !q.vals; put(host._choId, q); redraw(host); }); }
    const cur = p.type || (kind === 'line' && o.area ? 'area' : kind), sel = b.querySelector('.cho-t'), sig = types.join();
    if (sel.dataset.sig !== sig) { sel.dataset.sig = sig; sel.innerHTML = types.map(t => `<option value="${t}">${NAMES[t]}</option>`).join(''); } sel.value = types.includes(cur) ? cur : types[0];
    const v = b.querySelector('.cho-v'); v.classList.toggle('on', !!p.vals); v.style.display = cur === 'table' || cur === 'donut' ? 'none' : ''; v.setAttribute('aria-pressed', p.vals ? 'true' : 'false'); }
  function redraw(host) { const d = host._cho; if (d) window[d.name](host, d.o); }
  function wrap(name, kind) {
    const f0 = O[name]; if (typeof f0 !== 'function') return;
    window[name] = function (host, o) {
      if (!host || host._choBusy || !o) return f0.apply(this, arguments);
      host._cho = { name, o }; host._choId = idOf(host); const p = all()[host._choId] || {}; host._choP = p; let r;
      try { bar(host, kind, o, p); } catch (e) { }
      host._choBusy = 1;
      try {
        const allow = allowed(kind, o);
        if (p.type === 'table' && allow.includes('table')) { table(host, kind, o); return; }
        let fn = name, oo = o; const want = p.type && allow.includes(p.type) ? p.type : null, nat = kind === 'line' && o.area ? 'area' : kind;
        if (want && want !== nat) { const c = convert(kind, o, want); if (c) { fn = c.fn; oo = c.o; } }
        else if (want === 'area' && kind === 'line') oo = Object.assign({}, o, { area: true });
        oo = showVals(fn, oo, p.vals && fn !== 'plcDonut'); r = O[fn].call(this, host, oo);
      } finally { host._choBusy = 0; }
      return r; }; }
  wrap('plcCols', 'cols'); wrap('plcBarsH', 'barsH'); wrap('plcLine', 'line'); wrap('plcDonut', 'donut');
  const st = document.createElement('style'); st.textContent = '.cho{display:inline-flex;gap:5px;align-items:center;margin-left:auto;margin-right:4px}.cho select{font-size:11.5px;padding:2px 4px;border:1px solid #cbd5e1;border-radius:6px;background:#fff;color:#334155;max-width:120px}.cho .pl-ib.on{background:#4f46e5;color:#fff;border-color:#4f46e5}.cho-solo{display:flex;justify-content:flex-end;margin:0 0 4px}body.dark .cho select{background:#1e293b;color:#e2e8f0;border-color:#475569}.cho-tbl td,.cho-tbl th{padding:4px 8px}';
  document.head.appendChild(st);
})();
