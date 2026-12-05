/* ---------- Switchboard (home page): 9 styles (A–I), admin picks one ---------- */
const HOME_DEFAULT = { style: 'A', accent: '', font: '', scale: 100, radius: 16 };
(function () {
  const KEY = LS_BASE + '_home', Q = s => document.querySelector(s), esc = escapeHtml;
  const uid = () => (currentUser && currentUser.id) || 'anon';
  const VH = () => LS_BASE + '_vh_' + uid();
  const day = d => { d = d || new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); };
  const lastDays = n => { const o = []; for (let i = n - 1; i >= 0; i--) { const d = new Date(); d.setDate(d.getDate() - i); o.push({ k: day(d), n: d.toLocaleDateString(undefined, { weekday: 'short' }) }); } return o; };
  let draft = null;
  const saved = () => { let c = {}; try { c = JSON.parse(localStorage.getItem(KEY) || '{}') || {}; } catch (e) {} const d = HOME_DEFAULT; return { style: /^[A-I]$/.test(c.style || '') ? c.style : (/^[A-I]$/.test(d.style || '') ? d.style : 'A'), accent: c.accent != null ? c.accent : (d.accent || ''), font: c.font != null ? c.font : (d.font || ''), scale: +(c.scale || d.scale || 100), radius: c.radius != null ? +c.radius : +(d.radius != null ? d.radius : 16) }; };
  const cfg = () => draft || saved();
  const getStyle = () => cfg().style;
  const DEF_AC = { A: '#1d4ed8', B: '#4c8dff', C: '#14352a', D: '#6d28d9', E: '#2563eb', F: '#0f766e', G: '#7c3aed', H: '#1d4ed8', I: '#2563eb' };
  function applyCfg(host) { const c = cfg(); host.style.setProperty('--hm-ac', c.accent || DEF_AC[c.style]); host.style.setProperty('--hm-r', c.radius + 'px'); host.style.fontFamily = c.font ? `"${c.font}",system-ui,sans-serif` : ''; host.style.setProperty('--hm-z', (c.scale / 100).toString()); }
  const rd = () => { try { return JSON.parse(localStorage.getItem(VH()) || '{}') || {}; } catch (e) { return {}; } };
  /* ---- visit tracking (this browser, this user) ---- */
  let lastV = '';
  function track() {
    const v = activeViewId(); document.body.classList.toggle('on-home', v === 'home'); if (!v || v === lastV) return; lastV = v; if (v === 'home') { render(); try { Q('.content').scrollTop = 0; } catch (e) {} return; }
    try { const RK = LS_BASE + '_hmrec_' + uid(), r = (JSON.parse(localStorage.getItem(RK) || '[]') || []).filter(x => x !== v); r.unshift(v); localStorage.setItem(RK, JSON.stringify(r.slice(0, 12))); } catch (e) {}
    const h = rd(), k = day(); (h[k] = h[k] || {})[v] = (h[k][v] || 0) + 1;
    Object.keys(h).sort().slice(0, -14).forEach(x => delete h[x]);
    try { localStorage.setItem(VH(), JSON.stringify(h)); } catch (e) {}
  }
  /* ---- model from the side panel (permission-aware, follows the user's own layout) ---- */
  function model() {
    const days = lastDays(7), h = rd(), groups = [];
    document.querySelectorAll('.sidebar-nav .nav-group').forEach(g => {
      const items = [...g.querySelectorAll('.nav-item[data-view]')].filter(el => el.dataset.view !== 'home' && !el.classList.contains('locked') && el.style.display !== 'none')
        .map(el => ({ view: el.dataset.view, name: (el.querySelector('span:nth-child(2)') || el).textContent.trim(), icon: (el.querySelector('.icon') || {}).textContent || '' }));
      if (!items.length) return; const name = ((g.querySelector('.gname') || {}).textContent || g.dataset.g || '').trim();
      const per = days.map(d => items.reduce((s, it) => s + ((h[d.k] || {})[it.view] || 0), 0));
      groups.push({ name, items, per, total: per.reduce((a, b) => a + b, 0) });
    });
    const dayTot = days.map((d, i) => groups.reduce((s, g) => s + g.per[i], 0)), total = dayTot.reduce((a, b) => a + b, 0);
    const use = {}; days.forEach(d => Object.entries(h[d.k] || {}).forEach(([v, n]) => { use[v] = (use[v] || 0) + n; }));
    const top = Object.entries(use).sort((a, b) => b[1] - a[1])[0], meta = top && (typeof VIEW_META !== 'undefined' ? VIEW_META[top[0]] : null);
    return { days, groups, dayTot, total, use, today: dayTot[6], top: meta ? meta.title : '—', pages: groups.reduce((s, g) => s + g.items.length, 0) };
  }
  const COL = ['#2563eb', '#0e7490', '#7c3aed', '#b45309', '#047857', '#be185d', '#4338ca', '#0f766e', '#c2410c', '#0369a1'];
  const col = i => COL[i % COL.length];
  const hmOS = () => { try { return new Set(JSON.parse(sessionStorage.getItem('hmOpen') || '[]')); } catch (e) { return new Set(); } };
  const link = it => `<a href="#" class="hm-chip" data-go="${esc(it.view)}"><span>${esc(it.icon)}</span>${esc(it.name)}</a>`;
  const bars = (g, c, h) => { const mx = Math.max(1, ...g.per); return `<div class="hm-bars" style="height:${h}px" title="${g.total ? 'Your visits, last 7 days' : 'No visits recorded yet'}">${g.per.map(v => `<i style="height:${Math.max(3, Math.round(v / mx * h))}px;background:${c};opacity:${v ? .9 : .25}"></i>`).join('')}</div>`; };
  const hello = () => { const n = (currentUser && (currentUser.displayName || currentUser.username)) || ''; const hr = new Date().getHours(); return (hr < 12 ? 'Good morning' : hr < 18 ? 'Good afternoon' : 'Good evening') + (n ? ', ' + esc(n) : ''); };

  function viewA(m) {
    return `<div class="hmA"><div class="hm-ban"><div><div class="hm-eye">Supply Chain Management</div><h1>${hello()}</h1><p>Pick a group to open its pages. The bars show your own activity over the last 7 days.</p></div>
      <label class="hm-search"><span>🔍</span><input id="hmQ" placeholder="Search any page…" aria-label="Search pages"></label></div>
      <div class="hm-wrap"><div class="hm-kpis">${[['Pages you can open', m.pages], ['Groups', m.groups.length], ['Your visits today', m.today], ['Most used (7 days)', m.top]].map(k => `<div class="hm-kpi"><span>${k[0]}</span><b>${esc(k[1])}</b></div>`).join('')}</div>
      <div class="hm-grid">${m.groups.map((g, i) => `<section class="hm-card${hmOS().has(g.name.toLowerCase()) ? ' hm-open' : ''}" data-first="${esc(g.items[0].view)}" data-name="${esc(g.name.toLowerCase())}"><header><span class="hm-ico" style="background:${col(i)}1f;color:${col(i)}">${esc(g.items[0].icon || '▦')}</span><b>${esc(g.name)}</b><em>${g.items.length}</em></header>${bars(g, col(i), 44)}<div class="hm-chips">${g.items.map((it, j) => j < 5 ? link(it) : link(it).replace('class="hm-chip"', 'class="hm-chip hm-x"')).join('')}${g.items.length > 5 ? `<button type="button" class="hm-moreb" data-hmmore="1" data-n="${g.items.length - 5}">${hmOS().has(g.name.toLowerCase()) ? '－ Show less' : '＋ ' + (g.items.length - 5) + ' more'}</button>` : ''}</div></section>`).join('')}</div></div></div>`;
  }
  let selB = 0;
  function viewB(m) {
    const tot = Math.max(1, m.total); let acc = 0; const seg = m.total ? m.groups.map((g, i) => { const a = acc / tot * 100; acc += g.total; return `${col(i)} ${a}% ${acc / tot * 100}%`; }).join(',') : 'var(--hm-l) 0 100%';
    const mx = Math.max(1, ...m.dayTot); if (selB >= m.groups.length) selB = 0; const sg = m.groups[selB];
    return `<div class="hmB"><div class="hm-top"><div><div class="hm-eye">Supply Chain Management</div><h1>${hello()}</h1></div><label class="hm-search"><span>🔍</span><input id="hmQ" placeholder="Search pages…" aria-label="Search pages"></label></div>
      <div class="hm-two"><div class="hm-pan"><b>Where you work</b><div class="hm-donut-row"><div class="hm-donut" style="background:conic-gradient(${seg})"><div><small>Visits</small><b>${m.total}</b></div></div>
      <div class="hm-leg">${m.groups.slice(0, 7).map((g, i) => `<div><i style="background:${col(i)}"></i>${esc(g.name)}<em>${g.total}</em></div>`).join('')}</div></div></div>
      <div class="hm-pan hm-wide"><b>Your activity · last 7 days</b><div class="hm-col">${m.days.map((d, i) => `<div><span style="height:${Math.max(3, Math.round(m.dayTot[i] / mx * 100))}px;opacity:${m.dayTot[i] ? 1 : .25}"></span><small>${esc(d.n)}</small></div>`).join('')}</div></div></div>
      <div class="hm-tiles">${m.groups.map((g, i) => { const p = Math.round(g.total / tot * 100); return `<button type="button" class="hm-tile${i === selB ? ' on' : ''}" data-sel="${i}" data-name="${esc(g.name.toLowerCase())}"><span class="hm-ring" style="background:conic-gradient(${col(i)} 0 ${p}%,var(--hm-l) ${p}% 100%)"><span>${p}%</span></span><span><b>${esc(g.name)}</b><small>${g.items.length} page${g.items.length > 1 ? 's' : ''}</small></span></button>`; }).join('')}</div>
      ${sg ? `<div class="hm-pan"><b>${esc(sg.name)}</b><div class="hm-chips" style="margin-top:10px">${sg.items.map(link).join('')}</div></div>` : ''}</div>`;
  }
  const ZONES = [['Operations', 'Warehouse, logistics and daily execution', ['warehouse', 'logistics', 'daily plan', 'warehouse locations'], '#14785a'], ['Planning', 'Plans, demand and Milco upload', ['planning dept.', 'f&d plan', 'milco daily planning'], '#b4571b'], ['People', 'Roster, attendance and vouchers', ['staff roster', 'staff attendance', 'foc vouchers'], '#2f5fb3'], ['Insight & Admin', 'Data, reports, automation and setup', [], '#7a3e9d']];
  function viewC(m) {
    const z = ZONES.map(() => []); m.groups.forEach(g => { let k = ZONES.findIndex(zz => zz[2].includes(g.name.toLowerCase())); if (k < 0) k = 3; z[k].push(g); });
    return `<div class="hmC"><div class="hm-top"><div><div class="hm-eye">Supply Chain Management</div><h1>${hello()}</h1></div><label class="hm-search"><span>🔍</span><input id="hmQ" placeholder="Jump to a page…" aria-label="Search pages"></label></div>
      <div class="hm-zones">${ZONES.map((Z, k) => { if (!z[k].length) return ''; const per = m.days.map((d, i) => z[k].reduce((s, g) => s + g.per[i], 0)), mx = Math.max(1, ...per), pts = per.map((v, i) => `${2 + i * 24.3},${44 - Math.round(v / mx * 38)}`).join(' ');
        return `<section class="hm-zone" style="--zc:${Z[3]}"><header><div><b>${Z[0]}</b><small>${Z[1]}</small></div><svg width="150" height="48" viewBox="0 0 150 48" fill="none" role="img" aria-label="Your visits, last 7 days"><polyline points="${pts}" stroke="${Z[3]}" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round" opacity="${per.some(v => v) ? 1 : .3}"/></svg></header>
        ${z[k].map(g => `<div class="hm-zg" data-name="${esc(g.name.toLowerCase())}"><h4>${esc(g.name)}</h4>${g.items.map(it => `<a href="#" class="hm-row" data-go="${esc(it.view)}"><span><i></i>${esc(it.name)}</span><b>›</b></a>`).join('')}</div>`).join('')}</section>`; }).join('')}</div></div>`;
  }

  /* ---- styles D–I ---- */
  let selPop = -1, selE = -1, selH = '';
  const flat = m => m.groups.flatMap((g, gi) => g.items.map(it => ({ it, g, gi })));
  const recent = m => { let r = []; try { r = JSON.parse(localStorage.getItem(LS_BASE + '_hmrec_' + uid()) || '[]') || []; } catch (e) {} const f = flat(m); return r.map(v => f.find(x => x.it.view === v)).filter(Boolean); };
  const topUsed = (m, n) => { const f = flat(m), u = f.filter(x => (m.use[x.it.view] || 0) > 0).sort((a, b) => m.use[b.it.view] - m.use[a.it.view]); if (u.length) return { t: 'Most used (last 7 days)', l: u.slice(0, n) }; return { t: 'Suggested', l: m.groups.map((g, gi) => ({ it: g.items[0], g, gi })).slice(0, n) }; };
  const allList = m => `<div class="hm-all">${flat(m).map(x => link(x.it)).join('')}</div>`;
  const searchBox = ph => `<label class="hm-search"><span>🔍</span><input id="hmQ" placeholder="${ph}" aria-label="Search pages"></label>`;
  const itm = (x, extra) => `<a href="#" class="hm-it" data-go="${esc(x.it.view)}"${extra || ''}><span>${esc(x.it.icon)}</span><span>${esc(x.it.name)}</span></a>`;
  function pop(m) { const g = m.groups[selPop]; if (!g) return ''; return `<div class="hm-pop" data-gx="1"><div class="hm-popbox"><header><b>${esc(g.name)}</b><button type="button" data-gx="1" aria-label="Close">✕</button></header><div class="hm-chips">${g.items.map(link).join('')}</div></div></div>`; }
  function viewD(m) {
    return `<div class="hmD"><div class="hm-ban2"><div><div class="hm-eye">Supply Chain Management</div><h1>${hello()}</h1><p style="margin:0;opacity:.9;font-size:14px">Tap a tile to open its pages.</p></div>${searchBox('Search any page…')}</div>
      <div class="hm-apps hm-hq">${m.groups.map((g, i) => `<button type="button" class="hm-app" data-gt="${i}"><span class="ic" style="background:linear-gradient(145deg,${col(i)},color-mix(in srgb,${col(i)} 70%,#000))">${esc(g.items[0].icon || '▦')}</span><b>${esc(g.name)}</b><small>${g.items.length} page${g.items.length > 1 ? 's' : ''}</small></button>`).join('')}</div>${allList(m)}${pop(m)}</div>`;
  }
  function viewE(m) {
    const tu = topUsed(m, 8), rc = recent(m).slice(0, 6); if (selE >= m.groups.length) selE = -1; const sg = m.groups[selE];
    return `<div class="hmE"><div class="hm-hero"><div class="hm-eye">Supply Chain Management</div><h1>${hello()}</h1><label class="hm-search hm-bigsearch"><span>🔍</span><input id="hmQ" placeholder="What do you want to open?" aria-label="Search pages"></label></div>
      <div class="hm-hq"><div class="hm-sec">${tu.t}</div><div class="hm-fav">${tu.l.map(x => itm(x, ` style="--zc:${col(x.gi)}"`)).join('')}</div>
      ${rc.length ? `<div class="hm-sec" style="margin-top:18px">Recently opened</div><div class="hm-chips">${rc.map(x => link(x.it)).join('')}</div>` : ''}
      <div class="hm-sec" style="margin-top:18px">Groups</div><div class="hm-chips">${m.groups.map((g, i) => `<button type="button" class="hm-gchip${i === selE ? ' on' : ''}" data-se="${i}">${esc(g.name)} <em>${g.items.length}</em></button>`).join('')}</div>
      ${sg ? `<div class="hm-pan" style="margin-top:12px"><b>${esc(sg.name)}</b><div class="hm-chips" style="margin-top:10px">${sg.items.map(link).join('')}</div></div>` : ''}</div>${allList(m)}</div>`;
  }
  function viewF(m) {
    return `<div class="hmF"><div class="hm-top"><div><div class="hm-eye">Supply Chain Management</div><h1>${hello()}</h1></div>${searchBox('Search pages…')}</div>
      <div class="hm-board">${m.groups.map((g, i) => `<section class="hm-bcol" data-name="${esc(g.name.toLowerCase())}" style="--c:${col(i)}"><header><span>${esc(g.name)}</span><em>${g.items.length}</em></header><div class="lst">${g.items.map(it => itm({ it })).join('')}</div></section>`).join('')}</div></div>`;
  }
  function viewG(m) {
    const rc = recent(m), c = rc[0] || topUsed(m, 1).l[0];
    return `<div class="hmG"><div class="hm-top"><div><div class="hm-eye">Supply Chain Management</div><h1>${hello()}</h1></div>${searchBox('Search pages…')}</div>
      ${c ? `<div class="hm-cont hm-hq"><div><small>${rc[0] ? 'Continue where you left off' : 'Start with'}</small><div style="font-size:22px;font-weight:800;margin-top:2px">${esc(c.it.icon)} ${esc(c.it.name)}</div><small>${esc(c.g.name)}</small></div><a href="#" data-go="${esc(c.it.view)}">▶ Open</a></div>` : ''}
      ${m.groups.map((g, i) => `<section class="hm-grow" data-name="${esc(g.name.toLowerCase())}" style="--c:${col(i)}"><h3><i></i>${esc(g.name)} <em>${g.items.length}</em></h3><div class="hm-slide">${g.items.map(it => itm({ it })).join('')}</div></section>`).join('')}</div>`;
  }
  function viewH(m) {
    const f = flat(m).sort((a, b) => a.it.name.localeCompare(b.it.name)), letters = [...new Set(f.map(x => (x.it.name[0] || '#').toUpperCase()))];
    if (selH && !letters.includes(selH)) selH = ''; const list = selH ? f.filter(x => (x.it.name[0] || '#').toUpperCase() === selH) : f;
    return `<div class="hmH"><div class="hm-top"><div><div class="hm-eye">Supply Chain Management</div><h1>${hello()}</h1></div>${searchBox('Filter pages…')}</div>
      <div class="hm-az"><button type="button" data-az=""${selH ? '' : ' class="on"'}>All ${f.length}</button>${letters.map(l => `<button type="button" data-az="${esc(l)}"${l === selH ? ' class="on"' : ''}>${esc(l)}</button>`).join('')}</div>
      <div class="hm-dir"><div class="hm-dr hm-dh"><span>Page</span><span>Group</span><span style="text-align:right">Visits</span></div>${list.map(x => `<a href="#" class="hm-row hm-dr" data-go="${esc(x.it.view)}" style="--zc:${col(x.gi)}"><span><i></i>${esc(x.it.icon)} ${esc(x.it.name)}</span><span class="g">${esc(x.g.name)}</span><span class="n">${m.use[x.it.view] || '–'}</span></a>`).join('')}</div></div>`;
  }
  function viewI(m) {
    const ord = m.groups.map((g, gi) => ({ g, gi })).sort((a, b) => b.g.total - a.g.total || b.g.items.length - a.g.items.length), SZ = ['s22', '', '', 'T', '', '', 's21', '', '', 's21'];
    let k = 0; const tiles = []; ord.forEach(o => { let z = SZ[k % SZ.length]; if (z === 'T') { tiles.push(`<div class="hm-bt today"><div><small>Today</small><b>${m.today} page${m.today === 1 ? '' : 's'} opened</b></div><div class="hm-mini">${m.dayTot.map(v => `<i style="height:${Math.max(4, Math.round(v / Math.max(1, ...m.dayTot) * 36))}px;opacity:${v ? 1 : .25}"></i>`).join('')}</div></div>`.replace('class="hm-bt today"', 'class="hm-bt s21 today"')); k++; z = SZ[k % SZ.length]; }
      const big = z === 's22'; tiles.push(`<button type="button" class="hm-bt ${z}" data-gt="${o.gi}" style="background:linear-gradient(145deg,${col(o.gi)},color-mix(in srgb,${col(o.gi)} 72%,#000))"><span class="ic">${esc(o.g.items[0].icon || '▦')}</span><span><b>${esc(o.g.name)}</b><small>${o.g.items.length} pages${o.g.total ? ' · ' + o.g.total + ' visits' : ''}</small>${big ? `<span class="top">${o.g.items.slice(0, 4).map(it => esc(it.name)).join(' · ')}</span>` : ''}</span></button>`); k++; });
    return `<div class="hmI"><div class="hm-top"><div><div class="hm-eye">Supply Chain Management</div><h1>${hello()}</h1></div>${searchBox('Search any page…')}</div><div class="hm-bento hm-hq">${tiles.join('')}</div>${allList(m)}${pop(m)}</div>`;
  }
  function render() {
    const host = Q('#view-home'); if (!host) return; const st = getStyle(), m = model();
    applyCfg(host); host.innerHTML = '<div class="hm-zoom">' + ({ B: viewB, C: viewC, D: viewD, E: viewE, F: viewF, G: viewG, H: viewH, I: viewI }[st] || viewA)(m) + (m.total ? '' : '<p class="hm-note">Charts fill in as you open pages — they show your own activity on this browser.</p>') + '</div>';
    host.className = host.className.replace(/\bhm-s[A-I]\b/g, '') + ' hm-s' + st; try { locHomeStrip(host); } catch (e) {} try { window.aiHomeStrip && aiHomeStrip(host); } catch (e) {}
  }
  window.homeRender = render;
  const st = document.createElement('style'); st.textContent = `
#view-home{--hm-bg:#f3f5f9;--hm-c:#fff;--hm-t:#16223b;--hm-m:#51607f;--hm-l:#e3e8f2;margin:-24px -28px -60px;min-height:calc(100vh - 60px);background:var(--hm-bg);color:var(--hm-t)}
body.dark #view-home{--hm-bg:#0b1220;--hm-c:#131d33;--hm-t:#e8edf8;--hm-m:#9fb0d3;--hm-l:#243457}
#view-home.hm-sC{--hm-bg:#faf8f4;--hm-c:#fff;--hm-l:#e6dfcf;--hm-m:#6b6a55}body.dark #view-home.hm-sC{--hm-bg:#14171c;--hm-c:#1b2027;--hm-l:#2c333d;--hm-m:#a7b0bd}
#view-home.hm-sB{--hm-bg:#eef2f9;--hm-l:#dbe3f1;--hm-hi:#eef3ff}body.dark #view-home.hm-sB{--hm-bg:#0b1220;--hm-c:#131d33;--hm-l:#243457;--hm-hi:#1a2742}
body.dark .hm-adm{background:#3a2f10;color:#f1deb0;border-color:#5b4a1a}body.dark .hm-adm button{background:#2a2410;color:#f1deb0;border-color:#6b5a28}body.dark .hm-adm button.on{background:#f1deb0;color:#2a2410}
#view-home h1{margin:6px 0 4px;font-size:30px;font-weight:800;color:inherit}#view-home h4{margin:10px 0 4px;font-size:12px;text-transform:uppercase;letter-spacing:.06em;color:var(--hm-m)}
.hm-eye{font-size:12px;letter-spacing:.14em;text-transform:uppercase;font-weight:700;opacity:.8}
.hm-adm{display:flex;flex-wrap:wrap;gap:6px;align-items:center;padding:8px 20px;font-size:12px;background:#fff7e0;color:#5b4300;border-bottom:1px solid #ecd9a0}
.hm-adm button{border:1px solid #d9c27a;background:#fff;color:#5b4300;border-radius:6px;padding:3px 9px;font-size:12px;cursor:pointer}.hm-adm button.on{background:#5b4300;color:#fff}
.hm-search{display:flex;align-items:center;gap:8px;background:var(--hm-c);color:var(--hm-t);border-radius:12px;padding:0 14px;height:44px;width:320px;max-width:100%;box-sizing:border-box;border:1px solid var(--hm-l)}
.hm-search input{border:0!important;outline:0;flex:1;background:transparent!important;color:inherit!important;font-size:14px;box-shadow:none!important;margin:0!important;padding:0!important}
.hm-bars{display:flex;align-items:flex-end;gap:5px}.hm-bars i{flex:1;border-radius:4px 4px 0 0;display:block}
.hm-chips{display:flex;flex-wrap:wrap;gap:6px}#view-home:not(.hm-q) .hm-card:not(.hm-open) .hm-x{display:none}#view-home.hm-q .hm-moreb{display:none}.hm-moreb{display:inline-flex;align-items:center;gap:4px;border:1px dashed var(--brand,#0078d4)!important;background:transparent!important;color:var(--brand,#0078d4)!important;border-radius:999px!important;padding:4px 12px!important;font-size:12px!important;font-weight:700!important;cursor:pointer;height:auto!important;min-height:0!important}.hm-moreb:hover{background:var(--brand-light,#eff6fc)!important}.hm-chip{display:inline-flex;gap:6px;align-items:center;background:var(--hm-bg);border:1px solid var(--hm-l);color:var(--hm-t)!important;border-radius:999px;padding:5px 11px;font-size:12.5px;font-weight:600;text-decoration:none}.hm-chip:hover{border-color:var(--hm-ac,#2563eb)}
#navHomeHidden{display:none!important}.sidebar-brand{cursor:pointer}.on-home #backBtn{display:none!important}.tb-logo{display:none!important}
/* side panel = the end colour of the top bar */
html body .sidebar{--sidebar-bg:var(--acc-1);--sidebar-hover:color-mix(in srgb,#fff 12%,var(--acc-1));--sidebar-text:#fff;background:var(--acc-1)!important;color:#fff}
html body .sidebar .nav-item{color:#fff;font-weight:600}html body .sidebar .nav-item:hover{background:rgba(255,255,255,.12);color:#fff}
html body .sidebar .nav-item.active{background:rgba(255,255,255,.24)!important;color:#fff!important;box-shadow:inset 3px 0 0 #fff}
html body .sidebar .nav-section-label,html body .sidebar .nav-group-head,html body .sidebar .nav-group-head .gname{color:#fff!important}
html body .sidebar .nav-group-head .gcount{background:rgba(255,255,255,.26);color:#fff}
html body .sidebar .sidebar-header,html body .sidebar .user-card,html body .sidebar .sidebar-footer{border-color:rgba(255,255,255,.3)}
html body .sidebar .sidebar-footer,html body .sidebar .sidebar-tagline,html body .sidebar .user-info .user-name{color:#fff}
html body .sidebar .user-role,html body .sidebar .user-role.admin{color:#fff!important;opacity:.9}
html body .sidebar .nav-tools button,html body .sidebar .sb-toggle{color:#fff;border-color:rgba(255,255,255,.45)}html body .sidebar .nav-tools button:hover,html body .sidebar .sb-toggle:hover{background:rgba(255,255,255,.14)}
html body .sidebar .badge:not(.new):not(.role-admin){background:rgba(255,255,255,.2);color:#fff}
html body .sidebar .avatar{background:#fff!important;color:var(--acc-1)!important;font-weight:700}
html body .sidebar .user-card .logout-btn{color:#fff}html body .sidebar .user-card .logout-btn:hover{background:rgba(255,255,255,.14)}

.hmB>.hm-pan{flex:none}
#view-home .hm-tile{background:var(--hm-c)!important;color:var(--hm-t)!important}#view-home .hm-tile.on{background:var(--hm-hi,var(--hm-bg))!important}
#view-home .hm-tile:hover{background:var(--hm-ac,#3b5bdb)!important;border-color:var(--hm-ac,#3b5bdb)!important;color:#fff!important}#view-home .hm-tile:hover b,#view-home .hm-tile:hover small{color:#fff!important}#view-home .hm-tile:hover small{opacity:.85}
#view-home .hm-tile .hm-ring span,#view-home .hm-tile:hover .hm-ring span{color:#16223b!important}body.dark #view-home .hm-tile .hm-ring span,body.dark #view-home .hm-tile:hover .hm-ring span{color:#e8edf8!important}
.hm-note{margin:14px 24px;font-size:12px;color:var(--hm-m)}
.hm-zoom{zoom:var(--hm-z,1)}.hm-card,.hm-kpi,.hm-pan,.hm-tile,.hm-zone{border-radius:var(--hm-r,16px)!important}
.hmA .hm-ban{background:linear-gradient(120deg,color-mix(in srgb,var(--hm-ac,#1d4ed8) 40%,#000),var(--hm-ac,#1d4ed8));color:#fff;padding:30px 36px 62px;display:flex;flex-wrap:wrap;gap:20px;align-items:center;justify-content:space-between}.hmA p{margin:0;opacity:.9;font-size:14px}
.hmA .hm-wrap{max-width:1240px;margin:-34px auto 0;padding:0 24px 40px;display:flex;flex-direction:column;gap:18px}
.hm-kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:14px}.hm-kpi{background:var(--hm-c);border-radius:14px;padding:14px 16px;box-shadow:0 4px 16px rgba(20,40,90,.1);display:flex;flex-direction:column;gap:3px}.hm-kpi span{font-size:12px;color:var(--hm-m);font-weight:600}.hm-kpi b{font-size:20px}
.hm-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(250px,1fr));gap:14px}
.hm-card{background:var(--hm-c);border-radius:16px;padding:16px;box-shadow:0 2px 10px rgba(20,40,90,.08);display:flex;flex-direction:column;gap:12px;transition:.15s}.hm-card:hover{box-shadow:0 10px 28px rgba(20,40,90,.16);transform:translateY(-2px)}
.hm-card header{display:flex;align-items:center;gap:10px;cursor:pointer}.hm-card header b{flex:1;font-size:15px}.hm-card header em{font-style:normal;font-size:12px;color:var(--hm-m)}.hm-ico{width:34px;height:34px;border-radius:10px;display:flex;align-items:center;justify-content:center;font-size:16px}
.hmB{color:var(--hm-t);padding:26px 30px 40px;display:flex;flex-direction:column;gap:18px}.hm-top{display:flex;flex-wrap:wrap;gap:16px;align-items:center;justify-content:space-between}
.hm-two{display:flex;flex-wrap:wrap;gap:14px}.hm-pan{flex:1 1 360px;background:var(--hm-c);border:1px solid var(--hm-l);border-radius:16px;padding:18px}.hm-wide{flex:1.4 1 460px}
.hm-donut-row{display:flex;gap:20px;align-items:center;flex-wrap:wrap;margin-top:12px}.hm-donut{width:140px;height:140px;border-radius:50%;display:flex;align-items:center;justify-content:center}.hm-donut>div{width:90px;height:90px;border-radius:50%;background:var(--hm-c);display:flex;flex-direction:column;align-items:center;justify-content:center}.hm-donut small{font-size:11px;color:var(--hm-m)}
.hm-leg{display:flex;flex-direction:column;gap:6px;font-size:13px}.hm-leg div{display:flex;align-items:center;gap:8px}.hm-leg i{width:10px;height:10px;border-radius:3px}.hm-leg em{font-style:normal;color:var(--hm-m);margin-left:auto;padding-left:14px}
.hm-col{display:flex;align-items:flex-end;gap:14px;height:130px;margin-top:12px}.hm-col>div{flex:1;display:flex;flex-direction:column;align-items:center;justify-content:flex-end;gap:6px;height:100%}.hm-col span{width:60%;background:var(--hm-ac,#4c8dff);border-radius:4px 4px 0 0;display:block}.hm-col small{font-size:11px;color:var(--hm-m)}
.hm-tiles{display:grid;grid-template-columns:repeat(auto-fill,minmax(230px,1fr));gap:12px}.hm-tile{display:flex;align-items:center;gap:12px;background:var(--hm-c);border:1px solid var(--hm-l);border-radius:14px;padding:12px 14px;color:inherit;cursor:pointer;text-align:left;font:inherit}.hm-tile:hover,.hm-tile.on{border-color:var(--hm-ac,#3b5bdb);background:var(--hm-hi,var(--hm-bg))}
.hm-tile b{display:block;font-size:14px}.hm-tile small{font-size:12px;color:var(--hm-m)}.hm-ring{width:50px;height:50px;border-radius:50%;flex:none;display:flex;align-items:center;justify-content:center}.hm-ring span{width:38px;height:38px;border-radius:50%;background:var(--hm-c);display:flex;align-items:center;justify-content:center;font-size:11px;font-weight:800}
.hmC{padding:30px 40px 44px;display:flex;flex-direction:column;gap:22px}.hmC h1{color:var(--hm-ac,#14352a)}body.dark .hmC h1{color:color-mix(in srgb,var(--hm-ac,#14352a) 35%,#fff)}.hm-zones{display:grid;grid-template-columns:repeat(auto-fit,minmax(340px,1fr));gap:18px}
.hm-zone{background:var(--hm-c);border:1px solid var(--hm-l);border-radius:18px;padding:20px}.hm-zone header{display:flex;justify-content:space-between;gap:10px;align-items:flex-start}.hm-zone header b{font-size:18px;color:var(--zc);display:block}.hm-zone header small{font-size:12.5px;color:var(--hm-m)}
.hm-row{display:flex;justify-content:space-between;align-items:center;padding:9px 10px;border-radius:10px;font-size:14px;font-weight:600;color:var(--hm-t)!important;text-decoration:none}.hm-row:hover{background:var(--hm-bg)}.hm-row span{display:flex;align-items:center;gap:10px}.hm-row i{width:8px;height:8px;border-radius:50%;background:var(--zc)}.hm-row b{color:var(--hm-m)}

#view-home.hm-sG{--hm-bg:#0f172a;--hm-c:#1e293b;--hm-t:#e2e8f0;--hm-m:#94a3b8;--hm-l:#334155}
.hmD,.hmE,.hmF,.hmG,.hmH,.hmI{color:var(--hm-t);padding:26px 30px 44px;display:flex;flex-direction:column;gap:18px}
.hm-all{display:none;flex-wrap:wrap;gap:6px}#view-home.hm-q .hm-all{display:flex}#view-home.hm-q .hm-hq{display:none!important}
.hm-ban2{background:linear-gradient(120deg,color-mix(in srgb,var(--hm-ac,#6d28d9) 40%,#000),var(--hm-ac,#6d28d9));color:#fff;border-radius:var(--hm-r,16px);padding:22px 28px;display:flex;flex-wrap:wrap;gap:16px;align-items:center;justify-content:space-between}.hm-ban2 h1{color:#fff}
.hm-apps{display:grid;grid-template-columns:repeat(auto-fill,minmax(120px,1fr));gap:26px 14px;padding:10px 4px}
.hm-app{background:none!important;border:0!important;cursor:pointer;color:inherit!important;font:inherit;display:flex;flex-direction:column;align-items:center;gap:8px;padding:0!important}
.hm-app .ic{width:76px;height:76px;border-radius:calc(var(--hm-r,16px)*1.4);display:flex;align-items:center;justify-content:center;font-size:34px;color:#fff;box-shadow:0 8px 18px rgba(0,0,0,.2);transition:.15s}.hm-app:hover .ic{transform:translateY(-4px) scale(1.05)}.hm-app b{font-size:13px}.hm-app small{font-size:11px;color:var(--hm-m);margin-top:-6px}
.hm-pop{position:fixed;inset:0;background:rgba(15,23,42,.55);z-index:100000;display:flex;align-items:center;justify-content:center;padding:20px}
.hm-popbox{background:var(--hm-c);color:var(--hm-t);border-radius:var(--hm-r,16px);padding:18px;max-width:600px;width:100%;max-height:80vh;overflow:auto;box-shadow:0 24px 70px rgba(0,0,0,.45)}.hm-popbox header{display:flex;justify-content:space-between;align-items:center;margin-bottom:12px}.hm-popbox header b{font-size:18px}.hm-popbox header button{border:0!important;background:var(--hm-bg)!important;color:inherit!important;border-radius:50%!important;width:30px;height:30px;cursor:pointer;padding:0!important}
.hm-hero{background:var(--hm-c);border:1px solid var(--hm-l);border-radius:var(--hm-r,16px);padding:34px 20px;text-align:center}.hm-hero h1{color:var(--hm-ac,#2563eb)}.hm-bigsearch{width:620px;height:54px;margin:12px auto 0;box-shadow:0 6px 20px rgba(20,40,90,.1)}.hm-bigsearch input{font-size:16px!important}
.hm-sec{font-size:11px;letter-spacing:.14em;text-transform:uppercase;color:var(--hm-m);font-weight:700;margin-bottom:8px}
.hm-fav{display:grid;grid-template-columns:repeat(auto-fill,minmax(190px,1fr));gap:10px}
.hm-it{display:flex;align-items:center;gap:8px;background:var(--hm-c);border:1px solid var(--hm-l);border-left:4px solid var(--zc,var(--hm-ac,#2563eb));border-radius:10px;padding:9px 11px;font-size:13px;font-weight:600;color:var(--hm-t)!important;text-decoration:none}.hm-it:hover{border-color:var(--hm-ac,#2563eb);box-shadow:0 4px 12px rgba(20,40,90,.12)}
.hm-gchip{border:1px solid var(--hm-l)!important;background:var(--hm-c)!important;color:var(--hm-t)!important;border-radius:999px!important;padding:7px 14px!important;font-weight:600;cursor:pointer;font-size:13px}.hm-gchip em{font-style:normal;opacity:.6;margin-left:4px}.hm-gchip.on{background:var(--hm-ac,#2563eb)!important;color:#fff!important;border-color:transparent!important}
.hm-board{display:flex;gap:12px;overflow-x:auto;align-items:flex-start;padding-bottom:12px}
.hm-bcol{flex:0 0 260px;background:color-mix(in srgb,var(--hm-l) 55%,var(--hm-bg));border-radius:var(--hm-r,16px);padding:8px;max-height:68vh;display:flex;flex-direction:column}
.hm-bcol>header{background:var(--c);color:#fff;border-radius:calc(var(--hm-r,16px)*.65);padding:9px 12px;font-weight:700;display:flex;justify-content:space-between;margin-bottom:8px}.hm-bcol>header em{font-style:normal;opacity:.85}
.hm-bcol .lst{overflow:auto;display:flex;flex-direction:column;gap:6px;padding-right:2px}.hm-bcol .hm-it{border-left-width:1px}
.hm-cont{background:linear-gradient(110deg,#4c1d95,var(--hm-ac,#7c3aed));border-radius:var(--hm-r,16px);padding:24px 28px;color:#fff;display:flex;justify-content:space-between;align-items:center;gap:14px;flex-wrap:wrap}.hm-cont small{opacity:.85}.hm-cont a{background:#fff;color:#111!important;border-radius:999px;padding:9px 20px;font-weight:700;text-decoration:none}
.hm-grow h3{margin:0 0 8px;font-size:15px;display:flex;align-items:center;gap:8px}.hm-grow h3 i{width:10px;height:10px;border-radius:3px;background:var(--c)}.hm-grow h3 em{font-style:normal;font-size:12px;color:var(--hm-m);font-weight:500}
.hm-slide{display:flex;gap:10px;overflow-x:auto;scroll-snap-type:x mandatory;padding-bottom:8px}.hm-slide .hm-it{flex:0 0 190px;height:74px;scroll-snap-align:start;border-left-width:1px;border-top:4px solid var(--c);align-items:flex-start;padding-top:12px}
.hm-az{display:flex;gap:6px;flex-wrap:wrap}.hm-az button{border:1px solid var(--hm-l)!important;background:var(--hm-c)!important;color:var(--hm-t)!important;border-radius:8px!important;padding:4px 10px!important;font-size:12px;font-weight:700;cursor:pointer;min-width:30px}.hm-az button.on{background:var(--hm-ac,#1d4ed8)!important;color:#fff!important;border-color:transparent!important}
.hm-dir{background:var(--hm-c);border:1px solid var(--hm-l);border-radius:var(--hm-r,16px);overflow:hidden}
.hm-dr{display:grid!important;grid-template-columns:2.2fr 1.2fr 70px;gap:10px;padding:9px 16px!important;border-radius:0!important;border-bottom:1px solid var(--hm-l);align-items:center}.hm-dr:last-child{border-bottom:0}.hm-dh{font-size:11px;letter-spacing:.1em;text-transform:uppercase;color:var(--hm-m);font-weight:700;background:var(--hm-bg)}.hm-dr .g{color:var(--hm-m);font-weight:500;font-size:13px}.hm-dr .n{text-align:right;color:var(--hm-m);font-weight:600;display:block}
.hm-bento{display:grid;grid-template-columns:repeat(4,1fr);grid-auto-rows:118px;gap:12px}
.hm-bt{align-items:flex-start!important;text-align:left!important;border:0!important;border-radius:var(--hm-r,16px)!important;padding:14px!important;color:#fff!important;text-align:left;cursor:pointer;font:inherit;display:flex;flex-direction:column;justify-content:space-between;overflow:hidden;box-shadow:0 4px 14px rgba(20,40,90,.14);transition:.15s}.hm-bt:hover{transform:translateY(-2px);box-shadow:0 10px 24px rgba(20,40,90,.22)}
.hm-bt b{font-size:15px;display:block}.hm-bt small{opacity:.85;font-size:12px}.hm-bt .ic{font-size:26px}.hm-bt.s22{grid-column:span 2;grid-row:span 2}.hm-bt.s21{grid-column:span 2}.hm-bt .top{display:block;margin-top:10px;font-size:12px;opacity:.9;line-height:1.5}
.hm-bt.today{align-items:flex-end!important;background:var(--hm-c)!important;color:var(--hm-t)!important;border:1px solid var(--hm-l)!important;cursor:default;flex-direction:row;align-items:flex-end;justify-content:space-between;box-shadow:none}.hm-bt.today:hover{transform:none}.hm-bt.today small{color:var(--hm-m);display:block}.hm-mini{display:flex;align-items:flex-end;gap:4px}.hm-mini i{width:9px;background:var(--hm-ac,#2563eb);border-radius:3px 3px 0 0;display:block}
@media(max-width:700px){.hmD,.hmE,.hmF,.hmG,.hmH,.hmI{padding:18px 14px}.hm-bento{grid-template-columns:repeat(2,1fr)}.hm-dr{grid-template-columns:1.6fr 1fr 44px}.hm-bigsearch{width:100%}}
@media(max-width:700px){#view-home{margin:-12px -10px}.hmC,.hmB{padding:18px 14px}}`;
  document.head.appendChild(st); document.body.classList.add('on-home'); lastV = 'home';
  const sb = Q('.sidebar-brand'); if (sb) { sb.title = 'Dashboard — main page'; sb.addEventListener('click', () => { const n = Q('#navHomeHidden'); if (n) n.click(); }); }
  document.addEventListener('click', e => {
    const host = Q('#view-home'); if (!host || !host.contains(e.target)) return;
    const g = e.target.closest('[data-go]'), card = e.target.closest('.hm-card header'), sel = e.target.closest('[data-sel]');
    if (sel) { selB = +sel.dataset.sel; render(); return; }
    const gt = e.target.closest('[data-gt]'); if (gt) { selPop = +gt.dataset.gt; render(); return; }
    const gx = e.target.closest('[data-gx]'); if (gx && (gx.tagName === 'BUTTON' || e.target === gx)) { selPop = -1; render(); return; }
    const se = e.target.closest('[data-se]'); if (se) { selE = selE === +se.dataset.se ? -1 : +se.dataset.se; render(); return; }
    const az = e.target.closest('[data-az]'); if (az) { selH = az.dataset.az; render(); return; }
    const mb = e.target.closest('[data-hmmore]'); if (mb) { e.preventDefault(); e.stopPropagation(); const c = mb.closest('.hm-card'), op = !c.classList.contains('hm-open'); c.classList.toggle('hm-open', op); mb.textContent = op ? '－ Show less' : '＋ ' + mb.dataset.n + ' more'; try { const k = 'hmOpen', S = new Set(JSON.parse(sessionStorage.getItem(k) || '[]')); op ? S.add(c.dataset.name) : S.delete(c.dataset.name); sessionStorage.setItem(k, JSON.stringify([...S])); } catch (x) {} return; }
    const go = v => { const n = document.querySelector(`.nav-item[data-view="${v}"]`); if (n) n.click(); };
    if (g) { e.preventDefault(); selPop = -1; go(g.dataset.go); } else if (card) go(card.parentElement.dataset.first);
  });
  document.addEventListener('input', e => { if (e.target.id !== 'hmQ') return; const q = e.target.value.trim().toLowerCase(); Q('#view-home').classList.toggle('hm-q', !!q); Q('#view-home').querySelectorAll('.hm-chip,.hm-row,.hm-it').forEach(a => { const t = a.textContent.toLowerCase(), box = a.closest('.hm-card,.hm-zg,.hm-pan'); a.style.display = !q || t.includes(q) ? '' : 'none'; }); Q('#view-home').querySelectorAll('.hm-card,.hm-zg,.hm-bcol,.hm-grow').forEach(c => { const any = [...c.querySelectorAll('.hm-chip,.hm-row,.hm-it')].some(a => a.style.display !== 'none'); c.style.display = !q || any || (c.dataset.name || '').includes(q) ? '' : 'none'; }); });
  const nav = Q('.nav-item[data-view="home"]'); if (nav) nav.addEventListener('click', () => setTimeout(render, 0));
  const mo = new MutationObserver(() => { track(); if (activeViewId() === 'home' && !Q('#view-home .hm-ban,#view-home .hmB,#view-home .hmC,#view-home [class^=hm]:not(.hm-zoom)')) render(); });
  mo.observe(Q('.content'), { attributes: true, attributeFilter: ['class'], subtree: true });

  /* ---- Settings card ---- */
  (function () {
    const $q = s => Q('#hmSetCard ' + s), card = Q('#hmSetCard'); if (!card) return;
    const fill = () => { const c = cfg(); $q('#hmStyle').value = c.style; $q('#hmAcDef').checked = !c.accent; $q('#hmAc').value = c.accent || DEF_AC[c.style]; $q('#hmFont').value = c.font; $q('#hmScale').value = String(c.scale); $q('#hmRad').value = String(c.radius); };
    const read = () => ({ style: $q('#hmStyle').value, accent: $q('#hmAcDef').checked ? '' : $q('#hmAc').value, font: $q('#hmFont').value, scale: +$q('#hmScale').value, radius: +$q('#hmRad').value });
    const live = () => { if (!isAdmin()) return; draft = read(); if (!$q('#hmAcDef').checked || true) { if ($q('#hmAcDef').checked) $q('#hmAc').value = DEF_AC[draft.style]; } render(); };
    card.addEventListener('input', live); card.addEventListener('change', live);
    const msg = (t, w) => sectionToast(t, w ? 'warn' : 'ok');
    $q('#hmSave').onclick = () => { if (!isAdmin()) return msg('Only administrators can change this.', 1); const c = read(); try { localStorage.setItem(KEY, JSON.stringify(c)); } catch (e) {} draft = null; render(); msg('✔ Switchboard appearance saved on this browser.'); try { addActivity('settings', 'Switchboard appearance changed'); } catch (x) {} };
    $q('#hmCopy').onclick = () => { const t = 'const HOME_DEFAULT = ' + JSON.stringify(read()) + ';'; (navigator.clipboard ? navigator.clipboard.writeText(t) : Promise.reject()).then(() => msg('✔ Copied — paste it over the HOME_DEFAULT line in the HTML file.'), () => prompt('Copy this line:', t)); };
    $q('#hmReset').onclick = () => { draft = null; fill(); render(); };
    $q('#hmOpen').onclick = () => { const n = Q('.nav-item[data-view="home"]'); if (n) n.click(); };
    const sync = () => { card.style.display = isAdmin() ? '' : 'none'; if (isAdmin()) { draft = null; fill(); } };
    document.querySelectorAll('.nav-item[data-view="settings"]').forEach(n => n.addEventListener('click', () => setTimeout(sync, 0)));
    sync();
  })();
  const rb = Q('#sectionRefreshBtn'); if (rb) rb.addEventListener('click', e => { if (activeViewId() === 'home') { e.stopImmediatePropagation(); render(); } }, true);
  const _olc = onLoginComplete; onLoginComplete = function () { const r = _olc.apply(this, arguments); setTimeout(() => { const n = Q('.nav-item[data-view="home"]'); if (n && !n.classList.contains('locked')) n.click(); }, 400); return r; };
})();
