/* ---------- Switchboard (home page): 9 styles (A, B, C, J–O), admin picks one ---------- */
const HOME_DEFAULT = { style: 'A', accent: '', font: '', scale: 100, radius: 16 };
(function () {
  const KEY = LS_BASE + '_home', Q = s => document.querySelector(s), esc = escapeHtml;
  const uid = () => (currentUser && currentUser.id) || 'anon';
  const VH = () => LS_BASE + '_vh_' + uid();
  const day = d => { d = d || new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); };
  const lastDays = n => { const o = []; for (let i = n - 1; i >= 0; i--) { const d = new Date(); d.setDate(d.getDate() - i); o.push({ k: day(d), n: d.toLocaleDateString(undefined, { weekday: 'short' }) }); } return o; };
  let draft = null;
  const saved = () => { let c = {}; try { c = JSON.parse(localStorage.getItem(KEY) || '{}') || {}; } catch (e) {} const d = HOME_DEFAULT; return { style: /^[ABCJ-O]$/.test(c.style || '') ? c.style : (/^[ABCJ-O]$/.test(d.style || '') ? d.style : 'A'), accent: c.accent != null ? c.accent : (d.accent || ''), font: c.font != null ? c.font : (d.font || ''), scale: +(c.scale || d.scale || 100), radius: c.radius != null ? +c.radius : +(d.radius != null ? d.radius : 16) }; };
  const cfg = () => draft || saved();
  const getStyle = () => cfg().style;
  const DEF_AC = { A: '#1d4ed8', B: '#4c8dff', C: '#14352a', J: '#a855f7', K: '#702c8c', L: '#702c8c', M: '#702c8c', N: '#702c8c', O: '#74b236' };
  function applyCfg(host) { const c = cfg(); host.style.setProperty('--hm-ac', c.accent || DEF_AC[c.style]); host.style.setProperty('--hm-r', c.radius + 'px'); host.style.fontFamily = c.font ? `"${c.font}",system-ui,sans-serif` : ''; host.style.setProperty('--hm-z', (c.scale / 100).toString()); }
  const rd = () => { try { return JSON.parse(localStorage.getItem(VH()) || '{}') || {}; } catch (e) { return {}; } };
  /* ---- visit tracking (this browser, this user) ---- */
  let lastV = '';
  function track() {
    const v = activeViewId(); document.body.classList.toggle('on-home', v === 'home'); if (!v || v === lastV) return; lastV = v; if (v === 'home') { selPop = -1; render(); try { Q('.content').scrollTop = 0; } catch (e) {} return; }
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
  let selPop = -1;
  const flat = m => m.groups.flatMap((g, gi) => g.items.map(it => ({ it, g, gi })));
  const recent = m => { let r = []; try { r = JSON.parse(localStorage.getItem(LS_BASE + '_hmrec_' + uid()) || '[]') || []; } catch (e) {} const f = flat(m); return r.map(v => f.find(x => x.it.view === v)).filter(Boolean); };
  const topUsed = (m, n) => { const f = flat(m), u = f.filter(x => (m.use[x.it.view] || 0) > 0).sort((a, b) => m.use[b.it.view] - m.use[a.it.view]); if (u.length) return { t: 'Most used (last 7 days)', l: u.slice(0, n) }; return { t: 'Suggested', l: m.groups.map((g, gi) => ({ it: g.items[0], g, gi })).slice(0, n) }; };
  const allList = m => `<div class="hm-all">${flat(m).map(x => link(x.it)).join('')}</div>`;
  const searchBox = ph => `<label class="hm-search"><span>🔍</span><input id="hmQ" placeholder="${ph}" aria-label="Search pages"></label>`;
  const itm = (x, extra) => `<a href="#" class="hm-it" data-go="${esc(x.it.view)}"${extra || ''}><span>${esc(x.it.icon)}</span><span>${esc(x.it.name)}</span></a>`;
  function pop(m) { const g = m.groups[selPop]; if (!g) return ''; return `<div class="hm-pop" data-gx="1"><div class="hm-popbox"><header><b>${esc(g.name)}</b><button type="button" data-gx="1" aria-label="Close">✕</button></header><div class="hm-chips">${g.items.map(link).join('')}</div></div></div>`; }
  const streak = () => { const h = rd(); let n = 0; for (let i = 0; i < 14; i++) { const d = new Date(); d.setDate(d.getDate() - i); const k = day(d); if (Object.keys(h[k] || {}).length) n++; else if (i > 0) break; } return n; };
  const spark = (g, c, w, h) => { const mx = Math.max(1, ...g.per), pts = g.per.map((v, i) => `${(2 + i * (w - 4) / 6).toFixed(1)},${(h - 2 - v / mx * (h - 4)).toFixed(1)}`).join(' '); return `<svg width="${w}" height="${h}" viewBox="0 0 ${w} ${h}" fill="none" role="img" aria-label="Your visits, last 7 days"><polyline points="${pts}" stroke="${c}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" opacity="${g.total ? 1 : .35}"/></svg>`; };
  const kpis = (m, arr) => `<div class="hm-kp hm-hq">${arr.map(k => `<div><small>${esc(k[0])}</small><b>${esc(k[1])}</b></div>`).join('')}</div>`;
  const moreBtn = (g, i, n) => g.items.length > n ? `<button type="button" class="hm-mb" data-gt="${i}">+ ${g.items.length - n} more</button>` : '';
  const dateStr = () => new Date().toLocaleDateString(undefined, { weekday: 'long', day: 'numeric', month: 'long' });
  function viewJ(m) {
    return `<div class="hmJ"><i class="b1"></i><i class="b2"></i><div class="hm-top"><div><div class="hm-eye">Supply Chain Management</div><h1>${hello()}</h1></div>${searchBox('Search any page…')}</div>
      ${kpis(m, [['Pages you can open', m.pages], ['Groups', m.groups.length], ['Your visits today', m.today], ['Most used (7 days)', m.top]])}
      <div class="hm-gl hm-hq">${m.groups.map((g, i) => `<section class="hm-glc"><header><span class="hm-gi" style="background:${col(i)}">${esc(g.items[0].icon || '▦')}</span><div><b>${esc(g.name)}</b><small>${g.items.length} page${g.items.length > 1 ? 's' : ''}</small></div>${spark(g, '#fff', 54, 22)}</header><div class="hm-chips">${g.items.slice(0, 4).map(link).join('')}${moreBtn(g, i, 4)}</div></section>`).join('')}</div>${allList(m)}${pop(m)}</div>`;
  }
  function viewK(m) {
    return `<div class="hmK"><div class="hm-mast"><span>ORBIT · SUPPLY CHAIN</span><span>${esc(dateStr())}</span></div>
      <h1>${hello()}.<br><i>Where to today?</i></h1>${searchBox('Search any page…')}
      <div class="hm-edl hm-hq">${m.groups.map((g, i) => `<div class="hm-edr"><span class="no">${String(i + 1).padStart(2, '0')}</span><div><button type="button" class="nm" data-gt="${i}">${esc(g.name)}</button><div class="pv">${g.items.slice(0, 4).map(it => `<a href="#" data-go="${esc(it.view)}">${esc(it.name)}</a>`).join('<s>·</s>')}${g.items.length > 4 ? `<s>·</s><button type="button" class="mr" data-gt="${i}">+${g.items.length - 4} more</button>` : ''}</div></div></div>`).join('')}</div>${allList(m)}${pop(m)}</div>`;
  }
  function viewL(m) {
    const W = 780, H = 580, cx = W / 2, cy = H / 2, G = m.groups, r1 = G.slice(0, 6), r2 = G.slice(6), pl = (g, i, R, n, k, off) => { const a = (k / n) * Math.PI * 2 - Math.PI / 2 + off, x = cx + R * Math.cos(a) * 1.12, y = cy + R * Math.sin(a) * .98, rad = Math.min(34, 15 + Math.sqrt(g.items.length) * 3.2), nm = g.name.length > 15 ? g.name.slice(0, 14) + '…' : g.name; return `<g class="hm-pl" data-gt="${i}" tabindex="0"><title>${esc(g.name)} — ${esc(g.items.slice(0, 8).map(x => x.name).join(', '))}${g.items.length > 8 ? '…' : ''}</title><circle cx="${x.toFixed(1)}" cy="${y.toFixed(1)}" r="${rad.toFixed(1)}" fill="${col(i)}"/><text x="${x.toFixed(1)}" y="${(y + 4).toFixed(1)}" text-anchor="middle" class="in">${g.items.length}</text><text x="${x.toFixed(1)}" y="${(y + rad + 14).toFixed(1)}" text-anchor="middle" class="lb">${esc(nm)}</text></g>`; };
    return `<div class="hmL"><div class="hm-top"><div><div class="hm-eye">Supply Chain Management</div><h1>${hello()}</h1></div>${searchBox('Search any page…')}</div>
      <div class="hm-hq hm-map"><svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Your groups as planets around ORBIT"><defs><radialGradient id="hmCore"><stop offset="0" stop-color="#9b4fc0"/><stop offset="1" stop-color="#3b1a55"/></radialGradient></defs>
      <ellipse cx="${cx}" cy="${cy}" rx="${(125 * 1.12).toFixed(0)}" ry="${(125 * .98).toFixed(0)}" class="rg"/><ellipse cx="${cx}" cy="${cy}" rx="${(235 * 1.12).toFixed(0)}" ry="${(235 * .98).toFixed(0)}" class="rg"/>
      <circle cx="${cx}" cy="${cy}" r="40" fill="url(#hmCore)" class="core"/><text x="${cx}" y="${cy + 4}" text-anchor="middle" class="cn">ORBIT</text>
      ${r1.map((g, k) => pl(g, k, 125, r1.length, k, .3)).join('')}${r2.map((g, k) => pl(g, k + 6, 235, r2.length, k, 0)).join('')}</svg><p class="hm-hint">Bigger planet = more pages. Click a planet to open its pages.</p></div>${allList(m)}${pop(m)}</div>`;
  }
  function viewM(m) {
    const rc = recent(m), c = rc[0] || topUsed(m, 1).l[0], tot = Math.max(1, m.total), mx = Math.max(1, ...m.groups.map(g => g.total));
    return `<div class="hmM"><div class="hm-top"><div><div class="hm-eye">Supply Chain Management</div><h1>${hello()}</h1></div>${searchBox('Search any page…')}</div>
      <div class="hm-hq hm-m3">${c ? `<a href="#" class="hm-cc" data-go="${esc(c.it.view)}"><small>${rc[0] ? 'Continue where you left off' : 'Start here'}</small><b>${esc(c.it.icon)} ${esc(c.it.name)}</b><span>${esc(c.g.name)} ▸</span></a>` : ''}<div class="hm-sc"><small>Today</small><b>${m.today}</b><span>pages opened</span></div><div class="hm-sc"><small>Active streak</small><b>${streak()} d</b><span>days in a row</span></div></div>
      <div class="hm-sg hm-hq">${m.groups.map((g, i) => `<section class="hm-scd"><header><span class="dot" style="background:${col(i)}">${esc(g.items[0].icon || '▦')}</span><button type="button" data-gt="${i}"><b>${esc(g.name)}</b></button><em>${g.items.length}</em></header><div class="bar"><i style="width:${Math.round(g.total / mx * 100)}%;background:${col(i)}"></i></div><small>${g.total} visit${g.total === 1 ? '' : 's'} this week</small><div class="hm-chips">${g.items.slice(0, 3).map(link).join('')}${moreBtn(g, i, 3)}</div></section>`).join('')}</div>${allList(m)}${pop(m)}</div>`;
  }
  let selN = 0;
  function viewN(m) {
    if (selN >= m.groups.length) selN = 0; const g = m.groups[selN];
    return `<div class="hmN"><div class="hm-nb"><div><div class="hm-eye">Supply Chain Management</div><h1>${hello()}</h1></div>${searchBox('Search any page…')}</div>
      <div class="hm-tabs hm-hq" role="tablist">${m.groups.map((x, i) => `<button type="button" role="tab" data-tn="${i}"${i === selN ? ' class="on" aria-selected="true"' : ''}>${esc(x.name)} <em>${x.items.length}</em></button>`).join('')}</div>
      <div class="hm-pgs hm-hq">${g ? g.items.map(it => `<a href="#" class="hm-pg" data-go="${esc(it.view)}"><span style="background:${col(selN)}">${esc(it.icon || '▦')}</span><b>${esc(it.name)}</b></a>`).join('') : ''}</div>${allList(m)}</div>`;
  }
  function viewO(m) {
    const tm = new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
    return `<div class="hmO"><div class="hm-top"><div><div class="hm-eye">Control tower · Supply Chain Management</div><h1>${hello()}</h1></div>${searchBox('Search any page…')}</div>
      <div class="hm-live hm-hq"><span>● Live</span> · opened ${tm} · your own activity on this browser</div>
      ${kpis(m, [['Pages', m.pages], ['Groups', m.groups.length], ['Visits today', m.today], ['Visits · 7 days', m.total], ['Most used', m.top]])}
      <div class="hm-og hm-hq">${m.groups.map((g, i) => `<button type="button" class="hm-oc" data-gt="${i}" style="--c:${col(i)}"><div class="t"><b>${esc(g.name)}</b><em>${g.items.length}</em></div>${spark(g, col(i), 150, 34)}<small>${g.per[6]} today · ${g.total} this week</small></button>`).join('')}</div>${allList(m)}${pop(m)}</div>`;
  }
  function render() {
    const host = Q('#view-home'); if (!host) return; const st = getStyle(), m = model();
    applyCfg(host); host.innerHTML = '<div class="hm-zoom">' + ({ B: viewB, C: viewC, J: viewJ, K: viewK, L: viewL, M: viewM, N: viewN, O: viewO }[st] || viewA)(m) + (m.total ? '' : '<p class="hm-note">Charts fill in as you open pages — they show your own activity on this browser.</p>') + '</div>';
    host.className = host.className.replace(/\bhm-s[A-O]\b/g, '') + ' hm-s' + st; try { locHomeStrip(host); } catch (e) {} try { window.aiHomeStrip && aiHomeStrip(host); } catch (e) {}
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

#view-home.hm-sJ{--hm-bg:rgba(255,255,255,.1);--hm-c:rgba(255,255,255,.12);--hm-t:#fff;--hm-m:rgba(255,255,255,.72);--hm-l:rgba(255,255,255,.24);background:radial-gradient(circle at 15% 8%,#5b2a86 0,#2b1146 45%,#120a24 100%)}
#view-home.hm-sK{--hm-bg:#faf6ee;--hm-c:#fff;--hm-l:#d9cfbd;--hm-m:#6f6658}body.dark #view-home.hm-sK{--hm-bg:#17140f;--hm-c:#211d16;--hm-l:#3a3427;--hm-m:#b3a98f}
#view-home.hm-sL{--hm-bg:#0e1626;--hm-c:#16223b;--hm-t:#e2e8f0;--hm-m:#94a3b8;--hm-l:#2a3856}
#view-home.hm-sM{--hm-bg:#eef0f6;--hm-l:#e1e5ef}body.dark #view-home.hm-sM{--hm-bg:#0b1220;--hm-l:#243457}
#view-home.hm-sN{--hm-bg:#f4f1f8;--hm-l:#e2dbea}body.dark #view-home.hm-sN{--hm-bg:#0f0b18;--hm-c:#1a1426;--hm-l:#33284a}
#view-home.hm-sO{--hm-bg:#0e1a2b;--hm-c:#16263d;--hm-t:#e2e8f0;--hm-m:#8fa3c0;--hm-l:#22364f}
.hmJ,.hmK,.hmL,.hmM,.hmN,.hmO{color:var(--hm-t);padding:26px 30px 44px;display:flex;flex-direction:column;gap:18px;position:relative}
.hm-all{display:none;flex-wrap:wrap;gap:6px}#view-home.hm-q .hm-all{display:flex}#view-home.hm-q .hm-hq{display:none!important}
.hm-kp{display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:12px}.hm-kp>div{background:var(--hm-c);border:1px solid var(--hm-l);border-radius:var(--hm-r,16px);padding:13px 16px;display:flex;flex-direction:column;gap:3px}.hm-kp small{font-size:12px;color:var(--hm-m);font-weight:600}.hm-kp b{font-size:20px}
.hm-mb{border:1px dashed var(--hm-l)!important;background:transparent!important;color:var(--hm-m)!important;border-radius:999px!important;padding:4px 11px!important;font-size:12px!important;font-weight:700!important;cursor:pointer;height:auto!important;min-height:0!important}
.hm-pop{position:fixed;inset:0;background:rgba(15,23,42,.55);z-index:100000;display:flex;align-items:center;justify-content:center;padding:20px}
.hm-popbox{background:var(--hm-c);color:var(--hm-t);border:1px solid var(--hm-l);border-radius:var(--hm-r,16px);padding:18px;max-width:600px;width:100%;max-height:80vh;overflow:auto;box-shadow:0 24px 70px rgba(0,0,0,.45)}.hm-popbox header{display:flex;justify-content:space-between;align-items:center;margin-bottom:12px}.hm-popbox header b{font-size:18px}.hm-popbox header button{border:0!important;background:var(--hm-bg)!important;color:inherit!important;border-radius:50%!important;width:30px;height:30px;cursor:pointer;padding:0!important}
#view-home.hm-sJ .hm-popbox,#view-home.hm-sL .hm-popbox,#view-home.hm-sO .hm-popbox{background:#1b1230}#view-home.hm-sL .hm-popbox,#view-home.hm-sO .hm-popbox{background:#16223b}
/* J */
.hmJ{overflow:hidden}.hmJ>i{position:absolute;border-radius:50%;filter:blur(60px);pointer-events:none}.hmJ .b1{width:340px;height:340px;right:-80px;top:-90px;background:#74b236;opacity:.28}.hmJ .b2{width:300px;height:300px;left:-70px;bottom:-60px;background:#a855f7;opacity:.3}.hmJ>*:not(i){position:relative}
.hmJ h1,.hmJ .hm-eye{color:#fff}.hmJ .hm-kp>div,.hmJ .hm-glc{background:rgba(255,255,255,.1);border:1px solid rgba(255,255,255,.22);backdrop-filter:blur(14px);-webkit-backdrop-filter:blur(14px)}
.hm-gl{display:grid;grid-template-columns:repeat(auto-fill,minmax(270px,1fr));gap:14px}.hm-glc{border-radius:var(--hm-r,16px);padding:14px;display:flex;flex-direction:column;gap:12px;transition:.15s}.hm-glc:hover{background:rgba(255,255,255,.17)!important;transform:translateY(-2px)}.hm-glc header{display:flex;align-items:center;gap:10px}.hm-glc header>div{flex:1}.hm-glc b{display:block;font-size:15px}.hm-glc small{font-size:12px;opacity:.75}.hm-gi{width:36px;height:36px;border-radius:11px;display:flex;align-items:center;justify-content:center;font-size:17px}
.hmJ .hm-chip{background:rgba(255,255,255,.12);border-color:rgba(255,255,255,.28);color:#fff!important}.hmJ .hm-chip:hover{background:rgba(255,255,255,.24)}.hmJ .hm-search{background:rgba(255,255,255,.14);border-color:rgba(255,255,255,.3);color:#fff}.hmJ .hm-search input::placeholder{color:rgba(255,255,255,.7)}
/* K */
.hmK{max-width:1100px;margin:0 auto;width:100%;box-sizing:border-box}.hm-mast{display:flex;justify-content:space-between;border-bottom:2px solid var(--hm-t);padding-bottom:8px;font-size:11px;letter-spacing:.18em;text-transform:uppercase}.hm-mast span:last-child{opacity:.6;letter-spacing:.04em}
.hmK h1{font-family:Georgia,'Times New Roman',serif;font-weight:400;font-size:42px;line-height:1.1;margin:6px 0}.hmK h1 i{color:var(--hm-ac,#702c8c)}
.hm-edl{display:grid;grid-template-columns:repeat(auto-fit,minmax(340px,1fr));gap:0 44px}.hm-edr{display:flex;gap:16px;border-top:1px solid var(--hm-l);padding:14px 0}.hm-edr .no{font-family:Georgia,serif;font-size:26px;color:var(--hm-ac,#702c8c);min-width:34px}
.hm-edr .nm{border:0!important;background:none!important;padding:0!important;font-size:17px;font-weight:700;color:var(--hm-t)!important;cursor:pointer;text-align:left}.hm-edr .nm:hover{color:var(--hm-ac,#702c8c)!important}.hm-edr .pv{margin-top:4px;font-size:13px;color:var(--hm-m);line-height:1.8}.hm-edr .pv a{color:var(--hm-m)!important;text-decoration:none}.hm-edr .pv a:hover{color:var(--hm-ac,#702c8c)!important;text-decoration:underline}.hm-edr s{text-decoration:none;margin:0 7px;opacity:.5}.hm-edr .mr{border:0!important;background:none!important;color:var(--hm-ac,#702c8c)!important;padding:0!important;font-size:13px;cursor:pointer}
/* L */
.hm-map svg{width:100%;max-width:900px;display:block;margin:0 auto}.hm-map .rg{fill:none;stroke:#2a3856;stroke-dasharray:3 5}.hm-map .cn{fill:#fff;font-size:13px;font-weight:700;letter-spacing:.1em}.hm-map .core{filter:drop-shadow(0 0 14px rgba(155,79,192,.7))}
.hm-pl{cursor:pointer}.hm-pl circle{transition:.15s;stroke:rgba(255,255,255,.35);stroke-width:1.5}.hm-pl:hover circle,.hm-pl:focus circle{stroke:#fff;stroke-width:3;filter:drop-shadow(0 0 10px currentColor)}.hm-pl .in{fill:#fff;font-size:12px;font-weight:800;pointer-events:none}.hm-pl .lb{fill:#cbd5e1;font-size:12px;font-weight:600;pointer-events:none}.hm-hint{text-align:center;color:var(--hm-m);font-size:12px;margin:2px 0 0}
/* M */
.hm-m3{display:grid;grid-template-columns:1.8fr 1fr 1fr;gap:12px}.hm-cc{background:linear-gradient(120deg,var(--hm-ac,#702c8c),color-mix(in srgb,var(--hm-ac,#702c8c) 65%,#fff));color:#fff!important;border-radius:calc(var(--hm-r,16px)*1.2);padding:16px 18px;text-decoration:none;display:flex;flex-direction:column;gap:4px;box-shadow:0 8px 20px rgba(112,44,140,.28)}.hm-cc small,.hm-cc span{opacity:.85}.hm-cc b{font-size:19px}
.hm-sc{background:var(--hm-c);border-radius:calc(var(--hm-r,16px)*1.2);padding:16px 18px;display:flex;flex-direction:column;gap:2px;box-shadow:0 3px 0 var(--hm-l)}.hm-sc small,.hm-sc span{color:var(--hm-m);font-size:12px}.hm-sc b{font-size:28px}
.hm-sg{display:grid;grid-template-columns:repeat(auto-fill,minmax(250px,1fr));gap:12px}.hm-scd{background:var(--hm-c);border-radius:calc(var(--hm-r,16px)*1.2);padding:14px 16px;box-shadow:0 3px 0 var(--hm-l);display:flex;flex-direction:column;gap:8px}.hm-scd header{display:flex;align-items:center;gap:10px}.hm-scd .dot{width:32px;height:32px;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:15px}.hm-scd header button{flex:1;border:0!important;background:none!important;padding:0!important;text-align:left;color:var(--hm-t)!important;cursor:pointer;font-size:15px}.hm-scd header em{font-style:normal;color:var(--hm-m);font-weight:700}.hm-scd .bar{height:6px;border-radius:3px;background:var(--hm-l)}.hm-scd .bar i{display:block;height:100%;border-radius:3px;min-width:3px}.hm-scd>small{color:var(--hm-m);font-size:12px}
/* N */
.hmN{padding:0;gap:0}.hm-nb{background:var(--hm-ac,#702c8c);color:#fff;padding:22px 30px;display:flex;flex-wrap:wrap;gap:16px;align-items:center;justify-content:space-between}.hm-nb h1{color:#fff}
.hm-tabs{display:flex;background:var(--hm-c);border-bottom:1px solid var(--hm-l);padding:0 18px;overflow-x:auto;gap:2px}.hm-tabs button{border:0!important;border-bottom:3px solid transparent!important;background:none!important;color:var(--hm-m)!important;padding:13px 14px!important;font-size:14px;font-weight:600;cursor:pointer;white-space:nowrap;border-radius:0!important}.hm-tabs button em{font-style:normal;font-size:11px;opacity:.7;margin-left:3px}.hm-tabs button.on{color:var(--hm-ac,#702c8c)!important;border-bottom-color:var(--hm-ac,#702c8c)!important}
.hm-pgs{display:grid;grid-template-columns:repeat(auto-fill,minmax(200px,1fr));gap:12px;padding:22px 30px 44px}.hm-pg{background:var(--hm-c);border:1px solid var(--hm-l);border-radius:var(--hm-r,16px);padding:14px;display:flex;flex-direction:column;gap:10px;color:var(--hm-t)!important;text-decoration:none;transition:.15s}.hm-pg:hover{border-color:var(--hm-ac,#702c8c);box-shadow:0 8px 20px rgba(60,20,90,.14);transform:translateY(-2px)}.hm-pg span{width:34px;height:34px;border-radius:10px;display:flex;align-items:center;justify-content:center;font-size:17px;color:#fff}.hm-pg b{font-size:13.5px}
.hmN .hm-all{padding:22px 30px}
/* O */
.hm-live{font-size:12px;color:var(--hm-m)}.hm-live span{color:#74b236;font-weight:700}.hmO .hm-kp>div{border-left:3px solid var(--hm-ac,#74b236)}
.hm-og{display:grid;grid-template-columns:repeat(auto-fill,minmax(230px,1fr));gap:12px}.hm-oc{align-items:stretch!important;justify-content:flex-start!important;background:var(--hm-c)!important;border:1px solid var(--hm-l)!important;border-left:4px solid var(--c)!important;border-radius:calc(var(--hm-r,16px)*.7)!important;padding:12px 14px!important;color:var(--hm-t)!important;text-align:left;cursor:pointer;display:flex;flex-direction:column;gap:6px;font:inherit}.hm-oc:hover{background:color-mix(in srgb,var(--hm-c) 80%,#fff)!important}.hm-oc .t{width:100%;display:flex;justify-content:space-between;font-size:14px}.hm-oc .t em{font-style:normal;color:var(--hm-m)}.hm-oc small{color:var(--hm-m);font-size:12px}
@media(max-width:700px){.hmJ,.hmK,.hmL,.hmM,.hmO{padding:18px 14px}.hm-nb,.hm-pgs{padding-left:14px;padding-right:14px}.hmK h1{font-size:30px}.hm-m3{grid-template-columns:1fr}}
@media(max-width:700px){#view-home{margin:-12px -10px}.hmC,.hmB{padding:18px 14px}}`;
  document.head.appendChild(st); document.body.classList.add('on-home'); lastV = 'home';
  const sb = Q('.sidebar-brand'); if (sb) { sb.title = 'Dashboard — main page'; sb.addEventListener('click', () => { const n = Q('#navHomeHidden'); if (n) n.click(); }); }
  document.addEventListener('click', e => {
    const host = Q('#view-home'); if (!host || !host.contains(e.target)) return;
    const g = e.target.closest('[data-go]'), card = e.target.closest('.hm-card header'), sel = e.target.closest('[data-sel]');
    if (sel) { selB = +sel.dataset.sel; render(); return; }
    const gt = e.target.closest('[data-gt]'); if (gt) { selPop = +gt.dataset.gt; render(); return; }
    const gx = e.target.closest('[data-gx]'); if (gx && (gx.tagName === 'BUTTON' || e.target === gx)) { selPop = -1; render(); return; }
    const tn = e.target.closest('[data-tn]'); if (tn) { selN = +tn.dataset.tn; render(); return; }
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
