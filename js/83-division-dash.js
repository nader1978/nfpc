/* ============================================================
   🏢 DIVISION DASHBOARDS — the dashboard stays fixed in the background, every other tab opens as a pop-up window over it
   Used by: 🏗 Project Progress (prj) · 🛠 Marketing Equipment Workshop (eqw) · 🚚 Fleet (flt) · 🧪 RMPM inventory (rmp) · 👥 Attendance (att)
   Each division dashboard has its own colour theme + banner.
     DSTAGE.stage(body, o)  — for modules that render HTML strings:
        o = { div, tab, dashTab:'dash', dash: () => html, html: () => html, title, onClose: fn, head: html (optional, pop-up header extras) }
     DSTAGE.move(view, o)    — for modules with fixed panes (attendance): moves the tab's DOM nodes into the pop-up and back
        o = { div, dashEl, nodes: [el…], title, open: bool, onClose: fn }
   ============================================================ */
(function () {
  'use strict';
  const DIV = {
    prj: { n: 'Projects Division', ic: '🏗', s: 'Projects · phases · schedule · cost · manpower', c1: '#312e81', c2: '#7c3aed', t: '124,58,237' },
    eqw: { n: 'Marketing Equipment Workshop', ic: '🛠', s: 'Assets · repairs · estimates · technicians · spare parts', c1: '#134e4a', c2: '#14b8a6', t: '20,184,166' },
    flt: { n: 'Fleet & Transport Division', ic: '🚚', s: 'Vehicles · drivers · fuel · maintenance · documents', c1: '#7c2d12', c2: '#f59e0b', t: '245,158,11' },
    rmp: { n: 'RMPM Stores Division', ic: '🧪', s: 'Raw & packing materials · lots · QC · FEFO', c1: '#881337', c2: '#f43f5e', t: '244,63,94' },
    att: { n: 'People & Attendance', ic: '👥', s: 'Attendance · overtime · staff hours · KPIs', c1: '#0c4a6e', c2: '#0ea5e9', t: '14,165,233' }
  };
  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const css = document.createElement('style'); css.id = 'dstCss';
  css.textContent = Object.entries(DIV).map(([k, d]) => `[data-dv="${k}"]{--dv1:${d.c1};--dv2:${d.c2};--dvt:${d.t}}`).join('') + `
.dst-bg{--brand:var(--dv1);--brand-light:rgba(var(--dvt),.10);background:linear-gradient(180deg,rgba(var(--dvt),.09),rgba(var(--dvt),.015) 320px);border:1px solid rgba(var(--dvt),.22);border-radius:20px;padding:14px;margin-top:6px}
.dst-bg h4,.dst-bg h3{color:var(--dv1)}body.dark .dst-bg h4,body.dark .dst-bg h3,[data-theme="dark"] .dst-bg h4{color:var(--dv2)}
.dst-hero{position:relative;overflow:hidden;border-radius:16px;padding:16px 20px;margin-bottom:14px;color:#fff;background:radial-gradient(circle at 92% -30%,rgba(255,255,255,.28) 0 120px,transparent 121px),radial-gradient(circle at 78% 140%,rgba(255,255,255,.14) 0 90px,transparent 91px),linear-gradient(120deg,var(--dv1),var(--dv2));box-shadow:0 14px 30px -16px rgba(var(--dvt),.9);display:flex;align-items:center;gap:16px;flex-wrap:wrap}
.dst-hero .ic{font-size:30px;width:54px;height:54px;border-radius:14px;background:rgba(255,255,255,.18);display:flex;align-items:center;justify-content:center;flex:none}
.dst-hero b{font-size:19px;letter-spacing:.2px;display:block}.dst-hero small{opacity:.88;font-size:12.5px}.dst-hero .tm{margin-left:auto;text-align:right;font-size:12px;opacity:.92}.dst-hero .tm b{font-size:15px}
.dst-hero .hint{font-size:11.5px;background:rgba(255,255,255,.16);border-radius:999px;padding:3px 10px;display:inline-block;margin-top:5px}
.dst-ov{position:fixed;z-index:950;background:rgba(15,23,42,.42);backdrop-filter:blur(2.5px);-webkit-backdrop-filter:blur(2.5px);display:flex;align-items:flex-start;justify-content:center;padding:18px 18px 14px;box-sizing:border-box;animation:dstIn .16s ease-out}
@keyframes dstIn{from{opacity:0}to{opacity:1}}@keyframes dstUp{from{transform:translateY(14px);opacity:.4}to{transform:none;opacity:1}}
.dst-win{position:relative;background:var(--bg,#f8fafc);color:var(--text,#0f172a);width:min(1500px,100%);height:100%;border-radius:18px;display:flex;flex-direction:column;overflow:hidden;box-shadow:0 34px 80px -24px rgba(15,23,42,.65),0 0 0 1px rgba(var(--dvt),.35);animation:dstUp .18s ease-out}
body.dark .dst-win{background:var(--card,#0f172a)}
.dst-wh{display:flex;align-items:center;gap:12px;padding:10px 14px 10px 18px;color:#fff;background:linear-gradient(120deg,var(--dv1),var(--dv2));flex:none}
.dst-wh .t{font-weight:800;font-size:17px;text-shadow:0 1px 2px rgba(0,0,0,.35)}.dst-wh .d{font-size:12px;opacity:.92;text-shadow:0 1px 2px rgba(0,0,0,.3)}.dst-wh .t,.dst-wh .d,.dst-wh .t *,.dst-wh .d *,.dst-wh a,.dst-wh a:hover,.dst-wh a:visited{color:#fff!important;text-decoration:none!important;cursor:inherit}.dst-wh select{max-width:340px;border-radius:9px;border:0;padding:5px 8px;color:#0f172a}
.dst-x{background:#dc2626!important;color:#fff!important;border:0!important;border-radius:8px!important;width:34px;height:34px;min-width:34px;padding:0!important;cursor:pointer;font-weight:800;font-size:15px;line-height:1;display:inline-flex;align-items:center;justify-content:center;box-shadow:0 2px 8px rgba(0,0,0,.25)}.dst-x:hover{background:#b91c1c!important}
.dst-wc{display:inline-flex;gap:4px;flex:none}.dst-wc button:not(.dst-x){width:34px;height:34px;min-width:34px;padding:0;display:inline-flex;align-items:center;justify-content:center;background:rgba(255,255,255,.16);color:inherit;border:1px solid rgba(255,255,255,.4);border-radius:8px;cursor:pointer;line-height:1;font-size:15px}.dst-wc button:not(.dst-x):hover{background:rgba(255,255,255,.32)}body.ds-soft .dst-wc button:not(.dst-x){background:#fff;border-color:rgba(var(--dvt),.35)}.dst-ov.dst-mini{background:transparent!important;backdrop-filter:none!important;-webkit-backdrop-filter:none!important;pointer-events:none}.dst-ov.dst-mini .dst-win{pointer-events:auto;height:auto!important;max-height:none}.dst-ov.dst-mini .dst-b,.dst-ov.dst-mini .tt-rz{display:none}
.dst-back.dst-home{width:46px;height:44px;padding:0!important;display:inline-flex;align-items:center;justify-content:center;background:transparent!important;border:0!important;box-shadow:none!important;border-radius:8px!important}.dst-back.dst-home:hover{background:rgba(255,255,255,.14)!important}.dst-home svg{width:100%;height:100%;stroke-width:1.9}.dst-sub{display:flex;gap:8px;align-items:center;flex-wrap:wrap;padding:8px 18px;background:var(--card,#fff);border-bottom:1px solid var(--border,#e5e7eb);flex:none}.dst-sub:empty{display:none}.dst-sub select{max-width:460px;min-width:260px;border-radius:9px;border:1px solid var(--border,#cbd5e1);padding:6px 10px;color:var(--gray-800,#0f172a)}body.dark .dst-sub select{color:var(--gray-800,#e2e8f0)}
.dst-back{background:rgba(255,255,255,.18)!important;color:#fff!important;border:1px solid rgba(255,255,255,.35)!important;border-radius:9px!important;padding:5px 12px!important;cursor:pointer;font-weight:700;font-size:12.5px}
html body:not(.dark) .dst-ov .dst-win,html body:not(.dark) .dst-ov .dst-b{background:#fff !important}html body:not(.dark) .dst-ov .dst-b .ew-sec,html body:not(.dark) .dst-ov .dst-b .ew-wrap{background:#fff}
.dst-b{flex:1;overflow:auto;padding:16px 18px;--brand:var(--dv1);--brand-light:rgba(var(--dvt),.10)}
.dst-b > .card,.dst-b > .at-pane.card{box-shadow:none}
.dst-tabs-pop button[data-t]:not(.on){position:relative}
.pl-tabs button:hover:not(.on):not(:disabled){background:rgba(var(--dvt,0,120,212),.12)!important;color:var(--dv1,var(--brand,#0078d4))!important;border-color:rgba(var(--dvt,0,120,212),.45)!important}
body.dark .pl-tabs button:hover:not(.on):not(:disabled){color:#fff!important;background:rgba(255,255,255,.12)!important}
@media (max-width:760px){.dst-ov{padding:6px}.dst-win{border-radius:12px}.dst-hero .tm{margin-left:0;text-align:left}}`;
  document.head.appendChild(css);

  const now = () => new Date().toLocaleString([], { weekday: 'short', day: '2-digit', month: 'short', hour: '2-digit', minute: '2-digit' });
  function hero(div, extra) { const d = DIV[div] || DIV.prj; return `<div class="dst-hero"><span class="ic">${d.ic}</span><div><b>${esc(d.n)} — Dashboard</b><small>${esc(d.s)}</small><div class="hint">Open any tab above — it pops up over this dashboard · close it (✕) to come back here</div></div><div class="tm">Updated<br><b>${esc(now())}</b>${extra ? '<br>' + extra : ''}</div></div>`; }

  /* the pop-up covers the content area only — the side panel and the top bar stay visible */
  function place(ov) { if (!ov || !ov.isConnected) return; const mn = document.querySelector('.main'), r = mn ? mn.getBoundingClientRect() : { left: 0 }; let top = 0;
    const tb = mn && [...mn.children].find(c => !c.classList.contains('content') && c.offsetHeight > 20 && /fixed|sticky/.test(getComputedStyle(c).position)); if (tb) top = Math.max(0, tb.getBoundingClientRect().bottom);
    else { const ct = document.querySelector('.content'); if (ct) top = Math.max(0, ct.getBoundingClientRect().top); }
    const narrow = window.innerWidth < 820; ov.style.left = (narrow ? 0 : Math.max(0, r.left)) + 'px'; ov.style.top = top + 'px'; ov.style.right = '0'; ov.style.bottom = '0'; }
  const live = new Set(); const rePlace = () => live.forEach(o => o.isConnected ? place(o) : live.delete(o));
  window.addEventListener('resize', rePlace); window.addEventListener('scroll', rePlace, true);
  new MutationObserver(rePlace).observe(document.body, { attributes: true, attributeFilter: ['class'] });

  function makeOv(div, title, onClose, head) { const ov = document.createElement('div'); ov.className = 'dst-ov'; ov.dataset.dv = div; ov.dataset.nohc = '1';
    ov.innerHTML = `<div class="dst-win" data-nohc="1"><div class="dst-wh"><button type="button" class="dst-back dst-home" data-dstx="1" title="Home — back to the dashboard" aria-label="Home — back to the dashboard"><svg width="40" height="40" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3 11.5 12 4l9 7.5"/><path d="M5 10v10h5v-6h4v6h5V10"/></svg></button><div style="min-width:0"><div class="t" data-dstt></div><div class="d">${esc((DIV[div] || {}).n || '')}</div></div><span style="flex:1"></span><button type="button" class="dst-back ag-btn" data-acm="1" title="Excel · E-mail · Print · Print setup">☰ Actions ▾</button><div class="tm-hid" style="display:none"><button type="button" class="dst-back" data-dstpg="xl" title="Export the tables of this page to Excel">📊 Excel</button><button type="button" class="dst-back" data-dstpg="ml" title="E-mail the table of this page">✉ Email</button><button type="button" class="dst-back" data-dstpg="pr" title="Print this page">🖨 Print</button></div><span class="dst-wc"><button type="button" data-dstdup="1" title="Open this page again in a new window">⧉</button><button type="button" data-dstmn="1" title="Minimise / restore">—</button><button type="button" data-dstmx="1" title="Maximise / restore (or double-click the title bar) · drag the edges to resize">▢</button><button type="button" class="dst-x" data-dstx="1" title="Close this window">✕</button></span></div><div class="dst-sub" data-dsth></div><div class="dst-b"></div></div>`;
    ov.querySelector('[data-dstt]').textContent = title || ''; if (head) ov.querySelector('[data-dsth]').innerHTML = head;
    ov.addEventListener('click', e => { const pg = e.target.closest('[data-dstpg]'); if (pg) { e.preventDefault(); e.stopPropagation(); if (window.SDBPAGE) SDBPAGE[pg.dataset.dstpg](ov.querySelector('.dst-b'), (ov.querySelector('[data-dstt]') || {}).textContent || 'ORBIT page', (DIV[div] || {}).n || ''); return; } const mn = e.target.closest('[data-dstmn]'); if (mn) { ov.classList.toggle('dst-mini'); return; } const mx = e.target.closest('[data-dstmx]'); if (mx) { const w = ov.querySelector('.dst-win'); if (w && w._max) w._max(); return; } if (e.target.closest('[data-dstx]')) { e.preventDefault(); e.stopPropagation(); onClose && onClose(e.target.closest('.dst-home') ? 'all' : 'one'); } });
    live.add(ov); requestAnimationFrame(() => { place(ov); try { if (window.SDBWIN) SDBWIN(ov.querySelector('.dst-win'), ov.querySelector('.dst-wh'), 'page-' + div); } catch (e) {} }); return ov; }

  /* ---- HTML-string modules ---- */
  /* ORBIT 786 — every tab opens in its OWN window; windows stay open side by side; the same tab can be opened again (⧉ on the window, or Ctrl / Shift + click on the tab).
     A module takes part by passing swap(tab, fn) and setTab(tab) to stage(); without them the old single window is used. */
  const ovsOf = body => [...body.querySelectorAll(':scope > .dst-ov')].filter(x => !x.dataset.mv);
  const zOf = e => parseInt(getComputedStyle(e).zIndex) || 0;
  function syncTabs(body, t) { const v = body.closest('.view') || body.parentElement; if (!v) return; v.querySelectorAll('[id$="Tabs"] button,.wd-tabs button,.pl-tabs button').forEach(b => { let k = b.dataset.t; if (k == null) { const a = [...b.attributes].find(x => /^data-.*-?tab$/.test(x.name)); k = a ? a.value : null; } if (k != null) b.classList.toggle('on', k === t); }); }
  function fill(body, o, ov, cache) { const t = ov.dataset.tab, b = ov.querySelector('.dst-b'); let h = null; try { if (t === o.tab) h = cache.cur != null ? cache.cur : (cache.cur = o.html()); else if (o.swap) h = cache[t] != null ? cache[t] : (cache[t] = o.swap(t, o.html)); } catch (e) { h = null; } if (h == null) return; const st = b.scrollTop; b.innerHTML = h; b.scrollTop = st; }
  function closeWin(body, ov, mode) { const o = body._dstO; if (mode === 'all') { ovsOf(body).forEach(x => { x.remove(); live.delete(x); }); o && o.onClose && o.onClose(); return; }
    ov.remove(); live.delete(ov); const rest = ovsOf(body); if (!rest.length) { o && o.onClose && o.onClose(); return; }
    const top = rest.sort((a, b) => zOf(b) - zOf(a))[0], t = top.dataset.tab; if (o) { o.tab = t; o.setTab && o.setTab(t); } syncTabs(body, t); }
  function mkWin(body, o, tab, title) { let ov = null; ov = makeOv(o.div, title, mode => closeWin(body, ov, mode), o.head); ov.dataset.tab = tab; body.appendChild(ov); return ov; }
  document.addEventListener('pointerdown', e => { const ov = e.target.closest && e.target.closest('.dst-ov'); if (!ov || !ov.dataset.tab) return; const body = ov.parentElement, o = body && body._dstO; if (!o || !o.setTab || o.tab === ov.dataset.tab) return; o.tab = ov.dataset.tab; o.setTab(o.tab); syncTabs(body, o.tab); }, true);
  document.addEventListener('click', e => { const b = e.target.closest && e.target.closest('[data-dstdup]'); if (!b) return; e.preventDefault(); e.stopPropagation(); const ov = b.closest('.dst-ov'), body = ov && ov.parentElement, o = body && body._dstO; if (!o || !ov.dataset.tab) return;
    const n = mkWin(body, o, ov.dataset.tab, (ov.querySelector('[data-dstt]') || {}).textContent || o.title); fill(body, o, n, {}); place(n); }, true);
  document.addEventListener('click', e => { if (!(e.ctrlKey || e.shiftKey || e.metaKey)) return; const b = e.target.closest && e.target.closest('button'); if (!b || b.closest('.dst-ov')) return; const isTab = (b.parentElement && /Tabs?$/.test(b.parentElement.id || '')) || b.closest('.wd-tabs,.pl-tabs') || b.dataset.t != null; if (!isTab) return;
    const v = b.closest('.view'); if (v) v.querySelectorAll('[id$="Body"],.wd-body').forEach(x => { x._dstNew = Date.now(); }); }, true);
  function stage(body, o) { if (!body) return; const dashTab = o.dashTab || 'dash'; const vw = body.closest('.view'); if (vw) vw.dataset.dv = o.div; body._dstO = o;
    const multi = !!(o.swap && o.setTab);
    let bg = body.querySelector(':scope > .dst-bg');
    if (!bg) { if (!body.querySelector(':scope > .dst-ov')) body.innerHTML = ''; else [...body.childNodes].forEach(n => { if (!(n.classList && n.classList.contains('dst-ov'))) n.remove(); }); bg = document.createElement('div'); bg.className = 'dst-bg'; bg.dataset.dv = o.div; body.insertBefore(bg, body.firstChild); body._dstT = 0; }
    if (o.tab === dashTab) { bg.innerHTML = hero(o.div, o.heroExtra) + o.dash(); body._dstT = Date.now(); if (!multi) { [...body.querySelectorAll(':scope > .dst-ov')].forEach(x => { x.remove(); live.delete(x); }); } else { const c = {}; ovsOf(body).forEach(ov => { fill(body, o, ov, c); place(ov); }); } body._dstLast = o.tab; return; }
    if (!body._dstT || Date.now() - body._dstT > 5000) { try { bg.innerHTML = hero(o.div, o.heroExtra) + o.dash(); } catch (e) { bg.innerHTML = hero(o.div); } body._dstT = Date.now(); }
    if (!multi) { let ov = body.querySelector(':scope > .dst-ov');
      if (!ov) { ov = makeOv(o.div, o.title, o.onClose, o.head); body.appendChild(ov); }
      else { ov.querySelector('[data-dstt]').textContent = o.title || ''; const h = ov.querySelector('[data-dsth]'); if (o.head != null && h.dataset.v !== o.head) { h.innerHTML = o.head; h.dataset.v = o.head; } }
      const b = ov.querySelector('.dst-b'), same = ov.dataset.tab === o.tab, st = same ? b.scrollTop : 0; ov.dataset.tab = o.tab; b.innerHTML = o.html(); b.scrollTop = st; place(ov); return; }
    let mine = ovsOf(body).filter(x => x.dataset.tab === o.tab); const wantNew = body._dstNew && Date.now() - body._dstNew < 900; body._dstNew = 0; const created = !mine.length || wantNew;
    if (created) { const ov = mkWin(body, o, o.tab, o.title); if (o.head != null) { const h = ov.querySelector('[data-dsth]'); h.innerHTML = o.head; h.dataset.v = o.head; } mine.push(ov); }
    else if (body._dstLast !== o.tab && window.ORBNM) { try { ORBNM.front(mine[mine.length - 1]); } catch (e) {} }
    body._dstLast = o.tab; const cache = {};
    ovsOf(body).forEach(ov => { if (ov.dataset.tab === o.tab) { const tt = ov.querySelector('[data-dstt]'); if (tt && tt.textContent !== (o.title || '')) tt.textContent = o.title || ''; const h = ov.querySelector('[data-dsth]'); if (o.head != null && h && h.dataset.v !== o.head) { h.innerHTML = o.head; h.dataset.v = o.head; } } fill(body, o, ov, cache); place(ov); }); }

  /* ---- fixed-pane modules ---- */
  function move(view, o) { if (!view) return; view.dataset.dv = o.div; let ov = view.querySelector(':scope .dst-ov[data-mv]');
    const back = () => { if (!ov) return; [...ov.querySelectorAll('.dst-b > *')].forEach(n => { if (n._dstPh && n._dstPh.parentNode) { n._dstPh.parentNode.insertBefore(n, n._dstPh); n._dstPh.remove(); n._dstPh = null; } }); ov.remove(); live.delete(ov); ov = null; };
    if (o.dashEl) { o.dashEl.classList.add('dst-bg'); o.dashEl.dataset.dv = o.div; let h = o.dashEl.querySelector(':scope > .dst-hero'); const hh = hero(o.div, o.heroExtra); if (!h) o.dashEl.insertAdjacentHTML('afterbegin', hh); else h.outerHTML = hh; }
    if (!o.open) return back();
    if (!ov) { ov = makeOv(o.div, o.title, o.onClose, o.head); ov.dataset.mv = '1'; view.appendChild(ov); }
    ov.querySelector('[data-dstt]').textContent = o.title || '';
    const b = ov.querySelector('.dst-b'), want = o.nodes.filter(Boolean);
    [...b.children].forEach(n => { if (!want.includes(n) && n._dstPh) { n._dstPh.parentNode.insertBefore(n, n._dstPh); n._dstPh.remove(); n._dstPh = null; } });
    want.forEach(n => { if (n.parentNode !== b) { const ph = document.createComment('dst'); n.parentNode.insertBefore(ph, n); n._dstPh = ph; } b.appendChild(n); });
    place(ov); }

  const dupCss = document.createElement('style'); dupCss.textContent = '.dst-ov[data-mv] [data-dstdup]{display:none!important}'; document.head.appendChild(dupCss);
  window.DSTAGE = { DIV, stage, move, hero, place };
})();
/* ---- 🎨 "Soft" dashboard style: the division banner, pop-up header and main buttons turn pastel too ---- */
(function () { const s = document.createElement('style'); s.id = 'dstSoftCss';
  s.textContent = `
body.ds-soft .dst-hero{color:var(--dv1);background:radial-gradient(circle at 92% -30%,rgba(var(--dvt),.10) 0 120px,transparent 121px),radial-gradient(circle at 78% 140%,rgba(var(--dvt),.07) 0 90px,transparent 91px),linear-gradient(120deg,rgba(var(--dvt),.16),rgba(var(--dvt),.05));border:1px solid rgba(var(--dvt),.28);box-shadow:0 10px 24px -18px rgba(var(--dvt),.9)}
body.ds-soft .dst-hero .ic{background:#fff;box-shadow:0 4px 12px -6px rgba(var(--dvt),.8)}body.ds-soft .dst-hero small{opacity:1;color:var(--gray-600,#64748b)}
body.ds-soft .dst-hero .hint{background:rgba(var(--dvt),.12);color:var(--dv1)}body.ds-soft .dst-hero .tm{opacity:1;color:var(--gray-600,#64748b)}body.ds-soft .dst-hero .tm b{color:var(--dv1)}
body.ds-soft .dst-wh{color:var(--dv1);background:linear-gradient(120deg,rgba(var(--dvt),.18),rgba(var(--dvt),.07)),var(--card,#fff);border-bottom:1px solid rgba(var(--dvt),.25)}
body.ds-soft .dst-wh .d{color:var(--gray-600,#64748b);opacity:1}body.ds-soft .dst-back{background:#fff!important;color:var(--dv1)!important;border:1px solid rgba(var(--dvt),.35)!important}
body.ds-soft .dst-wh select{border:1px solid rgba(var(--dvt),.3)}
body.ds-soft .sdb-go button.main{background:rgba(var(--dvt),.14)!important;color:var(--dv1)!important;border:1px solid rgba(var(--dvt),.4)!important}body.ds-soft .sdb-go button:hover{background:rgba(var(--dvt),.22)!important;color:var(--dv1)!important}
body.ds-soft.dark .dst-hero,body.ds-soft.dark .dst-wh{color:#e2e8f0;background:linear-gradient(120deg,rgba(var(--dvt),.30),rgba(var(--dvt),.10)),var(--card,#1e293b)}
body.ds-soft.dark .dst-hero .tm b,body.ds-soft.dark .dst-hero .hint,body.ds-soft.dark .sdb-go button.main,body.ds-soft.dark .dst-back{color:#fff!important}body.ds-soft.dark .dst-hero .ic,body.ds-soft.dark .dst-back{background:rgba(255,255,255,.1)!important}`;
  (document.head || document.documentElement).appendChild(s); })();

/* build 965 — dashboards, pages and pop-up windows with a plain white background in light mode */
(function () { if (document.querySelector('#whiteBgCss')) return; const s = document.createElement('style'); s.id = 'whiteBgCss';
  s.textContent = `html body:not(.dark):not(.ds-ai) .view:has(.dst-bg),html body:not(.dark):not(.ds-ai) .view:has(.sdb-host),html body:not(.dark):not(.ds-ai) .view:has(.ew-wrap){background:#fff!important;--bg:#fff;--card:#fff;--gray-50:#f8fafc;--gray-100:#f1f5f9}
html body:not(.dark):not(.ds-ai) .dst-bg,html body:not(.dark):not(.ds-ai) .sdb-host .dst-bg{background:#fff!important;--card:#fff;--gray-50:#f8fafc;--gray-100:#f1f5f9}
html body:not(.dark):not(.ds-ai) .dst-ov .dst-win,html body:not(.dark):not(.ds-ai) .dst-ov .dst-b,html body:not(.dark):not(.ds-ai) .dst-ov .dst-bg,html body:not(.dark):not(.ds-ai) .modal-content,html body:not(.dark):not(.ds-ai) [role=dialog],html body:not(.dark):not(.ds-ai) #jdD>div,html body:not(.dark):not(.ds-ai) #wpDD>div{background:#fff!important;--card:#fff;--gray-50:#f8fafc;--gray-100:#f1f5f9}
html body:not(.dark):not(.ds-ai) .sdb-k,html body:not(.dark):not(.ds-ai) .sdb-p,html body:not(.dark):not(.ds-ai) .ew-sec{background:#fff}`;
  (document.head || document.documentElement).appendChild(s); })();
