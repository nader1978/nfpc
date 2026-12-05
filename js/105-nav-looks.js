/* ORBIT side-panel looks & layouts (build 629).
   0 = current panel · 1-6 = colour/style designs · 7-12 = different layouts.
   The administrator chooses the default for everyone (kept in SharePoint, item "SidePanelLook") or for his own view only. */
(function () {
  'use strict';
  var LB = (typeof LS_BASE !== 'undefined' ? LS_BASE : 'sp_dashboard_secure_v12'), KC = LB + '_navlook_all', KM = LB + '_navlook_me', KP = LB + '_navpins', KR = LB + '_navrecent', ITEM = 'SidePanelLook';
  var LOOKS = [
    { id: '0', n: 'Current panel', d: 'The side panel as it is today.', g: 'Current' },
    { id: '1', n: '1 · Clean light', d: 'White panel, dark text, purple selected page.', g: 'Design' },
    { id: '2', n: '2 · Deep purple', d: 'Dark purple panel, rounded selected page.', g: 'Design' },
    { id: '3', n: '3 · Soft glass', d: 'Translucent frosted panel with thin borders.', g: 'Design' },
    { id: '4', n: '4 · Midnight gradient', d: 'Navy to indigo gradient, green marker on the selected page.', g: 'Design' },
    { id: '5', n: '5 · Pills & cards', d: 'Light panel, every group is a white rounded card.', g: 'Design' },
    { id: '6', n: '6 · High contrast', d: 'Black panel, white selected page, capital group names.', g: 'Design' },
    { id: '7', n: '7 · Top bar + drop-down', d: 'Groups across the top, pages in a drop-down menu. Full width for the page.', g: 'Layout' },
    { id: '8', n: '8 · Two-level panel', d: 'Groups in a narrow column, the pages of the open group in a second column.', g: 'Layout' },
    { id: '9', n: '9 · Bottom dock', d: 'A floating dock of groups at the bottom; pages open above it. Good on tablets.', g: 'Layout' },
    { id: '10', n: '10 · Search, pinned & recent', d: 'Search box, your pinned pages and recently used pages. All pages one click away.', g: 'Layout' },
    { id: '11', n: '11 · Tile menu drawer', d: 'A ☰ button opens a drawer of coloured group tiles.', g: 'Layout' },
    { id: '12', n: '12 · Accordion + page outline', d: 'One group open at a time, and a right-hand outline to jump inside the page.', g: 'Layout' }
  ];
  var esc = function (s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); };
  var rd = function (k) { try { return localStorage.getItem(k); } catch (e) { return null; } }, wr = function (k, v) { try { if (v == null) localStorage.removeItem(k); else localStorage.setItem(k, v); } catch (e) {} };
  var jr = function (k, d) { try { return JSON.parse(rd(k)) || d; } catch (e) { return d; } };
  var ok = function (id) { return LOOKS.some(function (l) { return l.id === id; }); };
  var cur = '0', prevActive = '';
  var $ = function (s, r) { return (r || document).querySelector(s); }, $$ = function (s, r) { return Array.prototype.slice.call((r || document).querySelectorAll(s)); };
  function effective() { var m = rd(KM), c = rd(KC); return ok(m) ? m : ok(c) ? c : '0'; }

  /* ---------------- CSS ---------------- */
  var css = '';
  function D(n, rules) { css += rules.replace(/@/g, 'html body[data-nl="' + n + '"] '); }
  /* designs 1-6 (colours only; they work on phones too) */
  D(1, '@.sidebar{background:#fff!important;color:#2a2233;border-right:1px solid #e5def0;--sidebar-hover:#f3ecf7}@.sidebar-header{background:#702c8c!important}@.sidebar-header .sidebar-brand,@.sidebar-header .sidebar-tagline{color:#fff!important}@.user-name{color:#2a2233!important}@.sidebar-footer,@.user-role{color:#7a6d8a!important}@.user-card,@.sidebar-footer{border-color:#eee6f5!important}@.nav-item{color:#3a3045!important}@.nav-item:hover{background:#f3ecf7!important;color:#702c8c!important}@.nav-item.active{background:#f0e1f8!important;color:#702c8c!important;box-shadow:inset 3px 0 0 #702c8c!important;font-weight:600}@.nav-section-label,@.nav-group-head,@.nav-group-head .gname{color:#702c8c!important}@.nav-group-head .gcount{background:#f0e1f8!important;color:#702c8c!important}@.nav-item .badge{background:#74b236!important;color:#fff!important}@.logout-btn{color:#702c8c!important}');
  D(2, '@.sidebar{background:#2b1440!important;color:#f3e9fa}@.nav-item{color:#e7d9f1!important;border-radius:0 20px 20px 0!important;margin-right:10px}@.nav-item:hover{background:rgba(255,255,255,.1)!important}@.nav-item.active{background:#702c8c!important;color:#fff!important;box-shadow:none!important}@.nav-section-label,@.nav-group-head{color:#c9a8dc!important;font-size:13px!important}@.sidebar-header,@.user-card,@.sidebar-footer{border-color:rgba(255,255,255,.1)!important}');
  D(3, '@.sidebar{background:rgba(32,20,54,.72)!important;backdrop-filter:blur(14px) saturate(1.2);-webkit-backdrop-filter:blur(14px) saturate(1.2);border-right:1px solid rgba(255,255,255,.18)}@.nav-item{border:1px solid transparent;border-radius:10px!important;color:#efe6f7!important}@.nav-item:hover{background:rgba(255,255,255,.12)!important;border-color:rgba(255,255,255,.18)}@.nav-item.active{background:rgba(255,255,255,.2)!important;border-color:rgba(255,255,255,.35)!important;color:#fff!important;box-shadow:0 4px 14px rgba(0,0,0,.25)!important}@.nav-group-head{border-bottom:1px solid rgba(255,255,255,.12);border-radius:0!important}');
  D(4, '@.sidebar{background:linear-gradient(190deg,#0f172a 0%,#1e1b4b 100%)!important}@.nav-item{border-radius:8px!important}@.nav-item.active{background:rgba(255,255,255,.08)!important;box-shadow:inset 4px 0 0 #74b236!important;color:#fff!important}@.nav-group-head{color:#a5b4fc!important}@.nav-group-head .gcount{background:rgba(165,180,252,.2)!important}@.nav-item .badge{background:#74b236!important;color:#10230a!important}');
  D(5, '@.sidebar{background:#f4eff8!important;color:#2a2233;--sidebar-hover:#ebe1f3}@.sidebar-header{background:#702c8c!important}@.sidebar-header .sidebar-brand,@.sidebar-header .sidebar-tagline{color:#fff!important}@.user-name{color:#2a2233!important}@.sidebar-footer,@.user-role{color:#7a6d8a!important}@.user-card,@.sidebar-footer{border-color:#e4d9ee!important}@.nav-group{background:#fff;border-radius:14px;margin:0 0 10px;padding:4px 4px 6px;box-shadow:0 1px 3px rgba(60,20,90,.08)}@.nav-item{color:#3a3045!important;border-radius:999px!important}@.nav-item:hover{background:#f3ecf7!important}@.nav-item.active{background:#702c8c!important;color:#fff!important}@.nav-section-label,@.nav-group-head,@.nav-group-head .gname{color:#702c8c!important}@.nav-group-head .gcount{background:#f0e1f8!important;color:#702c8c!important}@.logout-btn{color:#702c8c!important}@.nav-tools button{color:#7a6d8a!important;border-color:#dccfe9!important}');
  D(6, '@.sidebar{background:#000!important;color:#fff;border-right:2px solid #fff}@.nav-item{color:#fff!important;border-radius:0!important;border-left:3px solid transparent}@.nav-item:hover{background:#222!important}@.nav-item.active{background:#fff!important;color:#000!important;font-weight:700;box-shadow:none!important}@.nav-section-label,@.nav-group-head{color:#fff!important;text-transform:uppercase;letter-spacing:1.5px;border-bottom:1px solid #fff;border-radius:0!important;font-size:12px!important}@.nav-group-head .gcount{background:#fff!important;color:#000!important}@.nav-item .badge{background:#fff!important;color:#000!important}@.sidebar-header,@.user-card,@.sidebar-footer{border-color:#444!important}');
  /* layouts 7-12 (desktop only) */
  var M = '@media (min-width:821px){';
  function L(n, rules) { M += rules.replace(/@/g, 'html body[data-nl="' + n + '"] '); }
  L(7, '@.app-shell.visible{flex-direction:column}@.sidebar{width:100%!important;height:auto!important;flex-direction:row;align-items:center;gap:6px;padding:0 12px;position:relative;z-index:60}@.sidebar-header{border:0;padding:6px 8px;flex:none}@.sidebar-tagline,@.sb-toggle,@.nav-tools,@.sidebar-footer,@.user-info,@#myEmailBtn{display:none!important}@.sidebar-brand{margin:0;padding-right:0!important}@.sidebar-brand .logo{height:38px!important;max-width:120px!important}@.user-card{order:3;border:0;padding:4px 0;margin-left:auto;flex:none}@.sidebar-nav{order:2;display:flex;flex-direction:row;gap:2px;padding:0;overflow-x:auto;flex:1;min-width:0;align-items:center}@.nav-group{flex:none}@.nav-group-head{padding:9px 12px;margin:0;white-space:nowrap;font-size:13px!important;text-transform:none;letter-spacing:0}@.nav-group-head .caret,@.nav-group-head .gcount{display:none}@.nav-group.nl-act>.nav-group-head{background:rgba(255,255,255,.2)}@.nav-group-body{display:none!important}@.nav-group.nl-act>.nav-group-body{display:block!important;position:fixed;min-width:300px;max-width:560px;max-height:72vh;overflow:auto;background:var(--sidebar-bg);border-radius:0 0 12px 12px;padding:8px;box-shadow:0 10px 28px rgba(0,0,0,.35);z-index:1000;column-count:2;column-gap:10px}@.nav-item{break-inside:avoid}@.main{flex:1;min-height:0}');
  L(8, '@.sidebar{width:336px!important;position:relative}@.sidebar>*{width:96px;box-sizing:border-box}@.sidebar-brand span,@.sidebar-tagline,@.user-info,@#myEmailBtn,@.sidebar-footer,@.nav-tools,@.sb-toggle{display:none!important}@.sidebar-header{padding:12px 6px;text-align:center}@.sidebar-brand{justify-content:center;padding-right:0!important}@.user-card{padding:8px 4px;justify-content:center}@.sidebar-nav{padding:6px 4px}@.nav-group-head{padding:9px 2px;margin:0 0 2px;font-size:12px!important;text-align:center;justify-content:center;text-transform:none;letter-spacing:0}@.nav-group-head .gname{font-size:12px!important;overflow-wrap:anywhere;hyphens:auto;line-height:1.2}@.nav-group-head .caret,@.nav-group-head .gcount{display:none}@.nav-group.nl-act>.nav-group-head{background:var(--brand);color:#fff!important}@.nav-group-body{display:none!important}@.nav-group.nl-act>.nav-group-body{display:block!important;position:fixed;left:96px;top:0;bottom:0;width:240px;overflow:auto;padding:14px 8px;background:color-mix(in srgb,var(--sidebar-bg) 86%,#fff);border-right:1px solid rgba(255,255,255,.12);z-index:5}@.nav-group.nl-act>.nav-group-body::before{content:attr(data-g);display:block;font-size:11px;letter-spacing:.14em;text-transform:uppercase;opacity:.6;padding:0 8px 8px}');
  L(9, '@.sidebar{position:fixed!important;left:0;right:0;bottom:10px;margin:0 auto;width:max-content!important;max-width:94vw;height:auto!important;flex-direction:row;align-items:center;gap:4px;padding:6px 12px;border-radius:22px;z-index:900;box-shadow:0 10px 30px rgba(0,0,0,.4)}@.sidebar-header{padding:0 6px;border:0}@.sidebar-brand span,@.sidebar-tagline,@.sb-toggle,@.user-info,@#myEmailBtn,@.sidebar-footer,@.nav-tools{display:none!important}@.sidebar-brand{margin:0;padding-right:0!important}@.user-card{border:0;padding:0 4px}@.sidebar-nav{display:flex;flex-direction:row;padding:0;overflow-x:auto;flex:none;max-width:72vw;gap:2px}@.nav-group{flex:none}@.nav-group-head{padding:9px 12px;margin:0;white-space:nowrap;font-size:13px!important;text-transform:none;letter-spacing:0;border-radius:14px}@.nav-group-head .caret,@.nav-group-head .gcount{display:none}@.nav-group.nl-act>.nav-group-head{background:var(--brand);color:#fff!important}@.nav-group-body{display:none!important}@.nav-group.nl-act>.nav-group-body{display:block!important;position:fixed;min-width:280px;max-width:520px;max-height:62vh;overflow:auto;background:var(--sidebar-bg);border-radius:14px;padding:8px;box-shadow:0 10px 28px rgba(0,0,0,.4);z-index:1000}@.main{padding-bottom:84px;box-sizing:border-box}');
  L(10, '@.nl-quick{padding:2px 4px 8px}@.nl-quick input{width:100%;box-sizing:border-box;background:rgba(255,255,255,.1);border:1px solid rgba(255,255,255,.2);color:inherit;border-radius:8px;padding:8px 10px;font-size:13px}@.nl-quick .nl-h{font-size:11px;letter-spacing:.12em;text-transform:uppercase;opacity:.55;padding:10px 6px 4px}@.nl-quick .nl-e{display:flex;align-items:center;gap:6px}@.nl-quick .nl-e .nav-item{flex:1;min-width:0;margin:0}@.nl-quick .nl-s{cursor:pointer;opacity:.7;padding:0 6px;font-size:15px}@.nl-quick .nl-s:hover{opacity:1}@.nl-quick .nl-m{opacity:.55;font-size:12px;padding:4px 8px}@.nl-all-btn{margin:8px 4px 0;width:calc(100% - 8px);background:transparent;border:1px solid rgba(255,255,255,.22);color:inherit;border-radius:8px;padding:7px;cursor:pointer;font-size:12px}'+'body[data-nl="10"]:not(.nl-all) .nav-group{display:none}');
  L(11, '@.sidebar{position:fixed!important;left:0;top:0;bottom:0;height:100vh!important;width:min(92vw,440px)!important;transform:translateX(-105%);transition:transform .22s ease;z-index:100002;overflow-y:auto}body[data-nl="11"].nl-open .sidebar{transform:none;box-shadow:0 0 40px rgba(0,0,0,.5)}body[data-nl="11"].nl-open .m-backdrop{display:block;position:fixed;inset:0;background:rgba(15,23,42,.55);z-index:100001}@.m-menu-btn{display:inline-flex!important;align-items:center;justify-content:center;width:40px;height:40px;margin-right:10px;border:1px solid var(--border);border-radius:10px;background:var(--card);color:inherit;font-size:20px;flex-shrink:0;padding:0;cursor:pointer}@.sb-toggle{display:none!important}@.sidebar-nav{display:grid;grid-template-columns:1fr 1fr;gap:10px;align-content:start;padding:12px;overflow:visible}@.nav-tools{grid-column:1/-1}@.nav-group{border-radius:14px;background:rgba(255,255,255,.09);min-width:0;border-left:5px solid var(--nl-c,#702c8c)}@.nav-group:nth-of-type(6n+1){--nl-c:#a855f7}@.nav-group:nth-of-type(6n+2){--nl-c:#74b236}@.nav-group:nth-of-type(6n+3){--nl-c:#3b82f6}@.nav-group:nth-of-type(6n+4){--nl-c:#f59e0b}@.nav-group:nth-of-type(6n+5){--nl-c:#ec4899}@.nav-group:nth-of-type(6n){--nl-c:#14b8a6}@.nav-group-head{padding:16px 12px;font-size:14px!important;text-transform:none;letter-spacing:0}@.nav-group-head .caret{display:none}@.nav-group-body{display:none!important}@.nav-group.nl-act{grid-column:1/-1}@.nav-group.nl-act>.nav-group-body{display:block!important;padding:2px 6px 8px}');
  L(12, '@.nl-ol{position:fixed;right:10px;top:84px;width:172px;max-height:70vh;overflow:auto;background:var(--card);border:1px solid var(--border);border-radius:12px;padding:10px;font-size:12px;z-index:40;box-shadow:0 4px 14px rgba(0,0,0,.08)}@.nl-ol b{display:block;font-size:10px;letter-spacing:.12em;text-transform:uppercase;opacity:.55;margin-bottom:6px}@.nl-ol a{display:block;padding:5px 6px;border-radius:6px;color:inherit;cursor:pointer;text-decoration:none}@.nl-ol a:hover{background:var(--brand-light,#f3ecf7)}@.nav-group-head{border-bottom:1px solid rgba(255,255,255,.1)}body[data-nl="12"].nl-ol-on .main{padding-right:196px;box-sizing:border-box}');
  M += '}';
  /* outline panel is only drawn by layout 12, but its markup class must stay hidden elsewhere */
  css += '.nl-ol{display:none}body[data-nl="12"] .nl-ol{display:block}@media (max-width:820px){.nl-ol{display:none!important}}' + M;
  var st = document.createElement('style'); st.id = 'nlCss'; st.textContent = css; document.head.appendChild(st);

  /* ---------------- behaviour ---------------- */
  var nav = function () { return $('.sidebar-nav'); };
  var groups = function () { return $$('.sidebar-nav > .nav-group'); };
  var activeItem = function () { return $('.sidebar .nav-item.active[data-view]:not(#navHomeHidden)'); };
  function closeAll() { groups().forEach(function (g) { g.classList.remove('nl-act'); }); }
  function place(g, L) {
    var h = g.querySelector('.nav-group-head'), b = g.querySelector('.nav-group-body'); if (!h || !b) return; var r = h.getBoundingClientRect();
    if (L === 7) { b.style.top = r.bottom + 'px'; b.style.left = Math.max(6, Math.min(r.left, innerWidth - 580)) + 'px'; b.style.bottom = ''; }
    else if (L === 9) { b.style.bottom = (innerHeight - r.top + 12) + 'px'; b.style.top = ''; b.style.left = Math.max(6, Math.min(r.left + r.width / 2 - 150, innerWidth - 540)) + 'px'; }
  }
  function openGroup(g, L) {
    var was = g.classList.contains('nl-act');
    if (L === 7 || L === 9) { closeAll(); if (!was) { g.classList.add('nl-act'); place(g, L); } }
    else if (L === 8) { closeAll(); g.classList.add('nl-act'); }
    else if (L === 11) { var on = !was; closeAll(); if (on) g.classList.add('nl-act'); }
    else if (L === 12) { var shut = !g.classList.contains('collapsed'); groups().forEach(function (x) { x.classList.add('collapsed'); var hh = x.querySelector('.nav-group-head'); if (hh) hh.setAttribute('aria-expanded', 'false'); }); if (!shut) { g.classList.remove('collapsed'); g.querySelector('.nav-group-head').setAttribute('aria-expanded', 'true'); } }
  }
  function groupOfActive() { var a = activeItem(); return a ? a.closest('.nav-group') : null; }
  function bodies() { groups().forEach(function (g) { var b = g.querySelector('.nav-group-body'); if (b) b.dataset.g = g.dataset.g || ''; }); }
  function label(el) { var sp = $$('span', el).filter(function (s) { return !s.classList.contains('icon') && !s.classList.contains('badge'); })[0]; return sp ? sp.textContent.trim() : el.textContent.trim(); }
  function icon(el) { var i = el.querySelector('.icon'); return i ? i.textContent : '•'; }
  function pages() { return $$('.sidebar-nav .nav-item[data-view]').filter(function (el) { return !el.closest('.nl-quick') && el.style.display !== 'none' && !el.hidden && el.dataset.view !== 'home'; }); }
  function byView(v) { return $$('.sidebar-nav .nav-item[data-view]').filter(function (el) { return !el.closest('.nl-quick') && el.dataset.view === v; })[0]; }
  /* --- layout 10: search / pinned / recent --- */
  function quickRow(v, pin) { var el = byView(v); if (!el) return ''; return '<div class="nl-e"><div class="nav-item" data-nlv="' + esc(v) + '"><span class="icon">' + esc(icon(el)) + '</span><span>' + esc(label(el)) + '</span></div><span class="nl-s" data-nls="' + esc(v) + '" title="' + (pin ? 'Unpin' : 'Pin') + '">' + (pin ? '★' : '☆') + '</span></div>'; }
  function drawQuick() {
    var q = $('.nl-quick'); if (!q) return; var box = q.querySelector('.nl-body'), term = (q.querySelector('input').value || '').trim().toLowerCase(), pins = jr(KP, []), rec = jr(KR, []), h = '';
    if (term) { var hit = pages().filter(function (el) { return (label(el) + ' ' + (el.dataset.view || '')).toLowerCase().indexOf(term) >= 0; }).slice(0, 25); h = hit.length ? hit.map(function (el) { return quickRow(el.dataset.view, pins.indexOf(el.dataset.view) >= 0); }).join('') : '<div class="nl-m">No page matches.</div>'; }
    else { h = '<div class="nl-h">Pinned</div>' + (pins.filter(byView).length ? pins.filter(byView).map(function (v) { return quickRow(v, true); }).join('') : '<div class="nl-m">Press ☆ next to a page to pin it here.</div>') + '<div class="nl-h">Recent</div>' + (rec.filter(byView).length ? rec.filter(byView).slice(0, 6).map(function (v) { return quickRow(v, pins.indexOf(v) >= 0); }).join('') : '<div class="nl-m">Pages you open appear here.</div>'); }
    box.innerHTML = h; var a = activeItem(); if (a) { var e = box.querySelector('[data-nlv="' + a.dataset.view + '"]'); if (e) e.classList.add('active'); }
    var bt = q.querySelector('.nl-all-btn'); bt.textContent = document.body.classList.contains('nl-all') ? '▾ Hide all pages' : '▸ All pages';
  }
  function buildQuick() {
    var n = nav(); if (!n) return; var q = $('.nl-quick'); if (q) { drawQuick(); return; }
    q = document.createElement('div'); q.className = 'nl-quick'; q.innerHTML = '<input type="search" placeholder="🔍 Search any page…" autocomplete="off"><div class="nl-body"></div><button type="button" class="nl-all-btn"></button>'; n.insertBefore(q, n.firstChild); drawQuick();
  }
  function track(v) { if (!v || v === 'home') return; var r = jr(KR, []).filter(function (x) { return x !== v; }); r.unshift(v); wr(KR, JSON.stringify(r.slice(0, 12))); }
  /* --- layout 12: outline --- */
  var olSig = '';
  function outline() {
    if (cur !== '12') { var o0 = $('.nl-ol'); if (o0) o0.remove(); document.body.classList.remove('nl-ol-on'); return; }
    var v = $('.view.active'), hs = v ? $$('.card-title, h2, h3', v).filter(function (x) { return x.offsetParent && x.textContent.trim().length > 1 && x.textContent.trim().length < 70; }).slice(0, 14) : [], sig = (v ? v.id : '') + '|' + hs.map(function (x) { return x.textContent.trim(); }).join('|');
    var o = $('.nl-ol'); if (hs.length < 2) { if (o) o.remove(); document.body.classList.remove('nl-ol-on'); olSig = ''; return; }
    if (o && sig === olSig) return; olSig = sig; if (!o) { o = document.createElement('div'); o.className = 'nl-ol'; document.body.appendChild(o); }
    o.innerHTML = '<b>On this page</b>'; hs.forEach(function (x) { var a = document.createElement('a'); a.textContent = x.textContent.trim().replace(/\s+/g, ' '); a.onclick = function () { x.scrollIntoView({ behavior: 'smooth', block: 'start' }); }; o.appendChild(a); }); document.body.classList.add('nl-ol-on');
  }
  /* --- setup for the current layout --- */
  function setup() {
    var L = +cur || 0; document.body.classList.remove('nl-open'); bodies();
    if (L >= 7) document.body.classList.remove('sb-mini');
    if (L !== 10) { var q = $('.nl-quick'); if (q) q.remove(); document.body.classList.remove('nl-all'); }
    if (L === 8) { var g = groupOfActive() || groups()[0]; closeAll(); if (g) g.classList.add('nl-act'); }
    else if (L === 7 || L === 9 || L === 11) closeAll();
    else if (L === 12) { var a = groupOfActive() || groups()[0]; groups().forEach(function (x) { x.classList.toggle('collapsed', x !== a); }); }
    else if (L === 10) buildQuick();
    if (L !== 8 && L !== 7 && L !== 9 && L !== 11) closeAll();
    outline();
  }
  function apply(id) { if (!ok(id)) id = '0'; cur = id; document.body.setAttribute('data-nl', id); setup(); }
  function refresh() { apply(effective()); }

  /* events (capture so the old accordion handler does not also run) */
  function groupClick(e) { var L = +cur; if (L < 7 || L === 10) return; var h = e.target.closest && e.target.closest('.sidebar .nav-group-head'); if (!h) return; e.stopPropagation(); e.preventDefault(); openGroup(h.parentElement, L); }
  document.addEventListener('click', function (e) {
    var L = +cur, t = e.target; if (!(L >= 7)) { var it0 = t.closest && t.closest('.sidebar .nav-item[data-view]'); if (it0) track(it0.dataset.view); return; }
    if (L === 10) {
      var q = t.closest && t.closest('.nl-quick');
      if (q) { e.stopPropagation(); var s = t.closest('[data-nls]'); if (s) { var v = s.dataset.nls, p = jr(KP, []), i = p.indexOf(v); if (i >= 0) p.splice(i, 1); else p.unshift(v); wr(KP, JSON.stringify(p)); drawQuick(); return; }
        var n = t.closest('[data-nlv]'); if (n) { var el = byView(n.dataset.nlv); if (el) el.click(); setTimeout(drawQuick, 120); return; }
        if (t.closest('.nl-all-btn')) { document.body.classList.toggle('nl-all'); drawQuick(); } return; }
      var it = t.closest && t.closest('.sidebar .nav-item[data-view]'); if (it) { track(it.dataset.view); setTimeout(drawQuick, 120); } return;
    }
    var itm = t.closest && t.closest('.sidebar .nav-item[data-view]'); if (itm) { track(itm.dataset.view); if (L === 7 || L === 9) setTimeout(closeAll, 30); if (L === 11) setTimeout(function () { document.body.classList.remove('nl-open'); }, 60); if (L === 12 || L === 8) setTimeout(outline, 400); }
    if (L === 11 && t.closest && t.closest('#mMenuBtn')) { e.stopPropagation(); document.body.classList.toggle('nl-open'); return; }
    if (L === 11 && t.closest && t.closest('#mBackdrop')) { e.stopPropagation(); document.body.classList.remove('nl-open'); return; }
    if ((L === 7 || L === 9) && !(t.closest && t.closest('.sidebar .nav-group'))) closeAll();
    groupClick(e);
  }, true);
  document.addEventListener('keydown', function (e) { if (e.key === 'Escape') { closeAll(); document.body.classList.remove('nl-open'); } else if ((e.key === 'Enter' || e.key === ' ') && +cur >= 7 && +cur !== 10) groupClick(e); }, true);
  document.addEventListener('input', function (e) { if (e.target.closest && e.target.closest('.nl-quick')) drawQuick(); });
  window.addEventListener('resize', function () { if (+cur === 7 || +cur === 9) closeAll(); });
  /* the side panel is rebuilt by the system when access or the layout changes → set our layout up again */
  var obsT = null, obs = new MutationObserver(function (ml) { if (ml.every(function (m) { return m.target.closest && m.target.closest('.nl-quick,.nl-ol'); })) return; clearTimeout(obsT); obsT = setTimeout(function () { if (+cur >= 7 && !groups().length) return; var a = activeItem(), av = a ? a.dataset.view : ''; var rebuilt = groups().some(function (g) { var b = g.querySelector('.nav-group-body'); return b && !b.dataset.g; }); if (rebuilt) setup(); else if (av !== prevActive) { prevActive = av; if (+cur === 8) { var g = groupOfActive(); if (g) { closeAll(); g.classList.add('nl-act'); } } outline(); if (+cur === 10) drawQuick(); } }, 120); });
  function watch() { var n = nav(); if (!n) { setTimeout(watch, 400); return; } obs.observe(n, { childList: true, subtree: true, attributes: true, attributeFilter: ['class', 'style', 'hidden'] }); }
  setInterval(function () { if (+cur === 12) outline(); }, 2000);

  /* ---------------- SharePoint (default for everyone) ---------------- */
  function pull(items) {
    var it = (items || []).filter(function (x) { return String((x.fields || {}).Title || '').trim() === ITEM; })[0]; if (!it) return; var id = ''; try { id = JSON.parse(String((it.fields || {}).Config_Value || '')).id; } catch (e) { id = String((it.fields || {}).Config_Value || '').trim(); }
    if (ok(id) && id !== rd(KC)) { wr(KC, id); if (effective() !== cur) refresh(); }
  }
  async function push(id) {
    wr(KC, id); var c = await tpCtx(); if (!c) throw new Error('sign in / Site URL is not ready'); var its = await fetchAllItems(c.siteId, c.listId, c.token), ex = its.filter(function (x) { return String((x.fields || {}).Title || '').trim() === ITEM; })[0], val = JSON.stringify({ id: id, by: getCurrentUserValue(), at: new Date().toISOString() });
    if (ex) await updateItem(c.siteId, c.listId, ex.id, spCoerceFields(c.listId, { Config_Value: val }), c.token); else await createItem(c.siteId, c.listId, { Title: ITEM, Config_Value: val }, c.token);
  }

  /* ---------------- Admin Console tab ---------------- */
  var sel = null, scope = 'all', msg = '';
  function thumb(id) {
    var p = '#702c8c', W = 120, H = 72, o = '<svg viewBox="0 0 ' + W + ' ' + H + '" width="100%" style="display:block;border-radius:8px;background:#eceaf1"><rect x="52" y="8" width="60" height="14" rx="3" fill="#d9c6e6"/><rect x="52" y="28" width="18" height="14" rx="3" fill="#fff"/><rect x="74" y="28" width="18" height="14" rx="3" fill="#fff"/><rect x="96" y="28" width="16" height="14" rx="3" fill="#fff"/><rect x="52" y="46" width="60" height="18" rx="3" fill="#fff"/>';
    function rail(bg, fg, act, r) { var s = '<rect x="0" y="0" width="46" height="72" fill="' + bg + '"/>'; for (var i = 0; i < 6; i++) s += '<rect x="' + (r ? 0 : 5) + '" y="' + (10 + i * 10) + '" width="' + (r ? 40 : 34) + '" height="7" rx="' + (r ? 0 : 3) + '" fill="' + (i === 1 ? act : fg) + '" opacity="' + (i === 1 ? 1 : .55) + '"/>'; return s; }
    var n = +id;
    if (n === 0) o = o.replace('x="52"', 'x="52"') + rail('#1f2937', '#d1d5db', p);
    else if (n === 1) o += rail('#fff', '#a89ab8', '#f0e1f8') + '<rect x="45" y="0" width="1" height="72" fill="#e5def0"/>';
    else if (n === 2) o += rail('#2b1440', '#e7d9f1', p, 1);
    else if (n === 3) o += rail('#4a3a66', '#fff', '#8a76b0');
    else if (n === 4) o += '<defs><linearGradient id="g4" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#0f172a"/><stop offset="1" stop-color="#1e1b4b"/></linearGradient></defs><rect width="46" height="72" fill="url(#g4)"/><rect x="5" y="20" width="36" height="7" rx="3" fill="#fff" opacity=".15"/><rect x="5" y="20" width="2" height="7" fill="#74b236"/>';
    else if (n === 5) o += '<rect width="46" height="72" fill="#f4eff8"/><rect x="4" y="6" width="38" height="30" rx="7" fill="#fff"/><rect x="4" y="40" width="38" height="26" rx="7" fill="#fff"/><rect x="8" y="14" width="30" height="7" rx="4" fill="' + p + '"/>';
    else if (n === 6) o += rail('#000', '#fff', '#fff');
    else if (n === 7) o = '<svg viewBox="0 0 120 72" width="100%" style="display:block;border-radius:8px;background:#eceaf1"><rect width="120" height="12" fill="#3b1a55"/><rect x="26" y="3" width="14" height="6" rx="2" fill="#fff" opacity=".7"/><rect x="44" y="3" width="14" height="6" rx="2" fill="#fff" opacity=".4"/><rect x="62" y="3" width="14" height="6" rx="2" fill="#fff" opacity=".4"/><rect x="24" y="12" width="46" height="26" rx="3" fill="#fff" stroke="#ddd"/><rect x="8" y="42" width="104" height="22" rx="3" fill="#fff"/>';
    else if (n === 8) o += '<rect width="22" height="72" fill="#2b1440"/><rect x="22" y="0" width="28" height="72" fill="#fff"/><rect x="3" y="12" width="16" height="7" rx="3" fill="' + p + '"/><rect x="26" y="14" width="20" height="5" rx="2" fill="#f0e1f8"/><rect x="26" y="24" width="20" height="5" rx="2" fill="#eee"/>';
    else if (n === 9) o += '<rect x="30" y="58" width="60" height="11" rx="5" fill="#2b1440"/><rect x="36" y="61" width="8" height="5" rx="2" fill="' + p + '"/><rect x="48" y="61" width="8" height="5" rx="2" fill="#9a86ad"/><rect x="60" y="61" width="8" height="5" rx="2" fill="#9a86ad"/>';
    else if (n === 10) o += '<rect width="46" height="72" fill="#1b1228"/><rect x="4" y="6" width="38" height="8" rx="3" fill="#fff" opacity=".2"/><rect x="4" y="22" width="30" height="5" rx="2" fill="#74b236"/><rect x="4" y="31" width="30" height="5" rx="2" fill="#74b236"/><rect x="4" y="46" width="30" height="5" rx="2" fill="#fff" opacity=".35"/><rect x="4" y="55" width="30" height="5" rx="2" fill="#fff" opacity=".35"/>';
    else if (n === 11) o += '<rect width="120" height="72" fill="#2a1a3d"/><rect x="4" y="4" width="64" height="64" rx="7" fill="#fff"/><rect x="8" y="10" width="26" height="20" rx="5" fill="#f4eaf9"/><rect x="38" y="10" width="26" height="20" rx="5" fill="#eef6e5"/><rect x="8" y="34" width="26" height="20" rx="5" fill="#eaf0fb"/><rect x="38" y="34" width="26" height="20" rx="5" fill="#fbf0e6"/>';
    else if (n === 12) o += '<rect width="36" height="72" fill="#fff"/><rect x="4" y="8" width="28" height="6" rx="2" fill="' + p + '" opacity=".5"/><rect x="8" y="18" width="24" height="5" rx="2" fill="#f0e1f8"/><rect x="4" y="30" width="28" height="6" rx="2" fill="#bbb"/><rect x="4" y="40" width="28" height="6" rx="2" fill="#bbb"/><rect x="96" y="6" width="22" height="30" rx="4" fill="#fff" stroke="#ddd"/>';
    return o + '</svg>';
  }
  function html() {
    var all = rd(KC) || '0', me = rd(KM), eff = effective(); if (!sel) sel = eff; var get = function (id) { return LOOKS.filter(function (l) { return l.id === id; })[0]; };
    var card = function (l) { return '<div data-nlk="' + l.id + '" style="cursor:pointer;border:2px solid ' + (l.id === sel ? 'var(--primary,#702c8c)' : 'var(--border)') + ';border-radius:12px;padding:8px;background:var(--card)">' + thumb(l.id) + '<div style="display:flex;justify-content:space-between;gap:6px;margin-top:6px;font-size:13px"><b>' + esc(l.n) + '</b><span style="font-size:11px;text-align:right;color:#15803d;font-weight:600">' + (l.id === all ? '✔ everyone' : '') + (l.id === me ? ' ✔ me' : '') + '</span></div><div class="text-sm" style="opacity:.75">' + esc(l.d) + '</div></div>'; };
    return '<div class="text-sm" style="margin-bottom:8px">Choose how the side panel looks and where its pages are. Everyone now sees: <b>' + esc(get(all).n) + '</b>' + (me ? ' · your own view: <b>' + esc(get(me).n) + '</b>' : '') + '. Selected: <b>' + esc(get(sel).n) + '</b>' + (sel !== eff ? ' <span style="color:#b45309">(not saved)</span>' : '') + '.<br>Layouts 7–12 are for computers; on phones the usual slide-in menu is always used.</div>' +
      '<div style="display:flex;gap:14px;flex-wrap:wrap;align-items:center;margin:6px 0 10px"><label><input type="radio" name="nlScope" value="all"' + (scope === 'all' ? ' checked' : '') + '> <b>For all users</b> (saved in SharePoint)</label><label><input type="radio" name="nlScope" value="me"' + (scope === 'me' ? ' checked' : '') + '> <b>For my view only</b> (this browser)</label></div>' +
      '<div class="btn-row" style="gap:8px;margin-bottom:8px"><button type="button" class="primary" data-nla="save">💾 Save</button><button type="button" class="secondary" data-nla="try">👁 Try it now</button><button type="button" class="secondary" data-nla="stop">↩ Stop trying</button><button type="button" class="ghost" data-nla="reset-me">Use the default for everyone in my view</button></div>' +
      '<div id="nlMsg" class="text-sm" style="min-height:18px;margin-bottom:8px">' + esc(msg) + '</div>' +
      ['Current', 'Design', 'Layout'].map(function (g) { return '<div style="font-weight:700;margin:12px 0 6px">' + (g === 'Current' ? 'Current' : g === 'Design' ? 'Designs (colours and style)' : 'Layouts (where the pages are)') + '</div><div style="display:grid;grid-template-columns:repeat(auto-fill,minmax(210px,1fr));gap:12px">' + LOOKS.filter(function (l) { return l.g === g; }).map(card).join('') + '</div>'; }).join('');
  }
  function say(t) { msg = t; var m = $('#nlMsg'); if (m) m.textContent = t; }
  function after() {
    var host = $('#adHost'); if (!host || host.dataset.nlh) return; host.dataset.nlh = '1';
    host.addEventListener('change', function (e) { if (e.target.name === 'nlScope') scope = e.target.value; });
    host.addEventListener('click', async function (e) {
      var c = e.target.closest('[data-nlk]'); if (c) { sel = c.dataset.nlk; redraw(); return; } var b = e.target.closest('[data-nla]'); if (!b) return; var a = b.dataset.nla;
      if (a === 'try') { apply(sel); say('Trying “' + LOOKS.filter(function (l) { return l.id === sel; })[0].n + '” — not saved. Press Save to keep it, or Stop trying.'); }
      else if (a === 'stop') { refresh(); say('Back to the saved look.'); }
      else if (a === 'reset-me') { wr(KM, null); refresh(); sel = effective(); redraw(); say('Your view now follows the default for everyone.'); }
      else if (a === 'save') {
        if (scope === 'me') { wr(KM, sel); refresh(); redraw(); say('✅ Saved for your view only. Other users are not affected.'); try { addActivity('auth', 'Side panel look (my view) set to ' + sel); } catch (x) {} }
        else { say('⏳ Saving…'); try { await push(sel); wr(KM, null); refresh(); redraw(); say('✅ Saved for all users — each user gets it within 5 minutes or at the next sign-in.'); try { addActivity('auth', 'Side panel look (all users) set to ' + sel); } catch (x) {} } catch (x) { refresh(); say('⚠ Saved on this computer only — SharePoint: ' + x.message); } }
      }
    });
  }
  function redraw() { var host = $('#adHost'); if (host && typeof window.ADM !== 'undefined') { var k = host.scrollTop; host.innerHTML = html(); host.scrollTop = k; } }

  window.NLOOK = { html: html, after: after, pull: pull, apply: apply, refresh: refresh, effective: effective, LOOKS: LOOKS, setup: setup };
  apply(effective()); watch();
})();
