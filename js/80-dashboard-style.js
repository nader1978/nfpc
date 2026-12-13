/* ============================================================
   🎨 Dashboard style — a per-user choice applied to every KPI / summary card in ORBIT
   · Classic  — as designed in each module (default)
   · Elegant  — gradient cards with white text, soft shadow and a light circle (as the Workshop dashboard)
   · Soft     — white cards with a coloured top accent, coloured value and shadow
   Works on any group of cards whose container class ends with "-kpis" / "-tiles" (Projects, OT, Fleet, Planning …)
   and rounds + shadows the section panels ("-sec"). Chosen from the 🎨 button in the top bar; kept on this browser per user.
   ============================================================ */
(function () {
  'use strict';
  const KEY = () => LS_BASE + '_dashstyle_' + (((typeof currentUser !== 'undefined' && currentUser && currentUser.username) || 'all').toLowerCase());
  const STY = [['classic', 'Classic', 'as designed in each section'], ['elegant', 'Elegant', 'gradient cards, white text'], ['soft', 'Soft', 'white cards, coloured accent'], ['formal', 'Formal', 'white cards, one brand colour'], ['ai', 'AI glass', 'dark glass cards, neon glow'], ['ailight', 'AI light', 'white glass cards, cyan → violet line']];
  const NKEY = () => LS_BASE + '_navtheme_' + (((typeof currentUser !== 'undefined' && currentUser && currentUser.username) || 'all').toLowerCase());
  const NT = [['classic', 'Classic navy', 'as today', ['#0f2347', '#1e3a8a']], ['midnight', 'Midnight glass', 'deep navy, blue-violet glow', ['#0b1020', '#2563eb', '#7c3aed']], ['aurora', 'Aurora', 'indigo → violet → pink', ['#312e81', '#6d28d9', '#db2777']], ['ocean', 'Ocean', 'deep teal → turquoise', ['#042f3a', '#0e7490', '#14b8a6']], ['sunset', 'Sunset', 'charcoal with amber', ['#1c1917', '#c2410c', '#f59e0b']], ['pearl', 'Pearl (light)', 'white panel, gradient accent', ['#ffffff', '#2563eb', '#7c3aed']], ['nfpc', 'NFPC Corporate', 'deep NFPC purple, green for good status', ['#3a1450', '#712c8c', '#70b335']], ['nfpclight', 'NFPC Light', 'white panel, purple text, purple–green line', ['#ffffff', '#712c8c', '#70b335']], ['corporate', 'Corporate Navy', 'navy panel, one navy accent', ['#13294b', '#1f4e8c']], ['graphite', 'Graphite', 'charcoal & gray, NFPC purple accent', ['#1f2329', '#475569', '#712c8c']], ['ai', 'AI neural', 'deep space, cyan → violet glow', ['#060a1a', '#22d3ee', '#a855f7']], ['ailight', 'AI light', 'white glass, cyan → violet accents', ['#f8fbff', '#06b6d4', '#8b5cf6']]];
  const nget = () => { try { return localStorage.getItem(NKEY()) || 'classic'; } catch (e) { return 'classic'; } };
  function napply(t) { t = t || nget(); NT.forEach(x => document.body.classList.remove('nt-' + x[0])); if (t !== 'classic') document.body.classList.add('nt-' + t); }
  function nset(t) { try { localStorage.setItem(NKEY(), t); } catch (e) {} napply(t); try { sectionToast('🎨 Side panel & top bar: ' + (NT.find(x => x[0] === t) || NT[0])[1], 'success'); } catch (e) {} }
  const get = () => { try { return localStorage.getItem(KEY()) || localStorage.getItem(LS_BASE + '_dashstyle_all') || 'classic'; } catch (e) { return 'classic'; } };
  const G = ['linear-gradient(135deg,#1e3a8a,#3b82f6)', 'linear-gradient(135deg,#047857,#10b981)', 'linear-gradient(135deg,#0e7490,#22d3ee)', 'linear-gradient(135deg,#7c2d12,#f97316)', 'linear-gradient(135deg,#6d28d9,#a78bfa)', 'linear-gradient(135deg,#9f1239,#fb7185)', 'linear-gradient(135deg,#a16207,#facc15)', 'linear-gradient(135deg,#334155,#64748b)'];
  const C = ['#2563eb', '#10b981', '#0891b2', '#f97316', '#8b5cf6', '#f43f5e', '#ca8a04', '#64748b'];
  const css = document.createElement('style'); css.id = 'dashStyleCss'; css.textContent = `
body.ds-elegant .ds-k{background:var(--ds-g)!important;border:0!important;border-radius:16px!important;color:#fff!important;position:relative;overflow:hidden;box-shadow:0 10px 24px -12px rgba(15,23,42,.55)!important;transition:transform .15s,box-shadow .15s}
body.ds-elegant .ds-k *:not(.ds-keep):not(.ds-keep *){color:#fff!important;border-color:rgba(255,255,255,.35)!important}body.ds-elegant .ds-k:hover{transform:translateY(-2px);box-shadow:0 16px 28px -12px rgba(15,23,42,.6)!important}
body.ds-elegant .ds-k::after{content:'';position:absolute;right:-26px;top:-26px;width:92px;height:92px;border-radius:50%;background:rgba(255,255,255,.14);pointer-events:none}
body.ds-elegant .ds-k b,body.ds-elegant .ds-k strong{letter-spacing:-.3px}body.ds-elegant .ds-k small,body.ds-elegant .ds-k span{opacity:.92}
body.ds-elegant .ds-k [class*="bar"]:not(b){background:rgba(255,255,255,.25)!important}body.ds-elegant .ds-k [class*="bar"] i{background:#fff!important}
body.ds-soft .ds-k{background:var(--card,#fff)!important;border:1px solid var(--border)!important;border-top:4px solid var(--ds-c)!important;border-left-width:1px!important;border-radius:14px!important;box-shadow:0 6px 18px -10px rgba(15,23,42,.35)!important;transition:transform .15s}
body.ds-soft .ds-k:hover{transform:translateY(-2px)}body.ds-soft .ds-k b,body.ds-soft .ds-k strong{color:var(--ds-c)!important}
body.ds-elegant #view-home .hm-tile.ds-k,body.ds-elegant #view-home .hm-tile.ds-k:hover{background:var(--ds-g)!important;border:0!important;color:#fff!important}body.ds-elegant #view-home .hm-tile.ds-k b,body.ds-elegant #view-home .hm-tile.ds-k small{color:#fff!important}
body.ds-elegant #view-home .hm-tile.ds-k.on{box-shadow:0 0 0 3px var(--hm-c,#fff),0 0 0 6px rgba(37,99,235,.55),0 12px 26px -12px rgba(15,23,42,.6)!important;transform:translateY(-2px)}body.ds-elegant #view-home .hm-tile.ds-k .hm-ring{box-shadow:0 0 0 3px rgba(255,255,255,.35)}
body.ds-soft #view-home .hm-tile.ds-k{background:var(--hm-c,var(--card,#fff))!important;border:1px solid var(--hm-l,var(--border))!important;border-top:4px solid var(--ds-c)!important}body.ds-soft #view-home .hm-tile.ds-k b{color:var(--ds-c)!important}
body.ds-soft #view-home .hm-tile.ds-k:hover{background:var(--hm-c,var(--card,#fff))!important;color:inherit!important;border-color:var(--ds-c)!important;border-top-width:4px!important}body.ds-soft #view-home .hm-tile.ds-k:hover small{color:var(--hm-m,#64748b)!important;opacity:1}
body.ds-soft #view-home .hm-tile.ds-k.on{background:color-mix(in srgb,var(--ds-c) 10%,var(--hm-c,#fff))!important;box-shadow:0 0 0 2px var(--ds-c),0 8px 20px -10px rgba(15,23,42,.4)!important}
body.ds-elegant .ds-p,body.ds-soft .ds-p{border-radius:16px!important;box-shadow:0 4px 16px -8px rgba(15,23,42,.25)!important}
body.ds-elegant .ds-gap,body.ds-soft .ds-gap{gap:12px!important}
#dsBtn{position:relative}#dsMenu{position:fixed;z-index:2147483100;background:var(--card,#fff);color:var(--text,#0f172a);border:1px solid var(--border);border-radius:14px;box-shadow:0 20px 50px -15px rgba(15,23,42,.5);padding:8px;min-width:250px}
#dsMenu button{display:flex;gap:10px;align-items:center;width:100%;text-align:left;background:none;border:0;border-radius:10px;padding:8px 10px;cursor:pointer;color:inherit;font-size:13px}#dsMenu button:hover{background:var(--brand-light,#eef2fb)}#dsMenu button.on{background:var(--brand-light,#eef2fb);font-weight:700}
#dsMenu .sw{width:46px;height:28px;border-radius:8px;flex:none;display:grid;grid-template-columns:1fr 1fr;gap:3px;padding:3px;box-sizing:border-box;background:var(--gray-100,#f1f5f9)}#dsMenu .sw i{border-radius:4px}#dsMenu small{display:block;color:var(--gray-600,#64748b);font-weight:400}`;
  css.textContent += '\n/* ===== side panel & top bar themes (body.nt-*) ===== */\nbody[class*=" nt-"] .sidebar .nav-item,body[class^="nt-"] .sidebar .nav-item{border-radius:10px;margin:2px 8px;transition:background .15s,transform .12s}\nbody[class*=" nt-"] .sidebar .nav-item:hover{transform:translateX(2px)}\nbody[class*=" nt-"] .topbar .icon-btn,body[class*=" nt-"] .topbar .token-pill{border-radius:10px!important;backdrop-filter:blur(6px)}\n/* Midnight Glass */\nbody.nt-midnight .sidebar{background:linear-gradient(180deg,#0b1020 0%,#111a3a 55%,#0b1020 100%)!important;border-right:1px solid rgba(148,163,184,.12)}\nbody.nt-midnight .sidebar .nav-item{color:#cbd5e1!important}body.nt-midnight .sidebar .nav-item:hover{background:rgba(99,102,241,.16)!important}\nbody.nt-midnight .sidebar .nav-item.active{background:linear-gradient(120deg,#2563eb,#7c3aed)!important;color:#fff!important;box-shadow:0 6px 18px -6px rgba(124,58,237,.7)!important}\nbody.nt-midnight .sidebar .nav-section-label,body.nt-midnight .sidebar .nav-group-head{color:#a5b4fc!important;letter-spacing:.08em}body.nt-midnight .sidebar .nav-sub-head{background:rgba(99,102,241,.10)!important;border-left-color:#818cf8!important;color:#c7d2fe!important}\nbody.nt-midnight .topbar{background:linear-gradient(90deg,#0b1020,#1e1b4b 60%,#312e81)!important;box-shadow:0 6px 20px -10px rgba(2,6,23,.8)!important;border-bottom:1px solid rgba(129,140,248,.35)!important}\nbody.nt-midnight .topbar .icon-btn{background:rgba(255,255,255,.08)!important;border:1px solid rgba(165,180,252,.35)!important;color:#e0e7ff!important}\n/* Aurora */\nbody.nt-aurora .sidebar{background:linear-gradient(180deg,#1e1b4b 0%,#312e81 50%,#4c1d95 100%)!important}\nbody.nt-aurora .sidebar .nav-item{color:#e0e7ff!important}body.nt-aurora .sidebar .nav-item:hover{background:rgba(255,255,255,.10)!important}\nbody.nt-aurora .sidebar .nav-item.active{background:#fff!important;color:#4c1d95!important;font-weight:700;box-shadow:0 8px 20px -8px rgba(0,0,0,.5)!important}body.nt-aurora .sidebar .nav-item.active *{color:#4c1d95!important}\nbody.nt-aurora .sidebar .nav-section-label,body.nt-aurora .sidebar .nav-group-head{color:#f5d0fe!important}body.nt-aurora .sidebar .nav-sub-head{background:rgba(255,255,255,.08)!important;border-left-color:#f0abfc!important;color:#fae8ff!important}\nbody.nt-aurora .topbar{background:linear-gradient(90deg,#1e3a8a 0%,#6d28d9 55%,#db2777 100%)!important;box-shadow:0 8px 24px -12px rgba(109,40,217,.7)!important}\nbody.nt-aurora .topbar .icon-btn{background:rgba(255,255,255,.16)!important;border:1px solid rgba(255,255,255,.35)!important;color:#fff!important}\n/* Ocean */\nbody.nt-ocean .sidebar{background:linear-gradient(180deg,#042f3a 0%,#0b3b4a 60%,#042f3a 100%)!important}\nbody.nt-ocean .sidebar .nav-item{color:#cffafe!important}body.nt-ocean .sidebar .nav-item:hover{background:rgba(34,211,238,.12)!important}\nbody.nt-ocean .sidebar .nav-item.active{background:linear-gradient(120deg,#0e7490,#06b6d4)!important;color:#fff!important;box-shadow:0 6px 18px -6px rgba(6,182,212,.7)!important}\nbody.nt-ocean .sidebar .nav-section-label,body.nt-ocean .sidebar .nav-group-head{color:#67e8f9!important}body.nt-ocean .sidebar .nav-sub-head{background:rgba(34,211,238,.08)!important;border-left-color:#22d3ee!important;color:#a5f3fc!important}\nbody.nt-ocean .topbar{background:linear-gradient(90deg,#0c4a6e 0%,#0e7490 50%,#14b8a6 100%)!important;box-shadow:0 8px 22px -12px rgba(14,116,144,.8)!important}\nbody.nt-ocean .topbar .icon-btn{background:rgba(255,255,255,.14)!important;border:1px solid rgba(255,255,255,.35)!important;color:#fff!important}\n/* Sunset */\nbody.nt-sunset .sidebar{background:linear-gradient(180deg,#1c1917 0%,#292524 60%,#1c1917 100%)!important}\nbody.nt-sunset .sidebar .nav-item{color:#fde7d6!important}body.nt-sunset .sidebar .nav-item:hover{background:rgba(249,115,22,.14)!important}\nbody.nt-sunset .sidebar .nav-item.active{background:linear-gradient(120deg,#c2410c,#f59e0b)!important;color:#fff!important;box-shadow:0 6px 18px -6px rgba(245,158,11,.7)!important}\nbody.nt-sunset .sidebar .nav-section-label,body.nt-sunset .sidebar .nav-group-head{color:#fdba74!important}body.nt-sunset .sidebar .nav-sub-head{background:rgba(249,115,22,.08)!important;border-left-color:#fb923c!important;color:#fed7aa!important}\nbody.nt-sunset .topbar{background:linear-gradient(90deg,#7c2d12 0%,#c2410c 50%,#f59e0b 100%)!important;box-shadow:0 8px 22px -12px rgba(194,65,12,.8)!important}\nbody.nt-sunset .topbar .icon-btn{background:rgba(255,255,255,.16)!important;border:1px solid rgba(255,255,255,.35)!important;color:#fff!important}\n/* Pearl (light) */\nbody.nt-pearl .sidebar{background:linear-gradient(180deg,#ffffff,#f1f5ff)!important;border-right:1px solid #e2e8f0;box-shadow:6px 0 24px -16px rgba(15,23,42,.35)}\nbody.nt-pearl .sidebar,body.nt-pearl .sidebar *:not(.nav-badge):not([class*="badge"]){color:#1e293b!important}\nbody.nt-pearl .sidebar .nav-item:hover{background:#eef2ff!important}\nbody.nt-pearl .sidebar .nav-item.active{background:linear-gradient(120deg,#2563eb,#7c3aed)!important;box-shadow:0 6px 16px -6px rgba(37,99,235,.6)!important}body.nt-pearl .sidebar .nav-item.active,body.nt-pearl .sidebar .nav-item.active *{color:#fff!important}\nbody.nt-pearl .sidebar .nav-section-label,body.nt-pearl .sidebar .nav-group-head,body.nt-pearl .sidebar .nav-group-head *{color:#3730a3!important}\nbody.nt-pearl .sidebar .nav-sub-head{background:#eef2ff!important;border-left-color:#6366f1!important}body.nt-pearl .sidebar .nav-sub-body{border-left-color:#c7d2fe!important}\nbody.nt-pearl .sidebar .sidebar-header,body.nt-pearl .sidebar .sidebar-footer{border-color:#e2e8f0!important}\nbody.nt-pearl .sidebar .sidebar-brand img,body.nt-pearl .sidebar .sidebar-header img{filter:brightness(.25) saturate(1.6)}body.nt-pearl .sidebar button,body.nt-pearl .sidebar input,body.nt-pearl .sidebar select{background:#fff!important;border-color:#cbd5e1!important}\nbody.nt-pearl .topbar{background:#ffffff!important;color:#0f172a!important;border-bottom:3px solid transparent!important;border-image:linear-gradient(90deg,#2563eb,#7c3aed,#db2777) 1!important;box-shadow:0 6px 18px -12px rgba(15,23,42,.35)!important}\nbody.nt-pearl .topbar .topbar-title,body.nt-pearl .topbar .topbar-sub,body.nt-pearl .topbar .topbar-title *{color:#0f172a!important}body.nt-pearl .topbar .topbar-sub{color:#475569!important}\nbody.nt-pearl .topbar .icon-btn{background:#f8fafc!important;border:1px solid #cbd5e1!important;color:#1e293b!important}body.nt-pearl .topbar .icon-btn:hover{background:#eef2ff!important}\n';
  css.textContent += '\n/* the Home banner ("Good morning / evening …") follows the side panel & top bar design */\nbody.nt-midnight #view-home .hm-ban{background:radial-gradient(circle at 92% -10%,rgba(255,255,255,.10) 0 160px,transparent 161px),linear-gradient(120deg,#0b1020 0%,#1e1b4b 55%,#312e81 100%)!important}\nbody.nt-aurora #view-home .hm-ban{background:radial-gradient(circle at 92% -10%,rgba(255,255,255,.10) 0 160px,transparent 161px),linear-gradient(120deg,#1e3a8a 0%,#6d28d9 55%,#db2777 100%)!important}\nbody.nt-ocean #view-home .hm-ban{background:radial-gradient(circle at 92% -10%,rgba(255,255,255,.10) 0 160px,transparent 161px),linear-gradient(120deg,#0c4a6e 0%,#0e7490 50%,#14b8a6 100%)!important}\nbody.nt-sunset #view-home .hm-ban{background:radial-gradient(circle at 92% -10%,rgba(255,255,255,.10) 0 160px,transparent 161px),linear-gradient(120deg,#7c2d12 0%,#c2410c 50%,#f59e0b 100%)!important}\nbody.nt-pearl #view-home .hm-ban{background:radial-gradient(circle at 92% -10%,rgba(255,255,255,.10) 0 160px,transparent 161px),linear-gradient(120deg,#2563eb 0%,#7c3aed 60%,#a855f7 100%)!important}\n';
  document.head.appendChild(css);
  /* which elements are KPI cards / panels */
  const isGroup = el => { for (const c of el.classList) if (/-(kpis|tiles|hero)$/.test(c) || c === 'kpi-grid') return true; return false; };
  const skip = el => el.closest('#dsMenu,#orbAlert,.modal,[id$="Modal"],.wd-hero,#view-eqw .wd-hero') || el.classList.contains('wd-hero');
  let busy = false;
  function scan(root) {
    if (busy) return; busy = true;
    try { const st = get(); if (st === 'classic') return;
      (root || document).querySelectorAll('[class*="kpis"],[class*="tiles"],.kpi-grid').forEach(g => { if (!isGroup(g) || skip(g) || !g.offsetParent) return; g.classList.add('ds-gap');
        [...g.children].filter(k => k.nodeType === 1 && !/^(SCRIPT|STYLE|BR)$/.test(k.tagName)).forEach((k, i) => { if (!k.classList.contains('ds-k')) k.classList.add('ds-k'); const gi = G[i % G.length], ci = C[i % C.length]; if (k.style.getPropertyValue('--ds-g') !== gi) { k.style.setProperty('--ds-g', gi); k.style.setProperty('--ds-c', ci); } }); });
      /* cards found by their own class too (…-k / …-kpi / …-tile), whatever their container is called (e.g. Consolidated Inventory .ci-kp > .ci-k) */
      const isCard = el => { for (const c of el.classList) if (/-(k|kpi|tile)$/.test(c)) return true; return false; };
      const mark = (k, i) => { k.classList.add('ds-k'); if (k.parentElement) k.parentElement.classList.add('ds-gap'); k.style.setProperty('--ds-g', G[i % G.length]); k.style.setProperty('--ds-c', C[i % C.length]); };
      (root || document).querySelectorAll('[class$="-k"],[class*="-k "],[class$="-kpi"],[class*="-kpi "],[class$="-tile"],[class*="-tile "]').forEach(k => { if (k.classList.contains('ds-k') || k.classList.contains('ds-gap') || !isCard(k) || skip(k) || !k.querySelector('b,strong') || !k.offsetParent) return;
        /* a "…-k" that is really a ROW of cards (e.g. WHs Inspection .in-k > .in-kc): style its children, not the row */
        const kids = [...k.children].filter(c => c.nodeType === 1 && !/^(B|STRONG|SPAN|SMALL|I|EM|BR)$/.test(c.tagName) && c.querySelector('b,strong'));
        if (kids.length >= 2) { k.classList.add('ds-gap'); kids.forEach((c, i) => { if (!c.classList.contains('ds-k')) mark(c, i); }); return; }
        const sib = [...k.parentElement.children].filter(isCard); mark(k, Math.max(0, sib.indexOf(k))); });
      (root || document).querySelectorAll('[class*="-sec"],[class*="-box"],[class*="-pan"]').forEach(p => { if (skip(p)) return; for (const c of p.classList) if (/-(sec|box|pan)$/.test(c)) { if (!p.classList.contains('ds-p')) p.classList.add('ds-p'); break; } });
    } finally { busy = false; } }
  function apply(st) { st = st || get(); document.body.classList.remove('ds-elegant', 'ds-soft', 'ds-formal', 'ds-ai', 'ds-ailight'); if (st !== 'classic') { document.body.classList.add('ds-' + st); scan(); } const b = document.querySelector('#dsBtn'); if (b) b.title = 'Dashboard style: ' + (STY.find(x => x[0] === st) || STY[0])[1] + ' — click to change'; }
  function set(st) { try { localStorage.setItem(KEY(), st); } catch (e) {} apply(st); try { sectionToast('🎨 Dashboard style: ' + (STY.find(x => x[0] === st) || STY[0])[1], 'success'); } catch (e) {} }
  /* top-bar button + menu */
  function menu(btn) { let m = document.querySelector('#dsMenu'); if (m) { m.remove(); return; } const cur = get(); m = document.createElement('div'); m.id = 'dsMenu'; m.dataset.nohc = '1';
    const sw = k => k === 'ailight' ? `<span class="sw" style="background:#eef6ff">${[0, 1, 2, 3].map(() => '<i style="background:#fff;border-top:2px solid #06b6d4;box-shadow:0 1px 4px rgba(139,92,246,.35)"></i>').join('')}</span>` : k === 'ai' ? `<span class="sw" style="background:#060a1a">${[0, 1, 2, 3].map(() => '<i style="background:linear-gradient(160deg,#1e2952,#0f172a);border-top:2px solid #22d3ee;box-shadow:0 0 6px rgba(34,211,238,.6)"></i>').join('')}</span>` : k === 'formal' ? `<span class="sw" style="background:#fff;border:1px solid var(--border)">${[0, 1, 2, 3].map(() => '<i style="background:#fff;border-top:3px solid #712c8c;box-shadow:0 1px 2px rgba(0,0,0,.15)"></i>').join('')}</span>` : k === 'elegant' ? `<span class="sw"><i style="background:${G[0]}"></i><i style="background:${G[1]}"></i><i style="background:${G[3]}"></i><i style="background:${G[4]}"></i></span>` : k === 'soft' ? `<span class="sw" style="background:#fff;border:1px solid var(--border)">${C.slice(0, 4).map(c => `<i style="background:#fff;border-top:3px solid ${c};box-shadow:0 1px 3px rgba(0,0,0,.15)"></i>`).join('')}</span>` : `<span class="sw">${[0, 1, 2, 3].map(() => '<i style="background:#fff;border:1px solid #cbd5e1"></i>').join('')}</span>`;
    const nc = nget(); m.innerHTML = (window.FMT ? FMT.menuHtml() : '') + '<div style="font-size:12px;font-weight:700;color:var(--gray-600,#64748b);padding:10px 10px 6px;border-top:1px solid var(--border);margin-top:6px">🎨 Dashboard style — every section</div>' + STY.map(([k, t, d]) => `<button type="button" data-ds="${k}" class="${k === cur ? 'on' : ''}">${sw(k)}<span>${t}${k === cur ? ' ✓' : ''}<small>${d}</small></span></button>`).join('') + '<div style="font-size:12px;font-weight:700;color:var(--gray-600,#64748b);padding:10px 10px 6px;border-top:1px solid var(--border);margin-top:6px">🧭 Side panel & top bar</div>' + NT.map(([k, t, d, c]) => `<button type="button" data-nt="${k}" class="${k === nc ? 'on' : ''}"><span class="sw" style="grid-template-columns:1fr 2fr;background:#e2e8f0"><i style="background:${c[0]};${k === 'pearl' ? 'border:1px solid #cbd5e1' : ''}"></i><i style="background:linear-gradient(90deg,${c.slice(k === 'classic' ? 0 : 1).join(',')})"></i></span><span>${t}${k === nc ? ' ✓' : ''}<small>${d}</small></span></button>`).join('') + (window.PTONE ? PTONE.menuHtml() : '') + (window.SECFX ? SECFX.menuHtml() : '');
    document.body.appendChild(m); const r = btn.getBoundingClientRect(); m.style.top = (r.bottom + 6) + 'px'; m.style.left = Math.max(8, Math.min(innerWidth - m.offsetWidth - 8, r.right - m.offsetWidth)) + 'px';
    m.addEventListener('click', e => { const b = e.target.closest('[data-ds]'); if (b) { set(b.dataset.ds); m.remove(); } const n = e.target.closest('[data-nt]'); if (n) { nset(n.dataset.nt); m.remove(); } const fp = e.target.closest('[data-fmp]'); if (fp && window.FMT) { FMT.set(fp.dataset.fmp); m.remove(); return; } const pt = e.target.closest('[data-pt]'); if (pt && window.PTONE) { PTONE.set(pt.dataset.pt); m.remove(); } const sx = e.target.closest('[data-sfx]'); if (sx && window.SECFX) { SECFX.set(sx.dataset.sfx); m.remove(); } });
    setTimeout(() => document.addEventListener('click', function off(e) { if (!e.target.closest('#dsMenu,#dsBtn')) { const x = document.querySelector('#dsMenu'); if (x) x.remove(); document.removeEventListener('click', off, true); } }, true), 0); }
  function addBtn() { const t = document.querySelector('#themeToggle'); if (!t || document.querySelector('#dsBtn')) return; const b = document.createElement('button'); b.id = 'dsBtn'; b.className = t.className; b.type = 'button'; b.textContent = '🎨'; t.insertAdjacentElement('beforebegin', b); b.addEventListener('click', e => { e.stopPropagation(); menu(b); }); }
  let tm = 0; const mo = new MutationObserver(() => { if (get() === 'classic') return; clearTimeout(tm); tm = setTimeout(() => scan(document.querySelector('.view.active') || document.body), 120); });
  function start() { addBtn(); apply(); napply(); mo.observe(document.body, { childList: true, subtree: true }); }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', start); else start();
  /* the choice is per user: re-apply after sign-in / user switch */
  let lastU = ''; setInterval(() => { const u = (typeof currentUser !== 'undefined' && currentUser && currentUser.username) || ''; if (u !== lastU) { lastU = u; apply(); napply(); } }, 1500);
  window.DSTYLE = { get, set, apply, scan, nget, nset, napply, NT };
})();
/* ---- side panel scroll bar follows the side-panel theme: dark track, gray handle, accent on hover/drag ---- */
(function () { const st = document.createElement('style'); st.id = 'sbScrollCss';
  const T = { '': ['#0a1a38', '#8a9bb5', '#60a5fa'], midnight: ['#0e1630', '#8b95ab', '#8b5cf6'], aurora: ['#231d5e', '#a5a3c7', '#ec4899'], ocean: ['#032833', '#8fb3bb', '#2dd4bf'], sunset: ['#211d1b', '#a8a29e', '#f59e0b'], pearl: ['#e8edf5', '#a3afc2', '#2563eb'] };
  st.textContent = Object.entries(T).map(([k, c]) => `${k ? 'body.nt-' + k + ' ' : ''}.sidebar-nav{--sbT:${c[0]};--sbH:${c[1]};--sbA:${c[2]}}`).join('') + `
.sidebar-nav::-webkit-scrollbar{width:10px;height:10px;display:block}
.sidebar-nav::-webkit-scrollbar-track{background:var(--sbT);border-radius:10px;box-shadow:inset 0 0 0 1px rgba(255,255,255,.04)}
.sidebar-nav::-webkit-scrollbar-thumb{background:var(--sbH);border-radius:10px;border:2px solid var(--sbT);min-height:40px}
.sidebar-nav::-webkit-scrollbar-thumb:hover{background:var(--sbA)}.sidebar-nav::-webkit-scrollbar-thumb:active{background:var(--sbA)}
.sidebar-nav::-webkit-scrollbar-button{display:none;width:0;height:0}.sidebar-nav::-webkit-scrollbar-corner{background:transparent}
@supports not selector(::-webkit-scrollbar){.sidebar-nav{scrollbar-width:thin;scrollbar-color:var(--sbH) var(--sbT)}}`;
  (document.head || document.documentElement).appendChild(st); })();
/* ---- the KPI "hide" ✕ stays visible on coloured / gradient tiles ---- */
(function () { const st = document.createElement('style'); st.id = 'kxFixCss';
  st.textContent = 'html body .kx-wrap>.kx-x.kx-x.kx-x.kx-x,html body button.kx-x.kx-x.kx-x.kx-x{background:rgba(255,255,255,.96)!important;color:#334155!important;-webkit-text-fill-color:#334155!important;border:1px solid rgba(15,23,42,.18)!important;font-size:12px!important;font-weight:800!important;text-shadow:none!important;opacity:1!important;z-index:5;box-shadow:0 2px 6px rgba(15,23,42,.25)!important;align-items:center;justify-content:center}html body .kx-wrap>.kx-x.kx-x.kx-x.kx-x:hover,html body button.kx-x.kx-x.kx-x.kx-x:hover{background:#dc2626!important;color:#fff!important;-webkit-text-fill-color:#fff!important;border-color:#dc2626!important}html body .kx-wrap>.kx-x.kx-x.kx-x.kx-x:before,html body .kx-wrap>.kx-x.kx-x.kx-x.kx-x:after{display:none!important}';
  (document.head || document.documentElement).appendChild(st); })();

/* ---- 🌗 Page brightness — background + form / data sections: Bright · Soft · Dim · Dark · Darker ---- */
(function () { const KEY = () => LS_BASE + '_ptone_' + (((typeof currentUser !== 'undefined' && currentUser && (currentUser.id || currentUser.username)) || 'u'));
  const PT = [['bright', 'Bright', 'white sections on light gray (as today)', ['#f3f2f1', '#ffffff']], ['soft', 'Soft', 'off-white sections, softer background', ['#e6eaf0', '#f6f8fb']], ['dim', 'Dim', 'gray-blue background, muted sections', ['#c4ccd8', '#e2e7ee']], ['dark', 'Dark', 'slate night mode', ['#0f172a', '#1e293b']], ['darker', 'Darker', 'deep black-blue, low glare', ['#05080f', '#0d1424']]];
  const st = document.createElement('style'); st.id = 'ptoneCss';
  st.textContent = `
body.pt-soft:not(.dark){--bg:#e6eaf0;--card:#f6f8fb;--gray-50:#eef1f5;--gray-100:#e8ecf2;--gray-200:#dfe4eb;--border:#d6dce5;--brand-light:#e3ecf9;--topbar-bg:#f6f8fb}
body.pt-soft:not(.dark) input:not([type=checkbox]):not([type=radio]):not([type=range]),body.pt-soft:not(.dark) select,body.pt-soft:not(.dark) textarea,body.pt-soft:not(.dark) .combo-input{background-color:#fdfdfe}
body.pt-dim:not(.dark){--bg:#c4ccd8;--card:#e2e7ee;--gray-50:#d9dfe8;--gray-100:#d2d9e3;--gray-200:#c8d0dc;--gray-300:#aab4c3;--border:#bcc5d2;--brand-light:#d3def0;--topbar-bg:#e2e7ee}
body.pt-dim:not(.dark) input:not([type=checkbox]):not([type=radio]):not([type=range]),body.pt-dim:not(.dark) select,body.pt-dim:not(.dark) textarea,body.pt-dim:not(.dark) .combo-input{background-color:#f1f4f8;border-color:#b3bdcb}
body.pt-dim:not(.dark) table th,body.pt-soft:not(.dark) table th{background-color:var(--gray-100)}
body.pt-dim:not(.dark) .card,body.pt-dim:not(.dark) .sdb-p,body.pt-dim:not(.dark) .sdb-k,body.pt-dim:not(.dark) .dst-win{box-shadow:0 2px 10px -6px rgba(15,23,42,.35)}
body.dark.pt-darker{--bg:#05080f;--card:#0d1424;--gray-50:#0a101d;--gray-100:#111a2c;--gray-200:#1a2438;--gray-300:#2b3850;--border:#1c273b;--topbar-bg:#0d1424;--brand-light:#13243f}
body.dark.pt-darker input:not([type=checkbox]):not([type=radio]):not([type=range]),body.dark.pt-darker select,body.dark.pt-darker textarea,body.dark.pt-darker .combo-input{background:#070b14!important;border-color:#26324a}
body.pt-soft:not(.dark) .dst-bg,body.pt-dim:not(.dark) .dst-bg{background:linear-gradient(180deg,rgba(var(--dvt),.12),rgba(var(--dvt),.04) 320px)}
body.dark .sdb-k,body.dark .sdb-p,body.dark .sdb-go button:not(.main){background:var(--card)!important}
#dsMenu .pt-sw{width:46px;height:28px;border-radius:8px;flex:none;padding:5px 6px;box-sizing:border-box;border:1px solid rgba(100,116,139,.35)}#dsMenu .pt-sw i{display:block;height:100%;border-radius:4px}`;
  (document.head || document.documentElement).appendChild(st);
  const get = () => { try { return localStorage.getItem(KEY()) || ''; } catch (e) { return ''; } };
  let busy = false;
  function apply(t) { const b = document.body; if (!b || !t) return; busy = true; try { b.classList.remove('pt-soft', 'pt-dim', 'pt-darker'); const dk = t === 'dark' || t === 'darker';
      if (dk !== b.classList.contains('dark')) { if (typeof applyTheme === 'function') applyTheme(dk ? 'dark' : 'light'); else b.classList.toggle('dark', dk); }
      if (t === 'soft' || t === 'dim') b.classList.add('pt-' + t); if (t === 'darker') b.classList.add('pt-darker'); } finally { setTimeout(() => { busy = false; }, 0); } }
  function set(t) { try { localStorage.setItem(KEY(), t); } catch (e) {} apply(t); try { sectionToast('🌗 Page brightness: ' + (PT.find(x => x[0] === t) || PT[0])[1], 'success'); } catch (e) {} }
  const cur = () => get() || (document.body.classList.contains('dark') ? 'dark' : 'bright');
  const menuHtml = () => { const c = cur(); return '<div style="font-size:12px;font-weight:700;color:var(--gray-600,#64748b);padding:10px 10px 6px;border-top:1px solid var(--border);margin-top:6px">🌗 Page brightness — background & data sections</div>' + PT.map(([k, t, d, c2]) => `<button type="button" data-pt="${k}" class="${k === c ? 'on' : ''}"><span class="pt-sw" style="background:${c2[0]}"><i style="background:${c2[1]}"></i></span><span>${t}${k === c ? ' ✓' : ''}<small>${d}</small></span></button>`).join(''); };
  /* the 🌙 / ☀ button still works: switching it changes the brightness choice to match */
  new MutationObserver(() => { if (busy) return; const t = get(), dk = document.body.classList.contains('dark'); if (dk && (document.body.classList.contains('pt-soft') || document.body.classList.contains('pt-dim'))) document.body.classList.remove('pt-soft', 'pt-dim'); if (!t) return; if (dk && (t === 'bright' || t === 'soft' || t === 'dim')) { try { localStorage.setItem(KEY(), 'dark'); } catch (e) {} document.body.classList.remove('pt-soft', 'pt-dim'); } else if (!dk && (t === 'dark' || t === 'darker')) { try { localStorage.setItem(KEY(), 'bright'); } catch (e) {} document.body.classList.remove('pt-darker'); } }).observe(document.body || document.documentElement, { attributes: true, attributeFilter: ['class'] });
  const boot = () => apply(get()); if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', () => setTimeout(boot, 50)); else setTimeout(boot, 50);
  let lastU = ''; setInterval(() => { const u = KEY(); if (u !== lastU) { lastU = u; boot(); } }, 1500);
  window.PTONE = { set, apply, get: cur, menuHtml, PT };
})();
(function () { const s = document.createElement('style'); s.textContent = '#dsMenu{max-height:calc(100vh - 80px);overflow:auto;overscroll-behavior:contain}'; (document.head || document.documentElement).appendChild(s); })();
/* ============================================================
   🏛 FORMAL THEMES (NFPC colour guidelines: purple #712C8C · green #70B335) — added next to the previous looks
   A · NFPC Corporate · B · NFPC Light · C · Corporate Navy · D · Graphite  — one click sets the side panel & top bar,
   the "Formal" card style (white cards, one brand colour), the button / tab accent and a soft page background.
   "Previous look" puts back what the user had before. NFPC Corporate is the default once for every user.
   ============================================================ */
(function () {
  const U = () => (((typeof currentUser !== 'undefined' && currentUser && currentUser.username) || 'all').toLowerCase());
  const K = { snap: () => LS_BASE + '_fm_prev_' + U(), init: () => LS_BASE + '_fm_v1_' + U(), cur: () => LS_BASE + '_fm_cur_' + U(), acc: LS_BASE + '_accent' };
  const P = [['nfpc', 'A · NFPC Corporate', 'deep NFPC purple, green for good status', 'nfpc', ['#3a1450', '#712c8c', '#70b335']], ['nfpclight', 'B · NFPC Light', 'white panel, purple text — calmest', 'nfpc', ['#ffffff', '#712c8c', '#70b335']], ['corporate', 'C · Corporate Navy', 'navy, one accent, green for good', 'navy', ['#13294b', '#1f4e8c', '#70b335']], ['graphite', 'D · Graphite', 'charcoal & gray, NFPC purple accent', 'nfpc', ['#1f2329', '#475569', '#712c8c']], ['ai', '🤖 AI theme · dark', 'deep space, glass cards, cyan → violet glow', 'navy', ['#060a1a', '#22d3ee', '#a855f7']], ['ailight', '🤖 AI theme · light', 'bright glass, cyan → violet accents', 'blue', ['#f8fbff', '#06b6d4', '#8b5cf6']]];
  const ls = { g: k => { try { return localStorage.getItem(k); } catch (e) { return null; } }, s: (k, v) => { try { v == null ? localStorage.removeItem(k) : localStorage.setItem(k, v); } catch (e) {} } };
  const css = document.createElement('style'); css.id = 'fmCss';
  const side = (n, bg, txt, act, actTxt, bar, lab, hov, top, topTxt, btn, ban) => `
body.nt-${n} .sidebar{background:${bg}!important}
body.nt-${n} .sidebar .nav-item{color:${txt}!important}body.nt-${n} .sidebar .nav-item:hover{background:${hov}!important;transform:none!important}
body.nt-${n} .sidebar .nav-item.active{background:${act}!important;color:${actTxt}!important;box-shadow:none!important;border-left:3px solid ${bar}!important;border-radius:6px!important}body.nt-${n} .sidebar .nav-item.active *{color:${actTxt}!important}
body.nt-${n} .sidebar .nav-section-label,body.nt-${n} .sidebar .nav-group-head,body.nt-${n} .sidebar .nav-group-head *{color:${lab}!important}
body.nt-${n} .sidebar .nav-sub-head{background:${hov}!important;border-left-color:${bar}!important}
body.nt-${n} .topbar{background:${top}!important;box-shadow:0 1px 0 rgba(15,23,42,.08)!important}body.nt-${n} .topbar .topbar-title,body.nt-${n} .topbar .topbar-title *{color:${topTxt}!important}body.nt-${n} .topbar .topbar-sub{color:${topTxt}!important;opacity:.8}
body.nt-${n} .topbar .icon-btn{${btn}}body.nt-${n} .topbar .token-pill:not(.ok):not(.throttled){${btn}}
body.nt-${n} #view-home .hm-ban{background:${ban}!important}`;
  css.textContent = side('nfpc', 'linear-gradient(180deg,#3a1450,#4a1c63)', '#efe4f5', '#712c8c', '#fff', '#70b335', '#cfa8e0', 'rgba(255,255,255,.08)', 'linear-gradient(90deg,#4a1c63,#712c8c)', '#fff', 'background:rgba(255,255,255,.12)!important;border:1px solid rgba(255,255,255,.3)!important;color:#fff!important', 'linear-gradient(120deg,#3a1450,#712c8c)')
    + side('nfpclight', '#ffffff', '#3a1450', '#f3e8f8', '#712c8c', '#712c8c', '#712c8c', '#f7f0fa', '#ffffff', '#3a1450', 'background:#fff!important;border:1px solid #d9c7e3!important;color:#3a1450!important', 'linear-gradient(120deg,#4a1c63,#712c8c)')
    + side('corporate', '#13294b', '#dbe4f0', '#1f4e8c', '#fff', '#70b335', '#9fb3cf', 'rgba(255,255,255,.07)', '#1b365d', '#fff', 'background:rgba(255,255,255,.1)!important;border:1px solid rgba(255,255,255,.28)!important;color:#fff!important', 'linear-gradient(120deg,#13294b,#1f4e8c)')
    + side('graphite', '#1f2329', '#e5e7eb', '#374151', '#fff', '#712c8c', '#9ca3af', 'rgba(255,255,255,.06)', '#2b3038', '#fff', 'background:rgba(255,255,255,.08)!important;border:1px solid rgba(255,255,255,.22)!important;color:#fff!important', 'linear-gradient(120deg,#2b3038,#475569)') + `
body.nt-nfpclight .sidebar{border-right:1px solid #e9e1ee}body.nt-nfpclight .sidebar,body.nt-nfpclight .sidebar *:not(.nav-badge):not([class*="badge"]):not(.nav-item.active):not(.nav-item.active *){color:#3a1450!important}body.nt-nfpclight .sidebar .nav-section-label,body.nt-nfpclight .sidebar .nav-group-head,body.nt-nfpclight .sidebar .nav-group-head *{color:#712c8c!important}
body.nt-nfpclight .sidebar .sidebar-brand img,body.nt-nfpclight .sidebar .sidebar-header img{filter:none}body.nt-nfpclight .sidebar .sidebar-header,body.nt-nfpclight .sidebar .sidebar-footer{border-color:#eee6f2!important}
body.nt-nfpclight .sidebar button,body.nt-nfpclight .sidebar input,body.nt-nfpclight .sidebar select{background:#fff!important;border-color:#d9c7e3!important;color:#3a1450!important}
body.nt-nfpclight .topbar{border-bottom:3px solid transparent!important;border-image:linear-gradient(90deg,#712c8c,#70b335) 1!important}
body.nt-nfpclight .sidebar-nav{--sbT:#f3eef6;--sbH:#c9b3d6;--sbA:#712c8c}body.nt-nfpc .sidebar-nav{--sbT:#2e0f40;--sbH:#a98bb8;--sbA:#70b335}body.nt-corporate .sidebar-nav{--sbT:#0e203d;--sbH:#8a9bb5;--sbA:#70b335}body.nt-graphite .sidebar-nav{--sbT:#17191e;--sbH:#8b9099;--sbA:#712c8c}
/* brand colours used by the Formal card style and the division dashboards */
body{--fm1:#13294b;--fm2:#1f4e8c;--fm3:#94a3b8;--fmL:#70b335;--fmT:31,78,140}
body.nt-nfpc,body.nt-nfpclight{--fm1:#4a1c63;--fm2:#712c8c;--fm3:#70b335;--fmL:#70b335;--fmT:113,44,140}
body.nt-graphite{--fm1:#2b3038;--fm2:#475569;--fm3:#712c8c;--fmL:#712c8c;--fmT:71,85,105}
/* ---- Formal card style ---- */
body.ds-formal .ds-k{background:var(--card,#fff)!important;background-image:none!important;border:1px solid var(--border)!important;border-top:3px solid var(--fm2)!important;border-radius:10px!important;box-shadow:0 1px 3px rgba(15,23,42,.08)!important;transform:none!important}
body.ds-formal .ds-k,body.ds-formal .ds-k *:not(.ds-keep):not(.kx-x):not([class*="pill"]):not([class*="badge"]){color:#475569!important;text-shadow:none!important}
body.ds-formal .ds-k b,body.ds-formal .ds-k strong,body.ds-formal .ds-k b *,body.ds-formal .ds-k strong *{color:var(--fm1)!important}
body.ds-formal .ds-k::after{display:none!important}body.ds-formal .ds-k svg:not(.ds-keep) *{opacity:.8}
body.ds-formal .ds-k [class*="bar"]:not(b){background:rgba(var(--fmT),.14)!important}body.ds-formal .ds-k [class*="bar"] i{background:var(--fm2)!important}
body.dark.ds-formal .ds-k,body.dark.ds-formal .ds-k *:not(.ds-keep):not(.kx-x):not([class*="pill"]):not([class*="badge"]){color:#cbd5e1!important}body.dark.ds-formal .ds-k b,body.dark.ds-formal .ds-k strong{color:#fff!important}
body.ds-formal #view-home .hm-tile.ds-k,body.ds-formal #view-home .hm-tile.ds-k:hover{background:var(--card,#fff)!important;border:1px solid var(--border)!important;border-top:3px solid var(--fm2)!important}
body.ds-formal .ds-p{border-radius:12px!important;box-shadow:0 1px 4px rgba(15,23,42,.08)!important}body.ds-formal .ds-gap{gap:12px!important}
/* division dashboards: one brand colour instead of a colour per division */
body.ds-formal [data-dv]{--dv1:var(--fm1)!important;--dv2:var(--fm2)!important;--dvt:var(--fmT)!important;--sdb2:var(--fm3);--sdbp0:var(--fm2);--sdbp1:var(--fm3);--sdbp2:#94a3b8;--sdbp3:var(--fm1);--sdbp4:#cbd5e1;--sdbp5:#64748b;--sdbp6:#e2e8f0}
body.ds-formal .dst-hero{background:linear-gradient(120deg,var(--fm1),var(--fm2))!important;border-bottom:3px solid var(--fmL)!important;box-shadow:0 4px 12px -8px rgba(15,23,42,.5)!important}
body.ds-formal .dst-wh{background:linear-gradient(120deg,var(--fm1),var(--fm2))!important;border-bottom:3px solid var(--fmL)}
body.ds-formal .sdb-k{border-color:var(--border)!important;box-shadow:0 1px 3px rgba(15,23,42,.08)!important}body.ds-formal .sdb-k i{opacity:.22;filter:grayscale(1)}
body.ds-formal .sdb-k.g b{color:#2f7d32!important}body.ds-formal .sdb-k.r b{color:#b42318!important}body.ds-formal .sdb-k.o b{color:#a15c07!important}
body.ds-formal .dst-bg{background:linear-gradient(180deg,rgba(var(--fmT),.06),transparent 300px)}
#dsMenu .fm-sw{width:46px;height:28px;border-radius:7px;flex:none;display:grid;grid-template-columns:1fr 2fr;overflow:hidden;border:1px solid rgba(100,116,139,.35)}#dsMenu .fm-sw i{display:block}#dsMenu .fm-sw i:last-child{border-bottom:4px solid var(--l)}`;
  (document.head || document.documentElement).appendChild(css);
  const cur = () => ls.g(K.cur()) || '';
  function snap() { if (ls.g(K.snap())) return; ls.s(K.snap(), JSON.stringify({ ds: DSTYLE.get(), nt: DSTYLE.nget(), acc: ls.g(K.acc), pt: window.PTONE ? PTONE.get() : '' })); }
  function set(id, quiet) { const D = window.DSTYLE; if (!D) return;
    if (id === 'prev') { let z = null; try { z = JSON.parse(ls.g(K.snap()) || 'null'); } catch (e) {} z = z || { ds: 'classic', nt: 'classic', acc: null, pt: 'bright' }; D.set(z.ds || 'classic'); D.nset(z.nt || 'classic'); ls.s(K.acc, z.acc); try { accentRefresh(); } catch (e) {} if (window.PTONE && z.pt) PTONE.set(z.pt); ls.s(K.cur(), 'prev'); if (!quiet) try { sectionToast('🎨 Previous look restored', 'success'); } catch (e) {} return; }
    const p = P.find(x => x[0] === id); if (!p) return; snap(); D.set(id === 'ai' || id === 'ailight' ? id : 'formal'); D.nset(p[0]); ls.s(K.acc, p[3]); try { accentRefresh(); } catch (e) {} if (window.PTONE) { if (id === 'ai') PTONE.set('darker'); else if (id === 'ailight') PTONE.set('bright'); else if (PTONE.get() === 'darker' && cur() === 'ai') PTONE.set('soft'); else if (PTONE.get() !== 'dark' && PTONE.get() !== 'darker') PTONE.set('soft'); } ls.s(K.cur(), id);
    if (!quiet) try { sectionToast('🎨 Theme: ' + p[1], 'success'); } catch (e) {} }
  const menuHtml = () => { const c = cur(); return '<div style="font-size:12px;font-weight:700;color:var(--gray-600,#64748b);padding:4px 10px 6px">🏛 Themes — NFPC formal & AI</div>' + P.map(([k, t, d, , c3]) => `<button type="button" data-fmp="${k}" class="${k === c ? 'on' : ''}"><span class="fm-sw" style="--l:${c3[2] || c3[1]}"><i style="background:${c3[0]}${c3[0] === '#ffffff' ? ';border-right:1px solid #e5e7eb' : ''}"></i><i style="background:#f5f5f7;border-top:6px solid ${c3[1]}"></i></span><span>${t}${k === c ? ' ✓' : ''}<small>${d}</small></span></button>`).join('') + `<button type="button" data-fmp="prev" class="${c === 'prev' ? 'on' : ''}"><span class="fm-sw" style="--l:#f59e0b"><i style="background:linear-gradient(180deg,#0f2347,#1e3a8a)"></i><i style="background:linear-gradient(90deg,#2563eb,#10b981,#f97316,#8b5cf6)"></i></span><span>Previous look${c === 'prev' ? ' ✓' : ''}<small>the colourful look you had before</small></span></button>`; };
  /* default once for every user: NFPC Corporate (the previous look stays one click away) */
  function boot() { if (!window.DSTYLE || typeof currentUser === 'undefined' || !currentUser) return; if (ls.g(K.init())) return; ls.s(K.init(), '1'); set('nfpc', true); }
  /* NFPC Light: the side panel is white, so it shows the purple NFPC logo instead of the white one */
  function logo() { const on = document.body.classList.contains('nt-nfpclight') || document.body.classList.contains('nt-ailight'); let L = '', LD = ''; try { L = NFPC_LOGO; LD = NFPC_LOGO_DARK; } catch (e) { return; }
    document.querySelectorAll('.sidebar img').forEach(im => { if (on) { if (im.src === LD) { im.dataset.fmOrig = LD; im.src = L; } } else if (im.dataset.fmOrig) { im.src = im.dataset.fmOrig; delete im.dataset.fmOrig; } }); }
  new MutationObserver(logo).observe(document.body, { attributes: true, attributeFilter: ['class'] }); setInterval(logo, 2000);
  setInterval(boot, 1500); setTimeout(boot, 600);
  window.FMT = { set, menuHtml, P };
})();

/* ============================================================
   🤖 AI THEME — deep-space background with soft neon glows, glass cards, cyan → violet → pink accents
   (🎨 → Themes → 🤖 AI theme · or pick "AI neural" side panel + "AI glass" cards separately)
   ============================================================ */
(function () { const st = document.createElement('style'); st.id = 'aiThemeCss';
  st.textContent = `
@keyframes aiFlow{0%{background-position:0% 50%}100%{background-position:200% 50%}}
@keyframes aiPulse{0%,100%{box-shadow:0 0 0 1px rgba(34,211,238,.25),0 0 18px -6px rgba(34,211,238,.6)}50%{box-shadow:0 0 0 1px rgba(168,85,247,.35),0 0 22px -6px rgba(168,85,247,.7)}}
body.nt-ai .sidebar{background:radial-gradient(circle at 0% 0%,rgba(34,211,238,.14),transparent 45%),radial-gradient(circle at 100% 100%,rgba(168,85,247,.16),transparent 50%),linear-gradient(180deg,#060a1a 0%,#0a0f2c 60%,#110a2b 100%)!important;border-right:1px solid rgba(56,189,248,.18)!important}
body.nt-ai .sidebar .nav-item{color:#c7d2fe!important}body.nt-ai .sidebar .nav-item:hover{background:rgba(56,189,248,.08)!important}
body.nt-ai .sidebar .nav-item.active{background:linear-gradient(90deg,rgba(34,211,238,.24),rgba(168,85,247,.24))!important;color:#fff!important;border-left:3px solid #22d3ee!important;box-shadow:0 0 20px -6px rgba(34,211,238,.7)!important;border-radius:8px!important}
body.nt-ai .sidebar .nav-section-label,body.nt-ai .sidebar .nav-group-head,body.nt-ai .sidebar .nav-group-head *{color:#67e8f9!important;letter-spacing:.6px}
body.nt-ai .sidebar .nav-sub-head{background:rgba(56,189,248,.07)!important;border-left-color:#a855f7!important;color:#e0e7ff!important}
body.nt-ai .sidebar-nav{--sbT:#070b1f;--sbH:#3b4a7a;--sbA:#22d3ee}
body.nt-ai .topbar{background:rgba(7,11,30,.88)!important;backdrop-filter:blur(10px);border-bottom:2px solid transparent!important;border-image:linear-gradient(90deg,#22d3ee,#a855f7,#ec4899,#22d3ee) 1!important;box-shadow:0 10px 30px -18px rgba(34,211,238,.6)!important}
body.nt-ai .topbar .topbar-title,body.nt-ai .topbar .topbar-title *{color:#e0f2fe!important}body.nt-ai .topbar .topbar-sub{color:#93c5fd!important}
body.nt-ai .topbar .icon-btn,body.nt-ai .topbar .token-pill:not(.ok):not(.throttled){background:rgba(56,189,248,.08)!important;border:1px solid rgba(56,189,248,.35)!important;color:#e0f2fe!important}
body.nt-ai .topbar .icon-btn:hover{box-shadow:0 0 14px -2px rgba(34,211,238,.7)!important;border-color:#22d3ee!important}
body.nt-ai #view-home .hm-ban{background:radial-gradient(circle at 85% -20%,rgba(168,85,247,.45) 0,transparent 45%),radial-gradient(circle at 10% 120%,rgba(34,211,238,.35) 0,transparent 45%),linear-gradient(120deg,#070b1f,#1e1b4b 55%,#0e3a52)!important;border:1px solid rgba(56,189,248,.3)}
body.nt-ai.dark{--bg:#050816;--card:#0b1226;--gray-50:#0a1022;--gray-100:#10182f;--gray-200:#1a2440;--gray-300:#2a3658;--border:#1d2a4a;--brand:#38bdf8;--brand-dark:#0ea5e9;--brand-light:rgba(56,189,248,.12);--topbar-bg:#070b1e;
  background:radial-gradient(circle at 15% 0%,rgba(34,211,238,.10),transparent 35%),radial-gradient(circle at 95% 25%,rgba(168,85,247,.12),transparent 40%),radial-gradient(circle at 50% 110%,rgba(236,72,153,.08),transparent 40%),linear-gradient(rgba(56,189,248,.035) 1px,transparent 1px) 0 0/34px 34px,linear-gradient(90deg,rgba(56,189,248,.035) 1px,transparent 1px) 0 0/34px 34px,#050816!important}
body.nt-ai.dark .card{background:rgba(11,18,38,.86)!important;border:1px solid rgba(56,189,248,.16)!important;box-shadow:0 18px 40px -26px rgba(34,211,238,.45)!important;backdrop-filter:blur(6px)}
body.nt-ai.dark button.primary,body.nt-ai.dark .btn-primary{background:linear-gradient(90deg,#0891b2,#7c3aed)!important;border:0!important;color:#fff!important;box-shadow:0 6px 18px -8px rgba(124,58,237,.8)}
/* ---- AI glass cards ---- */
body.ds-ai .ds-k{position:relative;overflow:hidden;background:linear-gradient(160deg,rgba(30,41,82,.92),rgba(11,17,38,.96))!important;border:1px solid rgba(56,189,248,.28)!important;border-radius:14px!important;box-shadow:inset 0 0 0 1px rgba(168,85,247,.08),0 12px 30px -16px rgba(34,211,238,.55)!important;transition:transform .15s,box-shadow .15s}
body.ds-ai .ds-k:hover{transform:translateY(-2px);animation:aiPulse 2.4s ease-in-out infinite}
body.ds-ai .ds-k::after{content:''!important;display:block!important;position:absolute;left:0;right:0;top:0;height:2px;width:auto;border-radius:0;background:linear-gradient(90deg,#22d3ee,#a855f7,#ec4899,#22d3ee)!important;background-size:200% 100%!important;animation:aiFlow 6s linear infinite;pointer-events:none}
body.ds-ai .ds-k,body.ds-ai .ds-k *:not(.ds-keep):not(.kx-x):not([class*="pill"]):not([class*="badge"]){color:#cbd5e1!important;text-shadow:none!important}
body.ds-ai .ds-k b,body.ds-ai .ds-k strong{background:linear-gradient(90deg,#67e8f9,#c084fc)!important;-webkit-background-clip:text!important;background-clip:text!important;-webkit-text-fill-color:transparent!important;color:transparent!important}
body.ds-ai .ds-k b *,body.ds-ai .ds-k strong *{-webkit-text-fill-color:currentColor}
body.ds-ai .ds-k .sdb-pill{background:rgba(56,189,248,.12)!important;border:1px solid rgba(56,189,248,.3)}body.ds-ai .ds-k .sdb-pill.g{color:#4ade80!important}body.ds-ai .ds-k .sdb-pill.r{color:#fb7185!important}body.ds-ai .ds-k .sdb-pill.o{color:#fbbf24!important}body.ds-ai .ds-k .sdb-pill.b{color:#93c5fd!important}
body.ds-ai .ds-k [class*="bar"]:not(b){background:rgba(56,189,248,.14)!important}body.ds-ai .ds-k [class*="bar"] i{background:linear-gradient(90deg,#22d3ee,#a855f7)!important}
body.ds-ai #view-home .hm-tile.ds-k,body.ds-ai #view-home .hm-tile.ds-k:hover{background:linear-gradient(160deg,rgba(30,41,82,.92),rgba(11,17,38,.96))!important;border:1px solid rgba(56,189,248,.28)!important}
body.ds-ai .ds-p,body.ds-ai .sdb-p{background:rgba(11,18,38,.9)!important;border:1px solid rgba(56,189,248,.18)!important;border-radius:14px!important;box-shadow:0 14px 34px -22px rgba(34,211,238,.5)!important}
body.ds-ai .ds-gap{gap:12px!important}
/* division dashboards in AI */
body.ds-ai [data-dv]{--dv1:#22d3ee!important;--dv2:#a855f7!important;--dvt:56,189,248!important;--sdb2:#ec4899;--sdbp0:#22d3ee;--sdbp1:#a855f7;--sdbp2:#ec4899;--sdbp3:#38bdf8;--sdbp4:#818cf8;--sdbp5:#2dd4bf;--sdbp6:#64748b}
body.ds-ai .dst-bg{background:transparent!important;border:1px solid rgba(56,189,248,.16)!important}
body.ds-ai .dst-hero,body.ds-ai .dst-wh{color:#fff!important;background:radial-gradient(circle at 90% -40%,rgba(168,85,247,.55),transparent 50%),radial-gradient(circle at 0% 140%,rgba(34,211,238,.45),transparent 50%),linear-gradient(120deg,#070b1f,#1e1b4b 60%,#0b2a40)!important;border:1px solid rgba(56,189,248,.35)!important;box-shadow:0 0 30px -12px rgba(34,211,238,.7)!important}
body.ds-ai .dst-hero::after{content:'';position:absolute;left:0;right:0;bottom:0;height:2px;background:linear-gradient(90deg,#22d3ee,#a855f7,#ec4899,#22d3ee);background-size:200% 100%;animation:aiFlow 6s linear infinite}
body.ds-ai .dst-hero .ic{background:rgba(56,189,248,.14)!important;box-shadow:0 0 18px -4px rgba(34,211,238,.8)}body.ds-ai .dst-hero .hint{background:rgba(56,189,248,.14)!important;color:#e0f2fe!important}body.ds-ai .dst-hero small,body.ds-ai .dst-hero .tm{color:#bae6fd!important;opacity:1}body.ds-ai .dst-hero .tm b{color:#fff!important}
body.ds-ai .sdb-go button{background:rgba(11,18,38,.9)!important;color:#bae6fd!important;border:1px solid rgba(56,189,248,.35)!important}body.ds-ai .sdb-go button.main,body.ds-ai .sdb-go button:hover{background:linear-gradient(90deg,#0891b2,#7c3aed)!important;color:#fff!important;border-color:transparent!important;box-shadow:0 0 16px -4px rgba(124,58,237,.8)!important}
body.ds-ai .sdb-fb{background:rgba(11,18,38,.9)!important;border-color:rgba(56,189,248,.22)!important}body.ds-ai .sdb-p h4{color:#67e8f9!important}
body.ds-ai .sdb-tb>div.h>span{background:rgba(56,189,248,.1)!important;color:#bae6fd!important}
body.ds-ai #dsMenu,body.nt-ai #tbmPanel{box-shadow:0 0 0 1px rgba(56,189,248,.3),0 24px 50px -20px rgba(34,211,238,.5)!important}`;
  (document.head || document.documentElement).appendChild(st); })();

/* ============================================================
   🤖 AI theme · LIGHT — bright background with faint cyan / violet glows and grid, white glass cards with a flowing
   cyan → violet → pink line, gradient numbers; white glass side panel & top bar
   ============================================================ */
(function () { const st = document.createElement('style'); st.id = 'aiLightCss';
  st.textContent = `
body.nt-ailight .sidebar{background:radial-gradient(circle at 0% 0%,rgba(6,182,212,.10),transparent 45%),radial-gradient(circle at 100% 100%,rgba(139,92,246,.12),transparent 50%),linear-gradient(180deg,#ffffff,#f4f8ff)!important;border-right:1px solid #dbe7f5!important}
body.nt-ailight .sidebar,body.nt-ailight .sidebar *:not(.nav-badge):not([class*="badge"]):not(.nav-item.active):not(.nav-item.active *){color:#1e293b!important}
body.nt-ailight .sidebar .nav-item:hover{background:rgba(6,182,212,.08)!important}
body.nt-ailight .sidebar .nav-item.active{background:linear-gradient(90deg,#06b6d4,#8b5cf6)!important;color:#fff!important;border-left:0!important;box-shadow:0 8px 20px -10px rgba(139,92,246,.8)!important;border-radius:9px!important}body.nt-ailight .sidebar .nav-item.active *{color:#fff!important}
body.nt-ailight .sidebar .nav-section-label,body.nt-ailight .sidebar .nav-group-head,body.nt-ailight .sidebar .nav-group-head *{color:#0e7490!important;letter-spacing:.6px}
body.nt-ailight .sidebar .nav-sub-head{background:rgba(6,182,212,.07)!important;border-left-color:#8b5cf6!important}
body.nt-ailight .sidebar button,body.nt-ailight .sidebar input,body.nt-ailight .sidebar select{background:#fff!important;border-color:#cfe0f2!important}
body.nt-ailight .sidebar .sidebar-header,body.nt-ailight .sidebar .sidebar-footer{border-color:#e2ecf7!important}
body.nt-ailight .sidebar-nav{--sbT:#eef5fc;--sbH:#b7c8de;--sbA:#8b5cf6}
body.nt-ailight .topbar{background:rgba(255,255,255,.86)!important;backdrop-filter:blur(10px);color:#0f172a!important;border-bottom:2px solid transparent!important;border-image:linear-gradient(90deg,#06b6d4,#8b5cf6,#ec4899,#06b6d4) 1!important;box-shadow:0 10px 30px -22px rgba(139,92,246,.6)!important}
body.nt-ailight .topbar .topbar-title,body.nt-ailight .topbar .topbar-title *{color:#0f172a!important}body.nt-ailight .topbar .topbar-sub{color:#475569!important}
body.nt-ailight .topbar .icon-btn,body.nt-ailight .topbar .token-pill:not(.ok):not(.throttled){background:#fff!important;border:1px solid #c7d7ee!important;color:#1e293b!important}
body.nt-ailight .topbar .icon-btn:hover{border-color:#8b5cf6!important;box-shadow:0 0 14px -4px rgba(139,92,246,.7)!important}
body.nt-ailight #view-home .hm-ban{background:radial-gradient(circle at 85% -20%,rgba(236,72,153,.35) 0,transparent 45%),radial-gradient(circle at 10% 120%,rgba(34,211,238,.45) 0,transparent 45%),linear-gradient(120deg,#0891b2,#6d28d9)!important}
body.nt-ailight:not(.dark){--bg:#f5f8fd;--card:#ffffff;--border:#dfe8f4;--brand:#0891b2;--brand-dark:#0e7490;--brand-light:#e6f7fb;
  background:radial-gradient(circle at 12% 0%,rgba(6,182,212,.10),transparent 35%),radial-gradient(circle at 95% 20%,rgba(139,92,246,.10),transparent 40%),radial-gradient(circle at 50% 110%,rgba(236,72,153,.06),transparent 40%),linear-gradient(rgba(99,102,241,.045) 1px,transparent 1px) 0 0/34px 34px,linear-gradient(90deg,rgba(99,102,241,.045) 1px,transparent 1px) 0 0/34px 34px,#f5f8fd!important}
body.nt-ailight:not(.dark) .card{background:rgba(255,255,255,.88)!important;border:1px solid #e1eaf6!important;box-shadow:0 18px 40px -30px rgba(99,102,241,.55)!important;backdrop-filter:blur(6px)}
body.nt-ailight:not(.dark) button.primary,body.nt-ailight:not(.dark) .btn-primary{background:linear-gradient(90deg,#06b6d4,#8b5cf6)!important;border:0!important;color:#fff!important;box-shadow:0 6px 18px -8px rgba(139,92,246,.8)}
/* ---- AI light cards ---- */
body.ds-ailight .ds-k{position:relative;overflow:hidden;background:linear-gradient(160deg,#ffffff,#f6f9ff)!important;border:1px solid #dde7f5!important;border-radius:14px!important;box-shadow:0 12px 28px -20px rgba(99,102,241,.65)!important;transition:transform .15s,box-shadow .15s}
body.ds-ailight .ds-k:hover{transform:translateY(-2px);box-shadow:0 0 0 1px rgba(139,92,246,.35),0 16px 30px -18px rgba(139,92,246,.7)!important}
body.ds-ailight .ds-k::after{content:''!important;display:block!important;position:absolute;left:0;right:0;top:0;height:3px;width:auto;border-radius:0;background:linear-gradient(90deg,#06b6d4,#8b5cf6,#ec4899,#06b6d4)!important;background-size:200% 100%!important;animation:aiFlow 6s linear infinite;pointer-events:none}
body.ds-ailight .ds-k,body.ds-ailight .ds-k *:not(.ds-keep):not(.kx-x):not([class*="pill"]):not([class*="badge"]){color:#475569!important;text-shadow:none!important}
body.ds-ailight .ds-k b,body.ds-ailight .ds-k strong{background:linear-gradient(90deg,#0891b2,#7c3aed)!important;-webkit-background-clip:text!important;background-clip:text!important;-webkit-text-fill-color:transparent!important;color:transparent!important}
body.ds-ailight .ds-k b *,body.ds-ailight .ds-k strong *{-webkit-text-fill-color:currentColor}
body.ds-ailight .ds-k [class*="bar"]:not(b){background:#e6eef9!important}body.ds-ailight .ds-k [class*="bar"] i{background:linear-gradient(90deg,#06b6d4,#8b5cf6)!important}
body.ds-ailight #view-home .hm-tile.ds-k,body.ds-ailight #view-home .hm-tile.ds-k:hover{background:linear-gradient(160deg,#ffffff,#f6f9ff)!important;border:1px solid #dde7f5!important}
body.ds-ailight .ds-p,body.ds-ailight .sdb-p{background:rgba(255,255,255,.92)!important;border:1px solid #e1eaf6!important;border-radius:14px!important;box-shadow:0 14px 32px -26px rgba(99,102,241,.6)!important}
body.ds-ailight .ds-gap{gap:12px!important}
body.ds-ailight [data-dv]{--dv1:#0e7490!important;--dv2:#7c3aed!important;--dvt:99,102,241!important;--sdb2:#ec4899;--sdbp0:#06b6d4;--sdbp1:#8b5cf6;--sdbp2:#ec4899;--sdbp3:#3b82f6;--sdbp4:#a78bfa;--sdbp5:#14b8a6;--sdbp6:#94a3b8}
body.ds-ailight .dst-bg{background:transparent!important;border:1px solid #e1eaf6!important}
body.ds-ailight .dst-hero,body.ds-ailight .dst-wh{color:#fff!important;background:radial-gradient(circle at 90% -40%,rgba(236,72,153,.45),transparent 50%),radial-gradient(circle at 0% 140%,rgba(34,211,238,.55),transparent 50%),linear-gradient(120deg,#0891b2,#6d28d9)!important;border:0!important;box-shadow:0 16px 34px -18px rgba(109,40,217,.7)!important}
body.ds-ailight .dst-hero::after{content:'';position:absolute;left:0;right:0;bottom:0;height:3px;background:linear-gradient(90deg,#a5f3fc,#f0abfc,#fbcfe8,#a5f3fc);background-size:200% 100%;animation:aiFlow 6s linear infinite}
body.ds-ailight .dst-hero .ic{background:rgba(255,255,255,.2)!important}body.ds-ailight .dst-hero .hint{background:rgba(255,255,255,.18)!important;color:#fff!important}
body.ds-ailight .sdb-go button{background:#fff!important;color:#0e7490!important;border:1px solid #c7d7ee!important}body.ds-ailight .sdb-go button.main,body.ds-ailight .sdb-go button:hover{background:linear-gradient(90deg,#06b6d4,#8b5cf6)!important;color:#fff!important;border-color:transparent!important;box-shadow:0 6px 16px -8px rgba(139,92,246,.8)!important}
body.ds-ailight .sdb-fb{background:rgba(255,255,255,.92)!important;border-color:#dde7f5!important}body.ds-ailight .sdb-tb>div.h>span{background:#eef4fd!important;color:#0e7490!important}`;
  (document.head || document.documentElement).appendChild(st); })();

/* ============================================================
   🪟 SECTION EFFECT — Shadowed · Raised · Flat · Sunken · Etched · Chiseled (or as designed)
   Applied to every section block (.card) in the whole system. Chosen from the 🎨 menu; kept on this browser per user.
   ============================================================ */
(function () {
  'use strict';
  const U = () => (((typeof currentUser !== 'undefined' && currentUser && currentUser.username) || 'all').toLowerCase());
  const KEY = () => LS_BASE + '_secfx_' + U();
  const FX = [['none', 'Normal', 'The standard ORBIT look', 'border:1px solid #e2e8f0;box-shadow:0 1px 3px rgba(15,23,42,.08)'],
    ['shadowed', 'Shadowed', 'A soft, deep shadow behind each section', 'box-shadow:0 10px 16px -4px rgba(15,23,42,.45)'],
    ['flat', 'Flat', 'No shadow — a thin clean border', 'border:1px solid #cbd5e1'],
    ['raised', 'Raised', 'Lit from above, stands up from the page', 'box-shadow:0 1px 0 #fff inset,0 5px 8px -2px rgba(15,23,42,.4)'],
    ['sunken', 'Sunken', 'Pressed into the page, shadow inside', 'background:#f1f5f9;box-shadow:inset 0 3px 6px rgba(15,23,42,.35)'],
    ['etched', 'Etched', 'A fine double line cut around the edge', 'box-shadow:0 0 0 1px #94a3b8,inset 0 0 0 3px #fff,inset 0 0 0 4px #94a3b8'],
    ['chiseled', 'Chiseled', 'Bevelled edges: light top-left, dark bottom-right', 'box-shadow:inset 2px 2px 0 #fff,inset -2px -2px 0 rgba(15,23,42,.25),3px 3px 0 rgba(15,23,42,.18)'],
    ['floating', 'Floating', 'Lifted high with a wide shadow and a lift on hover', 'box-shadow:0 16px 22px -6px rgba(15,23,42,.45)'],
    ['outlined', 'Outlined', 'A strong coloured outline, no shadow', 'border:2px solid #a78bda;box-shadow:none']];
  const KORG = () => LS_BASE + '_secfx_org', ITEM = 'SectionEffect', ok = k => FX.some(x => x[0] === k);
  const org = () => { try { const j = JSON.parse(localStorage.getItem(KORG()) || 'null'); return j && ok(j.fx) ? { fx: j.fx, lock: j.lock !== false } : null; } catch (e) { return null; } };
  const mine = () => { try { const v = localStorage.getItem(KEY()) || localStorage.getItem(LS_BASE + '_secfx_all'); return ok(v) ? v : ''; } catch (e) { return ''; } };
  /* the administrator's choice for everyone wins when "everyone" is locked; otherwise the user's own pick, then the administrator's default */
  const get = () => { const o = org(); if (o && o.lock && !(typeof isAdmin === 'function' && isAdmin() && mine())) return o.fx; return mine() || (o ? o.fx : 'none'); };
  const CSS = (() => { const c = '.card', pre = k => 'body.sfx-' + k + ' ' + c; const L = (k, b) => pre(k) + '{' + b + '}'; const D = (k, b) => 'body.dark.sfx-' + k + ' ' + c + '{' + b + '}';
    return [
      L('flat', 'box-shadow:none!important;border:1px solid var(--border,#cbd5e1)!important'),
      L('raised', 'border:1px solid var(--border,#e2e8f0)!important;box-shadow:0 1px 0 rgba(255,255,255,.85) inset,0 8px 16px -6px rgba(15,23,42,.35),0 2px 4px rgba(15,23,42,.14)!important'),
      D('raised', 'box-shadow:0 1px 0 rgba(255,255,255,.08) inset,0 8px 18px -6px rgba(0,0,0,.7),0 2px 4px rgba(0,0,0,.4)!important'),
      L('shadowed', 'border:1px solid var(--border,#e2e8f0)!important;box-shadow:0 16px 32px -8px rgba(15,23,42,.42),0 4px 10px rgba(15,23,42,.16)!important'),
      D('shadowed', 'box-shadow:0 16px 34px -8px rgba(0,0,0,.85),0 4px 10px rgba(0,0,0,.5)!important'),
      L('sunken', 'border:1px solid rgba(15,23,42,.28)!important;box-shadow:inset 0 4px 10px rgba(15,23,42,.38),inset 0 -1px 0 rgba(255,255,255,.8)!important'),
      D('sunken', 'border-color:rgba(0,0,0,.6)!important;box-shadow:inset 0 3px 9px rgba(0,0,0,.65),inset 0 -1px 0 rgba(255,255,255,.07)!important'),
      L('etched', 'border:1px solid rgba(15,23,42,.3)!important;box-shadow:inset 0 0 0 3px var(--card,#fff),inset 0 0 0 4px rgba(15,23,42,.3),0 1px 0 rgba(255,255,255,.9)!important'),
      D('etched', 'border-color:rgba(0,0,0,.7)!important;box-shadow:inset 0 0 0 3px var(--card,#1e293b),inset 0 0 0 4px rgba(255,255,255,.18)!important'),
      L('chiseled', 'border:1px solid rgba(15,23,42,.12)!important;box-shadow:inset 2px 2px 0 rgba(255,255,255,.95),inset -2px -2px 0 rgba(15,23,42,.25),3px 3px 0 rgba(15,23,42,.14)!important'),
      D('chiseled', 'box-shadow:inset 2px 2px 0 rgba(255,255,255,.14),inset -2px -2px 0 rgba(0,0,0,.55),3px 3px 0 rgba(0,0,0,.4)!important'),
      L('floating', 'border:1px solid var(--border,#e2e8f0)!important;box-shadow:0 22px 40px -10px rgba(15,23,42,.45),0 6px 12px rgba(15,23,42,.12)!important;transition:transform .18s,box-shadow .18s'),
      'body.sfx-floating .card:hover{transform:translateY(-3px);box-shadow:0 30px 50px -12px rgba(15,23,42,.5),0 8px 16px rgba(15,23,42,.14)!important}',
      D('floating', 'box-shadow:0 22px 42px -10px rgba(0,0,0,.9),0 6px 12px rgba(0,0,0,.5)!important'),
      L('outlined', 'border:2px solid #a78bda!important;box-shadow:none!important'),
      D('outlined', 'border-color:#8b6cc0!important')].join('\n'); })();
  function apply(k) { k = k || get(); const b = document.body; if (!b) return; if (!document.querySelector('style#sfxCss')) { const st = document.createElement('style'); st.id = 'sfxCss'; st.textContent = CSS; document.head.appendChild(st); }
    FX.forEach(([x]) => { if (x !== 'none') { const on = x === k; if (b.classList.contains('sfx-' + x) !== on) b.classList.toggle('sfx-' + x, on); } }); }
  function set(k) { try { localStorage.setItem(KEY(), k); } catch (e) { } apply(k); try { sectionToast('🪟 Section effect: ' + (FX.find(x => x[0] === k) || FX[0])[1], 'success'); } catch (e) { } }
  function menuHtml() { const cur = get(), o = org(); if (o && o.lock && !(typeof isAdmin === 'function' && isAdmin())) return '<div style="font-size:12px;padding:10px 10px 6px;border-top:1px solid var(--border);margin-top:6px;color:var(--gray-600,#64748b)">🪟 Section effect: <b>' + esc((FX.find(x => x[0] === o.fx) || FX[0])[1]) + '</b> — set by the administrator for everyone</div>'; return '<div style="font-size:12px;font-weight:700;color:var(--gray-600,#64748b);padding:10px 10px 6px;border-top:1px solid var(--border);margin-top:6px">🪟 Section effect — every section</div>' +
    FX.map(([k, t, d, sw]) => `<button type="button" data-sfx="${k}" class="${k === cur ? 'on' : ''}"><span class="sw" style="background:#f1f5f9;place-items:center"><i style="display:block;width:70%;height:70%;background:#fff;border-radius:4px;${sw}"></i></span><span>${t}${k === cur ? ' ✓' : ''}<small>${d}</small></span></button>`).join(''); }
  const boot = () => apply(get()); if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', () => setTimeout(boot, 60)); else setTimeout(boot, 60);
  let last = ''; setInterval(() => { const u = KEY(); if (u !== last) { last = u; boot(); } }, 1500);
  const esc = x => String(x == null ? '' : x).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  /* ---------- administrator: choose and share with every user (SharePoint App_Config_tbl, item "SectionEffect") ---------- */
  function pull(items) { const it = (items || []).filter(x => String((x.fields || {}).Title || '').trim() === ITEM)[0]; if (!it) return; let j = null; try { j = JSON.parse(String((it.fields || {}).Config_Value || '')); } catch (e) { } if (!j || !ok(j.fx)) return; const n = JSON.stringify({ fx: j.fx, lock: j.lock !== false }); let o = ''; try { o = localStorage.getItem(KORG()) || ''; } catch (e) { } if (o !== n) { try { localStorage.setItem(KORG(), n); } catch (e) { } apply(); } }
  async function push(fx, lock) { try { localStorage.setItem(KORG(), JSON.stringify({ fx, lock })); } catch (e) { } const c = await tpCtx(); if (!c) throw new Error('sign in / Site URL is not ready'); const its = await fetchAllItems(c.siteId, c.listId, c.token), ex = its.filter(x => String((x.fields || {}).Title || '').trim() === ITEM)[0], val = JSON.stringify({ fx, lock, by: getCurrentUserValue(), at: new Date().toISOString() });
    if (ex) await updateItem(c.siteId, c.listId, ex.id, spCoerceFields(c.listId, { Config_Value: val }), c.token); else await createItem(c.siteId, c.listId, { Title: ITEM, Config_Value: val }, c.token); }
  const A = { sel: null, scope: 'all', lock: null, msg: '' };
  function html() { const o = org(), eff = get(); if (!A.sel) A.sel = eff; if (A.lock == null) A.lock = o ? o.lock : true; const nm = k => (FX.find(x => x[0] === k) || FX[0])[1];
    return '<div class="text-sm" style="margin-bottom:8px">Choose how every section of the system looks — the cards of every page. Everyone now sees: <b>' + esc(nm(o ? o.fx : 'none')) + '</b>' + (mine() ? ' · your own view: <b>' + esc(nm(mine())) + '</b>' : '') + '. Selected: <b>' + esc(nm(A.sel)) + '</b>' + (A.sel !== eff ? ' <span style="color:#b45309">(not saved)</span>' : '') + '.</div>' +
      '<div style="display:flex;gap:14px;flex-wrap:wrap;align-items:center;margin:6px 0 6px"><label><input type="radio" name="sfScope" value="all"' + (A.scope === 'all' ? ' checked' : '') + '> <b>For all users</b> (saved in SharePoint)</label><label><input type="radio" name="sfScope" value="me"' + (A.scope === 'me' ? ' checked' : '') + '> <b>Only my view</b></label></div>' +
      '<label style="display:block;margin:0 0 10px"><input type="checkbox" id="sfLock"' + (A.lock ? ' checked' : '') + '> Everyone gets this effect (users cannot change it). Untick to let each user choose their own from 🎨.</label>' +
      '<div class="btn-row" style="gap:8px;margin-bottom:8px"><button type="button" class="primary" data-sfa="save">💾 Save</button><button type="button" class="secondary" data-sfa="try">👁 Try it on the page</button><button type="button" class="secondary" data-sfa="stop">↩ Stop trying</button></div>' +
      '<div id="sfMsg" class="text-sm" style="min-height:18px;margin-bottom:8px">' + esc(A.msg) + '</div>' +
      '<div style="display:grid;grid-template-columns:repeat(auto-fill,minmax(190px,1fr));gap:14px">' + FX.map(([k, t, d, sw]) => '<div data-sfk="' + k + '" style="cursor:pointer;border:2px solid ' + (k === A.sel ? 'var(--primary,#702c8c)' : 'var(--border)') + ';border-radius:12px;padding:10px;background:var(--card)"><div style="background:#f1f5f9;border-radius:8px;padding:16px;display:grid"><div style="height:46px;background:#fff;border-radius:8px;' + sw + '"></div></div><div style="display:flex;justify-content:space-between;margin-top:8px;font-size:13px"><b>' + esc(t) + '</b><span style="font-size:11px;color:#15803d;font-weight:600">' + ((o ? o.fx : 'none') === k ? '✔ everyone' : '') + (mine() === k ? ' ✔ me' : '') + '</span></div><div class="text-sm" style="opacity:.75">' + esc(d) + '</div></div>').join('') + '</div>'; }
  const say = t => { A.msg = t; const m = document.querySelector('#sfMsg'); if (m) m.textContent = t; };
  function redraw() { const h = document.querySelector('#adHost'); if (h && typeof window.ADM !== 'undefined') { const k = h.scrollTop; h.innerHTML = html(); h.scrollTop = k; } }
  function after() { const h = document.querySelector('#adHost'); if (!h || h.dataset.sfh) return; h.dataset.sfh = '1';
    h.addEventListener('change', e => { if (e.target.name === 'sfScope') A.scope = e.target.value; else if (e.target.id === 'sfLock') A.lock = e.target.checked; });
    h.addEventListener('click', async e => { const c = e.target.closest('[data-sfk]'); if (c) { A.sel = c.dataset.sfk; redraw(); return; } const b = e.target.closest('[data-sfa]'); if (!b) return; const a = b.dataset.sfa;
      if (a === 'try') { apply(A.sel); say('Trying “' + (FX.find(x => x[0] === A.sel) || FX[0])[1] + '” — not saved. Press Save to keep it, or Stop trying.'); }
      else if (a === 'stop') { apply(); say('Back to the saved effect.'); }
      else if (a === 'reset-me') { try { localStorage.removeItem(KEY()); } catch (x) { } apply(); A.sel = get(); redraw(); say('Your view now follows the setting for everyone.'); }
      else if (a === 'save') { if (A.scope === 'me') { try { localStorage.setItem(KEY(), A.sel); } catch (x) { } apply(); redraw(); say('✅ Saved for your view only. Other users are not affected.'); }
        else { say('⏳ Saving…'); try { await push(A.sel, !!A.lock); try { localStorage.removeItem(KEY()); } catch (x) { } apply(); redraw(); say('✅ Saved for all users — each user gets it within 5 minutes or at the next sign-in.'); try { addActivity('auth', 'Section effect (all users) set to ' + A.sel); } catch (x) { } } catch (x) { apply(); say('⚠ Saved on this computer only — SharePoint: ' + x.message); } } } }); }
  window.SECFX = { set, apply, get, menuHtml, FX, html, after, pull };
})();
