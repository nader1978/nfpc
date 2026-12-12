/* ORBIT security hardening (build 605): sign-in lockout, idle sign-out, safe filter expressions, link/window safety. */
(function () {
  'use strict';
  const Q = s => document.querySelector(s), LK = (typeof LS_BASE !== 'undefined' ? LS_BASE : 'orbit') + '_authlock';
  const MAX = 5, BASE_MS = 60e3, IDLE_MS = 60 * 60e3, WARN_MS = 2 * 60e3;
  /* ---- 1. sign-in lockout: 5 wrong passwords → locked, doubling each time (1, 2, 4 … max 30 min); the counter lives in this browser ---- */
  const rd = () => { try { return JSON.parse(localStorage.getItem(LK) || '{}') || {}; } catch (e) { return {}; } }, wr = o => { try { localStorage.setItem(LK, JSON.stringify(o)); } catch (e) { } };
  const left = () => Math.max(0, (rd().until || 0) - Date.now());
  const form = Q('#loginForm'), err = Q('#loginError');
  if (form && err) {
    form.addEventListener('submit', e => { const l = left(); if (l > 0) { e.preventDefault(); e.stopImmediatePropagation(); err.textContent = '🔒 Too many wrong attempts. Try again in ' + Math.ceil(l / 1000) + ' seconds.'; err.classList.add('visible'); } }, true);
    const fail = () => { const o = rd(); o.n = (o.n || 0) + 1; o.last = Date.now(); if (o.n >= MAX) { const k = Math.min(5, o.n - MAX); o.until = Date.now() + Math.min(30 * 60e3, BASE_MS * Math.pow(2, k)); setTimeout(() => { err.textContent = '🔒 Too many wrong attempts. Sign-in is locked for ' + Math.ceil((o.until - Date.now()) / 60e3) + ' minute(s).'; err.classList.add('visible'); }, 50); } wr(o); };
    try { const orig = addActivity; addActivity = function (k, d) { try { if (k === 'auth' && /^Sign-in refused:/i.test(String(d)) && !/unreachable|unknown user/i.test(String(d))) fail(); else if (k === 'auth' && /^Sign-in refused:.*unknown user/i.test(String(d))) fail(); } catch (e) { } return orig.apply(this, arguments); }; } catch (e) { console.warn('lockout hook', e); }
    const ok = () => { const o = rd(); if (o.n || o.until) { try { localStorage.removeItem(LK); } catch (e) { } } };
    const poll = setInterval(() => { try { if (typeof currentUser !== 'undefined' && currentUser) { ok(); } } catch (e) { } }, 3000); void poll;
  }
  /* ---- 2. idle sign-out after 60 minutes without any activity (warning 2 minutes before) ---- */
  let last = Date.now(), warned = null;
  const bump = () => { last = Date.now(); if (warned) { warned.remove(); warned = null; } };
  ['pointerdown', 'keydown', 'wheel', 'touchstart'].forEach(ev => addEventListener(ev, bump, { passive: true, capture: true }));
  setInterval(() => { let u = null; try { u = typeof currentUser !== 'undefined' ? currentUser : null; } catch (e) { } if (!u) { last = Date.now(); return; }
    const idle = Date.now() - last;
    if (idle >= IDLE_MS) { try { addActivity('auth', 'Signed out (idle for 60 minutes)'); } catch (e) { } window.__orbitAutoLogout = true; const b = Q('#logoutBtn'); if (b) b.click(); else location.reload(); }
    else if (idle >= IDLE_MS - WARN_MS && !warned) { warned = document.createElement('div'); warned.style.cssText = 'position:fixed;left:50%;bottom:24px;transform:translateX(-50%);background:#7c2d12;color:#fff;padding:12px 18px;border-radius:12px;z-index:100000;box-shadow:0 10px 30px rgba(0,0,0,.4);font:600 14px system-ui'; warned.textContent = '⏱ You will be signed out in 2 minutes because of inactivity — move the mouse or press a key to stay.'; document.body.appendChild(warned); } }, 15000);
  /* ---- 3. every new window opened to an address is isolated from this page ---- */
  const wo = window.open; window.open = function (u, t, f) { const named = t && t !== '_blank'; if (u && /^https?:/i.test(String(u)) && !named && !/noopener/.test(f || '')) { const w = wo.call(window, u, '_blank', (f ? f + ',' : '') + 'noopener,noreferrer'); return w; } return wo.apply(window, arguments); };
  document.addEventListener('click', e => { const a = e.target.closest && e.target.closest('a[target=_blank]'); if (a) a.rel = ((a.rel || '') + ' noopener noreferrer').trim(); }, true);
  /* ---- 4. safe filter expressions for the uploader: a whitelist of tokens, no access to window / document / functions ---- */
  window.orbitSafeFilter = function (expr, row) {
    const s = String(expr || '').trim(); if (!s) return true; if (s.length > 400) return false;
    if (/[`;{}\\]|=>|\$\{|\/\*|\/\/|\b(?:window|document|self|top|parent|globalThis|this|eval|Function|constructor|prototype|__proto__|import|require|fetch|XMLHttpRequest|localStorage|sessionStorage|cookie|location|alert|prompt|confirm|setTimeout|setInterval|new|delete|var|let|const|function|return|class|with|yield|await|async)\b/.test(s)) return false;
    if (/(^|[^=!<>])=(?!=)/.test(s)) return false;
    if (/\[\s*['"]?[^\]'"\s0-9][^\]]*\]/.test(s.replace(/\brow\s*\[\s*['"][^'"\]]+['"]\s*\]/g, 'row.x'))) return false;
    const calls = s.match(/\.\s*([A-Za-z_]\w*)\s*\(/g) || []; const okM = new Set(['toString', 'toLowerCase', 'toUpperCase', 'trim', 'includes', 'startsWith', 'endsWith', 'indexOf', 'test', 'match', 'slice', 'substring', 'replace', 'split', 'length']);
    if (calls.some(c => !okM.has(c.replace(/[.\s(]/g, '')))) return false;
    if (/(?:^|[^.\w$'"])(?!(?:row|Number|String|Boolean|parseInt|parseFloat|isNaN|Math|Date|true|false|null|undefined|NaN)\b)[A-Za-z_$][\w$]*\s*\(/.test(s)) return false;
    try { return Boolean(new Function('row', '"use strict";return (' + s + ');')(row)); } catch (e) { return false; }
  };
})();

/* ===== On sign-out (idle, manual or expired) every open pop-up window / dialog is closed or hidden — nothing stays visible behind or over the sign-in page ===== */
(function () {
  const st = document.createElement('style');
  st.textContent = 'body.orb-locked>*:not(#loginScreen):not(script):not(style):not(link):not(noscript){display:none!important}body.orb-locked #loginScreen{z-index:2147483000!important}';
  document.head.appendChild(st);
  function closeAll() {
    document.body.classList.add('orb-locked');
    try { document.querySelectorAll('.dst-ov [data-dstx]').forEach(b => { try { b.click(); } catch (e) { } }); } catch (e) { }
    try { document.querySelectorAll('.modal.open,.modal.show,.modal-overlay.open,.modal-overlay.show,.modal-backdrop.open,.modal-backdrop.show,dialog[open]').forEach(m => { try { if (m.tagName === 'DIALOG') m.close(); else { m.classList.remove('open', 'show'); m.style.display = 'none'; } } catch (e) { } }); } catch (e) { }
    try { document.querySelectorAll('.orb-ask,#orbAsk,[id^="woMail"],[id^="wmvFix"]').forEach(m => m.remove()); } catch (e) { }
  }
  if (typeof showLogin === 'function') { const sl = showLogin; showLogin = async function () { closeAll(); const r = await sl.apply(this, arguments); closeAll(); return r; }; }
  if (typeof showApp === 'function') { const sa = showApp; showApp = function () { document.body.classList.remove('orb-locked'); return sa.apply(this, arguments); }; }
  window.orbCloseAllWindows = closeAll;
})();
