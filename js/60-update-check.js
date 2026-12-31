/* ---------- new-version check: the page compares its own build with version.json (never cached) and offers a one-click refresh ---------- */
const APP_BUILD = '1026', APP_START = '02.78.26', APP_SERIAL = APP_START + '.' + String(Math.max(1, +APP_BUILD - 472)).padStart(2, '0'); // APP_SERIAL = the version shown to people; APP_BUILD = the file build the update check compares
(function () { const D = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'], M = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'], p2 = n => String(n).padStart(2, '0');
  const tick = () => { const c = document.getElementById('sbClock'); if (c) { const d = new Date(); c.textContent = '🕒 ' + D[d.getDay()] + ' ' + d.getDate() + ' ' + M[d.getMonth()] + ' ' + d.getFullYear() + ' · ' + p2(d.getHours()) + ':' + p2(d.getMinutes()) + ':' + p2(d.getSeconds()); }
    const a = document.getElementById('sbAi'); if (a) { let k = null; try { k = window.LIM && LIM.aiCfg ? LIM.aiCfg() : null; } catch (e) {} const t = k && k.key ? '✦ AI · Google Gemini (' + (k.model || '') + ')' : '✦ AI · not switched on'; if (a.textContent !== t) a.textContent = t; a.style.opacity = k && k.key ? '1' : '.7'; } };
  setInterval(tick, 1000); document.addEventListener('DOMContentLoaded', tick); tick(); })();
(function () { const put = () => { const e = document.getElementById('sbBuild'); if (e) e.textContent = 'ORBIT · version ' + APP_SERIAL; const l = document.getElementById('loginVersion'); if (l) l.textContent = 'Version ' + APP_SERIAL; }; if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', put); else put(); })();
(function () {
  if (location.protocol === 'file:') return; let shown = false; const SK = 'orbUpd';
  const ss = { get: k => { try { return sessionStorage.getItem(k) || ''; } catch (e) { return ''; } }, set: (k, v) => { try { sessionStorage.setItem(k, v); } catch (e) {} } };
  const page = () => location.href.split('#')[0].split('?')[0];
  /* ---- build 804: update control. The administrator decides per update whether it is MANDATORY (blocking popup, as before) or applies at the user's NEXT LOGIN (nobody is interrupted).
     The choice is published in SharePoint (App_Config_tbl › UpdatePolicy). Every signed-in browser also reports its running version (App_Config_tbl › UserVer:<user>) so the administrator can see who runs what. ---- */
  const PK = 'orbit_updpol_v1', UVK = 'orbit_uvid_v1', serialOf = b => APP_START + '.' + String(Math.max(1, +b - 472)).padStart(2, '0');
  const signed = () => { try { return typeof currentUser !== 'undefined' && !!currentUser; } catch (e) { return false; } };
  let pol = null, polAt = 0, pend = '', lastRep = { sig: '', at: 0, u: '' };
  const chip = () => { try { const e = document.querySelector('#sbBuild'); if (e) e.textContent = 'ORBIT · version ' + APP_SERIAL + (pend ? ' · ⟳ update ' + serialOf(pend) + ' at your next login' : ''); } catch (e) {} };
  async function getPol() {
    if (pol && Date.now() - polAt < 90000) return pol;
    try { const c = typeof tpCtx === 'function' ? await tpCtx() : null; if (c) { const it = (await fetchAllItems(c.siteId, c.listId, c.token)).find(x => String((x.fields || {}).Title || '').trim() === 'UpdatePolicy'); pol = it ? (JSON.parse(String((it.fields || {}).Config_Value || '{}')) || {}) : {}; polAt = Date.now(); try { localStorage.setItem(PK, JSON.stringify(pol)); } catch (e) {} return pol; } } catch (e) {}
    if (!pol) { try { pol = JSON.parse(localStorage.getItem(PK) || '{}') || {}; } catch (e) { pol = {}; } } return pol; }
  const modeFor = async b => { const P = await getPol(); return (P.per && P.per[b]) || P.def || 'mandatory'; };
  const uaShort = () => { const u = navigator.userAgent || ''; const br = /Edg\//.test(u) ? 'Edge' : /OPR\//.test(u) ? 'Opera' : /Chrome\//.test(u) ? 'Chrome' : /Firefox\//.test(u) ? 'Firefox' : /Safari\//.test(u) ? 'Safari' : 'Browser', os = /Windows/.test(u) ? 'Windows' : /Android/.test(u) ? 'Android' : /iPhone|iPad/.test(u) ? 'iOS' : /Mac OS/.test(u) ? 'macOS' : /Linux/.test(u) ? 'Linux' : ''; return br + (os ? ' · ' + os : ''); };
  /* session tracking: li = when this sign-in began (kept across page reloads of the same tab), lo = last sign-out on this device, on = 1 while signed in, at = last heartbeat */
  const SSK = 'orbit_uvsess', LOK = 'orbit_uvlo'; let lastAct = Date.now(); ['mousemove', 'keydown', 'click', 'touchstart', 'scroll'].forEach(ev => document.addEventListener(ev, () => { lastAct = Date.now(); }, { passive: true, capture: true }));
  const getSess = () => { try { return JSON.parse(sessionStorage.getItem(SSK) || 'null'); } catch (e) { return null; } };
  const sess = u => { let x = getSess(); if (!x || x.u !== u) { x = { u, li: new Date().toISOString() }; try { sessionStorage.setItem(SSK, JSON.stringify(x)); } catch (e) {} } return x; };
  const loOf = u => { try { return (JSON.parse(localStorage.getItem(LOK) || '{}') || {})[u] || ''; } catch (e) { return ''; } };
  async function write(who, ex) {
    const c = await tpCtx(); if (!c) return false; const u = who.u, now = new Date().toISOString();
    const val = JSON.stringify(Object.assign({ u, n: who.n || '', r: who.r || '', b: APP_BUILD, s: APP_SERIAL, p: pend || '', at: now, ua: uaShort(), m: /mobile\.html/i.test(location.pathname) ? 'phone' : 'desktop' }, ex)), title = 'UserVer:' + u; let ids = {}; try { ids = JSON.parse(localStorage.getItem(UVK) || '{}') || {}; } catch (e) {} let id = ids[u] || '';
    if (id) { try { await updateItem(c.siteId, c.listId, id, spCoerceFields(c.listId, { Config_Value: val }), c.token); return true; } catch (e) { id = ''; } }
    const ex2 = (await fetchAllItems(c.siteId, c.listId, c.token)).find(x => String((x.fields || {}).Title || '').trim() === title);
    if (ex2) { id = ex2.id; await updateItem(c.siteId, c.listId, id, spCoerceFields(c.listId, { Config_Value: val }), c.token); } else { const r = await createItem(c.siteId, c.listId, { Title: title, Config_Value: val }, c.token); id = r && r.id; }
    if (id) { ids[u] = id; try { localStorage.setItem(UVK, JSON.stringify(ids)); } catch (e) {} } return true; }
  async function report(force) {
    if (!signed() || typeof tpCtx !== 'function' || typeof updateItem !== 'function') return; const u = String(currentUser.username || '').toLowerCase(); if (!u) return;
    const sig = APP_BUILD + '|' + pend, first = lastRep.u !== u;
    if (!force && !first && lastRep.sig === sig && (Date.now() - lastRep.at < 5 * 60e3 || Date.now() - lastAct > 10 * 60e3)) return;   /* heartbeat every 5 min while the user is working */
    lastRep = { sig, at: Date.now(), u };
    try { await write({ u, n: currentUser.displayName, r: currentUser.role }, { li: sess(u).li, on: 1, lo: loOf(u) }); } catch (e) { lastRep.at = Date.now() - 4 * 60e3; } }
  document.addEventListener('click', e => { try { if (!(e.target.closest && e.target.closest('#logoutBtn')) || !signed()) return; const who = { u: String(currentUser.username || '').toLowerCase(), n: currentUser.displayName, r: currentUser.role }, sl = getSess();
    setTimeout(async () => { if (signed()) return; const now = new Date().toISOString(); try { const m = JSON.parse(localStorage.getItem(LOK) || '{}') || {}; m[who.u] = now; localStorage.setItem(LOK, JSON.stringify(m)); } catch (x) {} try { sessionStorage.removeItem(SSK); } catch (x) {} lastRep = { sig: '', at: 0, u: '' };
      try { await write(who, { li: (sl && sl.u === who.u && sl.li) || '', on: 0, lo: now }); } catch (x) {} }, 1200); } catch (x) {} }, true);
  window.ORBUPD = { report, getPol, serialOf, uaShort };
  /* Update now: refresh the browser's copy of the page and of every script / style it uses (cache: 'reload'), then check that the server really sends the new build before reloading */
  async function go(b, d) { const msg = d.querySelector('[data-msg]') || d.querySelector('span'), bt = d.querySelectorAll('button'); bt.forEach(x => x.disabled = true); msg.textContent = 'Updating to build ' + b + '…';
    try { if (window.caches && caches.keys) { const k = await caches.keys(); await Promise.all(k.map(x => caches.delete(x))); } } catch (e) {}
    const urls = [page(), new URL('mobile.html', page()).href, ...[...document.scripts].map(s => s.src).filter(Boolean), ...[...document.querySelectorAll('link[rel=stylesheet]')].map(l => l.href)].filter(u => u.startsWith(location.origin));
    await Promise.all(urls.map(u => fetch(u, { cache: 'reload' }).catch(() => null)));
    let srv = ''; try { const h = await (await fetch(page() + '?t=' + Date.now(), { cache: 'no-store' })).text(); srv = (h.match(/60-update-check\.js\?v=(\d+)/) || [])[1] || ''; } catch (e) {}
    if (srv && srv !== b) { ss.set(SK, b); bt.forEach(x => x.disabled = false); msg.innerHTML = '⚠ version.json says build <b>' + b + '</b>, but the server still sends the build <b>' + srv + '</b> page. Upload <b>all</b> files of ORBIT_Version_' + b + '_split.zip (index.html, mobile.html and the js / css folders) — then press Ctrl+F5.'; bt[0].style.display = 'none'; bt[1].style.display = ''; bt[1].textContent = 'OK'; return; }
    ss.set(SK, b); const u = new URL(location.href); u.searchParams.set('r', b + '-' + Date.now()); location.replace(u.toString()); }
  async function chk() {
    try { const r = await fetch('version.json?t=' + Date.now(), { cache: 'no-store' }); if (!r.ok) return; const j = await r.json(), b = String(j.build || ''); if (!b || b === APP_BUILD) { if (pend) { pend = ''; chip(); } return; } if (shown) return;
      if (!signed()) { /* nobody is working yet (login screen) = the "next login" moment: update quietly */ const ae = document.activeElement; if (ae && ae.tagName === 'INPUT' && ae.value) return; if (ss.get(SK) !== b) { shown = true; const dm = document.createElement('div'); dm.innerHTML = '<span data-msg></span><button></button><button></button>'; go(b, dm); return; } }
      else { const m = await modeFor(b); if (m === 'nextlogin') { if (pend !== b) { pend = b; chip(); report(true); } return; } if (pend) { pend = ''; chip(); } }
      if (ss.get(SK + '_later') === b) return;   /* "Later" / "OK": not again for this build until the browser is closed */
      const tried = ss.get(SK) === b; shown = true;
      /* ⛔ MANDATORY UPDATE (build 787): a newer build blocks the whole screen until it is loaded — there is no "Later". It also starts by itself after 15 s.
         Only when the server itself still sends the old files (the administrator has not uploaded the new build) can the message be closed with OK. */
      const W = document.createElement('div'); W.id = 'orbUpdMand'; W.setAttribute('data-modal', '1'); W.style.cssText = 'position:fixed;inset:0;z-index:2147483600;background:rgba(15,23,42,.72);display:flex;align-items:center;justify-content:center;padding:16px';
      if (!document.querySelector('style#orbUpdCss')) { const st = document.createElement('style'); st.id = 'orbUpdCss'; st.textContent = `
#orbUpdMand{backdrop-filter:blur(3px)}#orbUpdMand .ou-card{position:relative;overflow:hidden;background:#fff!important;color:#1e1b4b!important;border:1px solid #e0e7ff!important;border-radius:18px;padding:22px 26px;box-shadow:0 24px 70px rgba(30,27,75,.45);display:flex;gap:18px;align-items:center;flex-wrap:wrap;width:min(560px,94vw);font-family:inherit;animation:ouIn .45s cubic-bezier(.2,.9,.3,1.2)}
#orbUpdMand .ou-card *{box-sizing:border-box}#orbUpdMand .ou-ic{position:relative;width:58px;height:58px;flex:none;display:flex;align-items:center;justify-content:center}
#orbUpdMand .ou-ic em{position:absolute;inset:7px;border-radius:50%;border:2px solid var(--ou,#818cf8);animation:ouRg 2s ease-out infinite}#orbUpdMand .ou-ic em+em{animation-delay:.9s}
#orbUpdMand .ou-ic b{position:relative;width:44px;height:44px;border-radius:12px;background:var(--ouc,#4f46e5)!important;display:flex;align-items:center;justify-content:center;color:#fff!important;font-size:24px;line-height:1}#orbUpdMand .ou-ic b i{font-style:normal;display:block;animation:ouSp 2.4s linear infinite}
#orbUpdMand .ou-wm{font-weight:600;letter-spacing:.38em;font-size:20px;color:var(--ouc,#3730a3)!important;background:linear-gradient(90deg,var(--ouc,#3730a3) 0,#a5b4fc 50%,var(--ouc,#3730a3) 100%);background-size:200% 100%;-webkit-background-clip:text;background-clip:text;-webkit-text-fill-color:transparent;animation:ouSh 3.2s linear infinite}
#orbUpdMand .ou-t{font-size:15px;margin-top:6px;color:#1e1b4b!important;font-weight:600}#orbUpdMand .ou-s{font-size:12.5px;color:#64748b!important;margin-top:2px;line-height:1.45}
#orbUpdMand .ou-go{border:0;border-radius:10px;padding:10px 22px;font-weight:600;font-size:14px;cursor:pointer;white-space:nowrap;background:var(--ouc,#4f46e5)!important;color:#fff!important}#orbUpdMand .ou-go:hover{filter:brightness(1.1)}#orbUpdMand .ou-go:disabled{opacity:.6;cursor:default}
#orbUpdMand .ou-lt{border:0;background:transparent!important;color:#4f46e5!important;cursor:pointer;text-decoration:underline;white-space:nowrap}
#orbUpdMand .ou-bar{position:absolute;left:0;bottom:0;height:3px;background:linear-gradient(90deg,#6366f1,#38bdf8);animation:ouPg 15s linear forwards}
@keyframes ouIn{from{opacity:0;transform:translateY(14px) scale(.96)}to{opacity:1;transform:none}}@keyframes ouSp{to{transform:rotate(360deg)}}@keyframes ouSh{to{background-position:-200% 0}}@keyframes ouPg{from{width:0}to{width:100%}}@keyframes ouRg{0%{transform:scale(.8);opacity:.75}100%{transform:scale(1.9);opacity:0}}`; document.head.appendChild(st); }
      const d = document.createElement('div'); d.className = 'ou-card'; if (tried) d.style.setProperty('--ouc', '#b45309'), d.style.setProperty('--ou', '#f59e0b');
      d.innerHTML = '<div class="ou-ic"><em></em><em></em><b><i>⟳</i></b></div><div style="flex:1;min-width:210px"><div class="ou-wm">ORBIT</div><div data-msg><div class="ou-t">' + (tried ? 'The update did not load' : 'A new version is available') + '</div><div class="ou-s">' + (tried ? 'This browser still runs build ' + APP_BUILD + '. Press <b>Ctrl+F5</b>; if it stays, ask the administrator to upload all files of build ' + b + '.' : 'Build ' + b + ' · you are on ' + APP_BUILD + '<br><span data-cd></span>') + '</div></div></div><button type="button" class="ou-go">' + (tried ? 'Try again' : 'Update now') + '</button><button type="button" data-l="1" class="ou-lt" style="display:none">Later</button>' + (tried ? '' : '<div class="ou-bar"></div>');
      W.appendChild(d); const go1 = () => { clearInterval(cd); go(b, d); }; d.querySelector('button').onclick = go1; d.querySelector('[data-l]').onclick = () => { ss.set(SK + '_later', b); W.remove(); };
      let n = 15; const cdE = d.querySelector('[data-cd]'); const cd = setInterval(() => { if (!document.body.contains(W) || tried) { clearInterval(cd); return; } if (cdE) cdE.textContent = 'Updating automatically in ' + n + ' s…'; if (n-- <= 0) go1(); }, 1000); if (cdE) cdE.textContent = 'Updating automatically in 15 s…';
      document.body.appendChild(W); } catch (e) {}
  }
  setTimeout(chk, 1500); setInterval(chk, 2 * 60 * 1000); document.addEventListener('visibilitychange', () => { if (!document.hidden) chk(); });
  setInterval(() => { try { report(false); } catch (e) {} }, 30 * 1000); setTimeout(() => { try { report(false); } catch (e) {} }, 8000);
  document.addEventListener('click', e => { try { if (e.target.closest && e.target.closest('#logoutBtn')) setTimeout(chk, 1500); } catch (x) {} });
})();
