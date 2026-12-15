/* ---------- new-version check: the page compares its own build with version.json (never cached) and offers a one-click refresh ---------- */
const APP_BUILD = '790', APP_START = '02.78.26', APP_SERIAL = APP_START + '.' + String(Math.max(1, +APP_BUILD - 472)).padStart(2, '0'); // APP_SERIAL = the version shown to people; APP_BUILD = the file build the update check compares
(function () { const D = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'], M = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'], p2 = n => String(n).padStart(2, '0');
  const tick = () => { const c = document.getElementById('sbClock'); if (c) { const d = new Date(); c.textContent = '🕒 ' + D[d.getDay()] + ' ' + d.getDate() + ' ' + M[d.getMonth()] + ' ' + d.getFullYear() + ' · ' + p2(d.getHours()) + ':' + p2(d.getMinutes()) + ':' + p2(d.getSeconds()); }
    const a = document.getElementById('sbAi'); if (a) { let k = null; try { k = window.LIM && LIM.aiCfg ? LIM.aiCfg() : null; } catch (e) {} const t = k && k.key ? '✦ AI · Google Gemini (' + (k.model || '') + ')' : '✦ AI · not switched on'; if (a.textContent !== t) a.textContent = t; a.style.opacity = k && k.key ? '1' : '.7'; } };
  setInterval(tick, 1000); document.addEventListener('DOMContentLoaded', tick); tick(); })();
(function () { const put = () => { const e = document.getElementById('sbBuild'); if (e) e.textContent = 'ORBIT · version ' + APP_SERIAL; const l = document.getElementById('loginVersion'); if (l) l.textContent = 'Version ' + APP_SERIAL; }; if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', put); else put(); })();
(function () {
  if (location.protocol === 'file:') return; let shown = false; const SK = 'orbUpd';
  const ss = { get: k => { try { return sessionStorage.getItem(k) || ''; } catch (e) { return ''; } }, set: (k, v) => { try { sessionStorage.setItem(k, v); } catch (e) {} } };
  const page = () => location.href.split('#')[0].split('?')[0];
  /* Update now: refresh the browser's copy of the page and of every script / style it uses (cache: 'reload'), then check that the server really sends the new build before reloading */
  async function go(b, d) { const msg = d.querySelectorAll('span')[1] || d.querySelector('span'), bt = d.querySelectorAll('button'); bt.forEach(x => x.disabled = true); msg.textContent = 'Updating to build ' + b + '…';
    try { if (window.caches && caches.keys) { const k = await caches.keys(); await Promise.all(k.map(x => caches.delete(x))); } } catch (e) {}
    const urls = [page(), new URL('mobile.html', page()).href, ...[...document.scripts].map(s => s.src).filter(Boolean), ...[...document.querySelectorAll('link[rel=stylesheet]')].map(l => l.href)].filter(u => u.startsWith(location.origin));
    await Promise.all(urls.map(u => fetch(u, { cache: 'reload' }).catch(() => null)));
    let srv = ''; try { const h = await (await fetch(page() + '?t=' + Date.now(), { cache: 'no-store' })).text(); srv = (h.match(/60-update-check\.js\?v=(\d+)/) || [])[1] || ''; } catch (e) {}
    if (srv && srv !== b) { ss.set(SK, b); bt.forEach(x => x.disabled = false); msg.innerHTML = '⚠ version.json says build <b>' + b + '</b>, but the server still sends the build <b>' + srv + '</b> page. Upload <b>all</b> files of ORBIT_Version_' + b + '_split.zip (index.html, mobile.html and the js / css folders) — then press Ctrl+F5.'; bt[0].style.display = 'none'; bt[1].style.display = ''; bt[1].textContent = 'OK'; return; }
    ss.set(SK, b); const u = new URL(location.href); u.searchParams.set('r', b + '-' + Date.now()); location.replace(u.toString()); }
  async function chk() {
    try { const r = await fetch('version.json?t=' + Date.now(), { cache: 'no-store' }); if (!r.ok) return; const j = await r.json(), b = String(j.build || ''); if (!b || b === APP_BUILD || shown) return;
      if (ss.get(SK + '_later') === b) return;   /* "Later" / "OK": not again for this build until the browser is closed */
      const tried = ss.get(SK) === b; shown = true;
      /* ⛔ MANDATORY UPDATE (build 787): a newer build blocks the whole screen until it is loaded — there is no "Later". It also starts by itself after 15 s.
         Only when the server itself still sends the old files (the administrator has not uploaded the new build) can the message be closed with OK. */
      const W = document.createElement('div'); W.id = 'orbUpdMand'; W.setAttribute('data-modal', '1'); W.style.cssText = 'position:fixed;inset:0;z-index:2147483600;background:rgba(15,23,42,.72);display:flex;align-items:center;justify-content:center;padding:16px';
      const d = document.createElement('div'); d.style.cssText = 'background:' + (tried ? '#b45309' : '#0b5cad') + ';color:#fff;border-radius:14px;padding:18px 22px;box-shadow:0 20px 60px rgba(0,0,0,.5);font-size:15px;display:flex;gap:14px;align-items:center;max-width:min(640px,94vw);flex-wrap:wrap';
      d.innerHTML = '<span style="font-size:26px">🔄</span> <span style="flex:1;min-width:240px">' + (tried ? 'The update to build ' + b + ' did not load — this browser still runs build ' + APP_BUILD + '. Press <b>Ctrl+F5</b>; if it stays, ask the administrator to upload all files of build ' + b + '.' : '<b>Update required.</b> A new version of the system is available (build ' + b + ', you are on ' + APP_BUILD + '). The system updates now — please wait.<br><small data-cd style="opacity:.85"></small>') + '</span><button type="button" style="border:0;border-radius:8px;padding:8px 16px;font-weight:700;cursor:pointer;white-space:nowrap">' + (tried ? 'Try again' : 'Update now') + '</button><button type="button" data-l="1" style="display:none;border:0;background:transparent;color:#fff;cursor:pointer;text-decoration:underline;white-space:nowrap">Later</button>';
      W.appendChild(d); const go1 = () => { clearInterval(cd); go(b, d); }; d.querySelector('button').onclick = go1; d.querySelector('[data-l]').onclick = () => { ss.set(SK + '_later', b); W.remove(); };
      let n = 15; const cdE = d.querySelector('[data-cd]'); const cd = setInterval(() => { if (!document.body.contains(W) || tried) { clearInterval(cd); return; } if (cdE) cdE.textContent = 'Updating automatically in ' + n + ' s…'; if (n-- <= 0) go1(); }, 1000); if (cdE) cdE.textContent = 'Updating automatically in 15 s…';
      document.body.appendChild(W); } catch (e) {}
  }
  setTimeout(chk, 1500); setInterval(chk, 2 * 60 * 1000); document.addEventListener('visibilitychange', () => { if (!document.hidden) chk(); });
})();
