/* ORBIT asset cache (build 619): the versioned files (js/…?v=NNN, css/…?v=NNN and the two pinned CDN libraries) are kept in the browser,
   so a refresh does not ask the server about 140+ files again. A changed file has a new ?v= number, so it is always fetched fresh;
   index.html, version.json and every data call are never cached here. */
const C = 'orbit-assets-v1';
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', e => e.waitUntil(self.clients.claim()));
self.addEventListener('fetch', e => {
  const r = e.request; if (r.method !== 'GET') return; let u; try { u = new URL(r.url); } catch (x) { return; }
  const mine = u.origin === self.location.origin && /\/(js|css)\/[^/]+$/.test(u.pathname) && /[?&]v=\d+/.test(u.search);
  const cdn = u.hostname === 'cdn.jsdelivr.net' && /\/npm\/[^/]+@\d/.test(u.pathname) || u.hostname === 'cdn.jsdelivr.net' && /\/npm\/@[^/]+\/[^/]+@\d/.test(u.pathname);
  if (!mine && !cdn) return;
  e.respondWith(caches.open(C).then(async c => {
    const hit = await c.match(r); if (hit) return hit;
    const res = await fetch(r);
    if (res && (res.ok || res.type === 'opaque')) { try { await c.put(r, res.clone()); if (mine) (await c.keys()).forEach(k => { const o = new URL(k.url); if (o.pathname === u.pathname && o.search !== u.search) c.delete(k); }); } catch (x) { } }
    return res;
  }));
});
