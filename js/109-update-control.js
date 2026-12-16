/* ============================================================
   🔄 UPDATE CONTROL (administrator) — who runs which version, and how each new version reaches the users
   • Every signed-in browser reports its running build (SharePoint App_Config_tbl › "UserVer:<user>", written by js/60-update-check.js).
   • The administrator chooses the TYPE of each update (App_Config_tbl › "UpdatePolicy"):
       Mandatory   = the blocking "new version" popup, the page updates by itself within 15 s (as before).
       Next login  = nobody is interrupted; the new version loads quietly when the user signs in again (or opens the page fresh).
   ============================================================ */
(function () {
  'use strict';
  const Q = s => document.querySelector(s), esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const isAdm = () => { try { return typeof isAdmin === 'function' && !!isAdmin(); } catch (e) { return false; } };
  const ITEM = 'UpdatePolicy', PFX = 'UserVer:';
  const S = { rows: [], latest: '', pol: { def: 'mandatory', per: {} }, mode: 'mandatory', def: 'mandatory', filt: 'all', msg: '', busy: false, loaded: false, at: '' };
  const serial = b => (typeof APP_START !== 'undefined' ? APP_START : '02.78.26') + '.' + String(Math.max(1, +b - 472)).padStart(2, '0');
  const ago = iso => { if (!iso) return '—'; const t = Date.parse(iso); if (!isFinite(t)) return '—'; const m = Math.round((Date.now() - t) / 60000); if (m < 2) return 'just now'; if (m < 60) return m + ' min ago'; const h = Math.round(m / 60); if (h < 24) return h + ' h ago'; const d = Math.round(h / 24); return d + ' day' + (d > 1 ? 's' : '') + ' ago'; };
  const stOf = r => { if (!r.b) return { k: 'none', t: '— no report yet', c: '#64748b' }; if (!S.latest || r.b === S.latest) return { k: 'ok', t: '✔ Up to date', c: '#047857' }; if (r.p && r.p === S.latest) return { k: 'pend', t: '⏳ Waiting for next login', c: '#b45309' }; return { k: 'behind', t: '⚠ Behind', c: '#b91c1c' }; };

  const MONS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'], p2 = n => String(n).padStart(2, '0');
  const fdt = iso => { const d = new Date(iso); return iso && isFinite(d) ? p2(d.getDate()) + ' ' + MONS[d.getMonth()] + ' ' + d.getFullYear() + ' · ' + p2(d.getHours()) + ':' + p2(d.getMinutes()) : '—'; };
  const dur = ms => { if (!isFinite(ms) || ms < 0) return '—'; const m = Math.round(ms / 60000); return m < 1 ? '< 1 min' : m < 60 ? m + ' min' : Math.floor(m / 60) + ' h ' + p2(m % 60) + ' min'; };
  /* activity: Active = signed in with a heartbeat in the last 7 min · Idle = signed in, no heartbeat for 7–60 min (no activity / tab closed) · Offline = signed out, or silent for over an hour */
  const actOf = r => { if (!r.li && !r.on && !r.lo) return { k: 'none', t: '— never seen', c: '#64748b' }; const age = Date.now() - Date.parse(r.at || 0); if (r.on === 1 && age <= 7 * 60e3) return { k: 'active', t: '🟢 Active now', c: '#047857' }; if (r.on === 1 && age <= 60 * 60e3) return { k: 'idle', t: '🟡 Idle', c: '#b45309' }; return { k: 'off', t: '⚪ Offline', c: '#64748b' }; };
  const lastOut = r => { if (!r.li) return '—'; const a = actOf(r); if (a.k === 'active') return r.lo ? fdt(r.lo) : '—'; return r.on === 1 ? 'closed without signing out' : (r.lo ? fdt(r.lo) : '—'); };
  const sessLen = r => { if (!r.li) return '—'; const a = actOf(r), li = Date.parse(r.li); if (a.k === 'active') return dur(Date.now() - li) + ' (running)'; const end = r.on === 1 ? Date.parse(r.at) : Date.parse(r.lo || r.at); return dur(end - li); };
  async function load() {
    S.busy = true; S.msg = 'Reading…'; render();
    try {
      try { const r = await fetch('version.json?t=' + Date.now(), { cache: 'no-store' }); if (r.ok) S.latest = String((await r.json()).build || ''); } catch (e) { }
      const c = await tpCtx(); if (!c) throw new Error('sign in / Site URL is not ready');
      const its = await fetchAllItems(c.siteId, c.listId, c.token), rows = [];
      its.forEach(x => { const f = x.fields || {}, t = String(f.Title || '').trim(); if (t === ITEM) { try { const j = JSON.parse(String(f.Config_Value || '{}')); S.pol = Object.assign({ def: 'mandatory', per: {} }, j); } catch (e) { } } else if (t.startsWith(PFX)) { try { const j = JSON.parse(String(f.Config_Value || '{}')); j.u = j.u || t.slice(PFX.length); rows.push(j); } catch (e) { } } });
      const have = new Set(rows.map(r => String(r.u || '').toLowerCase()));
      try { (users.list || []).forEach(u => { if (!have.has(String(u.username || '').toLowerCase())) rows.push({ u: u.username, n: u.displayName || '', r: u.role || '', b: '' }); }); } catch (e) { }
      S.rows = rows; S.def = S.pol.def || 'mandatory'; S.mode = (S.pol.per && S.pol.per[S.latest]) || S.def; S.loaded = true; S.at = new Date().toLocaleTimeString(); S.msg = '';
    } catch (e) { S.msg = '⚠ ' + e.message; }
    S.busy = false; render();
  }
  async function save() {
    if (!isAdm()) return; S.busy = true; S.msg = 'Saving…'; render();
    try {
      const c = await tpCtx(); if (!c) throw new Error('sign in / Site URL is not ready');
      const per = Object.assign({}, S.pol.per || {}); if (S.latest) per[S.latest] = S.mode; const keys = Object.keys(per).sort((a, b) => b - a).slice(0, 6), per2 = {}; keys.forEach(k => per2[k] = per[k]);
      const P = { def: S.def, per: per2, by: (typeof getCurrentUserValue === 'function' ? getCurrentUserValue() : '') || '', at: new Date().toISOString().slice(0, 16).replace('T', ' ') }, val = JSON.stringify(P);
      const its = await fetchAllItems(c.siteId, c.listId, c.token), ex = its.find(x => String((x.fields || {}).Title || '').trim() === ITEM);
      if (ex) await updateItem(c.siteId, c.listId, ex.id, spCoerceFields(c.listId, { Config_Value: val }), c.token); else await createItem(c.siteId, c.listId, { Title: ITEM, Config_Value: val }, c.token);
      S.pol = P; try { localStorage.setItem('orbit_updpol_v1', JSON.stringify(P)); } catch (e) { }
      S.msg = '✔ Saved — build ' + S.latest + ': ' + (S.mode === 'nextlogin' ? 'next login' : 'mandatory') + ' · future updates: ' + (S.def === 'nextlogin' ? 'next login' : 'mandatory') + '. Browsers pick this up within about 2 minutes.';
    } catch (e) { S.msg = '⚠ Could not save: ' + e.message; }
    S.busy = false; render();
  }

  function render() {
    const b = Q('#updadmBody'); if (!b) return;
    if (!isAdm()) { b.innerHTML = '<div style="padding:14px;color:#b91c1c">Only an administrator can open this page.</div>'; return; }
    const rows = S.rows.map(r => Object.assign({}, r, { st: stOf(r), ac: actOf(r) })), cnt = k => rows.filter(r => r.st.k === k).length, ca = k => rows.filter(r => r.ac.k === k).length, vis = rows.filter(r => S.filt === 'all' || r.st.k === S.filt || r.ac.k === S.filt);
    vis.sort((a, z) => { const o = { active: 0, idle: 1, off: 2, none: 3 }; return (o[a.ac.k] - o[z.ac.k]) || (Date.parse(z.li || 0) || 0) - (Date.parse(a.li || 0) || 0) || String(a.u).localeCompare(String(z.u)); });
    const tile = (n, l, c, f) => `<button type="button" data-ua="filt" data-f="${f}" style="border:1px solid ${S.filt === f ? c : '#e2e8f0'};background:${S.filt === f ? c + '18' : '#fff'};border-radius:12px;padding:10px 16px;min-width:130px;text-align:left;cursor:pointer"><div style="font-size:22px;font-weight:700;color:${c}">${n}</div><div style="font-size:12px;color:#475569">${l}</div></button>`;
    const radio = (name, val, cur, lab, sub) => `<label style="display:flex;gap:8px;align-items:flex-start;padding:8px 10px;border:1px solid ${cur === val ? '#6366f1' : '#e2e8f0'};border-radius:10px;background:${cur === val ? '#eef2ff' : '#fff'};cursor:pointer;flex:1;min-width:250px"><input type="radio" name="${name}" value="${val}" data-ua="${name}" ${cur === val ? 'checked' : ''} style="margin-top:3px"><span><b>${lab}</b><br><span style="font-size:12px;color:#64748b">${sub}</span></span></label>`;
    b.innerHTML = `
      <div style="display:flex;gap:10px;flex-wrap:wrap;margin-bottom:12px">${tile(rows.length, 'users in the list', '#334155', 'all')}${tile(ca('active'), '🟢 active now', '#047857', 'active')}${tile(ca('idle'), '🟡 idle', '#b45309', 'idle')}${tile(ca('off'), '⚪ offline', '#64748b', 'off')}${tile(cnt('ok'), '✔ up to date', '#047857', 'ok')}${tile(cnt('pend'), '⏳ waiting for next login', '#b45309', 'pend')}${tile(cnt('behind'), '⚠ behind (not yet updated)', '#b91c1c', 'behind')}${tile(cnt('none'), 'no report yet', '#64748b', 'none')}</div>
      <div style="border:1px solid #e2e8f0;border-radius:12px;padding:14px 16px;margin-bottom:14px">
        <div style="font-weight:700;margin-bottom:2px">Update type</div>
        <div style="font-size:12.5px;color:#64748b;margin-bottom:10px">Latest build on the server: <b>${esc(S.latest || '—')}</b>${S.latest ? ' (version ' + esc(serial(S.latest)) + ')' : ''}. Users already on it are not affected.</div>
        <div style="font-weight:600;font-size:13px;margin:4px 0">For build ${esc(S.latest || '—')}</div>
        <div style="display:flex;gap:10px;flex-wrap:wrap">${radio('mode', 'mandatory', S.mode, '⛔ Mandatory', 'A blocking popup — the page updates by itself within 15 seconds. Use it for fixes that cannot wait.')}${radio('mode', 'nextlogin', S.mode, '🕒 At next login', 'Nobody is interrupted. Each user gets the new version the next time he signs in or opens the page.')}</div>
        <div style="font-weight:600;font-size:13px;margin:12px 0 4px">Default for future updates</div>
        <div style="display:flex;gap:10px;flex-wrap:wrap">${radio('def', 'mandatory', S.def, 'Mandatory', 'Applies to a new build until you choose a type for it.')}${radio('def', 'nextlogin', S.def, 'At next login', 'Applies to a new build until you choose a type for it.')}</div>
        <div style="margin-top:12px;display:flex;gap:8px;align-items:center;flex-wrap:wrap"><button type="button" class="success" data-ua="save" ${S.busy ? 'disabled' : ''}>💾 Save update type</button><span style="font-size:12px;color:#64748b">Last saved: ${esc(S.pol.at || '—')}${S.pol.by ? ' by ' + esc(S.pol.by) : ''}</span></div>
      </div>
      <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin-bottom:6px"><button type="button" class="secondary" data-ua="reload" ${S.busy ? 'disabled' : ''}>⟳ Refresh</button><span style="font-size:12px;color:#64748b">${S.at ? 'Read at ' + esc(S.at) + ' · ' : ''}Active = a heartbeat in the last 7 min · Idle = signed in but silent for 7–60 min · Offline = signed out or silent for over an hour. A user appears here after he signs in with this build or newer; the last logout is recorded per browser. Press Refresh to update the list.</span></div>
      <div class="whk-w" style="overflow:auto"><table class="whk-t" id="updadmTbl"><thead><tr><th>User</th><th>Name</th><th>Role</th><th>Activity</th><th>Last login</th><th>Last logout</th><th>Last session</th><th>Running version</th><th>Build</th><th>Version status</th><th>Waiting for</th><th>Last seen</th><th>Device</th></tr></thead><tbody>${vis.map(r => `<tr><td><b>${esc(r.u)}</b></td><td>${esc(r.n)}</td><td>${esc(r.r)}</td><td style="color:${r.ac.c};font-weight:600;white-space:nowrap">${r.ac.t}</td><td style="white-space:nowrap">${esc(fdt(r.li))}</td><td style="white-space:nowrap">${esc(lastOut(r))}</td><td style="white-space:nowrap">${esc(sessLen(r))}</td><td>${r.b ? esc(r.s || serial(r.b)) : '—'}</td><td class="n">${esc(r.b || '—')}</td><td style="color:${r.st.c};font-weight:600;white-space:nowrap">${r.st.t}</td><td>${r.p ? 'build ' + esc(r.p) : '—'}</td><td>${esc(ago(r.at))}</td><td>${esc((r.m === 'phone' ? '📱 ' : r.b ? '🖥 ' : '') + (r.ua || ''))}</td></tr>`).join('') || '<tr><td colspan="13">' + (S.loaded ? 'No users in this filter.' : 'Press Refresh to read the users.') + '</td></tr>'}</tbody></table></div>`;
    const st = Q('#updadmStatus'); if (st) st.textContent = S.msg || '';
  }
  document.addEventListener('click', e => { const v = Q('#view-updadm'); if (!v || !v.contains(e.target)) return; const t = e.target.closest('[data-ua]'); if (!t) return; const a = t.dataset.ua; if (a === 'filt') { S.filt = S.filt === t.dataset.f ? 'all' : t.dataset.f; render(); } else if (a === 'reload') load(); else if (a === 'save') save(); else if (a === 'mode') { S.mode = t.value; render(); } else if (a === 'def') { S.def = t.value; render(); } });

  function css() { if (Q('style#updadmCss')) return; const st = document.createElement('style'); st.id = 'updadmCss'; st.textContent = '#view-updadm .whk-t{width:100%;border-collapse:collapse;font-size:13px}#view-updadm .whk-t th{background:#eef2ff;color:#312e81;text-align:left;padding:8px 10px;border-bottom:1px solid #c7d2fe;font-weight:600;white-space:nowrap}#view-updadm .whk-t td{padding:7px 10px;border-bottom:1px solid #f1f5f9;vertical-align:middle}#view-updadm .whk-t tbody tr:hover{background:#f8fafc}#view-updadm .whk-t td.n{text-align:right}'; document.head.appendChild(st); }
  function mount() {
    css();
    if (!Q('#view-updadm')) { const ref = Q('#view-users'); const d = document.createElement('div'); d.className = 'view'; d.id = 'view-updadm';
      d.innerHTML = `<div class="card"><div class="card-header"><div class="card-title">🔄 Update control <span class="text-sm" style="font-weight:400;">— who runs which version · mandatory or next-login updates</span></div></div><div id="updadmStatus" style="font-size:12px;margin-bottom:6px;min-height:16px;color:var(--gray-600,#4b5563)"></div><div id="updadmBody"></div></div>`;
      if (ref) ref.insertAdjacentElement('afterend', d); else (Q('.view') ? Q('.view').parentNode : document.body).appendChild(d); }
    if (!Q('.nav-item[data-view="updadm"]')) { const ref = Q('.nav-item[data-view="users"]'); if (ref) { const n = document.createElement('div'); n.className = 'nav-item'; n.dataset.view = 'updadm'; n.dataset.perm = 'users'; n.innerHTML = '<span class="icon">🔄</span><span>Update control</span><span class="badge new">NEW</span>'; ref.insertAdjacentElement('afterend', n); } }
    try { if (typeof VIEW_META !== 'undefined' && !VIEW_META.updadm) VIEW_META.updadm = { title: 'Update control', sub: 'Who runs which version, and how each new version reaches the users' }; } catch (e) { }
    try { const el = Q('.nav-item[data-view="updadm"]'); if (el && typeof navOrig !== 'undefined' && navOrig && !navMeta.updadm) { navMeta.updadm = { el, name: 'Update control' }; const g = navOrig.groups.find(x => x.items.includes('users')); if (g && !g.items.includes('updadm')) { g.items.splice(g.items.indexOf('users') + 1, 0, 'updadm'); } navApply(true); } } catch (e) { }
    const nav = Q('.nav-item[data-view="updadm"]'); if (nav && !nav._ua) { nav._ua = 1; nav.addEventListener('click', () => { if (nav.classList.contains('locked')) return; document.querySelectorAll('.nav-item').forEach(n => n.classList.remove('active')); nav.classList.add('active'); document.querySelectorAll('.view').forEach(v => v.classList.remove('active')); const v = Q('#view-updadm'); if (v) v.classList.add('active'); try { Q('#topbarTitle').textContent = VIEW_META.updadm.title; Q('#topbarSub').textContent = VIEW_META.updadm.sub; } catch (e) { } render(); if (!S.loaded && !S.busy && isAdm()) load(); }); }
  }
  mount(); render();
  window.UPDCTL = { S, load, save, render };
})();
