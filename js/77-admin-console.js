/* ============================================================
   ADMIN CONSOLE
   1) Module access — the administrator decides, per user (or for everybody), which sections are shown / view-only / hidden.
      Stored centrally in SharePoint (App_Config_tbl, item "UserAccess") and enforced on every user's screen after sign-in —
      a user cannot undo it from his own Settings.
   2) Logins & activity — every sign-in, sign-out, refused sign-in, section opened and action is logged with the user and sent
      to a SharePoint list (destination "System & login log"); the administrator reads it here.
   ============================================================ */
(function () {
  const Q = s => document.querySelector(s), esc = escapeHtml, ITEM = 'UserAccess', KEY = LS_BASE + '_useraccess', QK = LS_BASE + '_syslog_q', SKIPV = new Set(['admin', 'users', 'home', 'help']);
  const admin = () => typeof isAdmin === 'function' && !!isAdmin();
  const uname = u => String((u && u.username) || '').trim().toLowerCase();
  /* ---------- 1 · central access policy ---------- */
  const rdPol = () => { try { const j = JSON.parse(localStorage.getItem(KEY) || 'null'); return j && j.users ? j : { v: 1, users: {} }; } catch (e) { return { v: 1, users: {} }; } };
  const wrPol = p => { try { localStorage.setItem(KEY, JSON.stringify(p)); } catch (e) {} };
  /* the rule that applies to the signed-in (non-admin) user: his own entry wins over "Everyone" */
  /* the pages added in builds 576–617 are for administrators only until an administrator sets them to “Show” for a user (or for Everyone) — a page with no rule is hidden from everybody else */
  const ADMIN_ONLY = new Set(['lgtrips', 'api', 'cpx', 'uomm'].concat(Array.isArray(window.ORBIT_ADMIN_ONLY_PAGES) ? window.ORBIT_ADMIN_ONLY_PAGES : []));
  window.ORBIT_ADMIN_ONLY = ADMIN_ONLY;
  function eff() { const u = currentUser; if (!u || u.role === 'admin') return {}; const P = rdPol().users, a = (P['*'] || {}).m || {}, m = (P[uname(u)] || {}).m || {}, r = Object.assign({}, a, m); ADMIN_ONLY.forEach(v => { if (!r[v]) r[v] = 'hide'; }); return r; }
  const _lvl = acLevel;
  acLevel = function (view) { const b = _lvl.apply(this, arguments), e = eff()[view]; if (!e || SKIPV.has(view)) return b; if (e === 'hide') return 'none'; if (e === 'view') return b === 'none' ? b : 'view'; if (e === 'show') return b === 'none' && !((currentUser.viewAccess || {})[view] === false) ? 'full' : b; return b; };
  const _hp = hasPerm;
  hasPerm = function (perm) { if (_hp.apply(this, arguments)) return true; const e = eff(); for (const v in e) { if (e[v] !== 'show' || SKIPV.has(v)) continue; const el = document.querySelector('.nav-item[data-view="' + v + '"]'); if (el && el.dataset.perm === perm) return true; } return false; };
  const _apply = acApplyNav;
  acApplyNav = function () {
    _apply.apply(this, arguments);
    try { const e = eff(); if (Object.keys(e).length) { document.querySelectorAll('.nav-item[data-view]').forEach(el => { const v = el.dataset.view, s = e[v]; if (!s || SKIPV.has(v)) return; if (s === 'hide') { el.style.display = 'none'; el.classList.add('locked'); el.style.pointerEvents = 'none'; } else if (s === 'show' && (currentUser.viewAccess || {})[v] !== false) { el.style.display = ''; el.classList.remove('locked'); el.style.pointerEvents = ''; } });
      document.querySelectorAll('.sidebar-nav .nav-sub').forEach(g => { g.style.display = [...g.querySelectorAll('.nav-item')].some(n => n.style.display !== 'none') ? '' : 'none'; }); document.querySelectorAll('.sidebar-nav .nav-group').forEach(g => { g.style.display = [...g.querySelectorAll('.nav-item')].some(n => n.style.display !== 'none') ? '' : 'none'; }); acRoApply(); } } catch (x) {}
    /* a section that is hidden while it is open: go back to the home page */
    try { const cur = activeViewId(); if (cur && !SKIPV.has(cur) && acLevel(cur) === 'none') { const h = Q('.nav-item[data-view="home"]'); if (h) h.click(); } } catch (x) {}
  };
  async function polPull(silent) {
    try { const c = await tpCtx(); if (!c) return false; const all = await fetchAllItems(c.siteId, c.listId, c.token); try { bootApply(all); } catch (e) {} try { window.NLOOK && NLOOK.pull(all); } catch (e) {} const it = all.find(x => String((x.fields || {}).Title || '').trim() === ITEM);
      if (!it) { if (!silent) sectionToast('No “' + ITEM + '” row in ' + TP_LIST + ' yet — nothing is restricted centrally.', 'warn'); return false; }
      const j = JSON.parse(String((it.fields || {}).Config_Value || '')); if (!j || !j.users) return false; const old = JSON.stringify(rdPol().users); wrPol(j);
      if (JSON.stringify(j.users) !== old) { try { applyPermissions(); } catch (e) {} } if (!silent) sectionToast('✔ Access rules loaded from SharePoint.', 'success'); return true; }
    catch (e) { if (!silent) sectionToast('Could not read ' + TP_LIST + ': ' + e.message, 'warn'); return false; }
  }
  async function polPush(pol) {
    const cfg = Object.assign({}, pol, { v: 1, by: getCurrentUserValue(), at: new Date().toISOString() }); wrPol(cfg);
    const c = await tpCtx(); if (!c) throw new Error('sign in / Site URL is not ready'); const its = await fetchAllItems(c.siteId, c.listId, c.token), ex = its.find(x => String((x.fields || {}).Title || '').trim() === ITEM), val = JSON.stringify(cfg);
    if (ex) await updateItem(c.siteId, c.listId, ex.id, spCoerceFields(c.listId, { Config_Value: val }), c.token); else await createItem(c.siteId, c.listId, { Title: ITEM, Config_Value: val }, c.token);
  }
  { const prev = onLoginComplete; onLoginComplete = function () { const r = prev.apply(this, arguments); setTimeout(() => polPull(true), 500); return r; }; setInterval(() => { if (currentUser) polPull(true); }, 5 * 60 * 1000); }


  /* ---------- loading screen: the administrator picks one of the 22 designs; it is kept in SharePoint and copied to every browser ---------- */
  const BT = () => window.ORBIT_BOOT, BITEM = 'LoadingScreen';
  const btNow = () => { try { return BT().current(); } catch (e) { return 'T'; } };
  function bootApply(items) { const B = BT(); if (!B) return; const it = (items || []).find(x => String((x.fields || {}).Title || '').trim() === BITEM); if (!it) return; let id = ''; try { id = JSON.parse(String((it.fields || {}).Config_Value || '')).id; } catch (e) { id = String((it.fields || {}).Config_Value || '').trim(); }
    if (B.themes.some(t => t.id === id) && id !== localStorage.getItem(B.key)) localStorage.setItem(B.key, id); }
  async function bootPush(id) { const B = BT(); localStorage.setItem(B.key, id); const c = await tpCtx(); if (!c) throw new Error('sign in / Site URL is not ready'); const its = await fetchAllItems(c.siteId, c.listId, c.token), ex = its.find(x => String((x.fields || {}).Title || '').trim() === BITEM), val = JSON.stringify({ id, by: getCurrentUserValue(), at: new Date().toISOString() });
    if (ex) await updateItem(c.siteId, c.listId, ex.id, spCoerceFields(c.listId, { Config_Value: val }), c.token); else await createItem(c.siteId, c.listId, { Title: BITEM, Config_Value: val }, c.token); }
  let btSel = null, btTimer = null;
  function bootHtml() { const B = BT(); if (!B) return '<div class="text-sm">The loading-screen designs are not loaded.</div>'; if (!btSel) btSel = btNow(); const saved = btNow();
    return `<div class="text-sm" style="margin-bottom:10px">Choose the design shown while ORBIT opens or refreshes, for <b>every user</b>. Default: <b>${esc(B.get(B.def).n)}</b>. Selected: <b>${esc(B.get(btSel).n)}</b>${btSel !== saved ? ' <span style="color:#b45309">(not saved yet)</span>' : ''}. Users see the change the next time they open ORBIT after signing in.</div>
      <div class="btn-row" style="gap:8px;margin-bottom:12px"><button type="button" class="primary" data-ad="bt-save">💾 Save for everyone</button><button type="button" class="secondary" data-ad="bt-full">🖥 Preview full screen</button><button type="button" class="secondary" data-ad="bt-def">↩ Back to default (${esc(B.get(B.def).n)})</button></div>
      <div id="adMsg" class="text-sm" style="margin:-4px 0 10px;min-height:18px"></div>
      <div style="display:grid;grid-template-columns:repeat(auto-fill,minmax(230px,1fr));gap:12px">${B.themes.map(t => `<div data-bt="${t.id}" style="cursor:pointer;border:2px solid ${t.id === btSel ? 'var(--primary,#702c8c)' : 'var(--border)'};border-radius:12px;padding:8px;background:var(--card)"><div class="bt-th" data-btp="${t.id}"></div><div style="display:flex;justify-content:space-between;gap:6px;margin-top:6px;font-size:13px"><b>${esc(t.n)}</b>${t.id === saved ? '<span style="color:#15803d;font-weight:600">✔ in use</span>' : ''}</div><div class="text-sm" style="opacity:.75">${esc(t.d)}</div></div>`).join('')}</div>`; }
  function bootThumbs() { const B = BT(); if (!B) return; const hs = [...document.querySelectorAll('.bt-th[data-btp]')]; hs.forEach(h => { if (h.firstChild) return; const st = document.createElement('div'); st.className = 'bt-st'; st.innerHTML = B.get(h.dataset.btp).h(); h.appendChild(st); }); const fit = () => document.querySelectorAll('.bt-th[data-btp] > .bt-st').forEach(st => { st.style.transform = 'scale(' + (st.parentNode.clientWidth / 960) + ')'; }); fit();
    clearInterval(btTimer); btTimer = setInterval(() => { const ths = document.querySelectorAll('.bt-th[data-btp] > .bt-st'); if (!ths.length) { clearInterval(btTimer); return; } const P = Math.min(100, (((Date.now() - 0) / 90) % 125) / 1.05); ths.forEach(st => { try { B.upd(st, P, Math.round(P * 1.44), 144); } catch (e) {} }); fit(); }, 150); }
  function bootFull() { const B = BT(); if (!B) return; const o = document.createElement('div'); o.id = 'btFull'; o.className = 'bt-st'; o.style.cssText = 'position:fixed;inset:0;z-index:2147483640;cursor:pointer'; B.mount(o, btSel); document.body.appendChild(o); const t0 = Date.now(), iv = setInterval(() => { const P = Math.min(100, (((Date.now() - t0) / 90) % 125) / 1.05); try { B.upd(o, P, Math.round(P * 1.44), 144); } catch (e) {} }, 120);
    const x = document.createElement('div'); x.textContent = 'Click or press Esc to close'; x.style.cssText = 'position:absolute;left:50%;bottom:12px;transform:translateX(-50%);font:12px system-ui;color:#fff;background:rgba(0,0,0,.55);padding:6px 12px;border-radius:999px;z-index:9'; o.appendChild(x); try { o.requestFullscreen && o.requestFullscreen().catch(() => {}); } catch (e) {}
    const close = () => { clearInterval(iv); document.removeEventListener('keydown', kd, true); try { if (document.fullscreenElement) document.exitFullscreen(); } catch (e) {} o.remove(); }, kd = e => { if (e.key === 'Escape') close(); }; o.addEventListener('click', close); document.addEventListener('keydown', kd, true); }

  /* ---------- 2 · system & login log ---------- */
  utRegister('syslog', { section: 'Administration', label: 'System & login log → SharePoint', fields: () => [
    { key: 'when', label: 'Date & time', alias: ['when', 'timestamp', 'datetime', 'date', 'time', 'logtime'] },
    { key: 'user', label: 'User', alias: ['user', 'username', 'userid', 'loginname', 'person'] },
    { key: 'role', label: 'Role', alias: ['role', 'userrole'] },
    { key: 'kind', label: 'Event', alias: ['kind', 'event', 'eventtype', 'type', 'action', 'category'] },
    { key: 'module', label: 'Section / module', alias: ['module', 'section', 'view', 'page', 'screen'] },
    { key: 'detail', label: 'Detail', alias: ['detail', 'details', 'description', 'message', 'activity', 'title'] },
    { key: 'device', label: 'Browser / device', alias: ['device', 'browser', 'useragent', 'client', 'platform'] },
    { key: 'session', label: 'Session ID', alias: ['session', 'sessionid', 'sid'] },
    { key: 'ip', label: 'IP address', alias: ['ip', 'ipaddress', 'publicip', 'clientip'] },
    { key: 'location', label: 'Location (city, country)', alias: ['location', 'city', 'geo', 'place', 'country'] },
    { key: 'coords', label: 'Coordinates (lat,lon)', alias: ['coords', 'coordinates', 'latlon', 'gps', 'latlong'] },
    { key: 'devtype', label: 'Device type', alias: ['devicetype', 'devtype', 'formfactor'] },
    { key: 'os', label: 'Operating system', alias: ['os', 'operatingsystem', 'ostype', 'platformos'] },
    { key: 'devuser', label: 'Device user (Microsoft account)', alias: ['deviceuser', 'devuser', 'machineuser', 'msaccount', 'upn'] },
    { key: 'appver', label: 'System version (build)', alias: ['appversion', 'appver', 'systemversion', 'version', 'appbuild', 'build'] }],
    note: 'Used by 🛡 Admin Console → Logins & activity. Every sign-in, sign-out, refused sign-in, section opened and action is added here, one row each; sign-ins also carry IP, location, device, OS, device user and the system version. Create a list (Title + the columns below) and map it.' });
  let SID = ''; try { SID = sessionStorage.getItem(LS_BASE + '_sid') || ''; if (!SID) { SID = uid(); sessionStorage.setItem(LS_BASE + '_sid', SID); } } catch (e) { SID = uid(); }
  const device = (() => { const u = navigator.userAgent || '', b = /Edg\//.test(u) ? 'Edge' : /OPR\//.test(u) ? 'Opera' : /Chrome\//.test(u) ? 'Chrome' : /Firefox\//.test(u) ? 'Firefox' : /Safari\//.test(u) ? 'Safari' : 'Browser', o = /Android/.test(u) ? 'Android' : /iPhone|iPad/.test(u) ? 'iOS' : /Windows/.test(u) ? 'Windows' : /Mac OS/.test(u) ? 'macOS' : /Linux/.test(u) ? 'Linux' : ''; return b + (o ? ' · ' + o : '') + (document.body.classList.contains('mobile') || /Mobi/.test(u) ? ' · mobile' : ''); })();
  /* ---- where / what the user signed in from: IP, location, device type, operating system, device user ---- */
  const ENV = { ip: '', location: '', coords: '', devtype: '', os: '', devuser: '' }, EK = LS_BASE + '_env';
  (function () { const u = navigator.userAgent || '', ud = navigator.userAgentData;
    ENV.devtype = /iPad|Tablet|Android(?!.*Mobile)/i.test(u) ? 'Tablet' : (/Mobi|iPhone|Android/i.test(u) || (ud && ud.mobile)) ? 'Mobile' : 'Desktop / Laptop';
    ENV.os = /Windows NT 10/.test(u) ? 'Windows' : /Windows/.test(u) ? 'Windows' : /Android ([\d.]+)/.test(u) ? 'Android ' + RegExp.$1 : /iPhone OS ([\d_]+)|CPU OS ([\d_]+)/.test(u) ? 'iOS ' + (RegExp.$1 || RegExp.$2).replace(/_/g, '.') : /Mac OS X/.test(u) ? 'macOS' : /CrOS/.test(u) ? 'ChromeOS' : /Linux/.test(u) ? 'Linux' : '';
    try { if (ud && ud.getHighEntropyValues) ud.getHighEntropyValues(['platform', 'platformVersion', 'model']).then(h => { const v = parseInt(String(h.platformVersion || '0').split('.')[0], 10) || 0; if (h.platform === 'Windows') ENV.os = v >= 13 ? 'Windows 11' : 'Windows 10'; else if (h.platform) ENV.os = h.platform + (h.platformVersion ? ' ' + h.platformVersion : ''); if (h.model) ENV.devtype += ' · ' + h.model; }).catch(() => {}); } catch (e) {}
    try { const c = JSON.parse(sessionStorage.getItem(EK) || 'null'); if (c && Date.now() - c.at < 30 * 60 * 1000) Object.assign(ENV, c.v); } catch (e) {} })();
  const devUser = () => { try { const a = typeof ms_app !== 'undefined' && ms_app && ms_app.getAllAccounts()[0]; return a ? (a.username || a.name || '') : ''; } catch (e) { return ''; } };
  let envBusy = false;
  async function envLoad() {
    ENV.devuser = devUser() || ENV.devuser; if (ENV.ip || envBusy) return; envBusy = true;
    const get = async (u, ms) => { const c = new AbortController(), t = setTimeout(() => c.abort(), ms || 6000); try { const r = await fetch(u, { signal: c.signal }); return await r.json(); } finally { clearTimeout(t); } };
    try { let j = null; try { j = await get('https://ipwho.is/'); if (!j || j.success === false) j = null; } catch (e) {}
      if (j) { ENV.ip = j.ip || ''; ENV.location = [j.city, j.region, j.country].filter(Boolean).join(', '); if (j.latitude != null) ENV.coords = (+j.latitude).toFixed(4) + ',' + (+j.longitude).toFixed(4); }
      else { try { const k = await get('https://ipapi.co/json/'); if (k && k.ip) { ENV.ip = k.ip; ENV.location = [k.city, k.region, k.country_name].filter(Boolean).join(', '); if (k.latitude != null) ENV.coords = (+k.latitude).toFixed(4) + ',' + (+k.longitude).toFixed(4); } } catch (e) {} }
      if (!ENV.ip) { try { const k = await get('https://api.ipify.org?format=json'); ENV.ip = (k && k.ip) || ''; } catch (e) {} }
      /* precise GPS only when the user has already allowed it for this site (never prompts) */
      try { if (navigator.permissions && navigator.geolocation) { const ps = await navigator.permissions.query({ name: 'geolocation' }); if (ps.state === 'granted') await new Promise(res => navigator.geolocation.getCurrentPosition(pos => { ENV.coords = pos.coords.latitude.toFixed(5) + ',' + pos.coords.longitude.toFixed(5) + ' (GPS)'; res(); }, () => res(), { timeout: 6000, maximumAge: 600000 })); } } catch (e) {}
      if (ENV.ip) try { sessionStorage.setItem(EK, JSON.stringify({ at: Date.now(), v: ENV })); } catch (e) {};
    } finally { envBusy = false; } }
  setTimeout(envLoad, 800);
  const qRead = () => { try { return JSON.parse(localStorage.getItem(QK) || '[]') || []; } catch (e) { return []; } }, qWrite = a => { try { localStorage.setItem(QK, JSON.stringify(a.slice(-3000))); } catch (e) {} };
  /* IP, location, device, OS, device user and the system version are captured with EVERY event (build 620) */
  const isLg = k => k === 'login' || k === 'login-failed', appVer = () => { try { return 'Build ' + APP_BUILD + ' (' + APP_SERIAL + ')'; } catch (e) { return ''; } };
  const LUK = LS_BASE + '_lastuser'; let lastUser = '', lastRole = ''; try { lastUser = localStorage.getItem(LUK) || ''; } catch (e) {} const syncU = () => { try { if (currentUser && currentUser.username) { lastUser = currentUser.username; lastRole = currentUser.role; localStorage.setItem(LUK, lastUser); } } catch (e) {} }; setInterval(syncU, 1000);
  const ev = (kind, detail, user, module) => { const u = user || (currentUser && currentUser.username) || lastUser || ''; syncU(); qWrite(qRead().concat([Object.assign({ when: new Date().toISOString(), user: u, role: (currentUser && currentUser.role) || (u === lastUser ? lastRole : ''), kind, module: module == null ? (() => { try { return activeViewId(); } catch (e) { return ''; } })() : module, detail: String(detail || '').slice(0, 480), device, session: SID }, { ip: ENV.ip, location: ENV.location, coords: ENV.coords, devtype: ENV.devtype, os: ENV.os, devuser: devUser() || ENV.devuser, appver: appVer() })])); };
  /* readable page and action names for the log; background loads are not user actions */
  const pgName = m => { m = String(m || ''); if (!m) return ''; try { const t = VIEW_META[m] && VIEW_META[m].title; if (t) return t; } catch (e) {} try { const n = document.querySelector('.nav-item[data-view="' + m + '"]'); if (n) { const t = (n.querySelector('.nav-label,.nav-text,span:not(.badge)') || n).textContent.replace(/\s+/g, ' ').trim().replace(/\s+(NEW|PRO|BETA)$/i, ''); if (t) return t; } } catch (e) {} return ({ home: 'Dashboard', warehouse: 'Batch Allocation (FEFO)' })[m] || m; };
  const isAuto = r => r && r.kind === 'warehouse' && (/^UOM list ".+" loaded: \d+ SKUs$/.test(r.detail || '') || /^FEFO index \(/.test(r.detail || '') || /^FEFO Refresh All:/.test(r.detail || ''));
  const actLbl = (r, k) => { if (r.kind !== 'warehouse') return k ? k[1] : r.kind; const d = String(r.detail || ''); return /error|failed|failure/i.test(d) ? 'Error' : /exported|Excel|CSV|printed|opened in a new tab/i.test(d) ? 'Export' : /uploaded|upload →|→ "|saved/i.test(d) ? 'Upload' : /loaded|parsed|read/i.test(d) ? 'Data loaded' : 'Action'; };
  const _add = addActivity;
  addActivity = function (k, d) {
    const r = _add.apply(this, arguments);
    try { if (k === 'throttle') return r; d = String(d || ''); let kind = k, user = '';
      if (k === 'auth') { if (/^Signed in as /i.test(d)) { kind = 'login'; user = d.replace(/^Signed in as /i, ''); } else if (/^Signed out/i.test(d)) { kind = 'logout'; user = lastUser; } else if (/Sign-in refused/i.test(d)) { kind = 'login-failed'; user = (/refused:\s*(.+?)\s*(?:\(|—|$)/i.exec(d) || [])[1] || ''; } else kind = 'admin'; }
      ev(kind, d, user, kind === 'login' || kind === 'logout' || kind === 'login-failed' ? '' : null); if (kind === 'login') setTimeout(flush, 4000); } catch (e) {}
    return r; };
  /* a section was opened */
  let lastOpen = '', lastAt = 0;
  document.addEventListener('click', e => { const n = e.target.closest && e.target.closest('.nav-item[data-view]'); if (!n || n.classList.contains('locked') || !currentUser) return; const v = n.dataset.view; if (v === lastOpen && Date.now() - lastAt < 4000) return; lastOpen = v; lastAt = Date.now(); let t = v; try { t = VIEW_META[v].title; } catch (x) { t = (n.textContent || v).trim(); } ev('open', 'Opened: ' + t, null, v); }, true);
  const lo = Q('#logoutBtn'); if (lo) lo.addEventListener('click', () => { syncU(); try { flush(); } catch (e) {} }, true);
  /* the SharePoint log list needs a column for each detail (IP, location, device …); a missing one means the value is not saved — find it, map it by name when it exists, and tell the admin when it does not */
  const NEWK = ['session', 'ip', 'location', 'coords', 'devtype', 'os', 'devuser', 'appver'], CREATE = { session: 'SessionID', ip: 'IP', location: 'Location', coords: 'Coordinates', devtype: 'DeviceType', os: 'OS', devuser: 'DeviceUser', appver: 'AppVersion' };
  let colDone = 0;
  async function colCheck(force) { if (colDone && !force) return; try { const cfg = utGet('syslog'), tk = getGlobalAccessToken(), site = getGlobalSiteUrl(); if (!cfg.list || !tk || !site) return; colDone = 1;
      const ids = await resolveIds(site, cfg.list, tk), cols = (await fetchColumns(ids.siteId, ids.listId, tk)).filter(x => !READ_ONLY_COLUMNS.has(x.name.toLowerCase())), map = Object.assign({}, cfg.map), miss = []; let ch = 0;
      utFields('syslog').filter(f => NEWK.includes(f.key)).forEach(f => { const m = map[f.key]; if (m && m !== SKIP_VALUE && cols.some(c => c.name === m)) return; const als = [f.key, f.label, ...(Array.isArray(f.alias) ? f.alias : [f.alias])].filter(Boolean).map(utNz), hit = cols.find(c => als.includes(utNz(c.name)) || als.includes(utNz(c.displayName))); if (hit) { map[f.key] = hit.name; ch++; } else miss.push(f.key); });
      if (ch) { cfg.map = map; utSet('syslog', cfg); } A.colMiss = miss; A.colList = cfg.list; A.colFixed = ch; } catch (e) { colDone = 0; } }
  let busy = false;
  async function flush() {
    if (busy) return; await envLoad(); try { await colCheck(); } catch (e) {} let q = qRead(); if (!q.length) return; if (q.some(x => !x.appver || !x.os || (ENV.ip && !x.ip))) { q = q.map(x => Object.assign(x, { appver: x.appver || appVer(), devtype: x.devtype || ENV.devtype, os: x.os || ENV.os, devuser: x.devuser || devUser() || ENV.devuser }, x.ip || !ENV.ip ? {} : { ip: ENV.ip, location: ENV.location, coords: ENV.coords })); qWrite(q); } let ok = false; try { ok = !!getGlobalAccessToken() && !!getGlobalSiteUrl() && utReady('syslog'); } catch (e) {} if (!ok) return; busy = true; window.__orbQuiet = true;
    try { const part = q.slice(0, 40), r = await utPush('syslog', part, x => x.kind); if (r.ok || !r.fail) qWrite(qRead().slice(part.length)); else if (r.fail && !r.ok) throw new Error((r.errors && r.errors[0]) || 'refused'); } catch (e) { /* keep the queue; try again later */ }
    window.__orbQuiet = false; busy = false; if (qRead().length > 40) setTimeout(flush, 500); }
  setInterval(flush, 60000); setTimeout(flush, 6000);
  window.addEventListener('pagehide', () => { try { flush(); } catch (e) {} });

  /* ---------- admin screen ---------- */
  const A = { tab: 'acc', who: '*', q: '', pol: null, log: [], src: '', loaded: false, f: { u: '', k: '', from: '', to: '', q: '' }, msg: '' };
  const KIND = { login: ['#16a34a', 'Sign-in'], logout: ['#64748b', 'Sign-out'], 'login-failed': ['#dc2626', 'Refused'], open: ['#2563eb', 'Opened'], export: ['#7c3aed', 'Export'], upload: ['#0891b2', 'Upload'], edit: ['#d97706', 'Edit'], error: ['#dc2626', 'Error'], email: ['#9333ea', 'Email'], settings: ['#475569', 'Settings'], admin: ['#be185d', 'Admin'], warehouse: ['#0d9488', 'Warehouse'] };
  const day = d => d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
  const say = (t, bad) => { A.msg = t; const e = Q('#adMsg'); if (e) { e.textContent = t; e.style.color = bad ? '#b45309' : ''; } };
  function mods() {   /* the groups & pages exactly as the users see them (admin-arranged groups / sub-groups included) + any page that appeared after the first scan */
    navCapture(); document.querySelectorAll('.sidebar-nav .nav-item[data-view]').forEach(el => { const v = el.dataset.view; if (v && !navMeta[v]) navMeta[v] = { el, name: ((el.querySelector('span:nth-child(2)') || el).textContent || v).trim(), icon: (el.querySelector('.icon') || {}).textContent || '' }; });
    let lay; try { lay = navLayout(); } catch (e) { lay = navCapture(); }
    const out = [], seen = new Set(), add = (name, list) => { const items = list.filter(v => !SKIPV.has(v) && navMeta[v] && !seen.has(v)).map(v => { seen.add(v); return { v, n: navMeta[v].name, i: navMeta[v].icon }; }); if (items.length) out.push({ g: name, items }); };
    lay.groups.forEach(g => { add(g.name, g.items || []); (g.subs || []).forEach(x => add(g.name + ' › ' + x.name, x.items || [])); });
    add('Other', Object.keys(navMeta)); return out; }
  { const _na = navApply; navApply = function () { const r = _na.apply(this, arguments); try { if (A.tab === 'acc' && typeof activeViewId === 'function' && activeViewId() === 'admin' && !(document.activeElement && document.activeElement.closest && document.activeElement.closest('#adQ'))) draw(); } catch (e) {} return r; }; }
  /* people who sign in through the SharePoint login list (LoginUserList), appear in the activity log, or were added by hand — not only the users saved on this device */
  const XKEY = (typeof LS_BASE !== 'undefined' ? LS_BASE : 'app') + '_adm_extra_users';
  const xManual = () => { try { return JSON.parse(localStorage.getItem(XKEY) || '[]') || []; } catch (e) { return []; } };
  const xSave = a => { try { localStorage.setItem(XKEY, JSON.stringify(a)); } catch (e) { } };
  A.extra = A.extra || []; A.xTried = false;
  const fget = (f, names) => { for (const n of names) { for (const k in f) if (String(k).toLowerCase().replace(/[^a-z]/g, '') === n && f[k] != null && f[k] !== '') return String(typeof f[k] === 'object' ? (f[k].Value || f[k].Title || '') : f[k]).trim(); } return ''; };
  async function xLoad() { if (A.xTried) return; A.xTried = true; const out = []; try { if (typeof lulFetch === 'function') { const r = await lulFetch(); if (r && r.state === 'ok') r.items.forEach(it => { const f = it.fields || {}, un = fget(f, ['username', 'user', 'login', 'loginname', 'title', 'name']), dn = fget(f, ['displayname', 'fullname', 'employeename', 'name']) || un, rl = fget(f, ['role']); if (un && !/admin/i.test(rl)) out.push({ username: un, displayName: dn, role: 'login', x: 1 }); }); } } catch (e) { }
    A.extra = out; if (adminOpen()) draw(); }
  const allExtra = () => { const seen = new Set(users.list.map(uname)), o = []; const add = x => { const k = uname(x); if (k && !seen.has(k)) { seen.add(k); o.push(Object.assign({ x: 1 }, x)); } };
    A.extra.forEach(add); xManual().forEach(n => add({ username: n, displayName: n, role: 'manual' })); (A.log || []).forEach(r => { if (r.user && !/^(system|unknown|\s*)$/i.test(r.user)) add({ username: r.user, displayName: r.user, role: 'log' }); }); return o; };
  const people = () => users.list.filter(u => u.role !== 'admin').concat(allExtra()).sort((a, b) => String(a.displayName || a.username).localeCompare(String(b.displayName || b.username)));
  const stateOf = (who, v) => ((A.pol.users[who] || {}).m || {})[v] || '';
  function accHtml() {
    const P = people(), who = A.who, isAll = who === '*', e = (A.pol.users[who] || {}).m || {}, all = (A.pol.users['*'] || {}).m || {}, q = A.q.toLowerCase();
    const cnt = Object.values(e).filter(Boolean).length;
    const opts = [['', isAll ? 'Default (by role)' : 'Same as Everyone / role'], ['show', '✅ Show'], ['view', '👁 View only'], ['hide', '🚫 Hide']];
    return `<div class="btn-row" style="gap:10px;align-items:flex-end;flex-wrap:wrap;margin:6px 0 10px"><div class="form-group" style="margin:0;min-width:280px"><label>Set the access of</label><select id="adWho"><option value="*" ${isAll ? 'selected' : ''}>👥 Everyone (all non-admin users)</option>${P.map(u => `<option value="${esc(uname(u))}" ${who === uname(u) ? 'selected' : ''}>${esc(u.displayName || u.username)} · ${esc(u.username)} · ${esc((ROLES[u.role] || {}).label || ({ login: 'Login list', manual: 'Added', log: 'From log' }[u.role]) || u.role)}${(A.pol.users[uname(u)] || {}).m && Object.keys(A.pol.users[uname(u)].m).length ? ' · ' + Object.keys(A.pol.users[uname(u)].m).length + ' rule(s)' : ''}</option>`).join('')}</select></div>
      <div class="form-group" style="margin:0"><label>Find a section</label><input id="adQ" type="search" placeholder="🔍 section name…" value="${esc(A.q)}"></div>
      <button class="success" type="button" data-ad="push">☁ Publish to SharePoint</button><button class="ghost small" type="button" data-ad="pull">⬇ Load from SharePoint</button><button class="ghost small" type="button" data-ad="adduser" title="Add a user who is not in the list yet">➕ Add user</button><button class="ghost small" type="button" data-ad="clear">↺ Clear this ${isAll ? 'rule set' : 'user\'s rules'}</button></div>
      <div class="text-sm" style="margin:0 0 6px">${isAll ? 'Rules for <b>everybody</b> (administrators are never restricted). A rule set for one user overrides these.' : 'Rules for <b>' + esc(who) + '</b> — they override the “Everyone” rules.'} <b>${cnt}</b> rule(s) here. <span id="adMsg"></span></div>
      <div class="text-sm" style="margin:0 0 8px;color:var(--gray-600)">Changes are saved on this screen first; press <b>Publish to SharePoint</b> and they reach every user's screen within 5 minutes (or at his next sign-in). <b>Show</b> also opens a section his role would normally not allow. The user cannot change this from his own settings.</div>
      <div style="display:flex;gap:6px;flex-wrap:wrap;margin-bottom:8px"><button class="ghost small" type="button" data-ad="all-hide">🚫 Hide all sections</button><button class="ghost small" type="button" data-ad="all-show">✅ Show all sections</button><button class="ghost small" type="button" data-ad="all-def">Default for all</button></div>
      ${mods().map(g => { const its = g.items.filter(x => !q || (x.n + ' ' + g.g).toLowerCase().includes(q)); if (!its.length) return ''; return `<div class="card" style="margin:0 0 10px;padding:10px 12px"><div style="display:flex;gap:8px;align-items:center;margin-bottom:6px"><b>${esc(g.g)}</b><span style="flex:1"></span><button class="ghost small" type="button" data-ad="g-hide" data-g="${esc(g.g)}">Hide group</button><button class="ghost small" type="button" data-ad="g-def" data-g="${esc(g.g)}">Default</button></div>
        <div style="display:grid;grid-template-columns:repeat(auto-fill,minmax(300px,1fr));gap:6px 14px">${its.map(x => { const s = e[x.v] || '', inh = !s && all[x.v] && !isAll ? all[x.v] : ''; return `<div style="display:flex;gap:8px;align-items:center;justify-content:space-between;padding:3px 0;border-bottom:1px dashed var(--border)"><span style="min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">${esc(x.i)} ${esc(x.n)}${inh ? ' <span class="text-sm" style="color:#b45309">(Everyone: ' + inh + ')</span>' : ''}${!s && !inh && ADMIN_ONLY.has(x.v) ? ' <span class="text-sm" style="color:#b45309">🔒 admin only until set to Show</span>' : ''}</span><select data-mv="${esc(x.v)}" style="width:auto;margin:0;${s === 'hide' ? 'border-color:#dc2626;color:#b91c1c' : s === 'view' ? 'border-color:#d97706' : s === 'show' ? 'border-color:#16a34a' : ''}">${opts.map(o => `<option value="${o[0]}" ${s === o[0] ? 'selected' : ''}>${o[1]}</option>`).join('')}</select></div>`; }).join('')}</div></div>`; }).join('')}`;
  }
  /* ----- log reader ----- */
  async function readLog(manual) {
    try { await colCheck(true); } catch (e) {} const cfg = utGet('syslog'), local = qRead().map(x => Object.assign({}, x, { _loc: 1 })); let rows = [], src = '';
    try { if (cfg.list && getGlobalAccessToken() && getGlobalSiteUrl()) { say('⏳ Reading ' + cfg.list + '…'); const t = getGlobalAccessToken(), s = getGlobalSiteUrl(), ids = await resolveIds(s, cfg.list, t), items = await fetchAllItems(ids.siteId, ids.listId, t), m = cfg.map || {}, g = (f, k) => { const c = m[k]; return c && c !== SKIP_VALUE ? f[c] : ''; };
      rows = items.map(it => { const f = it.fields || {}, w = g(f, 'when') || f.Created || ''; return { when: w ? new Date(w).toISOString() : '', user: String(g(f, 'user') || ''), role: String(g(f, 'role') || ''), kind: String(g(f, 'kind') || ''), module: String(g(f, 'module') || ''), detail: String(g(f, 'detail') || ''), device: String(g(f, 'device') || ''), session: String(g(f, 'session') || ''), ip: String(g(f, 'ip') || ''), location: String(g(f, 'location') || ''), coords: String(g(f, 'coords') || ''), devtype: String(g(f, 'devtype') || ''), os: String(g(f, 'os') || ''), devuser: String(g(f, 'devuser') || ''), appver: String(g(f, 'appver') || '') }; });
      src = cfg.list + ' (' + rows.length + ' rows)'; } else src = cfg.list ? 'sign in with Microsoft to read ' + cfg.list : 'no SharePoint list is linked yet'; } catch (e) { src = 'could not read the list — ' + e.message; }
    A.log = rows.concat(local).filter(r => r.when && !isAuto(r)).sort((a, b) => b.when.localeCompare(a.when)); A.src = src + (local.length ? ' · ' + local.length + ' waiting in this browser' : ''); A.loaded = true; say(manual ? 'Log updated.' : ''); }
  const fLog = () => { const f = A.f, from = f.from ? new Date(f.from + 'T00:00:00').toISOString() : '', to = f.to ? new Date(f.to + 'T23:59:59').toISOString() : '', q = f.q.toLowerCase(); return A.log.filter(r => (!f.u || String(r.user).toLowerCase() === f.u) && (!f.k || r.kind === f.k) && (!from || r.when >= from) && (!to || r.when <= to) && (!q || (r.detail + ' ' + r.module + ' ' + r.user + ' ' + r.ip + ' ' + r.location + ' ' + r.os + ' ' + r.devtype + ' ' + r.devuser + ' ' + r.appver).toLowerCase().includes(q))); };
  const fmtT = iso => { const d = new Date(iso); return isNaN(d) ? '' : d.toLocaleDateString('en-GB') + ' ' + d.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit', second: '2-digit' }); };
  function logData() { const L = fLog(); return { title: 'System & login log', sheet: 'System log', note: A.src + ' · ' + L.length + ' event(s)', headers: ['Date & time', 'User', 'Role', 'Event', 'Section', 'Detail', 'Browser / device', 'Device type', 'Operating system', 'Device user', 'IP address', 'Location', 'Coordinates', 'System version', 'Session'], rows: L.map(r => [fmtT(r.when), r.user, r.role, actLbl(r, KIND[r.kind]), pgName(r.module), r.detail, r.device, r.devtype, r.os, r.devuser, r.ip, r.location, r.coords, r.appver, r.session]) }; }
  function logHtml() {
    const f = A.f, L = fLog(), us = [...new Set(A.log.map(r => String(r.user).toLowerCase()).filter(Boolean))].sort(), ks = [...new Set(A.log.map(r => r.kind).filter(Boolean))].sort();
    const logins = L.filter(r => r.kind === 'login'), fails = L.filter(r => r.kind === 'login-failed'), by = new Map(); A.log.forEach(r => { const u = String(r.user || '').toLowerCase(); if (!u) return; let o = by.get(u); if (!o) by.set(u, o = { u, last: '', in: 0, act: 0, fail: 0, mod: '', lastLogin: '', ip: '', loc: '', dev: '', ver: '', envAt: '' }); if (!o.last || r.when > o.last) { o.last = r.when; if (r.module) o.mod = r.module; } if ((r.ip || r.os || r.devtype || r.appver) && (!o.envAt || r.when > o.envAt)) { o.envAt = r.when; o.ip = r.ip; o.loc = r.location; o.dev = [r.devtype, r.os].filter(Boolean).join(' · '); o.ver = r.appver; } if (r.kind === 'login') { o.in++; if (!o.lastLogin || r.when > o.lastLogin) o.lastLogin = r.when; } else if (r.kind === 'login-failed') o.fail++; else o.act++; });
    const kp = (l, v) => `<div style="flex:1 1 150px;border:1px solid var(--border);border-radius:10px;padding:8px 12px"><div class="text-sm">${l}</div><div style="font-size:22px;font-weight:700">${v}</div></div>`;
    return `<div class="text-sm" style="margin:2px 0 8px">Source: <b>${esc(A.src || '—')}</b> <span id="adMsg"></span></div>
      ${!utGet('syslog').list ? '<div class="card" style="margin:0 0 10px;padding:10px 12px;border-left:4px solid #d97706">⚠ The log is not linked to a SharePoint list yet. Create a list (e.g. <b>System_Log_tbl</b>) with columns for date &amp; time, user, role, event, section, detail, browser, session, <b>IP, location, coordinates, device type, operating system, device user and system version</b> (all single line of text), then link it in <b>Upload Destinations &amp; Sources → Administration → System &amp; login log</b>. Until then events wait in each user\'s browser (the list below shows this browser only).</div>' : ''}
      ${A.colMiss && A.colMiss.length ? `<div style="background:#fef3c7;border:1px solid #f59e0b;color:#78350f;border-radius:10px;padding:10px 12px;margin-bottom:10px;font-size:13px"><b>⚠ ${A.colMiss.length} detail(s) are not being saved</b> because the SharePoint list <b>${esc(A.colList)}</b> has no column for them. Add these columns (type <i>Single line of text</i>) and press Update — ORBIT links them by name automatically: ${A.colMiss.map(k => '<b>' + esc(CREATE[k]) + '</b>').join(', ')}.</div>` : (A.colFixed ? `<div class="text-sm" style="color:#15803d;margin-bottom:8px">✔ ${A.colFixed} log column(s) were linked automatically — new events now carry IP, location, device, OS, device user and version.</div>` : '')}
      <div style="display:flex;gap:8px;flex-wrap:wrap;margin-bottom:10px">${kp('Sign-ins', logins.length)}${kp('Users seen', new Set(L.map(r => String(r.user).toLowerCase()).filter(Boolean)).size)}${kp('Refused sign-ins', fails.length)}${kp('Events', L.length)}</div>
      <div class="btn-row" style="gap:8px;align-items:flex-end;flex-wrap:wrap;margin-bottom:8px"><div class="form-group" style="margin:0"><label>User</label><select data-lf="u"><option value="">All users</option>${us.map(x => `<option value="${esc(x)}" ${f.u === x ? 'selected' : ''}>${esc(x)}</option>`).join('')}</select></div><div class="form-group" style="margin:0"><label>Event</label><select data-lf="k"><option value="">All events</option>${ks.map(x => `<option value="${esc(x)}" ${f.k === x ? 'selected' : ''}>${esc((KIND[x] || [0, x])[1])}</option>`).join('')}</select></div><div class="form-group" style="margin:0"><label>From</label><input type="date" data-lf="from" value="${esc(f.from)}"></div><div class="form-group" style="margin:0"><label>To</label><input type="date" data-lf="to" value="${esc(f.to)}"></div><div class="form-group" style="margin:0"><label>Search</label><input type="search" data-lf="q" value="${esc(f.q)}" placeholder="🔍 detail, section…"></div><button class="secondary small" type="button" data-ad="reload">🔄 Reload</button><button class="secondary small" type="button" data-ad="xl">📊 Excel</button></div>
      <details open style="margin-bottom:10px"><summary style="cursor:pointer;font-weight:600">👥 Users overview</summary><div class="table-wrap" style="max-height:240px;overflow:auto"><table><thead><tr><th>User</th><th>Last sign-in</th><th>Sign-ins</th><th>Actions</th><th>Refused</th><th>Last activity</th><th>Last section</th><th>Last IP</th><th>Location</th><th>Device</th><th>System version</th></tr></thead><tbody>${[...by.values()].sort((a, b) => b.last.localeCompare(a.last)).map(o => `<tr><td><b>${esc(o.u)}</b></td><td>${fmtT(o.lastLogin)}</td><td>${o.in}</td><td>${o.act}</td><td${o.fail ? ' style="color:#dc2626;font-weight:700"' : ''}>${o.fail}</td><td>${fmtT(o.last)}</td><td>${esc(o.mod)}</td><td>${esc(o.ip)}</td><td>${esc(o.loc)}</td><td>${esc(o.dev)}</td><td>${esc(o.ver)}</td></tr>`).join('') || '<tr><td colspan="11" style="text-align:center;padding:12px;color:var(--gray-600)">No events yet.</td></tr>'}</tbody></table></div></details>
      <div class="table-wrap" style="max-height:58vh;overflow:auto"><table><thead><tr><th>Date &amp; time</th><th>User</th><th>Event</th><th>Section</th><th>Detail</th><th>Browser / device</th><th>Device type</th><th>OS</th><th>Device user</th><th>IP</th><th>Location</th><th>System version</th></tr></thead><tbody>${L.slice(0, 1500).map(r => { const k = KIND[r.kind] || ['#64748b', r.kind]; return `<tr><td style="white-space:nowrap">${fmtT(r.when)}${r._loc ? ' ⏳' : ''}</td><td><b>${esc(r.user)}</b></td><td><span style="background:${k[0]};color:#fff;border-radius:99px;padding:1px 8px;font-size:11px;font-weight:700;white-space:nowrap">${esc(actLbl(r, k))}</span></td><td>${esc(pgName(r.module))}</td><td>${esc(r.detail)}</td><td style="white-space:nowrap">${esc(r.device)}</td><td style="white-space:nowrap">${esc(r.devtype)}</td><td style="white-space:nowrap">${esc(r.os)}</td><td style="white-space:nowrap">${esc(r.devuser)}</td><td style="white-space:nowrap">${esc(r.ip)}</td><td title="${esc(r.coords)}">${esc(r.location)}</td><td style="white-space:nowrap">${esc(r.appver)}</td></tr>`; }).join('') || '<tr><td colspan="12" style="text-align:center;padding:14px;color:var(--gray-600)">No events match.</td></tr>'}</tbody></table></div>${L.length > 1500 ? '<div class="text-sm">Showing the latest 1500 — narrow the filters or use Excel for all ' + L.length + '.</div>' : ''}`;
  }
  async function draw() {
    const host = Q('#adHost'); if (!host) return; if (!A.pol) A.pol = JSON.parse(JSON.stringify(rdPol()));
    if (A.tab === 'log' && !A.loaded) { host.innerHTML = '<div class="text-sm" style="padding:14px">⏳ Reading the log…</div>'; await readLog(false); }
    Q('#adTabs').querySelectorAll('button').forEach(b => b.classList.toggle('on', b.dataset.t === A.tab)); const keep = host.scrollTop; host.innerHTML = A.tab === 'acc' ? accHtml() : A.tab === 'boot' ? bootHtml() : A.tab === 'nav' ? (window.NLOOK ? NLOOK.html() : 'Not loaded') : logHtml(); host.scrollTop = keep; if (A.tab === 'boot') bootThumbs(); if (A.tab === 'nav' && window.NLOOK) NLOOK.after(); if (A.msg) say(A.msg); }
  function init() {
    const host = Q('#adHost'); if (!host || host.dataset.init) return; host.dataset.init = '1';
    Q('#adTabs').addEventListener('click', e => { const b = e.target.closest('button[data-t]'); if (!b) return; A.tab = b.dataset.t; A.msg = ''; draw(); });
    host.addEventListener('change', e => { const t = e.target;
      if (t.id === 'adWho') { A.who = t.value; draw(); return; }
      if (t.dataset.mv) { const u = A.pol.users[A.who] = A.pol.users[A.who] || { m: {} }; if (t.value) u.m[t.dataset.mv] = t.value; else delete u.m[t.dataset.mv]; draw(); say('Changed — press “Publish to SharePoint” to apply it to the users.'); return; }
      if (t.dataset.lf) { A.f[t.dataset.lf] = t.value; draw(); } });
    host.addEventListener('input', e => { const t = e.target; if (t.id === 'adQ') { A.q = t.value; clearTimeout(init.t); init.t = setTimeout(() => { draw(); const q = Q('#adQ'); if (q) { q.focus(); q.setSelectionRange(q.value.length, q.value.length); } }, 250); } else if (t.dataset.lf === 'q') { A.f.q = t.value; clearTimeout(init.t); init.t = setTimeout(() => { draw(); const q = Q('[data-lf=q]'); if (q) { q.focus(); q.setSelectionRange(q.value.length, q.value.length); } }, 300); } });
    host.addEventListener('click', async e => { const card = e.target.closest('[data-bt]'); if (card && A.tab === 'boot') { btSel = card.dataset.bt; draw(); return; } const b = e.target.closest('button[data-ad]'); if (!b) return;
      if (b.dataset.ad === 'bt-save') { say('⏳ Saving…'); try { await bootPush(btSel || btNow()); say('✅ Saved for everyone — each user gets it within 5 minutes or at the next sign-in, and sees it the next time ORBIT opens.'); addActivity('auth', 'Loading screen set to ' + BT().get(btSel || btNow()).n); } catch (x) { say('⚠ Saved on this computer only — SharePoint: ' + x.message, 1); } draw(); return; }
      if (b.dataset.ad === 'bt-def') { btSel = BT().def; draw(); say('Default selected — press “Save for everyone” to apply it.'); return; }
      if (b.dataset.ad === 'bt-full') { bootFull(); return; } const a = b.dataset.ad, u = A.pol.users[A.who] = A.pol.users[A.who] || { m: {} }, all = mods().flatMap(g => g.items.map(x => x.v));
      if (a === 'all-hide') all.forEach(v => { u.m[v] = 'hide'; }); else if (a === 'all-show') all.forEach(v => { u.m[v] = 'show'; }); else if (a === 'all-def') u.m = {};
      else if (a === 'g-hide' || a === 'g-def') { const g = mods().find(x => x.g === b.dataset.g); if (g) g.items.forEach(x => { if (a === 'g-hide') u.m[x.v] = 'hide'; else delete u.m[x.v]; }); }
      else if (a === 'adduser') { const n = (prompt('User name to add (exactly as he signs in):') || '').trim(); if (!n) return; const m = xManual(); if (!m.some(x => x.toLowerCase() === n.toLowerCase())) { m.push(n); xSave(m); } A.who = n.toLowerCase(); }
      else if (a === 'clear') { if (!confirm('Clear all rules of ' + (A.who === '*' ? 'Everyone' : A.who) + '?')) return; delete A.pol.users[A.who]; }
      else if (a === 'pull') { say('⏳ Loading…'); const ok = await polPull(false); A.pol = JSON.parse(JSON.stringify(rdPol())); say(ok ? '✔ Loaded.' : 'Nothing loaded.'); }
      else if (a === 'push') { Object.keys(A.pol.users).forEach(k => { if (!Object.keys((A.pol.users[k] || {}).m || {}).length) delete A.pol.users[k]; }); say('⏳ Publishing…'); try { await polPush(A.pol); say('✅ Published — users receive it within 5 minutes or at their next sign-in.'); addActivity('auth', 'Published module access rules (' + Object.keys(A.pol.users).length + ' rule set(s))'); } catch (x) { say('⚠ Saved on this computer only — SharePoint: ' + x.message, 1); } }
      else if (a === 'reload') { A.loaded = false; await draw(); say('Log updated.'); return; } else if (a === 'xl') { const d = logData(); if (typeof a2Export === 'function') a2Export(d); return; }
      draw(); });
  }
  document.querySelectorAll('.nav-item[data-view="admin"]').forEach(n => n.addEventListener('click', () => { if (!admin()) return; A.pol = JSON.parse(JSON.stringify(rdPol())); A.loaded = false; A.xTried = false; init(); draw(); xLoad(); polPull(true).then(ok => { if (ok && A.tab === 'acc') { A.pol = JSON.parse(JSON.stringify(rdPol())); draw(); } }); }));
  /* ---------- new users appear automatically on the Module-access page ---------- */
  const usig = () => users.list.map(u => u.username + '|' + (u.displayName || '') + '|' + u.role).join(';');
  let lastSig = '';
  const adminOpen = () => { try { return admin() && activeViewId() === 'admin' && !!Q('#adHost') && A.tab === 'acc'; } catch (e) { return false; } };
  const redrawIfIdle = () => { if (!adminOpen()) return; const ae = document.activeElement; if (ae && ae.closest && ae.closest('#adHost') && /INPUT|SELECT|TEXTAREA/.test(ae.tagName)) return; draw(); };
  { const _su = saveUsers; saveUsers = function () { const r = _su.apply(this, arguments); try { const g = usig(); if (g !== lastSig) { lastSig = g; setTimeout(redrawIfIdle, 50); } } catch (e) {} return r; }; }
  async function usersSync() { if (!adminOpen() || typeof usrSpRefresh !== 'function') return; try { await usrSpRefresh('quiet'); } catch (e) {} }
  setInterval(() => { if (adminOpen()) { if (usig() !== lastSig) { lastSig = usig(); redrawIfIdle(); } } }, 3000);
  setInterval(usersSync, 60000);
  document.addEventListener('click', e => { if (e.target.closest && e.target.closest('#adTabs button[data-t=acc]')) setTimeout(usersSync, 200); });
  document.querySelectorAll('.nav-item[data-view="admin"]').forEach(n => n.addEventListener('click', () => setTimeout(usersSync, 600)));
  window.ADM = { eff, flush, ev, polPull };
})();
