/* BACKGROUND WORK — everything started by a timer (setInterval) or a schedule runs silently:
   window.__orbBg counts the background jobs running; js/69 then shows no progress window and asks no question for their SharePoint requests
   (unless the user touched the screen in the last 3 s, so a user's own action is never hidden). */
(function () {
  window.__orbBg = 0; window.__orbSched = 0;
  window.orbBackground = function (fn) { return function () { window.__orbBg++; let r; try { r = fn.apply(this, arguments); } catch (e) { window.__orbBg--; throw e; }
    if (r && typeof r.then === 'function') { const d = () => { window.__orbBg = Math.max(0, window.__orbBg - 1); }; r.then(d, d); } else window.__orbBg = Math.max(0, window.__orbBg - 1);
    return r; }; };
  const SI = window.setInterval; window.setInterval = function (fn) { if (typeof fn === 'function') { const a = Array.prototype.slice.call(arguments); a[0] = window.orbBackground(fn); return SI.apply(window, a); } return SI.apply(window, arguments); };
})();

/* ============================================================
   SAFETY NET — install BEFORE any other code runs.
   Prevents a missing element from killing the whole script.
   ============================================================ */
(function installNullSafeGetElementById() {
  const orig = document.getElementById.bind(document);
  window.__missingIds = new Set();
  document.getElementById = function (id) {
    const el = orig(id);
    if (el) return el;
    if (!window.__missingIds.has(id)) {
      window.__missingIds.add(id);
      console.warn('[missing-id] #' + id + ' is not in the HTML — listener skipped');
    }
    return {
      addEventListener: () => {},
      removeEventListener: () => {},
      classList: { add: () => {}, remove: () => {}, toggle: () => {}, contains: () => false },
      style: {},
      dataset: {},
      setAttribute: () => {},
      getAttribute: () => null,
      appendChild: () => {},
      removeChild: () => {},
      remove: () => {},
      insertBefore: () => {},
      querySelector: () => null,
      querySelectorAll: () => [],
      innerHTML: '',
      textContent: '',
      value: '',
      disabled: false,
      checked: false,
      focus: () => {},
      blur: () => {},
      click: () => {},
      contains: () => false,
      scrollIntoView: () => {},
    };
  };
})();

/* ============================================================
   Constants
   ============================================================ */
const LS_BASE = "sp_dashboard_secure_v12";
const SKIP_VALUE = "__skip__";
/* ============================================================
   BIG DATA STORE (build 812) — the browser's localStorage holds only 5 MB for the WHOLE app; a year of attendance / a full roster fills it
   ("Browser storage is full"). Large working data now lives in IndexedDB (hundreds of MB): BIGKV keeps a copy in memory (read synchronously, as before)
   and writes it to IndexedDB in the background. A localStorage copy of the same key is removed so the 5 MB is left for the settings.
   Safety net: if ANY localStorage write still hits the limit, the regenerable caches (attendance copies) are cleared and the write is retried once.
   ============================================================ */
const BIGKV = (() => { const mem = new Map(), tm = {}; let dbp = null, wanted = [];
  const open = () => dbp || (dbp = new Promise((res, rej) => { try { const q = indexedDB.open('orbit_bigkv', 1); q.onupgradeneeded = () => q.result.createObjectStore('kv'); q.onsuccess = () => res(q.result); q.onerror = () => rej(q.error); } catch (e) { rej(e); } }));
  const put = async (k, v) => { try { const db = await open(); return await new Promise(res => { const t = db.transaction('kv', 'readwrite'); if (v == null) t.objectStore('kv').delete(k); else t.objectStore('kv').put(v, k); t.oncomplete = () => res(true); t.onerror = t.onabort = () => res(false); }); } catch (e) { return false; } };
  const load = async k => { try { const db = await open(); const v = await new Promise(res => { const q = db.transaction('kv').objectStore('kv').get(k); q.onsuccess = () => res(q.result); q.onerror = () => res(undefined); }); if (v !== undefined && !mem.has(k)) mem.set(k, v); return mem.has(k) ? mem.get(k) : null; } catch (e) { return null; } };
  const api = { mem, load, has: k => mem.has(k), get: k => mem.has(k) ? mem.get(k) : null,
    set(k, v) { mem.set(k, v); clearTimeout(tm[k]); return new Promise(res => { tm[k] = setTimeout(async () => { const ok = await put(k, v); if (ok) { try { if (typeof localStorage !== 'undefined' && localStorage.getItem(k) != null) localStorage.removeItem(k); } catch (e) { } } res(ok); }, 300); }); },
    del(k) { mem.delete(k); clearTimeout(tm[k]); return put(k, null); }, want(keys) { wanted = wanted.concat(keys); return Promise.all(keys.map(load)); } };
  return api; })();
(function () { try { if (typeof Storage === 'undefined' || Storage.prototype.__orbQ) return; const s0 = Storage.prototype.setItem; let busy = 0;
  Storage.prototype.setItem = function (k, v) { try { return s0.call(this, k, v); } catch (e) { if (this !== window.localStorage || !/quota|full/i.test(String(e && (e.name + ' ' + e.message))) || busy) throw e;
      busy = 1; try { let freed = 0; const drop = [LS_BASE + '_att', LS_BASE + '_att2_emp', LS_BASE + '_ro'].filter(x => x !== k); if (BIGKV.has(LS_BASE + '_ro') === false) drop.splice(drop.indexOf(LS_BASE + '_ro'), 1);
        drop.forEach(x => { try { const o = this.getItem(x); if (o != null) { freed += o.length; this.removeItem(x); } } catch (z) { } });
        if (!freed) { /* any other big cache-like key (never settings) */ for (let i = 0; i < this.length; i++) { const x = this.key(i); if (x && /_cache|_tmp$/i.test(x) && x !== k) { try { freed += (this.getItem(x) || '').length; this.removeItem(x); i--; } catch (z) { } } } }
        if (freed) { try { if (typeof sectionToast === 'function') sectionToast('Browser storage was full — old cached copies were cleared (the attendance and roster are kept safely in the large store).', 'warn'); } catch (z) { } return s0.call(this, k, v); } } finally { busy = 0; } throw e; } }; Storage.prototype.__orbQ = 1; } catch (e) { } })();
const MAX_ACTIVITY = 200;
const MAX_HISTORY = 500;
const LISTS_CACHE_TTL = 5 * 60 * 1000;
const MAX_RETRIES = 5;
const BASE_BACKOFF_MS = 2000;
const GLOBAL_KEY = LS_BASE + "_global";
const SUGGESTION_ROW_LIMIT = 10000;

const ROLES = {
  viewer:   { label: 'Viewer',   perms: new Set(['exporter','planning','dailyplan','fdplan','mdp','roster','listan','locsign','att','g5','rpa','mgt','mgw']) },
  operator: { label: 'Operator', perms: new Set(['exporter','planning','planning-upload','dailyplan','dailyplan-upload','fdplan','fdplan-upload','logplan','mdp','roster','listan','locsign','att','g5','rpa','mgt','mgw','foc','uploader','editor','editor-add','editor-edit','editor-json','scheduler','scheduler-upload']) },
  admin:    { label: 'Admin',    perms: new Set(['*']) },
};

const READ_ONLY_COLUMNS = new Set([
  "id","contenttype","modified","created","author","editor","_uiversionstring","attachments","edit",
  "linktitlenomenu","linktitle","docicon","itemchildcount","folderchildcount","_complianceflags",
  "_compliancetag","_compliancetagwrittentime","_compliancetaguserid","_isrecord","appauthor","appeditor",
  "complianceassetid","_colortag","_formsourceid_0","guid","workflowversion","workflowinstanceid",
  "owshiddenversion","fileleafref","filexsize","filetype","modified_x0020_by","created_x0020_by",
  "contenttypeid","scopeid","versions","instanceid","order","metainfo","doesuserhavepermissions",
  "effectivebasepermissions","permissions","progid","serverurl","htmlfiletype","checkoutuser",
  "virusstatus","parentversionstring","parentleafname","_vti_","vti_","_moderationstatus","_moderationcomments",
  "moderationstatus","moderationcomments","_level","_iscurrentversion","checkincomments",
  "approvedby","approvercomments","approvalstatus","_hascopy Destinations","copysource",
]);
const UNSUPPORTED_EDIT_TYPES = new Set(["hyperlinkOrPicture","lookup","personOrGroup","term","thumbnail","calculated","computed","geolocation","location"]);

/* ============================================================
   Helpers
   ============================================================ */
const $ = (id) => document.getElementById(id);
/* ---------- Current-User synthetic field (shared across all uploaders) ---------- */
const CURRENT_USER_FIELD_KEY   = '__current_user__';
const CURRENT_USER_FIELD_LABEL = '👤 Current User (auto)';

/* SharePoint column names we treat as "the username column" */
const CURRENT_USER_COLUMN_ALIASES = [
  'user_name','username','user name','user','userid','user_id','user id',
  'uploadedby','uploaded_by','uploaded by','createdby_text','author_text',
  'submittedby','submitted_by','submitted by','created_by','created by',
  'login','login_name','loginname','operator','operator_name','entered_by','enteredby',
];

/* Return the value to write into the target SharePoint column. */
function getCurrentUserValue() {
  if (!currentUser) return 'unknown';
  /* Swap for displayName if you prefer the human-readable name. */
  return currentUser.username || currentUser.displayName || 'unknown';
}

/* Given a target list's columns, find the best "username" column, or null. */
function findCurrentUserColumn(columns) {
  if (!Array.isArray(columns) || !columns.length) return null;
  return columns.find(c => {
    const a = normalize(c.name);
    const b = normalize(c.displayName || '');
    return CURRENT_USER_COLUMN_ALIASES.some(al => {
      const n = normalize(al);
      return a === n || b === n;
    });
  }) || null;
}

/* Convenience: an "output field" descriptor for the synthetic field. */
function currentUserOutputField() {
  return {
    key: CURRENT_USER_FIELD_KEY,
    label: CURRENT_USER_FIELD_LABEL,
    alias: 'User_Name',
    synthetic: true,
  };
}
const uid = () => Math.random().toString(36).slice(2, 10);
const escapeHtml = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const escapeRegex = (s) => String(s).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
const normalize = (s) => String(s).toLowerCase().replace(/[\s_\-\.]+/g, '').trim();
const truncate = (s, n = 60) => { s = String(s == null ? '' : s); return s.length > n ? s.slice(0, n) + '…' : s; };
const formatDate = (d) => new Date(d).toLocaleString();
/* Guard: some browsers/dropdowns try to insertBefore a node
   whose reference parent has already been replaced by a re-render.
   This wrapper swallows that specific error so it doesn't break
   the flow — the affected dropdown simply won't re-anchor itself. */
(function patchInsertBefore() {
  const orig = Node.prototype.insertBefore;
  Node.prototype.insertBefore = function (newNode, refNode) {
    if (refNode != null && refNode.parentNode !== this) {
      // Ref node was detached (likely a stale dropdown input).
      // Fall back to appending at the end.
      return orig.call(this, newNode, null);
    }
    return orig.call(this, newNode, refNode);
  };
})();
/* ============================================================
   Progress Bar Controller
   ============================================================ */
class CancelledError extends Error {
  constructor(m) { super(m || 'Stopped by user'); this.name = 'CancelledError'; this.cancelled = true; }
}
class ProgressBar {
  constructor(prefix) {
    this.prefix = prefix;
    this.panel = $(prefix + 'Panel');
    this.label = $(prefix + 'Label');
    this.labelText = $(prefix + 'LabelText');
    this.stats = $(prefix + 'Stats');
    this.pct = this.stats ? this.stats.querySelector('.pct') : null;
    this.counter = $(prefix + 'Counter');
    this.track = $(prefix + 'Track');
    this.fill = $(prefix + 'Fill');
    this.current = $(prefix + 'Current');
    this.eta = $(prefix + 'Eta');
    this.startTime = null;
    this.total = 0;
    this.cancelled = false; this.active = false; this.completed = 0; this.stopBtn = null;
    const hdr = this.panel && this.panel.querySelector ? this.panel.querySelector('.progress-header') : null;
    if (hdr) {
      const b = document.createElement('button');
      b.type = 'button'; b.className = 'danger small pb-stop'; b.textContent = '⏹ Stop'; b.style.display = 'none';
      b.title = 'Stop this operation (the current request finishes first)';
      b.addEventListener('click', () => this.requestStop());
      hdr.appendChild(b); this.stopBtn = b;
    }
  }
  requestStop() {
    if (!this.active) return;
    this.cancelled = true;
    if (this.stopBtn) { this.stopBtn.disabled = true; this.stopBtn.textContent = '⏹ Stopping…'; }
    if (this.labelText) this.labelText.textContent = 'Stopping… finishing the current request';
  }
  _endRun() { this.active = false; if (this.stopBtn) this.stopBtn.style.display = 'none'; }
  start(label, total) {
    this.cancelled = false; this.active = true; this.completed = 0;
    if (this.stopBtn) { this.stopBtn.disabled = false; this.stopBtn.textContent = '⏹ Stop'; this.stopBtn.style.display = ''; }
    this.startTime = Date.now();
    this.total = total;
    if (this.panel) this.panel.classList.add('visible');
    if (this.label) this.label.classList.remove('done', 'error');
    if (this.stats) this.stats.classList.remove('done', 'error');
    if (this.track) this.track.classList.remove('done', 'error');
    if (this.labelText) this.labelText.textContent = label || 'Working...';
    this.update(0, total, '');
  }
  update(completed, total, currentLabel = '') {
    this.completed = completed;
    if (this.cancelled) throw new CancelledError();
    const pct = total > 0 ? Math.round((completed / total) * 100) : 0;
    if (this.fill) this.fill.style.width = pct + '%';
    if (this.pct) this.pct.textContent = pct + '%';
    if (this.counter) {
      this.counter.textContent = total > 0 ? `${completed} / ${total} records` : `${completed} records`;
    }
    if (this.current) this.current.textContent = currentLabel || '';
    if (this.eta && this.startTime && completed > 0 && total > 0 && completed < total) {
      const elapsed = (Date.now() - this.startTime) / 1000;
      const perItem = elapsed / completed;
      const remaining = Math.round(perItem * (total - completed));
      if (remaining > 60) {
        const m = Math.floor(remaining / 60);
        const s = remaining % 60;
        this.eta.textContent = `ETA ~ ${m}m ${s}s`;
      } else {
        this.eta.textContent = `ETA ~ ${remaining}s`;
      }
    } else if (this.eta) this.eta.textContent = '';
  }
  finish(label, keep) {
    this._endRun();
    if (this.label) this.label.classList.add('done');
    if (this.stats) this.stats.classList.add('done');
    if (this.track) this.track.classList.add('done');
    if (this.fill) this.fill.style.width = '100%';
    if (this.pct) this.pct.textContent = '100%';
    if (this.labelText) this.labelText.textContent = label || 'Complete';
    if (this.eta) this.eta.textContent = '';
    if (!keep) setTimeout(() => { if (this.panel) this.panel.classList.remove('visible'); }, 3000);
  }
  error(label) {
    this._endRun();
    if (/Stopped by user/i.test(String(label || ''))) {
      if (this.labelText) this.labelText.textContent = `⏹ Stopped by user — ${this.completed} processed`;
      if (this.eta) this.eta.textContent = '';
      return;
    }
    if (this.label) this.label.classList.add('error');
    if (this.stats) this.stats.classList.add('error');
    if (this.track) this.track.classList.add('error');
    if (this.labelText) this.labelText.textContent = label || 'Failed';
    if (this.eta) this.eta.textContent = '';
  }
}

const uploadProgress = new ProgressBar('uploadProgress');
const expLoadProgress = new ProgressBar('expLoadProgress');
const expExportProgress = new ProgressBar('expExportProgress');
const editorLoadProgress = new ProgressBar('editorLoadProgress');
const bulkProgress = new ProgressBar('bulkProgress');
const inlineProgress = new ProgressBar('inlineProgress');
const warehouseParseProgress = new ProgressBar('warehouseParseProgress');
const wFefoUploadProgress = new ProgressBar('wFefoUploadProgress');
const wFefoProgress = new ProgressBar('wFefoProgress');

/* ============================================================
   Global Settings
   ============================================================ */
function loadGlobalSettings() {
  try {
    const raw = localStorage.getItem(GLOBAL_KEY);
    if (!raw) return { siteUrl: '', accessToken: '', updatedAt: null, updatedBy: null };
    const p = JSON.parse(raw);
    return { siteUrl: p.siteUrl || '', accessToken: p.accessToken || '', updatedAt: p.updatedAt || null, updatedBy: p.updatedBy || null };
  } catch (e) { return { siteUrl: '', accessToken: '', updatedAt: null, updatedBy: null }; }
}
function saveGlobalSettings(siteUrl, accessToken) {
  try { localStorage.setItem(GLOBAL_KEY, JSON.stringify({ siteUrl, accessToken, updatedAt: Date.now(), updatedBy: currentUser?.username || 'unknown' })); } catch (e) {}
}
function clearGlobalSettings() { try { localStorage.removeItem(GLOBAL_KEY); } catch (e) {} }
/* ============================================================
   Microsoft sign-in (MSAL) — no pasted token. Fill MS_AUTH_DEFAULT once in this file
   (or in Settings) and every user just clicks "Sign in with Microsoft".
   ============================================================ */
const MS_AUTH_DEFAULT = { tenantId: '', clientId: '', siteUrl: '' };
const MS_CFG_KEY = (typeof LS_BASE !== 'undefined' ? LS_BASE : 'app') + '_ms_cfg', MS_SP_KEY = (typeof LS_BASE !== 'undefined' ? LS_BASE : 'app') + '_ms_sptoken';
function ms_cfg() { let c = {}; try { c = JSON.parse(localStorage.getItem(MS_CFG_KEY) || '{}'); } catch (e) {} return { tenantId: c.tenantId || MS_AUTH_DEFAULT.tenantId, clientId: c.clientId || MS_AUTH_DEFAULT.clientId, siteUrl: c.siteUrl || MS_AUTH_DEFAULT.siteUrl }; }
function ms_configured() { const c = ms_cfg(); return !!(c.tenantId && c.clientId); }
let ms_app = null, ms_timer = null;
function ms_status(msg, type) { const el = document.querySelector('#msAuthStatus'); if (el) { el.className = 'status-msg ' + (type || 'info'); el.textContent = msg; } try { syncToken(); } catch (e) {} }
function ms_loadLib() {
  if (window.msal) return Promise.resolve();
  const urls = ['https://alcdn.msauth.net/browser/2.38.3/js/msal-browser.min.js', 'https://cdn.jsdelivr.net/npm/@azure/msal-browser@2.38.3/lib/msal-browser.min.js'];
  return urls.reduce((p, u) => p.catch(() => new Promise((res, rej) => { const sc = document.createElement('script'); sc.src = u; sc.onload = res; sc.onerror = () => rej(new Error('Could not load the Microsoft sign-in library.')); document.head.appendChild(sc); })), Promise.reject());
}
async function ms_init() {
  if (ms_app) return ms_app;
  const c = ms_cfg(); if (!ms_configured()) throw new Error('Enter the Tenant ID and Client ID first.');
  if (location.protocol === 'file:') throw new Error('Microsoft sign-in does not work from a local file. Open this page from an https:// address (e.g. a SharePoint site page / library) or http://localhost.');
  await ms_loadLib();
  ms_app = new msal.PublicClientApplication({ auth: { clientId: c.clientId, authority: 'https://login.microsoftonline.com/' + c.tenantId, redirectUri: location.origin + location.pathname }, cache: { cacheLocation: 'localStorage' } });
  if (ms_app.initialize) await ms_app.initialize();
  return ms_app;
}
function ms_spOrigin() { try { return new URL(getGlobalSiteUrl() || ms_cfg().siteUrl).origin; } catch (e) { return ''; } }
async function ms_acquire(interactive, pick) {
  const app = await ms_init(); let acct = pick ? null : (app.getActiveAccount() || app.getAllAccounts()[0]);   /* pick = let the user choose / type another Microsoft account */
  const graph = { scopes: ['https://graph.microsoft.com/Sites.ReadWrite.All', 'https://graph.microsoft.com/User.Read'] };
  let res;
  if (!acct) { if (!interactive) return null; res = await app.loginPopup(pick ? { ...graph, prompt: 'select_account' } : graph); acct = res.account; try { app.setActiveAccount(acct); } catch (e) {} }
  try { if (acct && acct.username) localStorage.setItem(MS_USER_KEY, acct.username); } catch (e) {}
  try { res = await app.acquireTokenSilent({ ...graph, account: acct }); }
  catch (e) { if (!interactive) throw e; res = await app.acquireTokenPopup(graph); }
  const site = getGlobalSiteUrl() || ms_cfg().siteUrl;
  saveGlobalSettings(site, res.accessToken);
  try {   // second token for SharePoint's own REST API (attachments)
    const o = ms_spOrigin(); if (o) { const r2 = await app.acquireTokenSilent({ scopes: [o + '/.default'], account: acct }); localStorage.setItem(MS_SP_KEY, r2.accessToken); }
  } catch (e) { try { localStorage.removeItem(MS_SP_KEY); } catch (x) {} }
  return { account: acct, expiresOn: res.expiresOn };
}
async function ms_signIn(interactive = true, pick) {
  try {
    ms_status('Signing in…', 'info');
    const r = await ms_acquire(interactive, pick);
    if (!r) { ms_status('Not signed in — click the token badge or "Sign in with Microsoft".', 'warn'); return false; }
    if (!(getGlobalSiteUrl() || ms_cfg().siteUrl)) ms_status(`✅ Signed in as ${escapeHtml(r.account.username)}, but the SharePoint Site URL is still empty. Type it in “Global SharePoint Site URL” above (https://<tenant>.sharepoint.com/sites/<YourSite>), click Save IDs, then Refresh.`, 'warn'); else ms_status(`✅ Signed in as ${escapeHtml(r.account.username)}. The token renews automatically.`, 'success');
    try { listsCache.clear(); applyGlobalSettingsToUI(); } catch (e) {} ms_showWho();
    clearInterval(ms_timer); ms_timer = setInterval(() => ms_acquire(false).then(() => { try { applyGlobalSettingsToUI(); } catch (e) {} }).catch(e => ms_status('⚠ Token renewal failed — sign in again. ' + e.message, 'warn')), 40 * 60 * 1000);
    return true;
  } catch (e) { window.ms_lastErr = String(e && (e.errorCode ? e.errorCode + ' — ' : '') + (e.errorMessage || e.message || e)).slice(0, 400); ms_status('✘ ' + (e.message || e), 'error'); return false; }
}
async function ms_signOut() { try { localStorage.removeItem(MS_USER_KEY); } catch (e) {} try { const app = await ms_init(); clearInterval(ms_timer); const a = app.getAllAccounts()[0]; clearGlobalSettings(); try { localStorage.removeItem(MS_SP_KEY); } catch (e) {} if (a) await app.logoutPopup({ account: a }); } catch (e) {} ms_status('Signed out.', 'warn'); try { applyGlobalSettingsToUI(); } catch (e) {} ms_showWho(); }
/* switch to another Microsoft username (and so another password): the old token is dropped and the Microsoft account picker opens */
async function ms_switch() { try { clearGlobalSettings(); try { localStorage.removeItem(MS_SP_KEY); } catch (e) {} try { listsCache.clear(); } catch (e) {} } catch (e) {} return ms_signIn(true, true); }
async function ms_showWho() { const el = document.querySelector('#msWho'); if (!el) return; try { if (!ms_configured() || location.protocol === 'file:') { el.textContent = ''; return; } const app = await ms_init(), a = app.getActiveAccount() || app.getAllAccounts()[0]; el.innerHTML = a ? '👤 Signed in as <b>' + String(a.username || '').replace(/</g, '&lt;') + '</b>' : 'Not signed in with Microsoft.'; } catch (e) { el.textContent = ''; } }
function sp_token() { try { return localStorage.getItem(MS_SP_KEY) || ''; } catch (e) { return ''; } }
/* SharePoint-scoped token on demand (attachments / photos). Silent first; with interactive=true Microsoft asks once for the SharePoint permission (needs a click). Returns '' when not possible. */
async function sp_ensure(interactive, force) {
  try {
    const o = ms_spOrigin(); if (!o) return ''; const app = await ms_init(), acct = app.getActiveAccount() || app.getAllAccounts()[0]; if (!acct) return '';
    const req = { scopes: [o + '/.default'], account: acct }; let r;
    try { r = await app.acquireTokenSilent(force ? { ...req, forceRefresh: true } : req); }
    catch (e) { if (!interactive) return ''; r = await app.acquireTokenPopup({ scopes: req.scopes, account: acct }); }
    try { localStorage.setItem(MS_SP_KEY, r.accessToken); } catch (e) {} return r.accessToken;
  } catch (e) { window.sp_lastErr = String(e && (e.errorCode ? e.errorCode + ' — ' : '') + (e.errorMessage || e.message || e)).slice(0, 300); return ''; }
}
/* ============================================================
   Direct email sending — Microsoft Graph sendMail or a Power Automate HTTP flow.
   Fill MAIL_SEND_DEFAULT once in this file to give every user the same method.
   ============================================================ */
const MAIL_SEND_DEFAULT = { method: 'graph', flowUrl: '' };   // method: 'graph' | 'flow' | 'draft'
const MAIL_SEND_KEY = (typeof LS_BASE !== 'undefined' ? LS_BASE : 'app') + '_mailsend';
function mailSend_cfg() { let c = {}; try { c = JSON.parse(localStorage.getItem(MAIL_SEND_KEY) || '{}'); } catch (e) {} return { method: c.method || MAIL_SEND_DEFAULT.method, flowUrl: (c.flowUrl !== undefined ? c.flowUrl : MAIL_SEND_DEFAULT.flowUrl) || '' }; }
function mailSend_label() { const c = mailSend_cfg(); return c.method === 'flow' ? '🚀 Send now (Power Automate)' : c.method === 'graph' ? '🚀 Send now (Microsoft 365)' : '🚀 Send now (not configured)'; }
/* e-mail of a person from his ORBIT user name / display name (users list), or the value itself when it is already an address */
/* the Microsoft 365 account the user is signed in with — the mailbox every e-mail is sent from (Graph /me/sendMail uses it). The ACTIVE account first (after "Switch account" the old one can still be cached). */
const MS_USER_KEY = (typeof LS_BASE !== 'undefined' ? LS_BASE : 'app') + '_msuser';
function ms_activeAcct(app) { try { return (app && (app.getActiveAccount() || app.getAllAccounts()[0])) || null; } catch (e) { return null; } }
function ms_loginEmail() { try { const v = String(localStorage.getItem(MS_USER_KEY) || '').trim(); return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(v) ? v : ''; } catch (e) { return ''; } }
/* "my e-mail": the Microsoft 365 login e-mail, else the e-mail in the user profile */
function orbMyEmail() { return ms_loginEmail() || ((typeof currentUser !== 'undefined' && currentUser && currentUser.email) || ''); }
function orbEmailOf(name) { const v = String(name || '').trim(); if (!v) return ''; if (/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(v)) return v;
  const L = (typeof users !== 'undefined' && users.list) || [], k = v.toLowerCase(), em = u => (u && u.email && /@/.test(u.email)) ? u.email : '';
  let u = L.find(x => String(x.username || '').toLowerCase() === k || String(x.displayName || '').toLowerCase() === k); if (em(u)) return em(u);
  u = L.find(x => { const a = String(x.username || '').toLowerCase(), b = String(x.displayName || '').toLowerCase(); return k.length > 2 && (a.startsWith(k) || b.startsWith(k) || k.startsWith(a + '.') || k.startsWith(a + ' ')); }); return em(u); }
function orbMailJoin(...a) { const seen = new Set(), out = []; a.flat().join(';').split(/[;,\s]+/).forEach(x => { x = x.trim(); if (x && /@/.test(x) && !seen.has(x.toLowerCase())) { seen.add(x.toLowerCase()); out.push(x); } }); return out.join('; '); }
function orbMailMinus(list, minus) { const M = new Set(String(minus || '').toLowerCase().split(/[;,\s]+/).filter(Boolean)); return String(list || '').split(/[;,\s]+/).filter(x => x && !M.has(x.toLowerCase())).join('; '); }
function mailSend_list(t) { return String(t || '').split(/[;,\s]+/).map(x => x.trim()).filter(Boolean); }
async function mailSend_graphToken() {
  const app = await ms_init(); let acct = ms_activeAcct(app);
  const req = { scopes: ['https://graph.microsoft.com/Mail.Send'] };
  if (!acct) { const r = await app.loginPopup({ scopes: ['https://graph.microsoft.com/Sites.ReadWrite.All', 'https://graph.microsoft.com/User.Read', 'https://graph.microsoft.com/Mail.Send'] }); acct = r.account; }
  try { return (await app.acquireTokenSilent({ ...req, account: acct })).accessToken; }
  catch (e) { return (await app.acquireTokenPopup({ ...req, account: acct })).accessToken; }   // asks once for the Mail.Send permission
}
/* photos are shrunk step by step (smaller size / lower JPEG quality) until the whole mail fits the ~3 MB the Graph sendMail call can carry */
async function mailSend_fit(all, limit) {
  const sz = a => a.reduce((s, x) => s + x.dataB64.length, 0); if (sz(all) <= limit) return all;
  const isImg = x => /^image\/(jpe?g|png|webp|gif|bmp)/i.test(x.contentType || '') || /\.(jpe?g|png|webp|gif|bmp)$/i.test(x.fileName || '');
  if (!all.some(isImg) || typeof createImageBitmap !== 'function') return all;
  const toBlob = x => { const bin = atob(x.dataB64), u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return new Blob([u], { type: x.contentType || 'image/jpeg' }); };
  const enc = (bm, mx, q) => new Promise(res => { const k = Math.min(1, mx / Math.max(bm.width, bm.height)), c = document.createElement('canvas'); c.width = Math.max(1, Math.round(bm.width * k)); c.height = Math.max(1, Math.round(bm.height * k)); c.getContext('2d').drawImage(bm, 0, 0, c.width, c.height); c.toBlob(b => { if (!b) return res(null); const fr = new FileReader(); fr.onload = () => res(String(fr.result).split(',')[1] || ''); fr.readAsDataURL(b); }, 'image/jpeg', q); });
  const bms = new Map(); for (const x of all) if (isImg(x)) { try { bms.set(x, await createImageBitmap(toBlob(x))); } catch (e) { } }
  let cur = all.map(x => x);
  for (const [mx, q] of [[2400, .85], [1900, .8], [1600, .75], [1280, .7], [1024, .62], [800, .55], [640, .5], [480, .45]]) {
    cur = []; for (const x of all) { const bm = bms.get(x); if (!bm) { cur.push(x); continue; } const d = await enc(bm, mx, q); cur.push(d && d.length < x.dataB64.length ? Object.assign({}, x, { dataB64: d, contentType: 'image/jpeg', fileName: String(x.fileName).replace(/\.(png|gif|webp|bmp|heic|heif)$/i, '.jpg') }) : x); }
    if (sz(cur) <= limit) break; }
  return cur;
}
/* what still does not fit goes in follow-up e-mails (the attachments part 2 of n …) */
function mailSend_split(all, limit) { const parts = []; let cur = [], s = 0; all.forEach(x => { const n = x.dataB64.length; if (cur.length && s + n > limit) { parts.push(cur); cur = []; s = 0; } cur.push(x); s += n; }); if (cur.length) parts.push(cur); return parts; }
async function mailSend_send(m) {   // m: { to, cc, subject, html, attachment:{fileName,dataB64}|null }
  const c = mailSend_cfg(), to = mailSend_list(m.to), cc = mailSend_list(m.cc), bad = to.concat(cc).filter(x => !EMAIL_RX.test(x));
  if (!to.length) throw new Error('Enter at least one recipient in "To".');
  if (bad.length) throw new Error('Not a valid e-mail address: ' + bad.join(', '));
  let ctype = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', att = m.attachment, more = (m.attachments || []).filter(x => x && x.dataB64), all = (att ? [{ fileName: att.fileName, dataB64: att.dataB64, contentType: ctype }] : []).concat(more.map(x => ({ fileName: x.fileName, dataB64: x.dataB64, contentType: x.contentType || 'application/octet-stream', cid: x.cid || '' }))), tot = all.reduce((a, x) => a + x.dataB64.length, 0);
  try { all = await mailSend_fit(all, 3300000); tot = all.reduce((a, x) => a + x.dataB64.length, 0); } catch (e) { }
  if (c.method === 'graph') {
    if (!ms_configured()) throw new Error('Microsoft sign-in is not set up (Settings → Microsoft sign-in). Use "Create Outlook draft" instead, or ask the admin.');
    if (tot > 3300000 && all.length > 1 && !m._part) { const P = mailSend_split(all, 3300000); if (P.every(q => q.reduce((a, x) => a + x.dataB64.length, 0) <= 3300000)) { for (let i = 0; i < P.length; i++) await mailSend_send(Object.assign({}, m, { attachment: null, attachments: P[i], _part: 1, subject: i ? m.subject + ' — attachments part ' + (i + 1) + ' of ' + P.length : m.subject, html: i ? '<p style="font-family:Segoe UI,Arial,sans-serif;font-size:13px">Attachments part ' + (i + 1) + ' of ' + P.length + ' of the e-mail “' + String(m.subject).replace(/</g, '&lt;') + '”.</p>' : m.html })); return 'sent through your Microsoft 365 mailbox in ' + P.length + ' e-mails (the photos were too big for one) — copies are in Sent Items'; } }
    if (tot > 3300000) throw new Error(more.length ? 'The attachments are too large for Microsoft Graph (about 3 MB in total). Attach fewer photos.' : 'The Excel attachment is too large for Microsoft Graph (about 3 MB). Untick "Attach the full list" or use a filter.');
    const token = await mailSend_graphToken();
    const rcpt = a => a.map(x => ({ emailAddress: { address: x } }));
    const body = { message: { subject: m.subject, body: { contentType: 'HTML', content: m.html }, toRecipients: rcpt(to), ccRecipients: rcpt(cc), attachments: all.map(x => Object.assign({ '@odata.type': '#microsoft.graph.fileAttachment', name: x.fileName, contentType: x.contentType, contentBytes: x.dataB64 }, x.cid ? { isInline: true, contentId: x.cid } : {})) }, saveToSentItems: true };
    const r = await fetch('https://graph.microsoft.com/v1.0/me/sendMail', { method: 'POST', headers: { Authorization: 'Bearer ' + token, 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
    if (!r.ok) { let t = ''; try { t = (await r.json()).error.message; } catch (e) {} throw new Error(`Microsoft Graph said HTTP ${r.status}${t ? ': ' + t : ''}${r.status === 403 ? ' — Mail.Send permission is missing or not consented.' : ''}`); }
    return 'sent from ' + (ms_loginEmail() || 'your Microsoft 365 mailbox') + ' (a copy is in Sent Items)';
  }
  if (c.method === 'flow') {
    if (!/^https:\/\//i.test(c.flowUrl)) throw new Error('The Power Automate URL is not configured (Settings → Send email directly).');
    const payload = JSON.stringify({ to: to.join(';'), cc: cc.join(';'), subject: m.subject, bodyHtml: m.html, sender: orbMyEmail() || (currentUser && currentUser.username) || '', attachments: all.map(x => ({ name: x.fileName, contentType: x.contentType, contentBase64: x.dataB64 })) });
    try {
      const r = await fetch(c.flowUrl, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: payload });
      if (!r.ok) throw new Error(`The flow answered HTTP ${r.status}. Check the flow's run history.`);
      return 'handed to the Power Automate flow (it sends the mail)';
    } catch (e) {
      if (!(e instanceof TypeError)) throw e;   // network / CORS: retry once as a "simple" request we cannot read back
      await fetch(c.flowUrl, { method: 'POST', mode: 'no-cors', headers: { 'Content-Type': 'text/plain' }, body: payload });
      return 'posted to the Power Automate flow (the browser cannot read its answer — check the flow run history to confirm)';
    }
  }
  throw new Error('Direct sending is not configured — choose a method in Settings → Send email directly, or use "Create Outlook draft".');
}
(function mailSend_ui() {
  const q = id => document.getElementById(id); if (!q('mailSendMethod')) return;
  const c = mailSend_cfg(); q('mailSendMethod').value = c.method; q('mailFlowUrl').value = c.flowUrl;
  const vis = () => { q('mailFlowRow').style.display = q('mailSendMethod').value === 'flow' ? '' : 'none'; }; vis(); q('mailSendMethod').addEventListener('change', vis);
  const st = (m, t) => { const el = q('mailSendStatus'); el.className = 'status-msg ' + (t || 'info'); el.textContent = m; };
  q('mailSendSaveBtn').addEventListener('click', () => {
    if (!isAdmin()) { st('✘ Only administrators can change this.', 'error'); return; }
    const m = q('mailSendMethod').value, u = q('mailFlowUrl').value.trim();
    if (m === 'flow' && !/^https:\/\//i.test(u)) { st('⚠ Paste the flow\'s HTTP POST URL (https://…).', 'warn'); return; }
    try { localStorage.setItem(MAIL_SEND_KEY, JSON.stringify({ method: m, flowUrl: u })); st('✅ Saved on this browser. To give it to every user, also set MAIL_SEND_DEFAULT in the HTML file.', 'success'); } catch (e) { st('✘ ' + e.message, 'error'); }
  });
  q('mailSendTestBtn').addEventListener('click', async () => {
    const me = orbMyEmail(); const to = prompt('Send the test e-mail to:', me); if (!to) return;
    try { localStorage.setItem(MAIL_SEND_KEY, JSON.stringify({ method: q('mailSendMethod').value, flowUrl: q('mailFlowUrl').value.trim() })); } catch (e) {}
    st('Sending…', 'info');
    try { st('✅ Test e-mail ' + await mailSend_send({ to, cc: '', subject: 'NFPC SC test e-mail', html: '<p>This is a test e-mail from the NFPC SC Management System.</p>', attachment: null }) + '.', 'success'); } catch (e) { st('✘ ' + e.message, 'error'); }
  });
})();

function getGlobalSiteUrl() { return loadGlobalSettings().siteUrl || ms_cfg().siteUrl || ''; }
function getGlobalAccessToken() { return loadGlobalSettings().accessToken || ''; }

function applyGlobalSettingsToUI() {
  const g = loadGlobalSettings();
  const siteUrlEl = $('siteUrl'); const tokenEl = $('accessToken');
  if (siteUrlEl) siteUrlEl.value = g.siteUrl;
  if (tokenEl) tokenEl.value = g.accessToken ? '••••••••••••••••' : '';
  const expSiteEl = $('expSiteUrl'); const edSiteEl = $('editorSiteUrl');
  if (expSiteEl) expSiteEl.value = g.siteUrl;
  if (edSiteEl) edSiteEl.value = g.siteUrl;
  const emlSiteEl = $('emlSiteUrl');                 // ← NEW
  if (emlSiteEl) emlSiteEl.value = g.siteUrl;        // ← NEW
  const gSite = $('globalSiteUrl'); const gTok = $('globalAccessToken');
  if (gSite) gSite.value = g.siteUrl;
  if (gTok) gTok.value = g.accessToken;
  const meta = $('globalSettingsMeta');
  if (meta) {
    if (g.updatedAt) meta.innerHTML = `Last updated: <strong>${formatDate(g.updatedAt)}</strong> by <strong>${escapeHtml(g.updatedBy || '—')}</strong>`;
    else meta.textContent = 'No global settings saved yet.';
  }
  syncToken();
}

/* ============================================================
   Auth
   ============================================================ */
/* SHA-256: the browser's crypto.subtle exists only on secure pages (https:// or localhost). When ORBIT is opened over plain http://,
   an IP address or a network path, the same hash is computed in JavaScript, so sign-in still works (identical result). */
function sha256js(bytes) {
  const K = [0x428a2f98,0x71374491,0xb5c0fbcf,0xe9b5dba5,0x3956c25b,0x59f111f1,0x923f82a4,0xab1c5ed5,0xd807aa98,0x12835b01,0x243185be,0x550c7dc3,0x72be5d74,0x80deb1fe,0x9bdc06a7,0xc19bf174,0xe49b69c1,0xefbe4786,0x0fc19dc6,0x240ca1cc,0x2de92c6f,0x4a7484aa,0x5cb0a9dc,0x76f988da,0x983e5152,0xa831c66d,0xb00327c8,0xbf597fc7,0xc6e00bf3,0xd5a79147,0x06ca6351,0x14292967,0x27b70a85,0x2e1b2138,0x4d2c6dfc,0x53380d13,0x650a7354,0x766a0abb,0x81c2c92e,0x92722c85,0xa2bfe8a1,0xa81a664b,0xc24b8b70,0xc76c51a3,0xd192e819,0xd6990624,0xf40e3585,0x106aa070,0x19a4c116,0x1e376c08,0x2748774c,0x34b0bcb5,0x391c0cb3,0x4ed8aa4a,0x5b9cca4f,0x682e6ff3,0x748f82ee,0x78a5636f,0x84c87814,0x8cc70208,0x90befffa,0xa4506ceb,0xbef9a3f7,0xc67178f2];
  const H = [0x6a09e667,0xbb67ae85,0x3c6ef372,0xa54ff53a,0x510e527f,0x9b05688c,0x1f83d9ab,0x5be0cd19];
  const l = bytes.length, n = ((l + 9 + 63) >> 6) << 6, m = new Uint8Array(n); m.set(bytes); m[l] = 0x80; const bits = l * 8; m[n - 4] = bits >>> 24; m[n - 3] = (bits >>> 16) & 255; m[n - 2] = (bits >>> 8) & 255; m[n - 1] = bits & 255; m[n - 5] = Math.floor(l / 0x20000000) & 255;
  const w = new Uint32Array(64), r = (x, k) => (x >>> k) | (x << (32 - k));
  for (let o = 0; o < n; o += 64) {
    for (let i = 0; i < 16; i++) w[i] = (m[o + i * 4] << 24) | (m[o + i * 4 + 1] << 16) | (m[o + i * 4 + 2] << 8) | m[o + i * 4 + 3];
    for (let i = 16; i < 64; i++) { const a = w[i - 15], b = w[i - 2]; w[i] = (w[i - 16] + (r(a, 7) ^ r(a, 18) ^ (a >>> 3)) + w[i - 7] + (r(b, 17) ^ r(b, 19) ^ (b >>> 10))) | 0; }
    let [a, b, c, d, e, f, g, h] = H;
    for (let i = 0; i < 64; i++) { const t1 = (h + (r(e, 6) ^ r(e, 11) ^ r(e, 25)) + ((e & f) ^ (~e & g)) + K[i] + w[i]) | 0, t2 = ((r(a, 2) ^ r(a, 13) ^ r(a, 22)) + ((a & b) ^ (a & c) ^ (b & c))) | 0; h = g; g = f; f = e; e = (d + t1) | 0; d = c; c = b; b = a; a = (t1 + t2) | 0; }
    H[0] = (H[0] + a) | 0; H[1] = (H[1] + b) | 0; H[2] = (H[2] + c) | 0; H[3] = (H[3] + d) | 0; H[4] = (H[4] + e) | 0; H[5] = (H[5] + f) | 0; H[6] = (H[6] + g) | 0; H[7] = (H[7] + h) | 0;
  }
  return H.map(x => (x >>> 0).toString(16).padStart(8, '0')).join('');
}
async function sha256(text) {
  const enc = new TextEncoder().encode(text);
  if (window.crypto && crypto.subtle && crypto.subtle.digest) {
    const buf = await crypto.subtle.digest('SHA-256', enc);
    return Array.from(new Uint8Array(buf)).map(b => b.toString(16).padStart(2, '0')).join('');
  }
  return sha256js(enc);
}
async function hashPassword(password, salt) {
  let h = salt + ":" + password;
  for (let i = 0; i < 10000; i++) h = await sha256(h);
  return h;
}
function randomSalt() {
  const arr = new Uint8Array(16);
  crypto.getRandomValues(arr);
  return Array.from(arr).map(b => b.toString(16).padStart(2, '0')).join('');
}

/* Built-in administrator — stored inside this file as a salted hash (the password itself is not in the file). Only this user can change or reset it. */
const BUILTIN_USER = { username: 'nader', displayName: 'Nader Al Najjar', role: 'admin', salt: '38235b55aa4aa5abc05404b8afcdf9c4', hash: '78e0211c590b958a30c0d5d1bc1063a064a37e9ae76b64961e92b47c3c869c1a' };
const isBuiltinLocked = u => !!(u && u.builtin && !(currentUser && String(currentUser.username).toLowerCase() === BUILTIN_USER.username));
const users = { list: [] };
async function loadUsers() {
  try {
    const raw = localStorage.getItem(LS_BASE + "_users");
    if (raw) users.list = JSON.parse(raw);
  } catch (e) { users.list = []; }
  users.list.forEach(u => { if (u && u.fromSP && !u.builtin) { u.locationId = ''; u.whName = ''; } });   /* old browser copies of the SharePoint Location ID are dropped — it is read from LoginUserList again */
  { const b = users.list.find(x => String(x.username).toLowerCase() === BUILTIN_USER.username);
    if (b) { b.builtin = true; b.role = 'admin'; b.mustChangePassword = false; if (!b.salt || !b.hash) { b.salt = BUILTIN_USER.salt; b.hash = BUILTIN_USER.hash; } }
    else { users.list.unshift({ id: uid(), username: BUILTIN_USER.username, displayName: BUILTIN_USER.displayName, role: 'admin', salt: BUILTIN_USER.salt, hash: BUILTIN_USER.hash, builtin: true, mustChangePassword: false, allowedLists: [], editableLists: [], createdAt: Date.now(), lastLogin: null }); }
    saveUsers(); }
  try {   /* central user list from js/00-users-data.js (GitHub): add missing users; refresh file-managed ones whose password was not changed locally */
    (window.NFPC_USERS || []).forEach(f => {
      const key = String(f.username).toLowerCase(); if (key === BUILTIN_USER.username) return;
      const ex = users.list.find(x => String(x.username).toLowerCase() === key);
      if (!ex) users.list.push({ id: uid(), username: f.username, displayName: f.displayName || f.username, role: f.role, jobTitle: f.jobTitle || '', email: f.email || '', empId: f.empId || '', locationId: f.locationId != null ? String(f.locationId) : '', bu: f.bu || '', region: f.region || '', lineMngr: f.lineMngr || '', accessLevel: f.accessLevel != null ? String(f.accessLevel) : '', managerEmail: '', salt: f.salt, hash: f.hash, src: 'file', fileHash: f.hash, mustChangePassword: false, allowedLists: [], editableLists: [], createdAt: Date.now(), lastLogin: null });
      else if (ex.src === 'file' && ex.hash === ex.fileHash && !ex.builtin) Object.assign(ex, { salt: f.salt, hash: f.hash, fileHash: f.hash, jobTitle: f.jobTitle || '', email: f.email || ex.email || '', empId: f.empId || '', bu: f.bu || '', region: f.region || '', lineMngr: f.lineMngr || '', accessLevel: f.accessLevel != null ? String(f.accessLevel) : '' }); if (f.locationId != null && ex.locUser !== 1) ex.locationId = String(f.locationId);
    });
    saveUsers();
  } catch (e) {}
  if (!users.list.length) {
    const salt = randomSalt();
    const hash = await hashPassword("admin", salt);
    users.list.push({
      id: uid(), username: "admin", displayName: "Administrator",
      role: "admin", salt, hash,
      mustChangePassword: true,
      allowedLists: [], editableLists: [],
      createdAt: Date.now(), lastLogin: null,
    });
    saveUsers();
    $('firstRunHint').style.display = 'block';
  }
}
/* users that come from the SharePoint LoginUserList: their Location ID / warehouse name are NEVER kept in the browser — they are read from LoginUserList at every sign-in / refresh */
function saveUsers() { try { localStorage.setItem(LS_BASE + "_users", JSON.stringify(users.list.map(u => u && u.fromSP && !u.builtin ? Object.assign({}, u, { locationId: '', whName: '' }) : u))); } catch (e) {} }
function findUser(username) {
  const u = String(username || '').trim().toLowerCase();
  return users.list.find(x => x.username.toLowerCase() === u);
}

let currentUser = null;
function saveSession() {
  if (!currentUser) { try { sessionStorage.removeItem(LS_BASE + "_session"); } catch (e) {} return; }
  try { sessionStorage.setItem(LS_BASE + "_session", JSON.stringify({ userId: currentUser.id, ts: Date.now() })); } catch (e) {}
}
function loadSession() {
  try {
    const raw = sessionStorage.getItem(LS_BASE + "_session");
    if (!raw) return null;
    const s = JSON.parse(raw);
    return users.list.find(x => x.id === s.userId) || null;
  } catch (e) { return null; }
}
function hasPerm(perm) {
  if (!currentUser) return false;
  const role = ROLES[currentUser.role];
  if (!role) return false;
  return role.perms.has('*') || role.perms.has(perm);
}
function isAdmin() { return currentUser && currentUser.role === 'admin'; }
/* Super Admin = an administrator flagged superAdmin (or the built-in one). Until somebody is flagged, every administrator counts as super so nobody is locked out. Only a Super Admin sees everything and decides what the other administrators and the staff may see (Admin Console → Module access). */
function isSuperAdmin(u) { u = u || currentUser; if (!u || u.role !== 'admin') return false; if (u.superAdmin || u.builtin) return true; try { return !users.list.some(x => x && x.role === 'admin' && (x.superAdmin || x.builtin)); } catch (e) { return true; } }
const roleLbl = u => u && u.role === 'admin' && isSuperAdmin(u) && (u.superAdmin || u.builtin) ? 'Super Admin' : (ROLES[u.role] || {}).label || u.role;

/* KPI arrow vs target: ▲ above · ▼ below · ■ (black) on target (as shown, rounded). Colour by meaning: higherGood = true → ▲ green / ▼ red; false (e.g. overtime) → ▲ red / ▼ green */
function kpiArrow(v, base, higherGood, dec) { if (v == null || !isFinite(v)) return ''; base = base == null ? 100 : base; const f = Math.pow(10, dec || 0), r = Math.round(v * f) / f, b = Math.round(base * f) / f;
  if (r === b) return '<span class="kpi-ar" style="color:#0f172a;font-size:.72em;margin-right:5px;vertical-align:.12em">■</span>'; const up = r > b, good = higherGood === false ? !up : up;
  return `<span class="kpi-ar" style="color:${good ? '#16a34a' : '#dc2626'};font-size:.8em;margin-right:5px;vertical-align:.08em">${up ? '▲' : '▼'}</span>`; }

/* ===== Resizable table columns — every table with a header row gets drag handles (double-click a handle = reset that table). Widths are remembered per table. Opt out with data-noresize. ===== */
(function () {
  if (window.__orbColRs) return; window.__orbColRs = 1;
  const KEY = 'orbit_colw_v1'; let store = {}; try { store = JSON.parse(localStorage.getItem(KEY) || '{}') || {}; } catch (e) {}
  const save = () => { try { localStorage.setItem(KEY, JSON.stringify(store)); } catch (e) {} };
  const css = document.createElement('style');
  css.textContent = '.orb-cr{position:absolute;top:0;right:0;width:8px;height:100%;cursor:col-resize;user-select:none;z-index:6;touch-action:none}.orb-cr:hover,.orb-cr.on{background:rgba(37,99,235,.35)}th.orb-th{position:relative;overflow:visible}table.orb-rs{table-layout:fixed}table.orb-rs th,table.orb-rs td{overflow-wrap:anywhere}body.orb-resizing{cursor:col-resize!important;user-select:none!important}';
  document.head.appendChild(css);
  const sig = t => { const hs = [...t.querySelectorAll('thead th, tr:first-child th')].map(h => (h.textContent || '').trim().slice(0, 18)).join('|'); const host = t.closest('[id]'); return (host ? host.id : '') + '#' + hs; };
  function apply(t, w) { const ths = t.querySelectorAll('thead tr:last-child th, tr:first-child th'); const list = [...ths].slice(0, w.length); list.forEach((h, i) => { if (w[i]) { h.style.width = w[i] + 'px'; h.style.minWidth = w[i] + 'px'; h.style.maxWidth = w[i] + 'px'; } }); t.classList.add('orb-rs'); t.style.width = w.reduce((a, b) => a + (b || 0), 0) + 'px'; t.style.minWidth = '0'; }
  function freeze(t) { const ths = [...(t.tHead ? t.tHead.rows[t.tHead.rows.length - 1].cells : t.rows[0].cells)]; const w = ths.map(h => Math.round(h.getBoundingClientRect().width)); apply(t, w); return w; }
  function reset(t) { const k = t.__orbK; delete store[k]; save(); t.classList.remove('orb-rs'); t.style.width = t.style.minWidth = ''; t.querySelectorAll('th').forEach(h => { h.style.width = h.style.minWidth = h.style.maxWidth = ''; }); }
  window.orbColsReset = function (root) { let n = 0; (root || document).querySelectorAll('table').forEach(t => { if (t.__orbK && (t.classList.contains('orb-rs') || store[t.__orbK])) { reset(t); n++; } }); return n; };
  function enhance(t) {
    if (t.__orbDone || t.hasAttribute('data-noresize') || t.querySelector('.col-resizer,.ct-rz')) return;   /* tables the column tools (js/61) already handle keep their own handles */
    const hr = t.tHead && t.tHead.rows.length ? t.tHead.rows[t.tHead.rows.length - 1] : null; if (!hr) return; const cells = [...hr.cells]; if (cells.length < 3 || cells.some(c => c.colSpan > 1)) return;
    t.__orbDone = 1; t.__orbK = sig(t); const sv = store[t.__orbK]; if (sv && sv.length === cells.length) apply(t, sv);
    cells.forEach((th, i) => { if (i === cells.length) return; th.classList.add('orb-th'); const h = document.createElement('span'); h.className = 'orb-cr'; h.title = 'Drag to resize · double-click to reset';
      h.addEventListener('click', e => { e.stopPropagation(); e.preventDefault(); }); h.addEventListener('dblclick', e => { e.stopPropagation(); reset(t); });
      h.addEventListener('pointerdown', e => { e.preventDefault(); e.stopPropagation(); let w = t.classList.contains('orb-rs') && store[t.__orbK] ? store[t.__orbK].slice() : freeze(t); const x0 = e.clientX, w0 = w[i]; h.classList.add('on'); document.body.classList.add('orb-resizing'); try { h.setPointerCapture(e.pointerId); } catch (x) {}
        const mv = ev => { w[i] = Math.max(36, Math.round(w0 + ev.clientX - x0)); apply(t, w); };
        const up = () => { h.removeEventListener('pointermove', mv); h.removeEventListener('pointerup', up); h.removeEventListener('pointercancel', up); h.classList.remove('on'); document.body.classList.remove('orb-resizing'); store[t.__orbK] = w.slice(); save(); };
        h.addEventListener('pointermove', mv); h.addEventListener('pointerup', up); h.addEventListener('pointercancel', up); });
      th.appendChild(h); });
  }
  let q = 0; const scan = () => { q = 0; document.querySelectorAll('table').forEach(enhance); };
  const kick = () => { if (!q) q = setTimeout(scan, 120); };
  const start = () => { new MutationObserver(kick).observe(document.body, { childList: true, subtree: true }); kick(); };
  if (document.body) start(); else document.addEventListener('DOMContentLoaded', start);
})();

/* ============ ORBFR — the shared "🔎 Filter Results" panel (➕ Add filter · ↺ Clear all) used by every table / list ============
   ORBFR.mount(host, { id, cols:[{k,h,n?}], st:{rows:[]}, onChange(), info?:()=>text })   — draws the panel into host
   ORBFR.test(st, cols, getVal(colKey))  — true when the row passes every filter row                                    */
window.ORBFR = (function () {
  const OPS = [['has', 'contains'], ['nhas', 'does not contain'], ['eq', 'equals'], ['ne', 'not equal to'], ['sw', 'starts with'], ['any', 'is any of (a, b, c)'], ['gt', '> greater than'], ['ge', '≥ at least'], ['lt', '< less than'], ['le', '≤ at most'], ['emp', 'is empty'], ['nemp', 'is not empty']];
  const NOVAL = { emp: 1, nemp: 1 }, esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  let css = 0, foc = null;
  function styles() { if (css) return; css = 1; const s = document.createElement('style'); s.textContent = '.orbfr{margin:0 0 10px;background:var(--gray-50,#f8fafc);border:1px solid var(--border,#e2e8f0);border-radius:10px;padding:10px 12px}.orbfr-h{display:flex;flex-wrap:wrap;gap:8px;align-items:center;margin-bottom:6px}.orbfr-h b{font-size:13px}.orbfr-h .sp{flex:1}.orbfr-r{display:grid;grid-template-columns:1.3fr 1.2fr 2.6fr auto;gap:8px;align-items:center;background:var(--card,#fff);border:1px solid var(--border,#e2e8f0);border-radius:6px;padding:6px 8px;margin-bottom:6px}.orbfr-r select,.orbfr-r input{margin:0;padding:6px 8px;font-size:12px;width:100%;box-sizing:border-box}.orbfr-e{font-style:italic;font-size:12.5px;color:var(--gray-500,#64748b);padding:2px 0}@media(max-width:700px){.orbfr-r{grid-template-columns:1fr 1fr}}'; document.head.appendChild(s); }
  const num = v => { if (v === '' || v == null) return NaN; const n = +String(v).replace(/,/g, ''); return n; };
  function pass(r, val) { const v = val == null ? '' : String(val), l = v.toLowerCase().trim(), q = String(r.v || '').toLowerCase().trim();
    if (r.op === 'emp') return l === ''; if (r.op === 'nemp') return l !== ''; if (q === '') return true;
    if (r.op === 'has') return l.includes(q); if (r.op === 'nhas') return !l.includes(q); if (r.op === 'sw') return l.startsWith(q);
    if (r.op === 'any') return q.split(/[,;\n]/).map(x => x.trim()).filter(Boolean).some(x => l === x);
    const a = num(v), b = num(q), bothN = !isNaN(a) && !isNaN(b);
    if (r.op === 'eq') return bothN ? a === b : l === q; if (r.op === 'ne') return bothN ? a !== b : l !== q;
    if (!bothN) return false; return r.op === 'gt' ? a > b : r.op === 'ge' ? a >= b : r.op === 'lt' ? a < b : a <= b; }
  function test(st, cols, get) { const R = (st && st.rows) || []; for (const r of R) { if (!r.f) continue; if (!pass(r, get(r.f))) return false; } return true; }
  const active = st => ((st && st.rows) || []).filter(r => r.f && (NOVAL[r.op] || String(r.v || '').trim() !== '')).length;
  function dl(o, k) { if (!o.vals || !k) return ''; let a = []; try { a = o.vals(k) || []; } catch (e) { } const seen = new Set(), out = []; for (const x of a) { const v = x == null ? '' : String(x).trim(); if (v && !seen.has(v)) { seen.add(v); out.push(v); } } out.sort((p, q) => p.localeCompare(q, undefined, { numeric: true, sensitivity: 'base' })); return out.slice(0, 400).map(v => '<option value="' + esc(v) + '">').join(''); }
  function draw(host, o) { const st = o.st; st.rows = st.rows || [];
    host.innerHTML = '<div class="orbfr-h"><b>🔎 Filter Results</b><button type="button" class="secondary small" data-fr="add">➕ Add filter</button><button type="button" class="ghost small" data-fr="clr">↺ Clear all</button><span class="sp"></span><span class="text-sm" data-fr="sum"></span></div>' +
      (st.rows.length ? st.rows.map((r, i) => `<div class="orbfr-r" data-i="${i}"><select data-fr="f">${o.cols.map(c => `<option value="${esc(c.k)}"${c.k === r.f ? ' selected' : ''}>${esc(c.h)}</option>`).join('')}</select><select data-fr="op">${OPS.map(p => `<option value="${p[0]}"${p[0] === r.op ? ' selected' : ''}>${p[1]}</option>`).join('')}</select><input data-fr="v" list="orbfr-dl-${esc(o.id)}-${i}" autocomplete="off" value="${esc(r.v)}" placeholder="${o.vals ? 'type or pick a value' : 'value'}"${NOVAL[r.op] ? ' disabled style="opacity:.4"' : ''}><datalist id="orbfr-dl-${esc(o.id)}-${i}">${dl(o, r.f)}</datalist><button type="button" class="ghost small" data-fr="del" title="Remove this filter">✕</button></div>`).join('') : (o.compact ? '' : '<div class="orbfr-e">No filters applied — showing all rows.</div>'));
    sum(host, o); }
  function sum(host, o) { const s = host.querySelector('[data-fr=sum]'); if (!s) return; const n = active(o.st), x = o.info ? o.info() : ''; s.textContent = (n ? n + ' filter(s) active' : '') + (n && x ? ' · ' : '') + (x || ''); }
  function mount(host, o) { if (!host) return; styles(); host.classList.add('orbfr'); o.st = o.st || { rows: [] }; host._fro = o; draw(host, o);
    if (foc && foc.id === o.id) { const el = host.querySelector('.orbfr-r[data-i="' + foc.i + '"] [data-fr=v]'); if (el) { el.focus(); try { el.setSelectionRange(foc.p, foc.p); } catch (e) { } } foc = null; }
    if (host._frb) return; host._frb = 1;
    const ch = () => { const o2 = host._fro; sum(host, o2); o2.onChange && o2.onChange(); foc = null; };
    host.addEventListener('click', e => { const b = e.target.closest('[data-fr]'); if (!b) return; const o2 = host._fro, a = b.dataset.fr, st = o2.st;
      if (a === 'add') { st.rows.push({ f: o2.cols[0].k, op: 'has', v: '' }); draw(host, o2); const el = host.querySelector('.orbfr-r:last-of-type [data-fr=v]'); if (el) el.focus(); }
      else if (a === 'clr') { st.rows = []; draw(host, o2); ch(); } else if (a === 'del') { st.rows.splice(+b.closest('.orbfr-r').dataset.i, 1); draw(host, o2); ch(); } });
    host.addEventListener('change', e => { const t = e.target, row = t.closest('.orbfr-r'); if (!row) return; const o2 = host._fro, r = o2.st.rows[+row.dataset.i]; if (!r) return; if (t.dataset.fr === 'f') { r.f = t.value; r.v = ''; draw(host, o2); } else if (t.dataset.fr === 'op') { r.op = t.value; draw(host, o2); } else return; ch(); });
    host.addEventListener('input', e => { const t = e.target; if (t.dataset.fr !== 'v') return; const row = t.closest('.orbfr-r'), o2 = host._fro, r = o2.st.rows[+row.dataset.i]; if (!r) return; r.v = t.value; foc = { id: o2.id, i: +row.dataset.i, p: t.selectionStart }; clearTimeout(host._frt); host._frt = setTimeout(ch, 160); }); }
  return { mount, test, active, pass, OPS, num };
})();


/* ============ ORBFR.auto — a "🔎 Filter Results" panel on EVERY table / list (➕ Add filter · ↺ Clear all) ============
   Works on the rows already on screen: choose a column, a condition and a value (suggestions come from the column). Tables that have their own
   Filter Results panel (3D Expiry list, Missing location) or fewer than 6 rows are left alone; add data-nofilter to a table to exclude it. */
(function () {
  'use strict';
  const STATE = {}, MINROWS = 6;
  const txt = c => String(c ? c.textContent : '').replace(/\s+/g, ' ').trim();
  const sig = (t, hs) => (t.id || '') + '|' + hs.map(h => h.h).join('~').slice(0, 160);
  function heads(t) { const hr = t.tHead && t.tHead.rows.length ? t.tHead.rows[t.tHead.rows.length - 1] : null; if (!hr) return null; const out = []; [...hr.cells].forEach((c, i) => { if (c.colSpan > 1) return; const h = txt(c).replace(/[▲▼↑↓⇅]/g, '').trim(); if (h && !c.querySelector('input[type=checkbox]') || (h && h.length > 1)) out.push({ k: String(i), i, h }); }); return out; }
  const rowsOf = t => [...(t.tBodies[0] ? t.tBodies[0].rows : [])];
  function apply(t) { const st = t.__frs; if (!st) return; const rows = rowsOf(t); let shown = 0; const act = st.rows.some(r => r.f);
    rows.forEach(tr => { let ok = true; if (act && !tr.querySelector('td[colspan]')) { for (const r of st.rows) { if (!r.f) continue; const c = tr.cells[+r.f]; if (!window.ORBFR.pass(r, txt(c))) { ok = false; break; } } }
      const want = ok ? '' : 'none'; if (tr.style.display !== want) tr.style.display = want; if (ok) shown++; });
    t.__frShown = shown; t.__frRows = rows.length; try { document.dispatchEvent(new CustomEvent('orbfr-applied', { detail: { table: t } })); } catch (e) { } const h = t.__frHost; if (h) { const s = h.querySelector('[data-fr=sum]'); if (s) { const n = window.ORBFR.active(st); s.textContent = n ? n + ' filter(s) active · ' + shown + ' of ' + rows.length + ' row(s)' : ''; } } }
  function enhance(t) {
    if (t.hasAttribute('data-nofilter') || t.id === 'inlineEditTable' || t.closest('[data-orbfr-own],.wo-exp,#wmvMiss,.orbfr,#orbAlert,.cal,.calendar')) return;
    const hs = heads(t); if (!hs || hs.length < 2) return; const rows = rowsOf(t); if (rows.length < MINROWS && !(t.__frs && window.ORBFR.active(t.__frs))) return;
    const wrap = t.parentElement && t.parentElement.children.length === 1 && t.parentElement !== document.body ? t.parentElement : t, k = sig(t, hs);
    let host = null; for (let e = wrap.previousElementSibling, i = 0; e && i < 4; e = e.previousElementSibling, i++) if (e.classList.contains('orbfr') && e.dataset.auto) { host = e; break; }
    if (host) { if (host.dataset.k === k) { t.__frHost = host; if (!t.__frs) t.__frs = STATE[k] || (STATE[k] = { rows: [] }); if (t.__frN !== rows.length || t.__frL !== rows[0]) { t.__frN = rows.length; t.__frL = rows[0]; apply(t); } return; } host.remove(); host = null; }
    const st = t.__frs = STATE[k] || (STATE[k] = { rows: [] }); host = document.createElement('div'); host.dataset.auto = '1'; host.dataset.k = k; host.dataset.nohc = '1'; { let at = wrap; const pv = wrap.previousElementSibling; if (pv && pv.classList.contains('tbl-expand-bar')) at = pv; wrap.parentElement.insertBefore(host, at); } t.__frHost = host;
    window.ORBFR.mount(host, { id: 'auto' + k.length + k.slice(0, 20), cols: hs.map(x => ({ k: x.k, h: x.h })), st, compact: true, onChange: () => apply(t),
      vals: kk => rowsOf(t).map(tr => txt(tr.cells[+kk])).filter(Boolean) });
    host.style.padding = '6px 10px'; t.__frN = rows.length; t.__frL = rows[0]; apply(t); }
  let q = 0; const scan = () => { q = 0; document.querySelectorAll('table').forEach(t => { try { enhance(t); } catch (e) { } }); };
  const kick = () => { if (!q) q = setTimeout(scan, 400); };
  const start = () => { new MutationObserver(ms => { if (ms.some(m => ![...m.addedNodes].every(n => n.nodeType === 1 && (n.classList.contains('orbfr') || n.classList.contains('orb-cr'))))) kick(); }).observe(document.body, { childList: true, subtree: true }); kick(); };
  window.ORBFR.scan = scan;
  /* ORBFR.preset(table, [{col:'Machine', op:'eq', v:'Pallet Conveyer'}, …]) — open the Filter Results panel of a table with these filters already set (user can change, add or remove them) */
  window.ORBFR.preset = (t, list) => { try { const hs = heads(t); if (!hs) return; const k = sig(t, hs), st = STATE[k] || (STATE[k] = { rows: [] }); st.rows = (list || []).map(r => { const h = hs.find(x => x.h.toLowerCase() === String(r.col).toLowerCase()); return h ? { f: h.k, op: r.op || 'eq', v: r.v } : null; }).filter(Boolean); t.__frs = st; if (t.__frHost) { t.__frHost.remove(); t.__frHost = null; } scan(); } catch (e) { } };
  /* "select all" in a filtered table ticks ONLY the rows that pass the filter (so bulk actions run on the filtered rows, not the whole table) */
  const hdrAll = e => { const c = e.target; if (!c || c.tagName !== 'INPUT' || c.type !== 'checkbox' || !c.closest) return null; const th = c.closest('thead th'); if (!th || c.dataset.stc || c.dataset.orbfrSkip) return null; const t = th.closest('table'); if (!t || !t.__frs || !window.ORBFR.active(t.__frs)) return null; return { c, t }; };
  const hdrSet = (c, t) => { const want = c.checked, key = t.__frHost && t.__frHost.dataset.k; let guard = 0;
    while (guard++ < 5000) { if (!document.contains(t)) { scan(); t = [...document.querySelectorAll('table')].find(x => x.__frHost && x.__frHost.dataset.k === key && x.__frs); if (!t) return; }
      const tr = [...(t.tBodies[0] ? t.tBodies[0].rows : [])].find(r => { if (r.style.display === 'none') return false; const b = r.querySelector('td input[type=checkbox]'); return b && !b.disabled && b.checked !== want; }); if (!tr) return; tr.querySelector('td input[type=checkbox]').click(); } };
  ['click', 'change'].forEach(ev => document.addEventListener(ev, e => { const h = hdrAll(e); if (!h) return; e.stopImmediatePropagation(); if (ev === 'click') { const { c, t } = h; try { hdrSet(c, t); } catch (x) { } } }, true));
  if (document.body) start(); else document.addEventListener('DOMContentLoaded', start);
})();

/* ===== ORBDRAFT — draft of the data a user is typing by hand (movement entry, stock movement entry …). Kept per user and per area: in this browser at once, and in SharePoint (App_Config_tbl row "ORBIT_DRAFT|user|area") a moment later, so the draft is still there when he comes back — on any device. Emptying the table (posting, Clear) removes the draft. ===== */
(function () {
  const PRE = 'orbit_draft_v1|', LIM = 60000, T = {}, P = {};
  const uid = () => { try { return String((currentUser && (currentUser.id || currentUser.email || currentUser.name)) || 'anon').toLowerCase(); } catch (e) { return 'anon'; } };
  const lk = a => PRE + uid() + '|' + a, title = a => 'ORBIT_DRAFT|' + uid() + '|' + a;
  const rd = a => { try { return JSON.parse(localStorage.getItem(lk(a)) || 'null'); } catch (e) { return null; } };
  async function item(a) { if (typeof tpCtx !== 'function') return null; const c = await tpCtx(); if (!c) return null; const its = await fetchAllItems(c.siteId, c.listId, c.token); return Object.assign(c, { it: its.find(x => String((x.fields || {}).Title || '').trim() === title(a)) || null }); }
  async function spPut(a, doc) { const c = await item(a); if (!c) return; const v = doc ? JSON.stringify(doc) : ''; if (doc && v.length > LIM) { ORBDRAFT.note[a] = 'too big for SharePoint — kept on this device'; return; } ORBDRAFT.note[a] = '';
    if (c.it) await updateItem(c.siteId, c.listId, c.it.id, spCoerceFields(c.listId, { Config_Value: v }), c.token); else if (doc) await createItem(c.siteId, c.listId, { Title: title(a), Config_Value: v }, c.token); }
  const ORBDRAFT = window.ORBDRAFT = {
    note: {},
    /* data = what to keep; has = false when the table is empty (then the draft is removed) */
    save(a, data, has) { clearTimeout(T[a]); T[a] = setTimeout(() => { try { if (!has) return ORBDRAFT.clear(a); const doc = { at: new Date().toISOString(), by: uid(), data }; try { localStorage.setItem(lk(a), JSON.stringify(doc)); } catch (e) { } ORBDRAFT.known[a] = true; clearTimeout(P[a]); P[a] = setTimeout(() => { spPut(a, doc).catch(() => { }); }, 3000); } catch (e) { } }, 600); },
    local(a) { return rd(a); },
    async remote(a) { const a2 = a; try { const c = await item(a); if (!c || !c.it) return null; const v = String((c.it.fields || {}).Config_Value || ''); if (v) ORBDRAFT.known[a2] = true; return v ? JSON.parse(v) : null; } catch (e) { return null; } },
    clear(a) { clearTimeout(T[a]); clearTimeout(P[a]); const had = !!rd(a); try { localStorage.removeItem(lk(a)); } catch (e) { } if (had || ORBDRAFT.known[a]) spPut(a, null).catch(() => { }); ORBDRAFT.known[a] = false; },
    known: {},
    when(doc) { try { return new Date(doc.at).toLocaleString([], { day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit' }); } catch (e) { return ''; } }
  };
})();

/* every field that opens something on DOUBLE-CLICK looks like a link: hand cursor, blue + underline on hover */
(function () {
  const cell = ['td[data-loc]', '[data-rdi]', '[data-dbd]', '[data-dr]', '[data-rkc]', '[data-pm]', 'th[data-who]', 'td.jc-code', 'td.dbl-link', '.dbl-link', '[data-dblk]', '[title*="ouble-click" i]:not(button):not(input):not(select):not(textarea):not(table):not(tbody):not(thead):not(tr):not(.view):not(.card):not(.modal):not(.sp-ov):not([title*="maximise" i]):not([title*="maximize" i]):not(.dst-wh)'];
  const row = ['tr[data-code]', 'tr[data-ose]', 'tr[data-pds]', 'tr[data-pdm]', 'tr[data-ri]', 'tr[data-rid]', 'tr[data-capr]', 'tr[data-open]', '#teBody tr[data-id]', '#fhTable tr[data-id]', '#wGRBBody tr[data-k]', '#roStaffBody tr[data-i]', 'tr[data-emp]', 'tr[title*="ouble-click" i]'];
  const st = document.createElement('style'); st.id = 'dblLinkCss';
  st.textContent = cell.join(',') + '{cursor:pointer}' + cell.map(c => c + ':hover').join(',') + '{color:#1f5fd6!important;text-decoration:underline;text-decoration-thickness:1px;text-underline-offset:2px}'
    + row.join(',') + '{cursor:pointer}' + row.map(c => c + ':hover>td').join(',') + '{color:#1f5fd6!important;text-decoration:underline;text-underline-offset:2px}';
  (document.head || document.documentElement).appendChild(st);
})();
