/* ---------- 📧 Auto reports — e-mail a report automatically at the times set here ----------
   · Schedules are kept in SharePoint (ORBIT_Data/auto-reports/schedules.json) and shared by every user / device.
   · A "runner" is any signed-in ORBIT window with “Run schedules on this device” switched on: it checks the clock every
     20 s, builds the report and sends it with the normal ORBIT e-mail sender. Before sending, the runner claims the time slot
     in SharePoint, so two runners never send the same report twice.
   · Reports: 🌡 Temperature Daily Records (its designed e-mail report) or ANY ORBIT page (its current view as the e-mail body).
   · Needs a PC that stays on, signed in, with ORBIT open — for sending without any PC use the Power Automate guide. */
(function () {
  'use strict';
  if (window.AUTOREP) return;
  const Q = s => document.querySelector(s), esc = s => escapeHtml(String(s == null ? '' : s)), GR = 'https://graph.microsoft.com/v1.0/sites/', DIRP = 'ORBIT_Data/auto-reports', FILE = DIRP + '/schedules.json';
  const LSB = (typeof LS_BASE !== 'undefined' ? LS_BASE : 'orbit') + '_autorep', RUN = LSB + '_runner', DEV = LSB + '_dev';
  const A = { sch: [], log: [], loaded: false, loading: false, err: '', msg: '', ed: null, busy: false, lastCheck: 0, lastLoad: 0 };
  const pad = n => String(n).padStart(2, '0'), ymd = d => d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()), hm = d => pad(d.getHours()) + ':' + pad(d.getMinutes());
  const sleep = ms => new Promise(r => setTimeout(r, ms)), enc = p => p.split('/').map(encodeURIComponent).join('/');
  const DOW = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'], CATCH = 180;   /* a slot is still sent up to 3 h late (e.g. the PC was just switched on) */
  const devId = () => { try { let d = localStorage.getItem(DEV); if (!d) { d = 'dev-' + Math.random().toString(36).slice(2, 7); localStorage.setItem(DEV, d); } return d; } catch (e) { return 'dev'; } };
  const runnerOn = () => { try { return localStorage.getItem(RUN) === '1'; } catch (e) { return false; } };
  const me = () => { try { return getCurrentUserValue(); } catch (e) { return 'user'; } };
  const meMail = () => { try { return (currentUser && currentUser.email) || ''; } catch (e) { return ''; } };
  const ready = () => { try { return !!(typeof currentUser !== 'undefined' && currentUser); } catch (e) { return false; } };
  const uid = () => 's' + Date.now().toString(36) + Math.random().toString(36).slice(2, 5);

  /* ---------- SharePoint file ---------- */
  async function api(path, o, lab) { const { siteId, token } = await plSp(); return fetchWithRetry(GR + siteId + path, Object.assign({}, o || {}, { headers: Object.assign({ Authorization: 'Bearer ' + token }, (o || {}).headers || {}) }), lab || 'auto reports'); }
  async function readFile() { const r = await api('/drive/root:/' + enc(FILE) + ':/content', null, 'auto reports read'); if (r.status === 404) return { sch: [], log: [] }; if (!r.ok) throw new Error('SharePoint HTTP ' + r.status); try { const j = JSON.parse(await r.text()); return { sch: j.sch || [], log: j.log || [] }; } catch (e) { return { sch: [], log: [] }; } }
  async function writeFile(d) { const r = await api('/drive/root:/' + enc(FILE) + ':/content?@microsoft.graph.conflictBehavior=replace', { method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ v: 1, saved: new Date().toISOString(), sch: d.sch, log: (d.log || []).slice(0, 150) }) }, 'auto reports save'); if (!r.ok) throw new Error('SharePoint HTTP ' + r.status); }
  /* read the newest file, change it, write it back — so edits from two places do not overwrite each other */
  async function mutate(fn) { const d = await readFile(); fn(d); await writeFile(d); A.sch = d.sch; A.log = d.log; A.lastLoad = Date.now(); return d; }
  async function load(quiet) { if (A.loading) return; A.loading = true; if (!quiet) { A.err = ''; draw(); } try { const d = await readFile(); A.sch = d.sch; A.log = d.log; A.loaded = true; A.lastLoad = Date.now(); A.err = ''; } catch (e) { A.err = e.message || String(e); } finally { A.loading = false; draw(); } }

  /* ---------- schedule maths ---------- */
  const dim = (y, m) => new Date(y, m + 1, 0).getDate();
  function slotsOn(s, d) { const w = d.getDay(); if (s.freq === 'weekdays' && !(s.days || []).includes(w)) return []; if (s.freq === 'monthly' && d.getDate() !== Math.min(+s.dom || 1, dim(d.getFullYear(), d.getMonth()))) return []; return (s.times || []).map(t => ymd(d) + ' ' + t); }
  function dueSlot(s, now) { if (!s.on) return ''; const nk = ymd(now) + ' ' + hm(now), c = slotsOn(s, now).filter(k => k <= nk && k > (s.lastSlot || '')).sort(); if (!c.length) return ''; const k = c[c.length - 1]; return (now - new Date(k.replace(' ', 'T') + ':00')) / 6e4 <= CATCH ? k : ''; }
  function nextSlot(s, now) { if (!s.on) return ''; for (let i = 0; i < 62; i++) { const d = new Date(now.getFullYear(), now.getMonth(), now.getDate() + i), nk = ymd(now) + ' ' + hm(now); const c = slotsOn(s, d).filter(k => k > nk).sort(); if (c.length) return c[0]; } return ''; }
  const when = s => { const t = (s.times || []).join(', '); return s.freq === 'weekdays' ? (s.days || []).map(d => DOW[d]).join(' ') + ' · ' + t : s.freq === 'monthly' ? 'Day ' + (s.dom || 1) + ' of each month · ' + t : 'Every day · ' + t; };
  const fk = k => k ? k.replace(' ', ' · ') : '—';

  /* ---------- building a report ---------- */
  const PER = { today: 'Today', yesterday: 'Yesterday', last7: 'Last 7 days', mtd: 'Month to date' };
  function rangeOf(k) { const n = new Date(), t = ymd(n), sh = d => ymd(new Date(n.getFullYear(), n.getMonth(), n.getDate() + d)); return k === 'yesterday' ? [sh(-1), sh(-1)] : k === 'last7' ? [sh(-6), t] : k === 'mtd' ? [ymd(new Date(n.getFullYear(), n.getMonth(), 1)), t] : [t, t]; }
  function goView(id) { const n = Q('.nav-item[data-view="' + id + '"]'); if (!n) throw new Error('The page “' + id + '” is not available to this user.'); if (!n.classList.contains('active')) n.click(); }
  const STY = '<style>body{font-family:Segoe UI,Arial,sans-serif;font-size:13px;color:#0f172a}table{border-collapse:collapse;font-size:12px}th,td{border:1px solid #cbd5e1;padding:3px 7px;text-align:left}th{background:#eef3fb}td.n,th.n{text-align:right}h2{margin:0 0 4px}h4{margin:12px 0 4px}</style>';
  function clean(v) { const c = v.cloneNode(true); c.querySelectorAll('script,style,button,input,select,textarea,svg,canvas,iframe,.orb-actbar,.pl-tabs,.rp-f,.rp-tabbar,.tbl-expand-bar,.hc-bar,.ct-bar,.tbl-expand-inline,[data-ct-for],.dst-hero').forEach(x => x.remove()); c.querySelectorAll('[style*="display:none"]').forEach(x => x.remove()); c.querySelectorAll('*').forEach(x => { x.removeAttribute('onclick'); x.removeAttribute('data-sc'); }); return c.innerHTML; }
  async function waitIdle(root, max) { const t0 = Date.now(); while (Date.now() - t0 < max) { const tx = root.innerText || ''; if (!/⏳|Loading…|Reading the stored/.test(tx)) return; await sleep(1000); } }
  async function build(s) {
    const back = Q('.nav-item.active'), here = back && back.dataset.view;
    try {
      if (s.src === 'temp') {
        const W = window.WHDU; if (!W || !W.T) throw new Error('The Temperature Daily Records module is not loaded.');
        const p = rangeOf(s.range || 'today'); goView('whtmp'); await sleep(600); W.T.per = { from: p[0], to: p[1] }; W.T.tab = 'dash';
        let t0 = Date.now(); while (W.T.loading && Date.now() - t0 < 120000) await sleep(500);
        await W.load2(); t0 = Date.now(); while (W.T.loading && Date.now() - t0 < 120000) await sleep(500); await sleep(800);
        if (W.T.err) throw new Error(W.T.err); if (typeof W.T.wm !== 'function' || !W.T.rows.length) throw new Error('No temperature readings for ' + (PER[s.range] || 'the period').toLowerCase() + '.');
        const m = W.T.wm(); return { subject: s.subject || m.subject || m.title, html: m.html };
      }
      goView(s.view); await sleep(Math.max(2, +s.wait || 10) * 1000); const v = Q('#view-' + s.view); if (!v) throw new Error('Page not found: ' + s.view); await waitIdle(v, 60000);
      const nm = (pages().find(p => p[0] === s.view) || [])[1] || s.view, ttl = s.subject || (nm + ' — ' + ymd(new Date()));
      return { subject: ttl, html: STY + '<h2>' + esc(ttl) + '</h2><div style="color:#64748b;margin-bottom:8px">' + new Date().toLocaleString('en-GB') + ' · sent automatically by ORBIT</div>' + clean(v) };
    } finally { if (here && here !== 'autorep') { const b = Q('.nav-item[data-view="' + here + '"]'); if (b && !b.classList.contains('active')) b.click(); } else if (here === 'autorep') { const b = Q('.nav-item[data-view="autorep"]'); if (b) b.click(); } }
  }
  const logE = (s, ok, txt, slot, how) => ({ at: new Date().toISOString(), id: s.id, name: s.name, ok, txt, slot: slot || '', by: me() + ' @ ' + devId(), how: how || 'auto' });

  /* ---------- running ---------- */
  async function runOne(s, slot, manual) {
    if (A.busy) { A.msg = '⏳ Another report is being sent…'; draw(); return; } A.busy = true; A.msg = '⏳ ' + (manual ? 'Sending “' : 'Sending (scheduled) “') + s.name + '”…'; draw();
    try {
      if (!manual) { await sleep(Math.random() * 3000); let claimed = false; await mutate(d => { const x = d.sch.find(y => y.id === s.id); if (x && x.on && (x.lastSlot || '') < slot) { x.lastSlot = slot; x.lastBy = me() + ' @ ' + devId(); claimed = true; } }); if (!claimed) { A.msg = ''; return; } }
      let rep; try { rep = await build(s); await mailSend_send({ to: manual && manual !== true ? manual : s.to, cc: manual && manual !== true ? '' : s.cc, subject: (manual && manual !== true ? '[TEST] ' : '') + rep.subject, html: rep.html }); }
      catch (e) { await mutate(d => { d.log.unshift(logE(s, false, e.message || String(e), slot, manual ? 'manual' : 'auto')); const x = d.sch.find(y => y.id === s.id); if (x) { x.lastRun = new Date().toISOString(); x.lastOk = false; } }); A.msg = '✘ “' + s.name + '”: ' + (e.message || e); return; }
      await mutate(d => { d.log.unshift(logE(s, true, 'Sent to ' + (manual && manual !== true ? manual + ' (test)' : s.to + (s.cc ? ' · cc ' + s.cc : '')), slot, manual ? 'manual' : 'auto')); const x = d.sch.find(y => y.id === s.id); if (x) { x.lastRun = new Date().toISOString(); x.lastOk = true; } });
      A.msg = '✔ “' + s.name + '” sent'; try { addActivity('email', 'Auto report “' + s.name + '” sent'); } catch (e) { }
    } catch (e) { A.msg = '✘ ' + (e.message || e); } finally { A.busy = false; draw(); }
  }
  async function tick() {
    if (!runnerOn() || !ready() || A.busy) return; A.lastCheck = Date.now();
    try { if (!A.loaded) { await load(true); } else if (Date.now() - A.lastLoad > 4 * 6e4) await load(true); } catch (e) { }
    if (!A.loaded) return; const now = new Date();
    for (const s of A.sch) { const k = dueSlot(s, now); if (k) { await runOne(s, k, false); } }
    if (Q('#view-autorep.active')) draw();
  }

  /* ---------- screen ---------- */
  const CSS = `#view-autorep .ar-t{width:100%;border-collapse:collapse;font-size:12.5px}#view-autorep .ar-t th{background:#eef3fb;color:#0f2a47;text-align:left;padding:6px 8px;border-bottom:1px solid #cbd5e1;white-space:nowrap}#view-autorep .ar-t td{padding:6px 8px;border-bottom:1px solid #e5eaf1;vertical-align:top}
#view-autorep .ar-run{display:flex;gap:14px;align-items:center;flex-wrap:wrap;border:1px solid #cbd5e1;border-radius:12px;padding:12px 14px;margin:6px 0 12px;background:#f8fafc}#view-autorep .ar-run.on{background:#ecfdf5;border-color:#6ee7b7}
#view-autorep .ar-b{display:inline-block!important;padding:4px 10px!important;border:1px solid #94a3b8!important;border-radius:8px!important;background:#fff!important;color:#0f172a!important;font-size:12px!important;cursor:pointer;margin:1px!important}#view-autorep .ar-b.p{background:#0f2a47!important;color:#fff!important;border-color:#0f2a47!important}#view-autorep .ar-b.d{color:#b91c1c!important}
#view-autorep .ar-ok{color:#15803d;font-weight:600}#view-autorep .ar-no{color:#b91c1c;font-weight:600}#view-autorep .ar-sub{font-size:12px;color:#64748b}#view-autorep h4{margin:16px 0 6px;color:#0f2a47}
#arDlg{position:fixed;inset:0;z-index:2147483000;background:rgba(15,23,42,.55);display:flex;align-items:center;justify-content:center;padding:16px}#arDlg .bx{background:#fff;color:#0f172a;border-radius:14px;max-width:720px;width:100%;max-height:92vh;overflow:auto;padding:18px 20px;box-shadow:0 20px 60px rgba(0,0,0,.35)}
#arDlg label{display:block;font-size:12px;font-weight:600;margin:10px 0 3px;color:#334155}#arDlg input[type=text],#arDlg input[type=email],#arDlg input[type=number],#arDlg input[type=time],#arDlg select{width:100%!important;box-sizing:border-box;padding:7px 9px!important;border:1px solid #cbd5e1!important;border-radius:8px!important;background:#fff!important;color:#0f172a!important;font:inherit;font-size:13px!important}
#arDlg .g2{display:grid;grid-template-columns:1fr 1fr;gap:10px}#arDlg .chk{display:inline-flex;gap:4px;align-items:center;margin:2px 10px 2px 0;font-weight:500}#arDlg .chk input{width:auto!important}
#arDlg .ar-b{display:inline-block!important;padding:5px 12px!important;border:1px solid #94a3b8!important;border-radius:8px!important;background:#fff!important;color:#0f172a!important;font-size:12.5px!important;cursor:pointer;margin:2px!important}#arDlg .ar-b.p{background:#0f2a47!important;color:#fff!important;border-color:#0f2a47!important}`;
  function css() { if (!Q('#arCss')) { const s = document.createElement('style'); s.id = 'arCss'; s.textContent = CSS; document.head.appendChild(s); } }
  const pages = () => [...document.querySelectorAll('.nav-item[data-view]')].filter(n => !['autorep', 'home'].includes(n.dataset.view)).map(n => [n.dataset.view, (n.querySelector('span:nth-child(2)') || n).textContent.replace(/NEW$/i, '').trim()]).filter(x => x[1]);
  const srcName = s => s.src === 'temp' ? '🌡 Temperature Daily Records · ' + (PER[s.range] || 'Today') : '📄 ' + ((pages().find(p => p[0] === s.view) || [])[1] || s.view);
  function draw() {
    const root = Q('#arBody'); if (!root) return; const on = runnerOn(), now = new Date();
    const nx = A.sch.filter(s => s.on).map(s => [nextSlot(s, now), s]).filter(x => x[0]).sort((a, b) => a[0] < b[0] ? -1 : 1)[0];
    let h = `<div class="ar-run ${on ? 'on' : ''}"><div><b>${on ? '🟢 This device is the runner — schedules are sent from here' : '⚪ Runner is off on this device'}</b><div class="ar-sub">${on ? 'Keep ORBIT open and signed in on this PC (any page). Last check: ' + (A.lastCheck ? new Date(A.lastCheck).toLocaleTimeString('en-GB') : 'starting…') : 'Switch it on at ONE always-on PC. Several runners are safe — each time slot is claimed once.'}</div></div><span style="flex:1"></span><button class="ar-b ${on ? '' : 'p'}" data-ar="run">${on ? '⏹ Stop running here' : '▶ Run schedules on this device'}</button><button class="ar-b" data-ar="reload" title="Read the schedules from SharePoint">🔄 Reload</button><button class="ar-b p" data-ar="new">➕ New schedule</button></div>`;
    if (A.msg) h += `<div class="ar-sub" style="margin:0 0 8px;font-size:13px">${esc(A.msg)}</div>`; if (A.err) h += `<div style="color:#b91c1c;margin:6px 0">⚠ ${esc(A.err)}</div>`;
    if (nx) h += `<div class="ar-sub" style="margin-bottom:6px">⏭ Next report: <b>${esc(nx[1].name)}</b> at <b>${esc(fk(nx[0]))}</b> (this device's time)</div>`;
    h += A.loading && !A.loaded ? '<div class="ar-sub" style="padding:14px">⏳ Reading the schedules…</div>' : `<table class="ar-t"><thead><tr><th>On</th><th>Name</th><th>Report</th><th>When</th><th>To</th><th>Next</th><th>Last run</th><th></th></tr></thead><tbody>${A.sch.map(s => `<tr><td><input type="checkbox" data-ar="tog" data-id="${s.id}" ${s.on ? 'checked' : ''} style="width:auto"></td><td><b>${esc(s.name)}</b></td><td>${esc(srcName(s))}</td><td>${esc(when(s))}</td><td>${esc(s.to)}${s.cc ? '<div class="ar-sub">cc ' + esc(s.cc) + '</div>' : ''}</td><td>${esc(fk(nextSlot(s, now)))}</td><td>${s.lastRun ? (s.lastOk ? '<span class="ar-ok">✔</span> ' : '<span class="ar-no">✘</span> ') + esc(new Date(s.lastRun).toLocaleString('en-GB')) : '—'}</td><td style="white-space:nowrap"><button class="ar-b" data-ar="now" data-id="${s.id}" title="Send it now to the real recipients">▶ Send now</button><button class="ar-b" data-ar="test" data-id="${s.id}" title="Send only to ${esc(meMail() || 'me')}">✉ Test to me</button><button class="ar-b" data-ar="edit" data-id="${s.id}">✎ Edit</button><button class="ar-b d" data-ar="del" data-id="${s.id}">🗑</button></td></tr>`).join('') || '<tr><td colspan="8" style="padding:18px" class="ar-sub">No schedule yet — press “New schedule”.</td></tr>'}</tbody></table>`;
    h += `<h4>📜 Send log</h4><table class="ar-t"><thead><tr><th>When</th><th>Schedule</th><th>Result</th><th>Slot</th><th>Sent by</th></tr></thead><tbody>${A.log.slice(0, 40).map(l => `<tr><td>${esc(new Date(l.at).toLocaleString('en-GB'))}</td><td>${esc(l.name)}</td><td>${l.ok ? '<span class="ar-ok">✔</span> ' : '<span class="ar-no">✘</span> '}${esc(l.txt)}</td><td>${esc(l.how === 'manual' ? 'manual' : fk(l.slot))}</td><td class="ar-sub">${esc(l.by)}</td></tr>`).join('') || '<tr><td colspan="5" class="ar-sub" style="padding:12px">Nothing sent yet.</td></tr>'}</tbody></table>
<h4>🖥 Sending without a PC</h4><div class="ar-sub" style="max-width:900px">The runner works only while ORBIT is open. For a sender that works 24/7 (even when every PC is off), use the Power Automate flow described in <b>ORBIT_PowerAutomate_scheduled_reports.md</b> (delivered with this build). Both can run side by side.</div>`;
    root.innerHTML = h;
  }
  function edit(id) {
    const s = id ? JSON.parse(JSON.stringify(A.sch.find(x => x.id === id))) : { id: uid(), name: '', on: true, src: 'temp', range: 'today', view: '', wait: 10, to: meMail(), cc: '', subject: '', freq: 'daily', days: [1, 2, 3, 4, 5], dom: 1, times: ['07:00'], lastSlot: '' };
    A.ed = s; const old = Q('#arDlg'); if (old) old.remove(); const d = document.createElement('div'); d.id = 'arDlg'; d.dataset.nohc = '1';
    const pg = pages(); d.innerHTML = `<div class="bx"><h3 style="margin:0 0 4px">📧 ${id ? 'Edit' : 'New'} scheduled report</h3>
      <label>Name</label><input type="text" data-f="name" value="${esc(s.name)}" placeholder="e.g. Morning temperature report">
      <div class="g2"><div><label>Report</label><select data-f="src"><option value="temp">🌡 Temperature Daily Records (designed e-mail)</option><option value="page">📄 Any ORBIT page (its current view)</option></select></div>
      <div data-w="temp"><label>Period</label><select data-f="range">${Object.keys(PER).map(k => `<option value="${k}">${PER[k]}</option>`).join('')}</select></div>
      <div data-w="page"><label>Page</label><select data-f="view"><option value="">— choose —</option>${pg.map(p => `<option value="${esc(p[0])}">${esc(p[1])}</option>`).join('')}</select></div></div>
      <div data-w="page"><label>Seconds to wait for the page to load</label><input type="number" data-f="wait" min="2" max="120" value="${esc(s.wait)}"></div>
      <div class="g2"><div><label>To (separate with ;)</label><input type="text" data-f="to" value="${esc(s.to)}"></div><div><label>Cc</label><input type="text" data-f="cc" value="${esc(s.cc)}"></div></div>
      <label>Subject (empty = automatic)</label><input type="text" data-f="subject" value="${esc(s.subject)}">
      <div class="g2"><div><label>Repeat</label><select data-f="freq"><option value="daily">Every day</option><option value="weekdays">Selected weekdays</option><option value="monthly">Monthly on a day</option></select></div><div data-w="monthly"><label>Day of month (1–31; short months use the last day)</label><input type="number" data-f="dom" min="1" max="31" value="${esc(s.dom)}"></div></div>
      <div data-w="weekdays"><label>Weekdays</label>${DOW.map((n, i) => `<label class="chk"><input type="checkbox" data-day="${i}" ${(s.days || []).includes(i) ? 'checked' : ''}> ${n}</label>`).join('')}</div>
      <label>Times (this device's clock) — add several for several sends a day</label><div id="arTimes"></div><button class="ar-b" type="button" data-d="addt">➕ Add time</button>
      <div class="ar-sub" style="margin-top:8px">The report is built when the time comes: the page is opened by the runner, so it shows the data of that moment. A slot missed by up to 3 h (PC just switched on) is still sent.</div>
      <div style="margin-top:12px;text-align:right"><button class="ar-b" type="button" data-d="x">Cancel</button><button class="ar-b p" type="button" data-d="save">💾 Save</button></div><div class="ar-sub" id="arErr" style="color:#b91c1c"></div></div>`;
    document.body.appendChild(d);
    const set = (k, v) => { const e = d.querySelector('[data-f=' + k + ']'); if (e) e.value = v; }; ['src', 'range', 'view', 'freq'].forEach(k => set(k, s[k]));
    const times = () => { d.querySelector('#arTimes').innerHTML = s.times.map((t, i) => `<span style="display:inline-flex;gap:3px;align-items:center;margin:2px 8px 2px 0"><input type="time" data-t="${i}" value="${esc(t)}" style="width:120px!important"><button class="ar-b d" type="button" data-d="rmt" data-i="${i}">✕</button></span>`).join(''); };
    const vis = () => { const f = k => d.querySelector('[data-f=' + k + ']').value; d.querySelectorAll('[data-w]').forEach(e => { const w = e.dataset.w; e.style.display = (w === 'temp' ? f('src') === 'temp' : w === 'page' ? f('src') === 'page' : w === 'weekdays' ? f('freq') === 'weekdays' : f('freq') === 'monthly') ? '' : 'none'; }); };
    times(); vis(); d.addEventListener('change', e => { if (e.target.dataset.t != null) s.times[+e.target.dataset.t] = e.target.value; vis(); });
    d.addEventListener('click', e => { const b = e.target.closest('[data-d]'); if (e.target === d || (b && b.dataset.d === 'x')) { d.remove(); return; } if (!b) return;
      if (b.dataset.d === 'addt') { s.times.push('12:00'); times(); } else if (b.dataset.d === 'rmt') { s.times.splice(+b.dataset.i, 1); times(); }
      else if (b.dataset.d === 'save') { const f = k => d.querySelector('[data-f=' + k + ']').value.trim(), er = m => { d.querySelector('#arErr').textContent = m; };
        Object.assign(s, { name: f('name'), src: f('src'), range: f('range'), view: f('view'), wait: +f('wait') || 10, to: f('to'), cc: f('cc'), subject: f('subject'), freq: f('freq'), dom: Math.min(31, Math.max(1, +f('dom') || 1)), days: [...d.querySelectorAll('[data-day]')].filter(x => x.checked).map(x => +x.dataset.day) });
        s.times = [...new Set(s.times.filter(t => /^\d{2}:\d{2}$/.test(t)))].sort();
        if (!s.name) return er('Enter a name.'); if (s.src === 'page' && !s.view) return er('Choose the page.'); if (!s.to) return er('Enter at least one recipient.'); if (!s.times.length) return er('Add at least one time.'); if (s.freq === 'weekdays' && !s.days.length) return er('Tick at least one weekday.');
        const keep = A.sch.find(x => x.id === s.id); if (keep) { s.lastSlot = keep.lastSlot; s.lastRun = keep.lastRun; s.lastOk = keep.lastOk; }
        d.querySelector('[data-d=save]').disabled = true; mutate(dd => { const i = dd.sch.findIndex(x => x.id === s.id); if (i >= 0) dd.sch[i] = Object.assign({}, dd.sch[i], s); else dd.sch.push(s); }).then(() => { d.remove(); A.msg = '✔ Saved'; draw(); }).catch(x => { er('Could not save: ' + (x.message || x)); d.querySelector('[data-d=save]').disabled = false; }); } });
  }
  function wire(v) {
    v.addEventListener('click', async e => { const b = e.target.closest('[data-ar]'); if (!b) return; const a = b.dataset.ar, id = b.dataset.id, s = A.sch.find(x => x.id === id);
      if (a === 'run') { try { localStorage.setItem(RUN, runnerOn() ? '0' : '1'); } catch (x) { } draw(); if (runnerOn()) { if (!A.loaded) await load(); tick(); } }
      else if (a === 'reload') load(); else if (a === 'new') edit(); else if (a === 'edit' && s) edit(id);
      else if (a === 'now' && s) { if (await spAsk('Send “' + s.name + '” now to ' + s.to + '?', 'Send')) runOne(s, '', true); }
      else if (a === 'test' && s) { const em = meMail(); if (!em) { A.msg = 'Your user has no e-mail address.'; draw(); return; } runOne(s, '', em); }
      else if (a === 'del' && s) { if (await spAsk('Delete the schedule “' + s.name + '”?', 'Delete')) { await mutate(d => { d.sch = d.sch.filter(x => x.id !== id); }); draw(); } } });
    v.addEventListener('change', async e => { const t = e.target.closest('[data-ar=tog]'); if (!t) return; const id = t.dataset.id; try { await mutate(d => { const x = d.sch.find(y => y.id === id); if (x) { x.on = t.checked; if (t.checked) { /* do not send the slots that passed while it was off */ const n = new Date(), k = slotsOn(x, n).filter(q => q <= ymd(n) + ' ' + hm(n)).sort().pop(); if (k) x.lastSlot = k; } } }); } catch (x) { A.msg = '✘ ' + (x.message || x); } draw(); });
  }
  function mount() {
    css(); const ref = Q('#view-utility') || Q('#view-jstock') || Q('#view-floin') || Q('#view-users');
    if (!Q('#view-autorep')) { const d = document.createElement('div'); d.className = 'view'; d.id = 'view-autorep'; d.innerHTML = '<div class="card"><div class="card-header"><div class="card-title">📧 Auto reports <span class="text-sm" style="font-weight:400">— e-mail a report automatically at the times you set</span></div></div><div id="arBody" style="padding:4px 2px"></div></div>'; if (ref) ref.insertAdjacentElement('afterend', d); else document.body.appendChild(d); wire(d); }
    if (!Q('.nav-item[data-view="autorep"]')) { const r = Q('.nav-item[data-view="utility"]') || Q('.nav-item[data-view="jstock"]') || Q('.nav-item[data-view="users"]'); if (r) { const n = document.createElement('div'); n.className = 'nav-item'; n.dataset.view = 'autorep'; n.dataset.perm = 'exporter'; n.innerHTML = '<span class="icon">📧</span><span>Auto reports</span><span class="badge new">NEW</span>'; r.insertAdjacentElement('afterend', n); } }
    try { if (typeof VIEW_META !== 'undefined' && !VIEW_META.autorep) VIEW_META.autorep = { title: 'Auto reports', sub: 'E-mail a report automatically at the times set here' }; } catch (e) { }
    try { const el = Q('.nav-item[data-view="autorep"]'); if (el && typeof navOrig !== 'undefined' && navOrig && !navMeta.autorep) { navMeta.autorep = { el, name: 'Auto reports', icon: '📧' }; const g0 = navOrig.groups.find(x => x.items.includes('utility')) || navOrig.groups.find(x => x.items.includes('jstock')) || navOrig.groups[navOrig.groups.length - 1]; if (g0 && !g0.items.includes('autorep')) g0.items.push('autorep'); navApply(true); } } catch (e) { }
    const nav = Q('.nav-item[data-view="autorep"]'); if (nav && !nav._ar) { nav._ar = 1; nav.addEventListener('click', () => { if (nav.classList.contains('locked')) return; document.querySelectorAll('.nav-item').forEach(n => n.classList.remove('active')); nav.classList.add('active'); document.querySelectorAll('.view').forEach(v => v.classList.remove('active')); const v = Q('#view-autorep'); if (v) v.classList.add('active'); try { Q('#topbarTitle').textContent = VIEW_META.autorep.title; Q('#topbarSub').textContent = VIEW_META.autorep.sub; } catch (e) { } draw(); if (!A.loaded && ready()) load(); }); }
  }
  mount(); setInterval(() => { if (!Q('.nav-item[data-view="autorep"]')) mount(); }, 4000); setInterval(tick, 20000);
  window.AUTOREP = { A, load, tick, dueSlot, nextSlot, build, runOne, slotsOn };
})();
