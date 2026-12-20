/* ============================================================
   📥 Inbox — incoming WhatsApp messages + the user's Outlook e-mails, inside ORBIT
   · WhatsApp: Meta posts every incoming message to a Power Automate flow which stores it in the SharePoint list WA_Inbox; ORBIT reads that list (📘 Receiving setup explains the 4 steps)
   · replies go out from the user's registered WhatsApp number (see 💬 Send via WhatsApp → ⚙ My WhatsApp number) and from his own mailbox
   · e-mail: Microsoft Graph (Mail.Read — Microsoft asks the user once)
   ============================================================ */
(function () {
  'use strict';
  if (window.ORBINBOX) return;
  const LSB = typeof LS_BASE !== 'undefined' ? LS_BASE : 'app';
  const esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const Q = s => document.querySelector(s);
  const jget = (k, d) => { try { return JSON.parse(localStorage.getItem(k) || 'null') || d; } catch (e) { return d; } };
  const jset = (k, v) => { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) { } };
  const digits = v => String(v || '').replace(/\D/g, '');
  const lc = v => String(v == null ? '' : v).trim().toLowerCase();
  const meK = () => { try { return lc((typeof orbMyEmail === 'function' && orbMyEmail()) || (currentUser && (currentUser.email || currentUser.username)) || 'user').replace(/[^a-z0-9@._-]/g, '_'); } catch (e) { return 'user'; } };
  const SEEN = () => LSB + '_inb_seen_' + meK(), OUT = () => LSB + '_inb_out_' + meK(), LN = LSB + '_inb_list', MK = () => LSB + '_inb_mail_' + meK();
  const listName = () => { try { return localStorage.getItem(LN) || 'WA_Inbox'; } catch (e) { return 'WA_Inbox'; } };
  const WK = LSB + '_inb_w';
  const S = { mode: 'in', pop: null, w: 0, tab: 'all', wa: [], mail: [], sentMail: [], sentLoaded: false, sel: null, waLoaded: false, mailLoaded: false, loading: false, waErr: '', mailErr: '', q: '', all: false, body: {}, known: null, t: 0, box: '', days: 0 };
  const toast = (t, k) => { try { sectionToast(t, k || 'info'); } catch (e) { } };
  const getF = (f, n) => { if (f[n] !== undefined) return f[n]; const t = lc(n).replace(/_/g, ''); for (const k in f) if (lc(k).replace(/_/g, '') === t) return f[k]; return undefined; };
  const reg = () => { try { return window.ORBWA && ORBWA.getReg ? ORBWA.getReg() : null; } catch (e) { return null; } };
  const myNum = () => { const r = reg(); return r && r.num ? digits(r.num) : ''; };
  const fmtT = d => { if (!d || isNaN(d)) return ''; const n = new Date(), same = d.toDateString() === n.toDateString(); return same ? d.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' }) : d.toLocaleDateString('en-GB', { day: '2-digit', month: 'short' }) + (d.getFullYear() !== n.getFullYear() ? ' ' + d.getFullYear() : '') + ' ' + d.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' }); };
  const seen = () => new Set(jget(SEEN(), []));
  const markSeen = ids => { const s = seen(); ids.forEach(i => s.add(String(i))); jset(SEEN(), [...s].slice(-4000)); };

  /* ---------------- WhatsApp (SharePoint list WA_Inbox) ---------------- */
  async function loadWA() {
    const token = typeof getGlobalAccessToken === 'function' ? getGlobalAccessToken() : '', site = typeof getGlobalSiteUrl === 'function' ? getGlobalSiteUrl() : '';
    if (!token || !site) throw new Error('Sign-in / Site URL is not ready.');
    const r = await resolveIds(site, listName(), token), items = await fetchAllItems(r.siteId, r.listId, token);
    const arr = items.map(it => { const f = it.fields || {}, t = new Date(getF(f, 'WA_Time') || it.createdDateTime || 0);
      return { id: String(getF(f, 'Title') || it.id), from: digits(getF(f, 'WA_From')), name: String(getF(f, 'WA_Name') || '').trim(), to: digits(getF(f, 'WA_To')), body: String(getF(f, 'WA_Body') || ''), type: lc(getF(f, 'WA_Type')) || 'text', media: String(getF(f, 'WA_MediaId') || ''), t: isNaN(t) ? new Date(0) : t, dir: 'in' }; }).filter(m => m.from && +m.t >= cutoff()).sort((a, b) => a.t - b.t);
    const fresh = S.known ? arr.filter(m => !S.known.has(m.id) && inMine(m)) : [];
    S.known = new Set(arr.map(m => m.id)); S.wa = arr; S.waLoaded = true; S.waErr = '';
    if (fresh.length) { const m = fresh[fresh.length - 1]; toast('💬 New WhatsApp from ' + (m.name || '+' + m.from) + (fresh.length > 1 ? ' (+' + (fresh.length - 1) + ' more)' : ''), 'info'); }
  }
  const inMine = m => { const n = myNum(); return S.all || !n || !m.to || m.to === n; };
  function convs() {
    const map = new Map(), sn = seen(), out = jget(OUT(), []).filter(o => o.t >= cutoff());
    S.wa.filter(inMine).forEach(m => { let c = map.get(m.from); if (!c) { c = { k: 'wa', id: m.from, name: '', msgs: [], unread: 0 }; map.set(m.from, c); } if (m.name) c.name = m.name; c.msgs.push(m); if (!sn.has(m.id)) c.unread++; });
    out.forEach(o => { const c = map.get(o.to); if (c) c.msgs.push({ id: 'o' + o.t, from: o.to, body: o.body, type: 'text', t: new Date(o.t), dir: 'out', ok: o.ok, err: o.err }); });
    map.forEach(c => { c.msgs.sort((a, b) => a.t - b.t); c.last = c.msgs[c.msgs.length - 1]; c.t = c.last ? c.last.t : new Date(0); c.title = c.name || '+' + c.id; });
    return [...map.values()].sort((a, b) => b.t - a.t);
  }
  /* true / false = the 24-hour reply window of this number is open / closed, null = not known yet */
  function windowOpen(to) { if (!S.waLoaded) return null; const n = digits(to); let last = 0; S.wa.forEach(m => { if (m.from === n && inMine(m) && +m.t > last) last = +m.t; }); return last ? (Date.now() - last) < 86400000 : false; }
  const typeLbl = m => ({ text: '', image: '📷 Image', document: '📎 Document', audio: '🎤 Voice message', video: '🎬 Video', sticker: 'Sticker', location: '📍 Location', contacts: '👤 Contact', button: 'Button reply', interactive: 'Reply' }[m.type] || '');

  /* ---------------- e-mail (Microsoft Graph) ---------------- */
  /* ---- period (max 30 days, keeps the load light) and extra mailboxes ---- */
  const DAYS = [1, 3, 7, 14, 30], DK = () => LSB + '_inb_days', BK = () => LSB + '_inb_boxes_' + meK();
  const days = () => { if (!S.days) { const d = +jget(DK(), 30); S.days = DAYS.includes(d) ? d : 30; } return S.days; };
  const cutoff = () => Date.now() - days() * 864e5, boxes = () => jget(BK(), []), eml = x => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(x);
  const base = () => S.box ? '/users/' + encodeURIComponent(S.box) : '/me';
  async function pagedMail(url, tok, cap) { let out = [], u = url; for (let i = 0; i < (cap || 3) && u; i++) { const j = await gget(u, tok); out = out.concat(j.value || []); u = j['@odata.nextLink'] || ''; } return out; }
  async function mailTok() {
    const app = await ms_init(), acct = ms_activeAcct(app); if (!acct) throw new Error('Sign in to Microsoft 365 first (Tools → Re-login).');
    const req = { scopes: S.box ? ['https://graph.microsoft.com/Mail.Read', 'https://graph.microsoft.com/Mail.Read.Shared'] : ['https://graph.microsoft.com/Mail.Read'] };
    try { return (await app.acquireTokenSilent({ ...req, account: acct })).accessToken; } catch (e) { return (await app.acquireTokenPopup({ ...req, account: acct })).accessToken; }   // Microsoft asks once for the Mail.Read permission
  }
  async function gget(url, tok, extra) {
    const r = await fetch(url, { headers: Object.assign({ Authorization: 'Bearer ' + tok }, extra || {}) }); if (!r.ok) { let t = ''; try { t = (await r.json()).error.message; } catch (e) { } throw new Error('Microsoft Graph said HTTP ' + r.status + (t ? ': ' + t : '') + (r.status === 403 ? (S.box ? ' — you need Full Access (Read) to ' + S.box + ' in Microsoft 365, and Mail.Read.Shared must be allowed for the app.' : ' — the Mail.Read permission is missing.') : '')); } return r.json();
  }
  async function loadMail() {
    const tok = await mailTok(), f = encodeURIComponent('receivedDateTime ge ' + new Date(cutoff()).toISOString()), V = await pagedMail('https://graph.microsoft.com' + '/v1.0' + base() + '/mailFolders/inbox/messages?$top=100&$filter=' + f + '&$orderby=receivedDateTime desc&$select=id,subject,from,receivedDateTime,bodyPreview,isRead,webLink', tok, 3);
    S.mail = V.map(m => ({ k: 'mail', id: m.id, subject: m.subject || '(no subject)', from: m.from && m.from.emailAddress ? (m.from.emailAddress.name || m.from.emailAddress.address) : '', addr: m.from && m.from.emailAddress ? m.from.emailAddress.address : '', t: new Date(m.receivedDateTime), prev: m.bodyPreview || '', read: !!m.isRead, link: m.webLink || '' }));
    S.mailLoaded = true; S.mailErr = ''; jset(MK(), 1);
  }
  async function loadSent() {
    const tok = await mailTok(), f = encodeURIComponent('sentDateTime ge ' + new Date(cutoff()).toISOString()), V = await pagedMail('https://graph.microsoft.com' + '/v1.0' + base() + '/mailFolders/sentitems/messages?$top=100&$filter=' + f + '&$orderby=sentDateTime desc&$select=id,subject,toRecipients,sentDateTime,bodyPreview,webLink', tok, 3);
    S.sentMail = V.map(m => { const to = (m.toRecipients || []).map(x => x.emailAddress && (x.emailAddress.name || x.emailAddress.address)).filter(Boolean).join(', '); return { k: 'ms', id: m.id, subject: m.subject || '(no subject)', from: 'To: ' + (to || '—'), addr: '', t: new Date(m.sentDateTime), prev: m.bodyPreview || '', read: true, link: m.webLink || '', sent: true }; });
    S.sentLoaded = true; S.mailErr = ''; jset(MK(), 1);
  }
  /* what ORBIT sent by WhatsApp: replies from the Inbox and reports from 💬 Send via WhatsApp */
  function logOut(o) { const a = jget(OUT(), []); a.push({ to: digits(o.to), name: o.name || '', body: o.body || '', file: o.file || '', t: o.t || Date.now(), ok: o.ok !== false, err: o.err || '' }); jset(OUT(), a.slice(-400)); }
  const nameOf = n => { const m = S.wa.find(x => x.from === n && x.name); return m ? m.name : ''; };
  async function mailBody(id) {
    if (S.body[id]) return S.body[id]; const tok = await mailTok(), j = await gget('https://graph.microsoft.com/v1.0' + base() + '/messages/' + encodeURIComponent(id) + '?$select=body,toRecipients,ccRecipients', tok, { Prefer: 'outlook.body-content-type="html"' });
    const names = a => (a || []).map(x => x.emailAddress && (x.emailAddress.name || x.emailAddress.address)).filter(Boolean).join(', ');
    return (S.body[id] = { html: j.body && j.body.content || '', isHtml: !j.body || j.body.contentType !== 'text', to: names(j.toRecipients), cc: names(j.ccRecipients) });
  }

  /* ---------------- load / badge ---------------- */
  async function refresh(quiet) {
    if (S.loading) return; S.loading = true; if (!quiet) paint();
    try { await loadWA(); } catch (e) { S.waErr = e.message || String(e); }
    if (S.tab !== 'wa' && (jget(MK(), 0) || S.mailLoaded || S.tab === 'mail')) { try { if (S.mode === 'sent') await loadSent(); else await loadMail(); } catch (e) { S.mailErr = e.message || String(e); } }
    S.loading = false; S.t = Date.now(); badge(); if (Q('#view-inb.active') || !quiet) paint();
  }
  function unreadN() { const sn = seen(); return convs().reduce((a, c) => a + c.unread, 0) + (S.box ? 0 : S.mail.filter(m => !m.read && !sn.has('m' + m.id)).length); }
  function badge() { const b = Q('#inbBadge'); if (!b) return; const n = unreadN(); b.textContent = n > 99 ? '99+' : n; b.style.display = n ? '' : 'none'; }

  /* ---------------- screen ---------------- */
  function items() {
    const sn = seen(), q = lc(S.q); let L = [];
    if (S.mode === 'sent') {
      L = jget(OUT(), []).map(o => ({ k: 'wo', id: String(o.t), title: 'To: ' + (o.name || nameOf(o.to) || '+' + o.to), sub: (o.ok === false ? '✘ not sent — ' : '') + (o.file ? '📎 ' + o.file + ' · ' : '') + (o.body || ''), t: new Date(o.t), unread: 0, ic: '💬' }))
        .filter(() => S.tab !== 'mail').concat(S.tab === 'wa' ? [] : S.sentMail.map(m => ({ k: 'ms', id: m.id, title: m.from, sub: m.subject + ' — ' + m.prev, t: m.t, unread: 0, ic: '✉' })));
      if (q) L = L.filter(x => lc(x.title + ' ' + x.sub).includes(q)); return L.sort((a, b) => b.t - a.t);
    }
    if (S.tab !== 'mail') L = L.concat(convs().map(c => ({ k: 'wa', id: c.id, title: c.title, sub: (c.last ? (c.last.dir === 'out' ? 'You: ' : '') + (c.last.body || typeLbl(c.last) || '…') : ''), t: c.t, unread: c.unread })));
    if (S.tab !== 'wa') L = L.concat(S.mail.map(m => ({ k: 'mail', id: m.id, title: m.from || m.addr, sub: m.subject + ' — ' + m.prev, t: m.t, unread: (!m.read && !sn.has('m' + m.id)) ? 1 : 0 })));
    if (q) L = L.filter(x => lc(x.title + ' ' + x.sub).includes(q)); return L.sort((a, b) => b.t - a.t);
  }
  function listHtml() {
    const L = items(); if (!L.length) return '<div class="ib-empty">' + (S.loading ? '⏳ Loading…' : 'No messages here yet.') + '</div>';
    return L.map(x => `<div class="ib-it${x.unread ? ' un' : ''}${S.sel && S.sel.k === x.k && S.sel.id === x.id ? ' on' : ''}" data-k="${x.k}" data-id="${esc(x.id)}"><div class="ib-ic">${x.ic || (x.k === 'wa' ? '💬' : '✉')}</div><div class="ib-tx"><div class="ib-t1"><b>${esc(x.title)}</b><span>${esc(fmtT(x.t))}</span></div><div class="ib-t2">${esc(String(x.sub).slice(0, 120))}</div></div>${x.unread ? `<i class="ib-n">${x.unread}</i>` : ''}</div>`).join('');
  }
  function waPane(c) {
    const w = windowOpen(c.id), r = reg(), ok = r && r.num;
    const msgs = c.msgs.map(m => `<div class="ib-m ${m.dir}"><div class="ib-b">${typeLbl(m) ? `<div class="ib-ty">${typeLbl(m)}${m.media ? ' · file not stored' : ''}</div>` : ''}${esc(m.body).replace(/\n/g, '<br>')}${m.dir === 'out' && m.ok === false ? `<div class="ib-er">✘ ${esc(m.err || 'not sent')}</div>` : ''}<span>${esc(fmtT(m.t))}</span></div></div>`).join('');
    return `<div class="ib-ph"><div><b>${esc(c.title)}</b><div class="ib-s">+${esc(c.id)} · WhatsApp${w === true ? ' · <span style="color:#16a34a">reply window open</span>' : w === false ? ' · <span style="color:#b45309">24 h window closed — only a template can be sent</span>' : ''}</div></div></div>
      <div class="ib-ms" id="ibMs">${msgs}</div>
      <div class="ib-rp">${ok ? `<textarea id="ibTx" rows="2" placeholder="Reply from +${esc(digits(r.num))}…"></textarea><button type="button" class="success" data-a="wsend">Send</button>` : '<div class="ib-s">To reply, register your WhatsApp number: 💬 Send via WhatsApp → ⚙ My WhatsApp number. <button type="button" class="secondary small" data-a="reg">⚙ Register</button></div>'}</div><div class="ib-s" id="ibSt"></div>`;
  }
  function woPane(id) {
    const o = jget(OUT(), []).find(x => String(x.t) === id); if (!o) return '<div class="ib-empty">Select a message on the left.</div>'; const nm = o.name || nameOf(o.to) || '';
    return `<div class="ib-ph"><div><b>To: ${esc(nm || '+' + o.to)}</b><div class="ib-s">+${esc(o.to)} · WhatsApp · ${esc(new Date(o.t).toLocaleString('en-GB'))}</div></div></div><div class="ib-ms"><div class="ib-m out"><div class="ib-b">${o.file ? `<div class="ib-ty">📎 ${esc(o.file)}</div>` : ''}${esc(o.body).replace(/\n/g, '<br>')}${o.ok === false ? `<div class="ib-er">✘ ${esc(o.err || 'not sent')}</div>` : `<div class="ib-s">✔ accepted by WhatsApp</div>`}<span>${esc(fmtT(new Date(o.t)))}</span></div></div></div>`;
  }
  async function mailPane(m) {
    let b; try { b = await mailBody(m.id); } catch (e) { return `<div class="ib-ph"><b>${esc(m.subject)}</b></div><div class="ib-er" style="padding:12px">✘ ${esc(e.message)}</div>`; }
    const doc = b.isHtml ? b.html : '<pre style="white-space:pre-wrap;font:13px Segoe UI,Arial">' + esc(b.html) + '</pre>';
    return `<div class="ib-ph"><div><b>${esc(m.subject)}</b><div class="ib-s">${m.sent ? '' : 'From <b>' + esc(m.from) + '</b> &lt;' + esc(m.addr) + '&gt; · '}${esc(m.t.toLocaleString('en-GB'))}<br>To ${esc(b.to)}${b.cc ? ' · Cc ' + esc(b.cc) : ''}</div></div>${m.link ? `<a class="ib-lk" href="${esc(m.link)}" target="_blank" rel="noopener">Open in Outlook ↗</a>` : ''}</div>
      <iframe class="ib-fr" sandbox="allow-popups" referrerpolicy="no-referrer" srcdoc="${esc('<base target="_blank"><style>body{font:13px Segoe UI,Arial,sans-serif;margin:12px;word-wrap:break-word}img{max-width:100%;height:auto}</style>' + doc)}"></iframe>
      ${m.sent ? '' : `<div class="ib-rp"><textarea id="ibTx" rows="3" placeholder="Reply to ${esc(m.from)}…"></textarea><button type="button" class="success" data-a="msend">Reply</button></div><div class="ib-s" id="ibSt"></div>`}`;
  }
  async function paneHtml() {
    if (!S.sel) return '<div class="ib-empty">Select a message on the left.</div>';
    if (S.sel.k === 'wa') { const c = convs().find(x => x.id === S.sel.id); if (!c) return '<div class="ib-empty">Select a message on the left.</div>'; markSeen(c.msgs.filter(m => m.dir === 'in').map(m => m.id)); badge(); return waPane(c); }
    if (S.sel.k === 'wo') return woPane(S.sel.id);
    const m = (S.sel.k === 'ms' ? S.sentMail : S.mail).find(x => x.id === S.sel.id); if (!m) return '<div class="ib-empty">Select a message on the left.</div>'; if (!m.sent) { markSeen(['m' + m.id]); badge(); } return mailPane(m);
  }
  /* the big header band of the page (added by the page-heroes script from the menu item "Inbox") follows the mode */
  function heroSync() {
    const h = Q('#view-inb > .ph-hero .dst-hero'); if (!h) return; const sent = S.mode === 'sent', name = sent ? 'Sent box' : 'Inbox';
    const ic = h.querySelector(':scope > .ic'); if (ic) ic.textContent = sent ? '📤' : '📥'; const b = h.querySelector(':scope > div > b'); if (b) b.textContent = name;
    const sm = h.querySelector(':scope > div > small'); if (sm) { const w = document.createTreeWalker(sm, NodeFilter.SHOW_TEXT); let n, last = null; while ((n = w.nextNode())) last = n; if (last) last.nodeValue = last.nodeValue.replace(/(Inbox|Sent box)\s*$/, name); }
  }
  let _pn = 0;
  async function paint() {
    const v = Q('#ibBody'); if (!v) return; const ps = ++_pn;
    const tabs = [['all', '📥 All'], ['wa', '💬 WhatsApp'], ['mail', '✉ E-mail']].map(([k, l]) => `<button type="button" data-tab="${k}" class="${S.tab === k ? 'on' : ''}">${l}</button>`).join('');
    const err = [S.mode !== 'sent' && (S.tab === 'all' || S.tab === 'wa') && S.waErr ? 'WhatsApp: ' + S.waErr + ' — open 📘 Receiving setup if the WA_Inbox list does not exist yet.' : '', S.tab !== 'wa' && S.mailErr ? 'E-mail: ' + S.mailErr : ''].filter(Boolean);
    const mailHint = S.tab !== 'wa' && !(S.mode === 'sent' ? S.sentLoaded : S.mailLoaded) && !S.mailErr ? '<div class="ib-hint">✉ Press <b>Load my e-mails</b> — Microsoft asks once for permission to read your mailbox.</div>' : '';
    const adm = typeof isAdmin === 'function' && isAdmin();
    const P = {
      new: '<button type="button" class="success small" data-a="new">✉ New e-mail</button>', tabs: tabs, q: `<input type="search" id="ibQ" placeholder="Search…" value="${esc(S.q)}">`,
      loadmail: S.tab !== 'wa' && !(S.mode === 'sent' ? S.sentLoaded : S.mailLoaded) ? '<button type="button" class="success small" data-a="loadmail">✉ Load my e-mails</button>' : '',
      markall: S.mode === 'sent' ? '' : '<button type="button" class="secondary small" data-a="markall">✔ Mark all read</button>', all: adm ? `<label class="ib-s"><input type="checkbox" data-a="all"${S.all ? ' checked' : ''}> all numbers</label>` : '', sp: '<span class="ib-sp2"></span>',
      period: `<label class="ib-s" title="Only the last N days are loaded (maximum 30) so the system stays fast">📅 <select data-days>${DAYS.map(d => `<option value="${d}"${d === days() ? ' selected' : ''}>${d === 1 ? 'Last 24 h' : 'Last ' + d + ' days'}${d === 30 ? ' (max)' : ''}</option>`).join('')}</select></label>`,
      box: `<label class="ib-s">📬 <select data-box><option value="">My mailbox</option>${boxes().map(b => `<option value="${esc(b)}"${b === S.box ? ' selected' : ''}>${esc(b)}</option>`).join('')}</select></label>`, refresh: '<button type="button" class="secondary small" data-a="refresh">🔄 Refresh</button>' };
    const TB = tbCfg(), hd = `<div class="ib-tabs">${TB.order.filter(k => P[k] && !TB.hide.includes(k)).map(k => P[k]).join('')}</div><span class="tm-hid" style="display:none"><button type="button" data-a="boxes" title="Add another e-mail ID (shared mailbox or another account you have access to)">➕ Add mailbox</button><button type="button" data-a="setup">📘 Receiving setup</button>${adm ? '<button type="button" data-a="arrange">↕ Arrange toolbar</button>' : ''}</span>${err.map(e => `<div class="ib-warn">${esc(e)}</div>`).join('')}${mailHint}`;
    const right = await paneHtml(); if (ps !== _pn) return;
    const keepQ = document.activeElement && document.activeElement.id === 'ibQ', tx = Q('#ibTx') ? Q('#ibTx').value : '', pb = S.pop && Q('#ibPopBody');
    if (pb) { pb.innerHTML = right; const h = pb.querySelector('.ib-ph b'); const t = Q('#ibPopT'); if (t && h) t.textContent = (S.pop.k === 'wa' ? '💬 ' : S.pop.k === 'wo' ? '📤 ' : '✉ ') + h.textContent; }
    heroSync(); const ttl = Q('#ibTtl'); if (ttl) ttl.innerHTML = S.mode === 'sent' ? '📤 Sent box <span class="text-sm" style="font-weight:400">— what you sent by WhatsApp and e-mail · double-click a message to open it in a window</span>' : '📥 Inbox <span class="text-sm" style="font-weight:400">— incoming WhatsApp messages and your e-mails · double-click a message to open it in a window</span>';
    v.innerHTML = hd + `<div class="ib-g"><div class="ib-l" id="ibL">${listHtml()}</div><div class="ib-sp" id="ibSp" title="Drag to resize the list · double-click to reset"></div><div class="ib-r" id="ibR">${pb ? '<div class="ib-empty">This message is open in its own window.<br><button type="button" class="secondary small" data-a="popfocus" style="margin-top:8px">Bring the window to front</button></div>' : right}</div></div>`;
    if (tx && Q('#ibTx')) Q('#ibTx').value = tx; if (keepQ && Q('#ibQ')) { const x = Q('#ibQ'); x.focus(); x.setSelectionRange(x.value.length, x.value.length); }
    const ms = Q('#ibMs'); if (ms) ms.scrollTop = ms.scrollHeight;
  }

  /* ---------------- actions ---------------- */
  const st = (t, bad) => { const e = Q('#ibSt'); if (e) e.innerHTML = t ? `<span style="color:${bad ? '#dc2626' : '#16a34a'}">${t}</span>` : ''; };
  async function waSend() {
    const tx = Q('#ibTx'), t = tx && tx.value.trim(); if (!t || !S.sel) return; const r = reg(), to = S.sel.id; st('⏳ Sending…'); const rec = { to, body: t, t: Date.now() };
    try { await ORBWA.sendText(r, to, t); logOut(rec); tx.value = ''; try { addActivity('whatsapp', 'WhatsApp reply → +' + to); } catch (e) { } await paint(); st('✔ Accepted by WhatsApp — sent from +' + digits(r.num)); }
    catch (e) { st('✘ ' + esc(e.message) + (windowOpen(to) === false ? ' — the 24 h window is closed; ask them to write to the number first, or send your approved template.' : ''), true); }
  }
  async function sharedSendTok() { const app = await ms_init(), acct = ms_activeAcct(app), req = { scopes: ['https://graph.microsoft.com/Mail.Send', 'https://graph.microsoft.com/Mail.Send.Shared'] }; try { return (await app.acquireTokenSilent({ ...req, account: acct })).accessToken; } catch (e) { return (await app.acquireTokenPopup({ ...req, account: acct })).accessToken; } }
  async function mailSend() {
    const tx = Q('#ibTx'), t = tx && tx.value.trim(); if (!t || !S.sel) return; st('⏳ Sending…');
    try { const tok = S.box ? await sharedSendTok() : await mailSend_graphToken(), r = await fetch('https://graph.microsoft.com/v1.0' + base() + '/messages/' + encodeURIComponent(S.sel.id) + '/reply', { method: 'POST', headers: { Authorization: 'Bearer ' + tok, 'Content-Type': 'application/json' }, body: JSON.stringify({ comment: t }) });
      if (!r.ok) { let m = ''; try { m = (await r.json()).error.message; } catch (e) { } throw new Error('HTTP ' + r.status + (m ? ': ' + m : '')); } tx.value = ''; st('✔ Reply sent'); }
    catch (e) { st('✘ ' + esc(e.message), true); }
  }
  /* ---------------- write a new e-mail ---------------- */
  const MAXATT = 3 * 1024 * 1024;
  function compose(pre) {
    css(); pre = pre || {}; const old = Q('#ibNew'); if (old) old.remove();
    if (!Q('#cnCss')) { const st = document.createElement('style'); st.id = 'cnCss'; st.textContent = `
#ibNew .cn-b{padding:12px 16px 4px;font-size:13px}#ibNew .cn-from{display:flex;align-items:center;gap:12px;background:linear-gradient(90deg,rgba(37,99,235,.10),rgba(99,102,241,.06));border:1px solid rgba(99,102,241,.25);border-radius:12px;padding:10px 14px}
#ibNew .cn-av{width:34px;height:34px;border-radius:50%;background:#2563eb;color:#fff;display:flex;align-items:center;justify-content:center;font-weight:800;flex:0 0 auto}#ibNew .cn-from small{display:block;font-size:11px;opacity:.65}#ibNew .cn-from .cn-pill{margin-left:auto;font-size:11px;background:var(--card,#fff);border:1px solid rgba(99,102,241,.3);border-radius:999px;padding:3px 10px;white-space:nowrap;color:#1d4ed8}
#ibNew .cn-r{display:flex;align-items:flex-start;gap:12px;border-bottom:1px solid var(--border,#e2e8f0);padding:9px 2px}#ibNew .cn-r>b{width:26px;padding-top:6px;font-weight:700;opacity:.85}#ibNew .cn-w{flex:1;display:flex;flex-wrap:wrap;gap:6px;align-items:center;min-width:0}
#ibNew .cn-w input{border:0!important;outline:0!important;box-shadow:none!important;background:transparent!important;flex:1;min-width:150px;padding:5px 2px;margin:0;font-size:13px}#ibNew .cn-ch{display:inline-flex;align-items:center;gap:6px;border-radius:999px;padding:2px 8px 2px 3px;background:rgba(99,102,241,.12);border:1px solid rgba(99,102,241,.35);font-weight:700;font-size:12.5px}
#ibNew .cn-ch i{font-style:normal;width:20px;height:20px;border-radius:50%;background:#6366f1;color:#fff;display:flex;align-items:center;justify-content:center;font-size:11px}#ibNew .cn-ch u{text-decoration:none;cursor:pointer;opacity:.6;padding:0 2px}#ibNew .cn-ch u:hover{opacity:1}
#ibNew .cn-ch.bad{background:rgba(220,38,38,.10);border-color:rgba(220,38,38,.45);color:#b91c1c}#ibNew .cn-ch.bad i{background:#dc2626}#ibNew .cn-cc{color:#2563eb;font-weight:700;cursor:pointer;padding-top:6px;white-space:nowrap;font-size:12.5px}
#ibNew .cn-sb{width:100%;border:0!important;border-bottom:1px solid var(--border,#e2e8f0)!important;border-radius:0!important;box-shadow:none!important;background:transparent!important;font-size:17px;font-weight:700;padding:12px 2px;margin:2px 0 10px}
#ibNew .cn-bd{width:100%;min-height:170px;resize:vertical;border:1px solid var(--border,#cbd5e1);border-radius:12px;padding:12px 14px;font:inherit;line-height:1.5}
#ibNew .cn-dz{display:flex;align-items:center;gap:12px;margin:12px 0 8px;border:2px dashed var(--border,#cbd5e1);border-radius:12px;padding:12px 16px}#ibNew .cn-dz{cursor:pointer;transition:border-color .15s,background .15s}#ibNew .cn-dz:hover,#ibNew .cn-dz.on{border-color:var(--brand,#16a34a);border-style:dashed;background:color-mix(in srgb,var(--brand,#16a34a) 8%,transparent)}#ibNew .cn-dz:hover .ic,#ibNew .cn-dz.on .ic{transform:scale(1.08)}#ibNew .cn-dz .ic{transition:transform .15s}#ibNew .cn-dz .ic{font-size:26px}#ibNew .cn-dz a{text-decoration:underline;cursor:pointer;color:inherit}
#ibNew .cn-pg{height:5px;border-radius:3px;background:rgba(100,116,139,.25);margin:5px 0 2px;overflow:hidden;width:min(220px,100%)}#ibNew .cn-pg i{display:block;height:100%;background:#16a34a}#ibNew .cn-pg.over i{background:#dc2626}#ibNew .cn-dz small{font-size:11px;font-weight:700;opacity:.8}
#ibNew .cn-fs{display:flex;flex-wrap:wrap;gap:8px;margin:6px 0 4px}#ibNew .cn-f{display:inline-flex;align-items:center;gap:6px;border:1px solid var(--border,#cbd5e1);border-radius:9px;padding:6px 10px;font-weight:600;font-size:12.5px}#ibNew .cn-f small{opacity:.6;font-weight:600}#ibNew .cn-f u{text-decoration:none;cursor:pointer;opacity:.6}
#ibNew .cn-ft{display:flex;align-items:center;gap:12px;padding:12px 16px;border-top:1px solid var(--border,#e2e8f0);flex-wrap:wrap}#ibNew .cn-ft .st{font-size:12.5px;flex:1;min-width:140px}#ibNew .cn-ft .k{font-size:11px;opacity:.6;font-weight:700}`; document.head.appendChild(st); }
    const me = (() => { try { return (typeof orbMyEmail === 'function' && orbMyEmail()) || ''; } catch (e) { return ''; } })(), meN = (() => { try { return (currentUser && (currentUser.displayName || currentUser.username)) || ''; } catch (e) { return ''; } })() || (me ? me.split('@')[0] : 'You');
    const opts = (() => { try { return ((typeof users !== 'undefined' && users.list) || []).filter(u => u.email && /@/.test(u.email)).map(u => `<option value="${esc(u.email)}">${esc(u.displayName || u.username || '')}</option>`).join(''); } catch (e) { return ''; } })();
    const m = document.createElement('div'); m.id = 'ibNew'; m.style.cssText = 'position:fixed;inset:0;background:rgba(0,0,0,.5);z-index:2147483450;display:flex;align-items:center;justify-content:center;padding:20px';
    m.innerHTML = `<div class="card" style="max-width:780px;width:100%;max-height:92vh;overflow:auto;margin:0;padding:0"><div class="card-header"><div class="card-title">✉ New e-mail <small style="display:block;font-size:11px;font-weight:400;opacity:.8">Sent from your own Microsoft 365 mailbox</small></div><button id="ibNewClose" class="ghost small" type="button">✖ Close</button></div>
      <div class="cn-b"><div class="cn-from"><span class="cn-av">${esc((meN[0] || 'U').toUpperCase())}</span><div><small>From</small><b>${esc(meN)}</b> <span style="opacity:.7">&lt;${esc(me || 'your Microsoft 365 account')}&gt;</span></div><span class="cn-pill">📥 saved in your Outlook Sent Items</span></div>
      <datalist id="ibDl">${opts}</datalist>
      <div class="cn-r"><b>To</b><div class="cn-w" data-w="to"><input type="text" list="ibDl" autocomplete="off" placeholder="Name or e-mail — press Enter" data-in="to"></div><span class="cn-cc" data-n="cc">+ Cc</span></div>
      <div class="cn-r" id="cnCcRow" style="display:none"><b>Cc</b><div class="cn-w" data-w="cc"><input type="text" list="ibDl" autocomplete="off" placeholder="Name or e-mail" data-in="cc"></div></div>
      <input type="text" class="cn-sb" id="inSb" placeholder="Subject" value="${esc(pre.subject || '')}">
      <textarea class="cn-bd" id="inBd" placeholder="Write your message…">${esc(pre.body || '')}</textarea>
      <div class="cn-dz" id="cnDz"><span class="ic">📎</span><div><b>Attach files</b> — drop them here or <a data-n="browse">browse</a><div class="cn-pg" id="cnPg"><i style="width:0"></i></div><small id="cnSz">0 KB of 3 MB</small></div><input type="file" id="inFl" multiple style="display:none"></div>
      <div class="cn-fs" id="cnFs"></div></div>
      <div class="cn-ft"><button type="button" class="success" data-n="send">✉ Send</button><button type="button" class="ghost" data-n="x">Cancel</button><span class="st" id="inSt"></span><span class="k">Ctrl + Enter to send</span></div></div>`;
    document.body.appendChild(m); const q = i => m.querySelector(i), say = (t, bad) => { q('#inSt').innerHTML = t ? `<span style="color:${bad ? '#dc2626' : '#16a34a'}">${t}</span>` : ''; };
    const resolve = t => { t = String(t || '').trim(); const a = typeof orbEmailOf === 'function' ? orbEmailOf(t) : (/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(t) ? t : ''); return { t, a: a || '' }; };
    const R = { to: [], cc: [] }, FL = [];
    const chips = k => { const w = q('[data-w=' + k + ']'), inp = w.querySelector('input'); w.querySelectorAll('.cn-ch').forEach(x => x.remove()); R[k].forEach((c, i) => { const e = document.createElement('span'); e.className = 'cn-ch' + (c.a ? '' : ' bad'); e.innerHTML = `<i>${esc((c.a || c.t)[0] || '?').toUpperCase()}</i>${esc(c.a || c.t)}<u data-x="${k}|${i}">×</u>`; w.insertBefore(e, inp); }); };
    const commit = k => { const inp = q('[data-in=' + k + ']'); String(inp.value || '').split(/[;,]+/).map(x => x.trim()).filter(Boolean).forEach(t => { const c = resolve(t); if (!R[k].some(x => (x.a || x.t).toLowerCase() === (c.a || c.t).toLowerCase())) R[k].push(c); }); inp.value = ''; chips(k); };
    const showCc = () => { q('#cnCcRow').style.display = ''; q('[data-n=cc]').style.display = 'none'; };
    String(pre.to || '').split(/[;,]+/).map(x => x.trim()).filter(Boolean).forEach(t => R.to.push(resolve(t))); String(pre.cc || '').split(/[;,]+/).map(x => x.trim()).filter(Boolean).forEach(t => R.cc.push(resolve(t))); chips('to'); chips('cc'); if (R.cc.length) showCc();
    const total = () => FL.reduce((a, f) => a + f.size, 0), ic = f => /pdf/i.test(f.type + f.name) ? '📕' : /image/i.test(f.type) ? '🖼' : /sheet|excel|\.xls|csv/i.test(f.type + f.name) ? '📊' : /word|\.doc/i.test(f.type + f.name) ? '📘' : '📄';
    const files = () => { const t = total(), over = t > MAXATT; q('#cnFs').innerHTML = FL.map((f, i) => `<span class="cn-f">${ic(f)} ${esc(f.name)} <small>${Math.max(1, Math.round(f.size / 1024))} KB</small><u data-fx="${i}">×</u></span>`).join(''); const pg = q('#cnPg'); pg.className = 'cn-pg' + (over ? ' over' : ''); pg.firstChild.style.width = Math.min(100, t / MAXATT * 100) + '%'; q('#cnSz').innerHTML = Math.max(t ? 1 : 0, Math.round(t / 1024)) + ' KB of ' + Math.round(MAXATT / 1048576) + ' MB' + (over ? ' <span style="color:#dc2626">— over the limit</span>' : ''); };
    const addFiles = L => { [...L].forEach(f => FL.push(f)); files(); };
    const send = async () => {
      ['to', 'cc'].forEach(commit); const bad = R.to.concat(R.cc).filter(c => !c.a);
      const sb = q('#inSb').value.trim(), bd = q('#inBd').value;
      if (bad.length) return say('No e-mail address found for: ' + esc(bad.map(c => c.t).join(', ')) + ' — remove the red chip(s).', true); if (!R.to.length) return say('Enter at least one recipient.', true); if (!sb && !bd.trim()) return say('Write a subject or a message.', true);
      if (total() > MAXATT) return say('The attachments are over 3 MB — send fewer / smaller files.', true);
      const to = { out: [...new Set(R.to.map(c => c.a))] }, cc = { out: [...new Set(R.cc.map(c => c.a))] };
      const btn = q('[data-n=send]'); btn.disabled = true; say('⏳ Sending…');
      try { const att = []; for (const f of FL) att.push({ '@odata.type': '#microsoft.graph.fileAttachment', name: f.name, contentType: f.type || 'application/octet-stream', contentBytes: await new Promise((ok, no) => { const fr = new FileReader(); fr.onload = () => ok(String(fr.result).split(',')[1] || ''); fr.onerror = () => no(fr.error); fr.readAsDataURL(f); }) });
        const tok = await mailSend_graphToken(), body = { message: { subject: sb || '(no subject)', body: { contentType: 'Text', content: bd }, toRecipients: to.out.map(a => ({ emailAddress: { address: a } })), ccRecipients: cc.out.map(a => ({ emailAddress: { address: a } })) }, saveToSentItems: true }; if (att.length) body.message.attachments = att;
        const r = await fetch('https://graph.microsoft.com/v1.0/me/sendMail', { method: 'POST', headers: { Authorization: 'Bearer ' + tok, 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
        if (!r.ok) { let t = ''; try { t = (await r.json()).error.message; } catch (e) { } throw new Error('Microsoft Graph said HTTP ' + r.status + (t ? ': ' + t : '') + (r.status === 403 ? ' — the Mail.Send permission is missing.' : '')); }
        try { addActivity('email', 'E-mail → ' + to.out.join('; ') + ' · ' + (sb || '(no subject)')); } catch (e) { } say('✔ Sent to ' + esc(to.out.join(', '))); S.sentLoaded = false; setTimeout(() => { m.remove(); toast('✔ E-mail sent', 'ok'); if (S.tab === 'sent') refresh(true); }, 900); }
      catch (e) { btn.disabled = false; say('✘ ' + esc(e.message), true); } };
    const dirty = () => !!(R.to.length || R.cc.length || q('[data-in=to]').value.trim() || q('#inSb').value.trim() || q('#inBd').value.trim() || FL.length), shut = () => { if (dirty() && !confirm('Discard this e-mail?')) return; m.remove(); };
    m.addEventListener('click', e => { if (e.target.closest('[data-n="x"],#ibNewClose')) return shut(); if (e.target.closest('[data-n="send"]')) return send(); if (e.target.closest('[data-n=cc]')) { showCc(); return q('[data-in=cc]').focus(); } if (e.target.closest('[data-n=browse]') || (e.target.closest('#cnDz') && e.target.id !== 'inFl')) return q('#inFl').click();
      const x = e.target.closest('[data-x]'); if (x) { const [k, i] = x.dataset.x.split('|'); R[k].splice(+i, 1); return chips(k); } const fx = e.target.closest('[data-fx]'); if (fx) { FL.splice(+fx.dataset.fx, 1); return files(); }
      const w = e.target.closest('.cn-w'); if (w && !e.target.closest('.cn-ch')) w.querySelector('input').focus(); });
    m.addEventListener('change', e => { if (e.target.id === 'inFl') { addFiles(e.target.files); e.target.value = ''; } else if (e.target.dataset && e.target.dataset.in) commit(e.target.dataset.in); });
    m.addEventListener('keydown', e => { const k = e.target.dataset && e.target.dataset.in;
      if (k && (e.key === 'Enter' || e.key === ';' || e.key === ',') && !(e.ctrlKey || e.metaKey)) { if (e.target.value.trim()) { e.preventDefault(); commit(k); return; } if (e.key === 'Enter') { e.preventDefault(); return; } }
      if (k && e.key === 'Backspace' && !e.target.value && R[k].length) { R[k].pop(); chips(k); return; }
      if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); send(); } if (e.key === 'Escape' && !dirty()) m.remove(); });
    const dz = q('#cnDz'); ['dragenter', 'dragover'].forEach(ev => dz.addEventListener(ev, e => { e.preventDefault(); dz.classList.add('on'); })); ['dragleave', 'drop'].forEach(ev => dz.addEventListener(ev, e => { e.preventDefault(); dz.classList.remove('on'); })); dz.addEventListener('drop', e => addFiles(e.dataTransfer.files));
    files(); q(pre.to ? '#inSb' : '[data-in=to]').focus();
  }
  /* ---------------- ➕ Mailboxes: add / remove other e-mail IDs (shared mailboxes or accounts you have access to) ---------------- */
  function boxDialog() {
    const old = Q('#ibBoxes'); if (old) old.remove(); const m = document.createElement('div'); m.id = 'ibBoxes'; m.style.cssText = 'position:fixed;inset:0;background:rgba(0,0,0,.5);z-index:2147483450;display:flex;align-items:center;justify-content:center;padding:20px';
    const draw = () => { const L = boxes(); m.querySelector('#bxL').innerHTML = L.length ? L.map(b => `<div style="display:flex;align-items:center;gap:8px;padding:6px 0;border-bottom:1px solid var(--border,#e2e8f0)"><span style="flex:1">📬 <b>${esc(b)}</b></span><button type="button" class="secondary small" data-bx="open" data-v="${esc(b)}">Open</button><button type="button" class="ghost small" data-bx="del" data-v="${esc(b)}">🗑 Remove</button></div>`).join('') : '<div class="text-sm" style="opacity:.7">No extra mailbox yet.</div>'; };
    m.innerHTML = `<div class="card" style="max-width:560px;width:100%;margin:0"><div class="card-header"><div class="card-title">📬 Mailboxes</div><button type="button" class="ghost small" data-bx="x">✖ Close</button></div>
      <div style="padding:6px 4px 10px;font-size:13px">Add another e-mail ID to read here, next to your own mailbox — for example a shared mailbox (<i>logistics@company.com</i>) or a colleague's mailbox you have access to.
      <div style="display:flex;gap:8px;margin:10px 0"><input type="email" id="bxIn" placeholder="name@company.com" style="flex:1"><button type="button" class="success small" data-bx="add">➕ Add</button></div><div id="bxMsg" class="text-sm" style="min-height:18px"></div><div id="bxL"></div>
      <div class="text-sm" style="margin-top:10px;opacity:.75">Microsoft 365 only shows a mailbox you have been given access to (Full Access → Read). Microsoft will ask once for the “shared mailbox” permission. Only the last ${days()} days are loaded.</div></div></div>`;
    document.body.appendChild(m); draw(); const msg = (t, bad) => { const e = m.querySelector('#bxMsg'); e.textContent = t; e.style.color = bad ? '#dc2626' : '#16a34a'; };
    m.addEventListener('click', async e => { const b = e.target.closest('[data-bx]'); if (!b) { if (e.target === m) m.remove(); return; } const a = b.dataset.bx, v = b.dataset.v;
      if (a === 'x') return m.remove();
      if (a === 'add') { const x = (m.querySelector('#bxIn').value || '').trim().toLowerCase(); if (!eml(x)) return msg('Type a valid e-mail address.', true); const L = boxes(); if (L.includes(x)) return msg('Already in the list.', true); L.push(x); jset(BK(), L); m.querySelector('#bxIn').value = ''; msg('✔ Added — pick it in the 📬 list or press Open.'); draw(); return paint(); }
      if (a === 'del') { jset(BK(), boxes().filter(z => z !== v)); if (S.box === v) { switchBox(''); } draw(); return paint(); }
      if (a === 'open') { m.remove(); return switchBox(v); } });
    m.querySelector('#bxIn').addEventListener('keydown', e => { if (e.key === 'Enter') m.querySelector('[data-bx=add]').click(); });
  }
  /* ---------------- ↕ Arrange toolbar (admin): order + show / hide of the toolbar items, saved in this browser ---------------- */
  const TBK = LSB + '_inb_toolbar', TBN = { new: '✉ New e-mail', tabs: '📥 All · 💬 WhatsApp · ✉ E-mail tabs', q: '🔎 Search box', loadmail: '✉ Load my e-mails', markall: '✔ Mark all read', all: '☑ all numbers', sp: '↔ Flexible gap (pushes the items after it to the right)', period: '📅 Period list', box: '📬 Mailbox list', refresh: '🔄 Refresh' };
  const TBD = ['new', 'tabs', 'q', 'loadmail', 'markall', 'all', 'sp', 'period', 'box', 'refresh'];
  function tbCfg() { const c = jget(TBK, null) || {}, o = (c.order || []).filter(k => TBD.includes(k)); TBD.forEach(k => { if (!o.includes(k)) o.push(k); }); return { order: o, hide: (c.hide || []).filter(k => TBD.includes(k)) }; }
  function arrangeDialog() {
    const old = Q('#ibArr'); if (old) old.remove(); const m = document.createElement('div'); m.id = 'ibArr'; m.style.cssText = 'position:fixed;inset:0;background:rgba(0,0,0,.5);z-index:2147483450;display:flex;align-items:center;justify-content:center;padding:20px';
    let C = tbCfg(); const draw = () => { m.querySelector('#arL').innerHTML = C.order.map((k, i) => `<div style="display:flex;align-items:center;gap:8px;padding:5px 0;border-bottom:1px solid var(--border,#e2e8f0)"><label style="flex:1;display:flex;gap:8px;align-items:center;cursor:pointer"><input type="checkbox" data-k="${k}"${C.hide.includes(k) ? '' : ' checked'}> ${esc(TBN[k])}</label><button type="button" class="secondary small" data-mv="-1" data-i="${i}"${i ? '' : ' disabled'}>▲</button><button type="button" class="secondary small" data-mv="1" data-i="${i}"${i < C.order.length - 1 ? '' : ' disabled'}>▼</button></div>`).join(''); };
    m.innerHTML = `<div class="card" style="max-width:520px;width:100%;margin:0"><div class="card-header"><div class="card-title">↕ Arrange toolbar</div><button type="button" class="ghost small" data-ar="x">✖ Close</button></div><div style="padding:6px 4px 10px;font-size:13px">Use ▲ ▼ to move an item, untick to hide it. Add mailbox and Receiving setup stay under ⚙ Actions.<div id="arL" style="margin:8px 0"></div><div class="btn-row"><button type="button" class="success small" data-ar="ok">✔ Save</button><button type="button" class="secondary small" data-ar="reset">↺ Default layout</button></div><div class="text-sm" style="opacity:.7;margin-top:6px">Saved in this browser.</div></div></div>`;
    document.body.appendChild(m); draw();
    m.addEventListener('change', e => { const k = e.target.dataset && e.target.dataset.k; if (!k) return; C.hide = C.hide.filter(x => x !== k); if (!e.target.checked) C.hide.push(k); });
    m.addEventListener('click', e => { const b = e.target.closest('button'); if (!b) { if (e.target === m) m.remove(); return; } if (b.dataset.mv) { const i = +b.dataset.i, j = i + +b.dataset.mv, o = C.order; [o[i], o[j]] = [o[j], o[i]]; return draw(); }
      const a = b.dataset.ar; if (a === 'x') return m.remove(); if (a === 'reset') { C = { order: TBD.slice(), hide: [] }; return draw(); } if (a === 'ok') { jset(TBK, C); m.remove(); paint(); } });
  }
  async function switchBox(b) {
    S.box = b || ''; S.mail = []; S.sentMail = []; S.mailLoaded = false; S.sentLoaded = false; S.sel = null; S.body = {}; S.mailErr = ''; if (S.pop) closePop();
    if (S.tab === 'wa') S.tab = 'mail'; S.loading = false; badge(); await refresh();
  }
  function setup() {
    const old = Q('#ibSetup'); if (old) old.remove(); const m = document.createElement('div'); m.id = 'ibSetup'; m.dataset.modal = '1'; m.dataset.nohc = '1'; m.dataset.noct = '1'; m.style.cssText = 'position:fixed;inset:0;background:rgba(15,23,42,.55);z-index:2147483600;display:flex;align-items:center;justify-content:center;padding:16px';
    const code = s => `<code style="background:rgba(100,116,139,.15);padding:1px 5px;border-radius:5px;word-break:break-all">${s}</code>`;
    m.innerHTML = `<div class="ib-card" data-nohc data-noct style="background:var(--card,#fff);color:var(--text,#0f172a);border-radius:14px;width:min(760px,100%);max-height:92vh;overflow:auto;padding:16px 20px;font-size:13px;line-height:1.55"><div style="display:flex;align-items:center;margin-bottom:6px"><b style="flex:1;font-size:16px">📘 Receiving WhatsApp messages in ORBIT — one-time setup (admin)</b><button type="button" class="ghost small" data-a="sx">✖ Close</button></div>
      <p>WhatsApp sends every incoming message to a web address (webhook). ORBIT has no server, so a <b>Power Automate flow</b> receives it and saves it in a <b>SharePoint list</b> that this page reads.</p>
      <b>1 · SharePoint list</b> named ${code(esc(listName()))} (same site as the other ORBIT lists). Keep <b>Title</b> and add these columns (all “Single line of text”, except WA_Body = “Multiple lines of text”): ${code('WA_From')} ${code('WA_Name')} ${code('WA_To')} ${code('WA_Body')} ${code('WA_Type')} ${code('WA_MediaId')} ${code('WA_Time')}
      <p><b>2 · Flow</b> in Power Automate → Create → Instant cloud flow → trigger <b>When an HTTP request is received</b> (Who can trigger: <i>Anyone</i>; leave Method empty). Then:</p>
      <ol style="margin:4px 0 8px 18px;padding:0"><li><b>Condition</b>: ${code("triggerOutputs()?['queries']?['hub.mode']")} is equal to ${code('subscribe')}.</li>
      <li><b>Yes</b> → <b>Response</b>: Status 200, Body ${code("@{triggerOutputs()?['queries']?['hub.challenge']}")} (this lets Meta verify the address).</li>
      <li><b>No</b> → first a <b>Response</b> (Status 200, empty body), then <b>Apply to each</b> on ${code("@coalesce(triggerBody()?['entry']?[0]?['changes']?[0]?['value']?['messages'], json('[]'))")} → <b>Create item</b> in ${code(esc(listName()))}:
        <ul style="margin:3px 0 3px 16px"><li>Title: ${code("@{items('Apply_to_each')?['id']}")}</li><li>WA_From: ${code("@{items('Apply_to_each')?['from']}")} · WA_Type: ${code("@{items('Apply_to_each')?['type']}")}</li>
        <li>WA_Name: ${code("@{triggerBody()?['entry']?[0]?['changes']?[0]?['value']?['contacts']?[0]?['profile']?['name']}")}</li><li>WA_To: ${code("@{triggerBody()?['entry']?[0]?['changes']?[0]?['value']?['metadata']?['display_phone_number']}")}</li>
        <li>WA_Body: ${code("@{coalesce(items('Apply_to_each')?['text']?['body'], items('Apply_to_each')?['image']?['caption'], items('Apply_to_each')?['document']?['caption'], '')}")}</li>
        <li>WA_MediaId: ${code("@{coalesce(items('Apply_to_each')?['image']?['id'], items('Apply_to_each')?['document']?['id'], items('Apply_to_each')?['audio']?['id'], items('Apply_to_each')?['video']?['id'], '')}")}</li>
        <li>WA_Time: ${code("@{addSeconds('1970-01-01T00:00:00Z', int(items('Apply_to_each')?['timestamp']))}")}</li></ul></li></ol>
      Save the flow and copy the <b>HTTP POST URL</b> it shows.
      <p><b>3 · Meta</b> → developers.facebook.com → your app → WhatsApp → <b>Configuration</b> → Webhook: <i>Callback URL</i> = the flow URL, <i>Verify token</i> = any word (the Yes-branch above answers the check) → <b>Verify and save</b>, then under <i>Webhook fields</i> subscribe to <b>messages</b>.</p>
      <p><b>4 · Test</b>: send “hi” from your phone to the WhatsApp number — it appears here within a minute (this page refreshes by itself). Using another list name? ${code('localStorage.setItem("' + esc(LN) + '","MyListName")')}</p>
      <div class="ib-s">Only text, captions and the type of a file are stored: pictures, documents and voice notes are shown as “📷 Image”, “📎 Document”… without the file. E-mails need no setup: press <b>Load my e-mails</b>.</div></div>`;
    m.addEventListener('click', e => { if (e.target === m || e.target.closest('[data-a="sx"]')) m.remove(); }); document.body.appendChild(m);
  }
  function css() {
    if (Q('#ibCss')) return; const s = document.createElement('style'); s.id = 'ibCss'; s.textContent = `#view-inb .cc-btn{display:none!important}#view-inb .ib-sp2{flex:1;min-width:8px}#view-inb .ib-tabs{display:flex;gap:6px;flex-wrap:wrap;align-items:center;margin:8px 0}#view-inb .ib-tabs button{border-radius:999px}#view-inb .ib-tabs button[data-tab]{background:var(--gray-100,#f1f5f9);color:inherit;border:1px solid var(--border);padding:6px 14px;cursor:pointer;font-weight:600}#view-inb .ib-tabs button.on{background:var(--primary,#0e7490);color:#fff;border-color:transparent}#view-inb .ib-tabs input[type=search]{flex:1;min-width:140px;max-width:260px;margin:0;padding:6px 10px;border:1px solid var(--border);border-radius:8px}
#ibNew .ib-from{display:flex;gap:8px;align-items:center;flex-wrap:wrap;padding:8px 12px;margin:0 0 10px;border-radius:10px;background:rgba(14,116,144,.08);font-size:12.5px}#ibNew .ib-from span{color:#64748b;font-weight:700}#ibNew .ib-from i{color:#64748b;font-size:11.5px;margin-left:auto}#ibNew .ib-s{font-size:11.5px;color:#64748b}#ibNew input[type=file]{padding:6px}#ibNew input[list]::-webkit-calendar-picker-indicator{opacity:0;width:0;padding:0}
#view-inb .ib-g{display:grid;grid-template-columns:var(--ibw,360px) 10px minmax(0,1fr);gap:0;height:68vh;min-height:380px}#view-inb .ib-sp{cursor:col-resize;position:relative;touch-action:none}#view-inb .ib-sp::after{content:'';position:absolute;left:4px;top:8px;bottom:8px;width:2px;border-radius:2px;background:var(--border,#cbd5e1)}#view-inb .ib-sp:hover::after,#view-inb .ib-sp.on::after{background:var(--primary,#0e7490);width:3px;left:3px}#view-inb .ib-l,#view-inb .ib-r{border:1px solid var(--border);border-radius:12px;overflow:auto;background:var(--card,#fff)}#view-inb .ib-r{display:flex;flex-direction:column}
#view-inb .ib-it{display:flex;gap:9px;padding:9px 11px;border-bottom:1px solid var(--border);cursor:pointer;align-items:flex-start}#view-inb .ib-it:hover{background:rgba(14,116,144,.06)}#view-inb .ib-it.on{background:rgba(14,116,144,.13)}#view-inb .ib-tx{flex:1;min-width:0}#view-inb .ib-t1{display:flex;gap:8px;justify-content:space-between}#view-inb .ib-t1 b{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}#view-inb .ib-t1 span{font-size:11px;color:#64748b;white-space:nowrap}#view-inb .ib-t2{font-size:12px;color:#64748b;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}#view-inb .ib-it.un .ib-t2,#view-inb .ib-it.un .ib-t1 b{color:inherit;font-weight:800}
#view-inb .ib-n{background:#16a34a;color:#fff;border-radius:999px;font-size:11px;font-style:normal;min-width:18px;text-align:center;padding:1px 6px;font-weight:700}#view-inb .ib-empty{padding:24px;color:#64748b;text-align:center}
#view-inb .ib-ph{padding:10px 14px;border-bottom:1px solid var(--border);display:flex;gap:10px;align-items:flex-start;justify-content:space-between}#view-inb .ib-s{font-size:11.5px;color:#64748b}#view-inb .ib-lk{font-size:12px;white-space:nowrap}
#view-inb .ib-ms{flex:1;overflow:auto;padding:12px 14px;background:rgba(100,116,139,.06)}#view-inb .ib-m{display:flex;margin:5px 0}#view-inb .ib-m.out{justify-content:flex-end}#view-inb .ib-b{max-width:78%;padding:7px 10px;border-radius:12px;background:#fff;color:#0f172a;box-shadow:0 1px 2px rgba(0,0,0,.12);font-size:13px;word-wrap:break-word}#view-inb .ib-m.out .ib-b{background:#dcf8c6}#view-inb .ib-b span{display:block;font-size:10.5px;color:#64748b;text-align:right;margin-top:2px}#view-inb .ib-ty{font-size:11px;font-weight:700;color:#0e7490}#view-inb .ib-er{color:#dc2626;font-size:11.5px}
#view-inb .ib-rp{display:flex;gap:8px;padding:8px 10px;border-top:1px solid var(--border);align-items:flex-end}#view-inb .ib-rp textarea{flex:1;margin:0;padding:7px 9px;border:1px solid var(--border);border-radius:8px;font:inherit;background:var(--card,#fff);color:inherit}#view-inb .ib-r>.ib-s{padding:0 12px 8px}#view-inb .ib-fr{flex:1;border:0;width:100%;background:#fff;min-height:200px}
#view-inb .ib-warn,#view-inb .ib-hint{background:#fef3c7;border:1px solid #f59e0b;color:#78350f;border-radius:10px;padding:7px 12px;margin:6px 0;font-size:12.5px}#view-inb .ib-hint{background:#e0f2fe;border-color:#38bdf8;color:#075985}
@media(max-width:820px){#view-inb .ib-g{grid-template-columns:1fr;height:auto}#view-inb .ib-sp{display:none}#view-inb .ib-l{max-height:34vh}#view-inb .ib-r{min-height:48vh}}`; s.textContent = s.textContent.replace(/([^{}]+)\{([^{}]*)\}/g, (m, sel, body) => sel.indexOf('#view-inb') < 0 || /ib-g|ib-sp|ib-tabs|ib-l\b/.test(sel) ? m : sel + ',' + sel.split(',').filter(x => x.indexOf('#view-inb') >= 0).map(x => x.replace(/#view-inb/g, '#ibPop')).join(',') + '{' + body + '}');
    document.head.appendChild(s);
  }
  /* double-click a message → it opens in its own window (movable / resizable like every ORBIT window) */
  function openPop() {
    if (!S.sel) return; css(); const old = Q('#ibPop'); if (old) old.remove();
    const m = document.createElement('div'); m.id = 'ibPop'; m.style.cssText = 'position:fixed;inset:0;background:rgba(0,0,0,.45);z-index:2147483440;display:flex;align-items:center;justify-content:center;padding:20px';
    m.innerHTML = '<div class="card" style="max-width:920px;width:100%;height:80vh;max-height:94vh;margin:0;display:flex;flex-direction:column;overflow:hidden"><div class="card-header"><div class="card-title" id="ibPopT">Message</div><button id="ibPopClose" class="ghost small" type="button">✖ Close</button></div><div class="ib-r" id="ibPopBody" style="flex:1;min-height:0;border:0;border-radius:0"></div></div>';
    document.body.appendChild(m); S.pop = S.sel; m.addEventListener('click', e => { if (e.target.closest('#ibPopClose')) return closePop(); return onClick(e); });
    m.addEventListener('keydown', e => { onKey(e); if (e.key === 'Escape' && !(Q('#ibTx') && Q('#ibTx').value.trim())) closePop(); }); paint();
  }
  function closePop() { const m = Q('#ibPop'); if (m) m.remove(); S.pop = null; paint(); }
  function setMode(mode) { if (S.mode === mode) return; S.mode = mode; S.sel = null; S.tab = 'all'; S.q = ''; if (S.pop) closePop(); if (Q('#ibBody')) { paint(); if (mode === 'sent' && jget(MK(), 0) && !S.sentLoaded) refresh(true); } }
  const onKey = e => { if (e.target.id === 'ibTx' && e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); S.sel && S.sel.k === 'wa' ? waSend() : mailSend(); } };
  const onClick = async e => {
    const it = e.target.closest('.ib-it'); if (it) { S.sel = { k: it.dataset.k, id: it.dataset.id }; const now = Date.now(), lc2 = S._lc; S._lc = { k: S.sel.k, id: S.sel.id, t: now };
      /* the list is repainted after the first click, so a native dblclick never fires: two quick clicks on the same item open the window */
      if (lc2 && lc2.k === S.sel.k && lc2.id === S.sel.id && now - lc2.t < 450 && !e.target.closest('#ibPop')) { S._lc = null; return openPop(); } if (S.pop) S.pop = S.sel; return paint(); }
    const t = e.target.closest('[data-tab]'); if (t) { S.tab = t.dataset.tab; S.sel = null; if (S.pop) closePop(); if (S.tab !== 'wa' && !(S.mode === 'sent' ? S.sentLoaded : S.mailLoaded) && jget(MK(), 0)) { await refresh(); return; } return paint(); }
    const a = e.target.closest('[data-a]'); if (!a) return; const k = a.dataset.a;
    if (k === 'popfocus') { const p = Q('#ibPop'); if (p) p.style.zIndex = '2147483449'; return; }
    if (k === 'boxes') return boxDialog(); if (k === 'arrange') return arrangeDialog();
    if (k === 'new') return compose(); if (k === 'refresh') return refresh(); if (k === 'setup') return setup(); if (k === 'wsend') return waSend(); if (k === 'msend') return mailSend();
    if (k === 'reg') return window.ORBWA && ORBWA.register();
    if (k === 'markall') { markSeen(S.wa.map(m => m.id).concat(S.mail.map(m => 'm' + m.id))); badge(); return paint(); }
    if (k === 'loadmail') { S.mailErr = ''; try { if (S.mode === 'sent') await loadSent(); else await loadMail(); } catch (x) { S.mailErr = x.message || String(x); } badge(); return paint(); } };
  function init() {
    const v = Q('#view-inb'); if (!v || v._i) return; v._i = 1; css();
    v.innerHTML = '<div class="card" id="inbCard"><div class="card-header"><div class="card-title" id="ibTtl">📥 Inbox</div></div><div id="ibBody"></div></div>';
    v.addEventListener('click', onClick);
    v.addEventListener('dblclick', e => { if (e.target.closest('#ibSp')) { v.style.removeProperty('--ibw'); try { localStorage.removeItem(WK); } catch (x) { } return; } });
    v.addEventListener('pointerdown', e => { const sp = e.target.closest('#ibSp'); if (!sp) return; e.preventDefault(); const r = sp.parentElement.getBoundingClientRect(); try { sp.setPointerCapture(e.pointerId); } catch (x) { } sp.classList.add('on');
      const mv = ev => { S.w = Math.max(220, Math.min(r.width - 340, ev.clientX - r.left)); v.style.setProperty('--ibw', S.w + 'px'); };
      const up = () => { sp.removeEventListener('pointermove', mv); sp.removeEventListener('pointerup', up); sp.classList.remove('on'); try { localStorage.setItem(WK, String(Math.round(S.w))); } catch (x) { } }; sp.addEventListener('pointermove', mv); sp.addEventListener('pointerup', up); });
    try { const w = localStorage.getItem(WK); if (w) v.style.setProperty('--ibw', Math.max(220, +w || 360) + 'px'); } catch (x) { }
    v.addEventListener('change', e => { if (e.target.dataset.a === 'all') { S.all = e.target.checked; badge(); paint(); }
      if (e.target.matches && e.target.matches('[data-days]')) { const d = Math.min(30, +e.target.value || 30); S.days = DAYS.includes(d) ? d : 30; jset(DK(), S.days); S.mailLoaded = false; S.sentLoaded = false; S.mail = []; S.sentMail = []; S.sel = null; refresh(); }
      if (e.target.matches && e.target.matches('[data-box]')) switchBox(e.target.value); });
    v.addEventListener('input', e => { if (e.target.id === 'ibQ') { S.q = e.target.value; clearTimeout(S._q); S._q = setTimeout(paint, 250); } });
    v.addEventListener('keydown', onKey);
    paint(); refresh();
  }
  const META = { in: { id: 'inb', title: 'Inbox', sub: 'Incoming WhatsApp messages and your e-mails — read and reply' }, sent: { id: 'snt', title: 'Sent box', sub: 'What you sent by WhatsApp and e-mail from ORBIT and your mailbox' } };
  function mount() {
    if (!Q('#view-inb')) { const ref = Q('#view-tt') || Q('#view-prj'), d = document.createElement('div'); d.className = 'view'; d.id = 'view-inb'; if (ref) ref.insertAdjacentElement('afterend', d); else document.body.appendChild(d); }
    /* two menu items, one page: Inbox and Sent box */
    if (!Q('.nav-item[data-view="inb"]')) { const ref = Q('.nav-item[data-view="tt"]') || Q('.nav-item[data-view="prj"]'); if (ref) { const n = document.createElement('div'); n.className = 'nav-item'; n.dataset.view = 'inb'; n.innerHTML = '<span class="icon">📥</span><span>Inbox</span><span class="badge new" id="inbBadge" style="display:none"></span>'; ref.insertAdjacentElement('afterend', n); } }
    if (!Q('.nav-item[data-view="snt"]')) { const ref = Q('.nav-item[data-view="inb"]'); if (ref) { const n = document.createElement('div'); n.className = 'nav-item'; n.dataset.view = 'snt'; n.innerHTML = '<span class="icon">📤</span><span>Sent box</span>'; ref.insertAdjacentElement('afterend', n); } }
    ['inb', 'snt'].forEach(id => { try { const el = Q('.nav-item[data-view="' + id + '"]'); if (el && typeof navOrig !== 'undefined' && navOrig && !navMeta[id]) { navMeta[id] = { el, name: id === 'inb' ? 'Inbox' : 'Sent box' }; const g = navOrig.groups.find(x => x.items.includes('tt')) || navOrig.groups.find(x => x.items.includes('prj')); if (g && !g.items.includes(id)) { const at = id === 'inb' ? (g.items.includes('tt') ? 'tt' : 'prj') : 'inb'; g.items.splice(g.items.indexOf(at) + 1, 0, id); } } } catch (e) { } });
    try { if (typeof navApply === 'function' && typeof navOrig !== 'undefined' && navOrig) navApply(true); } catch (e) { }
    [['inb', 'in'], ['snt', 'sent']].forEach(([id, mode]) => { const nav = Q('.nav-item[data-view="' + id + '"]'); if (nav && !nav._fe) { nav._fe = 1; const meta = META[mode]; try { VIEW_META[id] = { title: meta.title, sub: meta.sub }; } catch (e) { }
      nav.addEventListener('click', () => { if (nav.classList.contains('locked')) return; document.querySelectorAll('.nav-item').forEach(n => n.classList.remove('active')); nav.classList.add('active'); document.querySelectorAll('.view').forEach(v => v.classList.remove('active')); const v = Q('#view-inb'); if (v) v.classList.add('active');
        try { Q('#topbarTitle').textContent = meta.title; Q('#topbarSub').textContent = meta.sub; } catch (e) { } const first = !(v && v._i); init(); setMode(mode); heroSync(); setTimeout(heroSync, 120); setTimeout(heroSync, 600); if (!first && Date.now() - S.t > 15000) refresh(true); }); } });
  }
  /* background: the badge and the "new message" notice — only once the user is signed in */
  function bg() { if (document.hidden || !currentUser || typeof getGlobalAccessToken !== 'function' || !getGlobalAccessToken() || !getGlobalSiteUrl()) return; if (!Q('#inbBadge')) mount(); if (S.loading) return; refresh(true); }
  setInterval(() => { if (Q('#view-inb.active') || Date.now() - S.t > 150000) bg(); }, 60000); setTimeout(bg, 6000); setTimeout(bg, 15000);
  document.addEventListener('visibilitychange', () => { if (!document.hidden && Date.now() - S.t > 60000) bg(); });
  /* This page decides for itself whether it is on screen: shown only while it is THE active page, hidden (inline !important, which beats any style sheet) in every other case.
     So it can never stay above / below the next page you open, whatever else toggles the page classes. */
  let lastNav = '';
  function vis(why) {
    const v = Q('#view-inb'); if (!v) return; if (!v.classList.contains('view')) v.classList.add('view');
    if (v.classList.contains('po-view')) { if (v.style.display) v.style.removeProperty('display'); return; }   /* popped out into its own window */
    const others = [...document.querySelectorAll('.view.active')].filter(x => x !== v && !x.classList.contains('po-view')), mine = lastNav === 'inb' || lastNav === 'snt';
    if (v.classList.contains('active') && others.length) { if (mine) others.forEach(x => x.classList.remove('active')); else v.classList.remove('active'); try { console.warn('[Inbox] two pages were active at once — kept the one you opened last'); } catch (e) { } }
    const on = v.classList.contains('active');
    if (on) { if (v.style.display) v.style.removeProperty('display'); }
    else if (v.style.display !== 'none' || v.style.getPropertyPriority('display') !== 'important') { v.style.setProperty('display', 'none', 'important'); if (why) { try { console.warn('[Inbox] page was left on screen (' + why + ') — hidden'); } catch (e) { } } }
  }
  const gmo = new MutationObserver(() => vis('class change')), gseen = new WeakSet();
  function watchViews() { document.querySelectorAll('.view').forEach(x => { if (!gseen.has(x)) { gseen.add(x); gmo.observe(x, { attributes: true, attributeFilter: ['class', 'style'] }); } }); }
  document.addEventListener('click', e => { const n = e.target.closest && e.target.closest('.nav-item[data-view]'); if (!n) return; lastNav = n.dataset.view; watchViews(); [0, 60, 300, 900, 2000].forEach(t => setTimeout(() => vis('menu click'), t)); }, true);
  setInterval(() => { if (!document.hidden) vis('check'); }, 1500);
  watchViews(); setTimeout(watchViews, 3000); setTimeout(vis, 300);
  mount();
  window.ORBINBOX = { S, logOut, compose, refresh, windowOpen, convs, loadWA, loadMail };
})();
