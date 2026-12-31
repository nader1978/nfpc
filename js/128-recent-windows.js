/* ---------- Recent windows: the last windows (pages) each user opened, with a one-click way back ---------- */
(function () {
  'use strict';
  const MAX = 150, KEEP = 3 * 24 * 3600 * 1000,   /* history is kept for 3 days */  KEY = () => (typeof LS_BASE !== 'undefined' ? LS_BASE : 'orbit') + '_recentwin_' + ((typeof currentUser !== 'undefined' && currentUser && (currentUser.id || currentUser.username)) || 'anon');
  const rd = () => { try { const a = JSON.parse(localStorage.getItem(KEY()) || '[]'); const lim = Date.now() - KEEP; return Array.isArray(a) ? a.filter(x => x && x.v && x.t >= lim) : []; } catch (e) { return []; } };
  const wr = a => { try { localStorage.setItem(KEY(), JSON.stringify(a.slice(0, MAX))); } catch (e) {} };
  const Q = s => document.querySelector(s), esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const navEl = v => document.querySelector('.nav-item[data-view="' + v + '"]:not([data-alias])');
  const meta = v => { const el = navEl(v); let n = '', ic = ''; if (el) { n = ((el.querySelector('span:nth-child(2)') || el).textContent || '').trim(); ic = ((el.querySelector('.icon') || {}).textContent || '').trim(); } if (!n) try { n = (VIEW_META[v] || {}).title || v; } catch (e) { n = v; } return { n, ic }; };
  const activeV = () => { const a = document.querySelector('.content .view.active'); return a && a.id ? a.id.replace(/^view-/, '') : ''; };
  const allowed = v => { const el = navEl(v); if (!el || el.classList.contains('locked') || el.style.display === 'none') return false; try { if (typeof acLevel === 'function' && acLevel(v) === 'none') return false; } catch (e) {} return true; };
  let last = '', who = '';
  function record() {
    const v = activeV(); if (!v) return; const k = KEY(); if (v === last && k === who) return; last = v; who = k; const m = meta(v);
    const all = rd(), a = all.filter(x => x.v !== v), old = all.find(x => x.v === v); a.unshift({ v, n: m.n, ic: m.ic, t: Date.now(), c: (old ? old.c || 1 : 0) + 1 }); wr(a); const b = Q('#recentWinBtn'); if (b && b.dataset.open) draw();
  }
  const ago = t => { const s = Math.max(0, (Date.now() - t) / 1000); if (s < 60) return 'just now'; if (s < 3600) return Math.floor(s / 60) + ' min ago'; if (s < 86400) return Math.floor(s / 3600) + ' h ago'; const d = new Date(t); return d.toLocaleDateString('en-GB', { day: '2-digit', month: 'short' }) + ' ' + d.toLocaleTimeString('en-GB', { hour: '2-digit', minute: '2-digit' }); };
  const dayLbl = t => { const d = new Date(t), n = new Date(), s0 = x => new Date(x.getFullYear(), x.getMonth(), x.getDate()).getTime(), df = Math.round((s0(n) - s0(d)) / 86400000); return df <= 0 ? 'Today' : df === 1 ? 'Yesterday' : d.toLocaleDateString('en-GB', { weekday: 'long', day: '2-digit', month: 'short' }); };
  function draw() {
    let box = Q('#recentWinBox'); if (!box) return; const cur = activeV(), list = rd().filter(x => allowed(x.v));
    box.innerHTML = `<div class="rw-h">🕙 Recently opened windows <small style="font-weight:400;opacity:.65">(last 3 days)</small> <button type="button" data-rw="clear" title="Clear my history">Clear</button></div>` + (list.length ? list.map((x, i) => { const m = meta(x.v), dk = dayLbl(x.t), sep = i === 0 || dayLbl(list[i - 1].t) !== dk ? `<div class="rw-d">${esc(dk)}</div>` : ''; return sep + `<button type="button" class="rw-i${x.v === cur ? ' cur' : ''}" data-rw-v="${esc(x.v)}"><span class="rw-ic">${esc(m.ic || x.ic || '▫')}</span><span class="rw-n">${esc(m.n || x.n)}${x.v === cur ? ' <i>(open now)</i>' : ''}</span><span class="rw-t">${esc(ago(x.t))}${x.c > 1 ? ' · ' + x.c + '×' : ''}</span></button>`; }).join('') : '<div class="rw-e">No windows opened yet — they appear here as you work.</div>');
  }
  function toggle(on) { const box = Q('#recentWinBox'), b = Q('#recentWinBtn'); if (!box || !b) return; const open = on == null ? box.style.display !== 'block' : on; if (open) { draw(); const r = b.getBoundingClientRect(); box.style.display = 'block'; box.style.top = (r.bottom + 6) + 'px'; box.style.right = Math.max(8, innerWidth - r.right) + 'px'; b.dataset.open = '1'; } else { box.style.display = 'none'; delete b.dataset.open; } }
  function init() {
    if (Q('#recentWinBtn')) return; const anchor = Q('#sectionRefreshBtn') || Q('.topbar-actions > *'); if (!anchor) return;
    const st = document.createElement('style'); st.textContent = '#recentWinBox{display:none;position:fixed;z-index:100000;width:330px;max-width:94vw;max-height:70vh;overflow:auto;background:var(--card,#fff);color:var(--text,#0f172a);border:1px solid var(--border,#cbd5e1);border-radius:12px;box-shadow:0 12px 32px rgba(0,0,0,.22);padding:6px}#recentWinBox .rw-h{display:flex;justify-content:space-between;align-items:center;padding:6px 8px;font-weight:700;font-size:13px}#recentWinBox .rw-h button{border:0!important;background:none!important;color:#2563eb!important;font-size:12px!important;cursor:pointer;padding:0!important;min-height:0!important;box-shadow:none!important}#recentWinBox .rw-i{display:flex!important;width:100%;gap:8px;align-items:center;text-align:left;border:0!important;background:none!important;color:inherit!important;padding:7px 8px!important;border-radius:8px!important;cursor:pointer;font-size:13px!important;min-height:0!important;box-shadow:none!important;font-weight:500!important}#recentWinBox .rw-i:hover{background:rgba(37,99,235,.10)!important}#recentWinBox .rw-i.cur{opacity:.55}#recentWinBox .rw-ic{width:22px;text-align:center}#recentWinBox .rw-n{flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}#recentWinBox .rw-n i{font-size:11px}#recentWinBox .rw-t{font-size:11px;opacity:.65;white-space:nowrap}#recentWinBox .rw-d{padding:6px 8px 2px;font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:.04em;opacity:.55}#recentWinBox .rw-e{padding:14px 10px;font-size:12px;opacity:.7}';
    document.head.appendChild(st);
    const b = document.createElement('button'); b.type = 'button'; b.id = 'recentWinBtn'; b.className = 'icon-btn'; b.title = 'Recently opened windows — click one to go back to it'; b.style.cssText = 'width:auto;padding:0 10px;font-size:13px;'; b.textContent = '🕙 Recent'; anchor.parentNode.insertBefore(b, anchor);
    const box = document.createElement('div'); box.id = 'recentWinBox'; document.body.appendChild(box);
    b.addEventListener('click', e => { e.stopPropagation(); toggle(); });
    box.addEventListener('click', e => { e.stopPropagation(); const i = e.target.closest('[data-rw-v]'), c = e.target.closest('[data-rw="clear"]'); if (c) { wr([]); draw(); return; } if (i) { const el = navEl(i.dataset.rwV); toggle(false); if (el) el.click(); } });
    document.addEventListener('click', () => toggle(false)); document.addEventListener('keydown', e => { if (e.key === 'Escape') toggle(false); });
    const content = Q('.content'); if (content) { let t = 0; new MutationObserver(() => { clearTimeout(t); t = setTimeout(record, 150); }).observe(content, { attributes: true, attributeFilter: ['class'], subtree: true }); }
    record();
  }
  const go = () => { try { init(); } catch (e) {} };
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', go); else go();
  setInterval(() => { try { if (!Q('#recentWinBtn')) init(); else record(); } catch (e) {} }, 3000);   /* also picks up a different user signing in */
})();
