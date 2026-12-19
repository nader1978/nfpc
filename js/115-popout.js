/* ============================================================
   ⧉ Pop out — every page of ORBIT can be opened in its own floating window (move · resize · minimise · maximise · close),
   so two pages can be on screen together. The page itself is moved into the window (nothing is reloaded) and put back on close / "Open in the main area".
   + one page on screen at a time: whenever a page becomes the active one, every other page is switched off (a page can no longer stay stacked above / below the next one).
   ============================================================ */
(function () {
  'use strict';
  if (window.ORBPOP) return;
  const Q = s => document.querySelector(s);
  const esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const toast = (t, k) => { try { sectionToast(t, k || 'info'); } catch (e) { } };
  const pops = new Map();   /* view id → { box, view, parent, next } */
  let zTop = 2147483300;

  /* ---------- one active page at a time ---------- */
  let busy = false;
  function onMut(list) {
    if (busy) return; let win = null;
    for (const m of list) { const t = m.target; if (!t.classList || !t.classList.contains('view') || t.classList.contains('po-view')) continue; if (t.classList.contains('active') && !/(^|\s)active(\s|$)/.test(m.oldValue || '')) win = t; }
    if (!win) return; busy = true;
    try { document.querySelectorAll('.view.active').forEach(v => { if (v !== win && !v.classList.contains('po-view')) v.classList.remove('active'); }); } finally { busy = false; }
  }
  const mo = new MutationObserver(onMut), seenV = new WeakSet();
  function watch() { document.querySelectorAll('.view').forEach(v => { if (!seenV.has(v)) { seenV.add(v); mo.observe(v, { attributes: true, attributeFilter: ['class'], attributeOldValue: true }); } }); }
  try { new MutationObserver(watch).observe(document.body, { childList: true, subtree: true }); } catch (e) { }
  watch();

  /* ---------- pop out ---------- */
  function info(v) {
    const id = v.id.replace(/^view-/, ''); let t = '', ic = '';
    try { if (typeof VIEW_META !== 'undefined' && VIEW_META[id]) t = VIEW_META[id].title; } catch (e) { }
    const n = document.querySelector('.nav-item[data-view="' + id + '"]'); if (n) { const sp = n.querySelectorAll(':scope > span'); ic = sp[0] ? sp[0].textContent.trim() : ''; if (!t) t = (sp[1] || sp[0] || n).textContent.trim(); }
    return { id, t: t || id, ic: ic || '🗔' };
  }
  function css() {
    if (Q('#popCss')) return; const s = document.createElement('style'); s.id = 'popCss';
    s.textContent = '.view.po-view{display:block !important;animation:none !important}.po-ov{position:fixed;inset:0;display:flex;align-items:center;justify-content:center;padding:20px;pointer-events:none;background:none}.po-ov>.card{pointer-events:auto;box-shadow:0 24px 70px -10px rgba(0,0,0,.55)}'
      + '.po-bar{display:flex;gap:8px;align-items:center;padding:6px 10px;border-bottom:1px solid var(--border,#e2e8f0);font-size:12px;color:#64748b}.po-body{flex:1;min-height:0;overflow:auto;padding:8px 10px}';
    document.head.appendChild(s);
  }
  function front(box) { box.style.zIndex = String(++zTop); }
  function popOut(v) {
    v = v || Q('.view.active:not(.po-view)'); if (!v || !v.id) return; if (v.id === 'view-home') { toast('Open a page first, then pop it out.', 'warn'); return; }
    const id = v.id.replace(/^view-/, ''); if (pops.has(id)) { front(pops.get(id).box); return; }
    css(); const I = info(v), parent = v.parentNode, next = v.nextSibling, n = pops.size;
    const box = document.createElement('div'); box.className = 'po-ov'; box.id = 'poWin_' + id; box.style.zIndex = String(++zTop);
    box.innerHTML = `<div class="card" style="width:min(1180px,94vw);height:82vh;max-width:100%;max-height:94vh;margin:0;display:flex;flex-direction:column;overflow:hidden;transform:translate(${n * 26}px,${n * 26}px)"><div class="card-header"><div class="card-title">${esc(I.ic)} ${esc(I.t)}</div><button class="ghost small" type="button" data-po="x">✖ Close</button></div>
      <div class="po-bar"><button type="button" class="secondary small" data-po="dock">⤓ Open in the main area</button><span>This page is open in its own window — you can keep working in the main area.</span></div><div class="po-body"></div></div>`;
    document.body.appendChild(box); const body = box.querySelector('.po-body');
    pops.set(id, { box, view: v, parent, next }); v.classList.add('po-view'); body.appendChild(v);
    box.addEventListener('mousedown', () => front(box), true);
    box.addEventListener('click', e => { const b = e.target.closest('[data-po]'); if (!b) return; if (b.dataset.po === 'x') return close(id, false); if (b.dataset.po === 'dock') return close(id, true); });
    /* the main area shows the start page instead (the popped page is no longer there) */
    const home = Q('.nav-item[data-view="home"]'); try { if (home) home.click(); } catch (e) { }
    try { window.dispatchEvent(new Event('resize')); } catch (e) { }
  }
  function close(id, dock) {
    const p = pops.get(id); if (!p) return; pops.delete(id); const v = p.view;
    try { if (p.parent && p.parent.isConnected) p.parent.insertBefore(v, p.next && p.next.parentNode === p.parent ? p.next : null); } catch (e) { }
    v.classList.remove('po-view'); v.classList.remove('active'); p.box.remove();
    if (dock) { const nav = Q('.nav-item[data-view="' + id + '"]'); if (nav) nav.click(); else { document.querySelectorAll('.view.active').forEach(x => x.classList.remove('active')); v.classList.add('active'); } }
    try { window.dispatchEvent(new Event('resize')); } catch (e) { }
  }
  /* clicking the menu item of a page that is in its own window brings that window to the front */
  document.addEventListener('click', e => { const n = e.target.closest && e.target.closest('.nav-item[data-view]'); if (!n) return; const p = pops.get(n.dataset.view); if (!p) return; e.stopPropagation(); e.preventDefault(); front(p.box); }, true);

  /* ---------- the button (top bar, next to Refresh) ---------- */
  function mountBtn() {
    if (Q('#orbPopBtn')) return true; const ref = Q('#sectionRefreshBtn'); if (!ref) return false;
    const b = document.createElement('button'); b.type = 'button'; b.id = 'orbPopBtn'; b.className = ref.className || 'icon-btn'; b.style.cssText = ref.style.cssText || 'width:auto;padding:0 10px;font-size:13px;'; b.title = 'Open this page in its own window (move, resize, minimise, maximise) — and keep working in the main area';
    b.textContent = '⧉ Pop out'; b.addEventListener('click', () => popOut()); ref.insertAdjacentElement('afterend', b); return true;
  }
  /* ---------- ↔ Reset columns: puts every table of the page you are on back to its normal column widths ---------- */
  function resetCols() {
    const v = Q('.view.active'), roots = [v, ...[...document.querySelectorAll('.view.po-view')]].filter(Boolean); let n = 0;
    (roots.length ? roots : [document]).forEach(r => { try { n += window.orbColsReset ? window.orbColsReset(r) : 0; } catch (e) { } try { n += window.ctResetW ? window.ctResetW(r) : 0; } catch (e) { } });
    /* other kinds of resizable tables (mapping lists, dashboard drill-down windows): same as double-clicking their column edge */
    document.querySelectorAll('table').forEach(t => { if (!t.offsetParent) return; const hs = t.querySelectorAll('.col-resizer'), sd = t.querySelector('.sdb-cr');
      hs.forEach(h => { try { h.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, cancelable: true })); } catch (e) { } }); if (hs.length) n++;
      if (sd) { try { sd.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, cancelable: true })); n++; } catch (e) { } } });
    try { sectionToast(n ? 'Column widths reset on this page (' + n + ' table' + (n > 1 ? 's' : '') + ').' : 'Columns are already at their normal widths.', n ? 'success' : 'info'); } catch (e) { }
    return n;
  }
  function mountRst() {
    if (Q('#orbColRstBtn')) return true; const ref = Q('#orbPopBtn'); if (!ref) return false;
    const b = document.createElement('button'); b.type = 'button'; b.id = 'orbColRstBtn'; b.className = ref.className; b.style.cssText = ref.style.cssText; b.title = 'Reset the column widths of every table on this page to normal (you can also double-click any column edge)';
    b.textContent = '↔ Reset columns'; b.addEventListener('click', resetCols); ref.insertAdjacentElement('afterend', b); return true;
  }
  window.ORBCOLRESET = resetCols;
  mountBtn(); [500, 2000, 6000].forEach(t => setTimeout(mountBtn, t)); mountRst(); [600, 2100, 6100].forEach(t => setTimeout(mountRst, t));
  window.ORBPOP = { popOut, close, list: () => [...pops.keys()] };
})();
