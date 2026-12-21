/* ============================================================
   ✅ APPROVALS — one consolidated dashboard of every approval request waiting for a decision
   Sources (each one is a small plug-in registered with ORBAPR.register):
     ⏱ OT requests            (OT Approvals module  → window.ORBOTAPR)
     📝 Inventory adjustments (Inventory Adj Request → window.IAR)  — initial approval / signed paper / final approval
   "Open ➜" jumps to the module of the request and opens it there, where it is approved / rejected as before.
   A new kind of request is added with  ORBAPR.register({ key, label, icon, load(force) → [rows], open(row) }).
   row = { ref, no, date 'YYYY-MM-DD', by, what, qty, st 'pend'|'ok'|'rej', stage, note }
   ============================================================ */
(function () {
  'use strict';
  const Q = s => document.querySelector(s), esc = s => escapeHtml(String(s == null ? '' : s));
  const pad = n => String(n).padStart(2, '0'), ymd = d => d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
  const dmy = s => { if (!s) return ''; const [y, m, d] = String(s).slice(0, 10).split('-'); return d ? d + ' ' + ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'][+m - 1] + ' ' + y : String(s); };
  const fmt = n => (Math.round((+n || 0) * 100) / 100).toLocaleString(undefined, { maximumFractionDigits: 2 });
  const wait = ms => new Promise(r => setTimeout(r, ms));
  const click = sel => { const e = Q(sel); if (e) e.click(); return !!e; };
  const H = window.ORBAPR = { srcs: [], rows: [], loaded: false, loading: false, err: '', f: { st: 'pend', src: '', q: '', days: 90 }, errs: {} };
  H.register = function (s) { const i = H.srcs.findIndex(x => x.key === s.key); if (i >= 0) H.srcs[i] = s; else H.srcs.push(s); };

  /* ---------- sources ---------- */
  H.register({
    key: 'ot', label: 'OT request', icon: '⏱', ok: () => !!window.ORBOTAPR && (typeof acLevel !== 'function' || acLevel('otapp') !== 'none'),
    async load(force) { const R = await window.ORBOTAPR.rows(force); return R.map(r => ({ ref: r.id, no: 'OT-' + r.id, date: r.date, by: r.by, what: [r.loc, r.type].filter(Boolean).join(' · ') + (r.why ? ' — ' + r.why : ''), qty: fmt(r.hrs) + ' h · ' + r.staff + ' staff', n: r.hrs, st: r.st, stage: r.st === 'pend' ? 'Approval' : (r.st === 'ok' ? 'Approved' : 'Rejected'), note: r.stTxt || '' })); },
    async open(r) { click('.nav-item[data-view="otapp"]'); await wait(450); try { window.ORBOTAPR.open(r.ref); } catch (e) { } }
  });
  H.register({
    key: 'iar', label: 'Inventory adjustment', icon: '📝', ok: () => !!window.IAR && (typeof acLevel !== 'function' || acLevel('wmv') !== 'none') && (typeof featOk !== 'function' || featOk('wmv_iar') !== false),
    async load(force) {
      const R = (await IAR.ensure(true)).filter(r => r.status !== 'draft'), STG = { submitted: 'Initial approval', initial: 'Waiting signed paper', signed: 'Final approval', posted: 'Approved & posted', rejected: 'Rejected' };
      return R.map(r => { const n = IAR.net(r); return { ref: r.id, no: r.id, date: r.date || String(r.at || '').slice(0, 10), by: r.by, what: String(r.reason || '') || (r.lines || []).slice(0, 2).map(l => l.sku).join(', '), qty: (n > 0 ? '+' : '') + fmt(n) + ' pcs · ' + (r.lines || []).filter(l => l.sku).length + ' row(s)', n, st: r.status === 'posted' ? 'ok' : r.status === 'rejected' ? 'rej' : 'pend', stage: STG[r.status] || r.status, note: '' }; });
    },
    async open(r) { click('.nav-item[data-view="wmv"]'); await wait(450); click('#wmvTabs button[data-t="iar"]'); for (let i = 0; i < 12; i++) { await wait(300); try { if (IAR.reqs && IAR.openReq(r.ref)) return; } catch (e) { } } }
  });

  /* ---------- data ---------- */
  async function load(force) {
    if (H.loading) return; H.loading = true; H.err = ''; H.errs = {}; draw();
    const out = [];
    for (const s of H.srcs) { let ok = true; try { ok = s.ok ? s.ok() : true; } catch (e) { } if (!ok) continue;
      try { (await s.load(force)).forEach(r => { r.src = s.key; out.push(r); }); } catch (e) { H.errs[s.key] = e.message || String(e); } }
    H.rows = out; H.loaded = true; H.loading = false; H.at = new Date(); badge(); draw();
  }
  H.load = load;
  const age = r => { if (!r.date) return 0; const d = new Date(String(r.date).slice(0, 10) + 'T00:00:00'); return isNaN(d) ? 0 : Math.max(0, Math.floor((Date.now() - d.getTime()) / 864e5)); };
  function badge() { try { const b = Q('.nav-item[data-view="aprhub"] .badge'); if (b) { const n = H.rows.filter(r => r.st === 'pend').length; b.textContent = n ? String(n) : 'NEW'; b.style.background = n ? '#dc2626' : ''; } } catch (e) { } }
  const srcOf = k => H.srcs.find(s => s.key === k) || { label: k, icon: '•' };
  const PILL = { pend: ['#fef3c7', '#92400e'], ok: ['#dcfce7', '#166534'], rej: ['#fee2e2', '#991b1b'] };

  /* ---------- view ---------- */
  function css() {
    return `<style>#view-aprhub .ah{font-size:13px;color:#1b2533;max-width:1500px;margin:0 auto;padding:4px 2px 24px}#view-aprhub .ah-top{display:flex;justify-content:space-between;align-items:flex-end;gap:12px;flex-wrap:wrap;margin-bottom:12px}
#view-aprhub .ah-h1{font-size:22px;font-weight:800;color:#14274e}#view-aprhub .ah-sub{color:#64748b;font-size:12.5px}
#view-aprhub .ah-kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:12px;margin-bottom:12px}#view-aprhub .ah-k{background:#fff;border:1px solid #dfe6f2;border-radius:12px;padding:10px 14px}#view-aprhub .ah-k span{display:block;color:#64748b;font-size:12px}#view-aprhub .ah-k b{display:block;font-size:24px;line-height:1.2}#view-aprhub .ah-k small{color:#64748b}
#view-aprhub .ah-bar{display:flex;gap:10px;flex-wrap:wrap;align-items:center;margin-bottom:12px}#view-aprhub .ah-seg{display:inline-flex;border:1px solid #c5cfe0;border-radius:10px;overflow:hidden}#view-aprhub .ah-seg button{border:0;background:#fff;padding:7px 14px;cursor:pointer;font:inherit;width:auto;margin:0;border-radius:0;color:#334155}#view-aprhub .ah-seg button.on{background:#1f4ea8;color:#fff;font-weight:700}
#view-aprhub .ah-in{height:36px;border:1px solid #c5cfe0;border-radius:8px;padding:0 10px;background:#fff;font:inherit;width:auto;margin:0}
#view-aprhub .ah-tw{overflow:auto;border:1px solid #dfe6f2;border-radius:12px;background:#fff}#view-aprhub table{border-collapse:collapse;width:100%}#view-aprhub th{background:#eef3fb;color:#1f3b73;text-align:left;padding:8px 10px;white-space:nowrap}#view-aprhub td{padding:8px 10px;border-top:1px solid #edf1f7;vertical-align:top}#view-aprhub tr:hover td{background:#f8fbff}
#view-aprhub .ah-pill{border-radius:999px;padding:2px 10px;font-size:11px;font-weight:700;white-space:nowrap;display:inline-block}#view-aprhub .ah-src{white-space:nowrap;font-weight:600}
#view-aprhub .ah-warn{background:#fff7ed;border:1px solid #fed7aa;color:#9a3412;border-radius:10px;padding:8px 12px;margin-bottom:10px}</style>`;
  }
  function view() {
    const f = H.f, q = f.q.toLowerCase(), lim = Date.now() - f.days * 864e5, all = H.rows;
    const V = all.filter(r => (!f.src || r.src === f.src) && (f.st === 'all' || r.st === f.st) && (f.st === 'pend' || !r.date || new Date(r.date).getTime() >= lim) && (!q || (r.no + ' ' + r.by + ' ' + r.what + ' ' + r.stage).toLowerCase().includes(q)))
      .sort((a, b) => f.st === 'pend' ? String(a.date || '').localeCompare(String(b.date || '')) : String(b.date || '').localeCompare(String(a.date || '')));
    const P = all.filter(r => r.st === 'pend'), bySrc = k => P.filter(r => r.src === k), old = P.filter(r => age(r) >= 3).length;
    const kp = (t, v, s, c) => `<div class="ah-k" style="border-top:3px solid ${c}"><span>${t}</span><b>${v}</b><small>${s}</small></div>`;
    const done = all.filter(r => r.st !== 'pend' && r.date && new Date(r.date).getTime() >= Date.now() - 30 * 864e5).length;
    const kpis = kp('Waiting for decision', P.length, 'all requests', '#d97706') + H.srcs.filter(s => all.some(r => r.src === s.key) || !H.loaded).map(s => kp(s.icon + ' ' + s.label, bySrc(s.key).length, 'waiting', '#1f4ea8')).join('') + kp('Waiting 3+ days', old, 'need attention', old ? '#dc2626' : '#16a34a') + kp('Decided (30 days)', done, 'approved or rejected', '#16a34a');
    const pills = [['pend', 'Waiting'], ['ok', 'Approved'], ['rej', 'Rejected'], ['all', 'All']].map(([k, t]) => `<button type="button" class="${f.st === k ? 'on' : ''}" data-ah="st" data-v="${k}">${t}</button>`).join('');
    const rows = V.map(r => { const a = age(r), s = srcOf(r.src), p = PILL[r.st] || PILL.pend;
      return `<tr><td class="ah-src">${s.icon} ${esc(s.label)}</td><td><b>${esc(r.no)}</b></td><td>${esc(dmy(r.date))}</td><td>${esc(r.by)}</td><td>${esc(String(r.what).slice(0, 110))}</td><td style="white-space:nowrap">${esc(r.qty)}</td><td><span class="ah-pill" style="background:${p[0]};color:${p[1]}">${esc(r.stage)}</span></td><td style="white-space:nowrap;${r.st === 'pend' && a >= 7 ? 'color:#b91c1c;font-weight:700' : r.st === 'pend' && a >= 3 ? 'color:#b45309;font-weight:700' : ''}">${r.st === 'pend' ? a + ' d' : ''}</td><td><button type="button" class="secondary small" data-ah="open" data-s="${esc(r.src)}" data-id="${esc(r.ref)}">Open ➜</button></td></tr>`; }).join('');
    const errs = Object.keys(H.errs).map(k => `<div class="ah-warn">⚠ ${esc(srcOf(k).label)}: ${esc(H.errs[k])}</div>`).join('');
    return `<div class="ah"><div class="ah-top"><div><div class="ah-h1">✅ Approvals</div><div class="ah-sub">Every request waiting for a decision in one place — OT requests and inventory adjustments. Open a request to approve or reject it${H.at ? ' · read ' + H.at.toLocaleTimeString() : ''}</div></div><button type="button" class="secondary small" data-ah="reload">🔄 Reload</button></div>
      ${errs}${H.loaded ? `<div class="ah-kpis">${kpis}</div>` : ''}
      <div class="ah-bar"><div class="ah-seg">${pills}</div><select class="ah-in" data-ahf="src"><option value="">All request types</option>${H.srcs.map(s => `<option value="${s.key}"${f.src === s.key ? ' selected' : ''}>${s.icon} ${esc(s.label)}</option>`).join('')}</select>${f.st === 'pend' ? '' : `<select class="ah-in" data-ahf="days">${[30, 90, 180, 365].map(d => `<option value="${d}"${f.days === d ? ' selected' : ''}>last ${d} days</option>`).join('')}</select>`}<input type="search" class="ah-in" data-ahf="q" placeholder="Search no. / person / text" value="${esc(f.q)}"></div>
      ${!H.loaded ? `<div class="ah-sub" style="padding:18px">${H.loading ? '⏳ Reading the requests…' : 'Press Reload to read the requests.'}</div>` : `<div class="ah-tw"><table><thead><tr><th>Type</th><th>Request</th><th>Date</th><th>Requested by</th><th>What</th><th>Quantity</th><th>Status / next step</th><th>Waiting</th><th></th></tr></thead><tbody>${rows || `<tr><td colspan="9" style="text-align:center;padding:18px;opacity:.7">${f.st === 'pend' ? '🎉 Nothing is waiting for a decision.' : 'No request in this filter.'}</td></tr>`}</tbody></table></div>`}</div>`;
  }
  function draw() { const v = Q('#view-aprhub'); if (!v) return; const keep = document.activeElement && document.activeElement.dataset && document.activeElement.dataset.ahf === 'q'; v.innerHTML = css() + view(); if (keep) { const i = v.querySelector('[data-ahf=q]'); if (i) { i.focus(); i.setSelectionRange(i.value.length, i.value.length); } } }
  function init() {
    const v = Q('#view-aprhub'); if (!v || v._i) return; v._i = 1;
    v.addEventListener('click', e => { const t = e.target.closest('[data-ah]'); if (!t) return; const a = t.dataset.ah;
      if (a === 'st') { H.f.st = t.dataset.v; draw(); } else if (a === 'reload') load(true);
      else if (a === 'open') { const r = H.rows.find(x => x.src === t.dataset.s && String(x.ref) === t.dataset.id), s = H.srcs.find(x => x.key === t.dataset.s); if (r && s) s.open(r); } });
    v.addEventListener('change', e => { const k = e.target.dataset.ahf; if (!k || k === 'q') return; H.f[k] = k === 'days' ? +e.target.value : e.target.value; draw(); });
    v.addEventListener('input', e => { if (e.target.dataset.ahf === 'q') { H.f.q = e.target.value.trim(); clearTimeout(H.tm); H.tm = setTimeout(draw, 250); } });
  }
  const nav = Q('.nav-item[data-view="aprhub"]'); if (nav) nav.addEventListener('click', () => { init(); draw(); load(false); });
})();
