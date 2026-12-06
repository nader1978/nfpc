/* ORBIT MOBILE — Count by camera: photograph the stock on the floor, the AI (Google Gemini, key set once by the administrator) estimates how many
   pallets / cartons / units are in the photo, the counter checks and corrects the number, and it is compared with the system stock (SKUs_Received_Batch_tbl).
   Nothing is written to SharePoint — the count sheet can be e-mailed. */
(function () {
  'use strict';
  const K = window.MOBXK; if (!K) return;
  const { reg, need, user, H, esc, nz, num, str, fmtN, today, toast, V, render, mail, mailGrid, dmy, dOnly } = K;
  let U_ = null; const U0 = () => { if (!U_) user().then(u => { U_ = u; render(); }); return U_ || { access: 0, loc: '' }; };
  const adm = u => u.access >= 5 || (typeof isAdmin === 'function' && isAdmin());
  const LS = { lines: 'orbit_camcount_sheet_v1' };
  const loadLines = () => { try { return JSON.parse(localStorage.getItem(LS.lines) || '[]') || []; } catch (e) { return []; } };
  const saveLines = a => { try { localStorage.setItem(LS.lines, JSON.stringify(a)); } catch (e) {} };
  const UNITS = [['pallets', 'Pallets'], ['cartons', 'Cartons / boxes'], ['units', 'Single units']];
  const TOL = 0.02;   /* within 2 % of the system balance = match */

  /* system balance of one item (optionally at one location) in base units, with its batches in FEFO order */
  function sys(d, code, loc) {
    const rows = (d.b || []).filter(b => nz(str(b.skuscode)) === nz(code) && num(b.totalbalqtybase) > 0 && (!loc || !str(b.locationid) || nz(str(b.locationid)) === nz(loc)));
    rows.sort((x, y) => String(dOnly(x.expirydate) || '9').localeCompare(String(dOnly(y.expirydate) || '9')));
    return { bal: rows.reduce((s, b) => s + num(b.totalbalqtybase), 0), rows, uom: rows[0] ? str(rows[0].uomdesc) : '' };
  }
  const verdict = (counted, system) => { const diff = counted - system, pct = system ? Math.abs(diff) / system : (counted ? 1 : 0); return pct <= TOL ? ['g', 'Match'] : diff < 0 ? ['r', 'Short ' + fmtN(-diff)] : ['o', 'Extra ' + fmtN(diff)]; };
  const itemName = (d, code) => { const i = (d.it || []).find(x => nz(str(x.itemcode)) === nz(code)); return i ? str(i.itemdtls) : ''; };
  const b64 = url => String(url || '').split(',')[1] || '';

  async function aiCount(v, d) {
    const cfg = window.LIM && LIM.aiCfg ? LIM.aiCfg() : { key: '' };
    if (!cfg.key) throw new Error('The AI is not switched on. An administrator sets the key once in the main ORBIT (AI Orbit → AI image analysis).');
    const ph = v.ccph || []; if (!ph.length) throw new Error('Take at least one photo first.');
    const unit = v.ccunit || 'pallets', code = v.mode === 'loc' ? v.cci : v.cci, desc = code ? itemName(d, code) : '';
    const parts = [{ text: 'You are a careful warehouse stock counter. The photos show goods on a warehouse floor or racking' + (desc ? ' — the goods being counted are: ' + code + ' ' + desc : '') + '. Count the number of ' + unit + ' you can see. '
      + (ph.length > 1 ? 'The photos are different views of the SAME stock unless they clearly show different stacks — do not count the same ' + unit + ' twice. ' : '')
      + (unit === 'pallets' ? 'Each separate pallet (a stack on its own base) counts as one; a stack of pallets on top of each other counts every pallet. ' : unit === 'cartons' ? 'Count the cartons: where they are stacked, count the cartons on one visible face and the layers, and multiply, but say so in "note". ' : '')
      + 'If part of the stock is hidden, behind other goods or out of view, say so and give your best estimate for what is visible only. Never invent items. '
      + 'Reply as JSON only: {"count":whole number,"confidence":0-100,"note":"max 2 short sentences on how you counted","hidden":"anything not visible, or empty"}.' }];
    ph.forEach(p => parts.push({ inline_data: { mime_type: 'image/jpeg', data: b64(p.url) } }));
    const t = await LIM.aiCall(cfg, parts, true); let j = null; try { j = JSON.parse(String(t).replace(/^```json|```$/g, '').trim()); } catch (e) { throw new Error('The AI answer could not be read — try a clearer photo.'); }
    const n = Math.round(num(j.count)); if (!(n >= 0)) throw new Error('The AI did not give a number — try a clearer photo.');
    return { n, conf: Math.max(0, Math.min(100, Math.round(num(j.confidence)))), note: String(j.note || '').slice(0, 240), hidden: String(j.hidden || '').slice(0, 160), unit, at: Date.now() };
  }

  reg('x_camcount', { lists: { it: ['Inventory_Item_List'], b: ['SKUs_Received_Batch_tbl'] }, load(v, f) { if (!v.mode) v.mode = 'item'; need('x_camcount', this.lists, f); user().then(u => { U_ = u; render(); }); },
    view(v, d) {
      const u = U0(), mode = v.mode || 'item', lines = loadLines(), batches = (d.b || []).filter(b => num(b.totalbalqtybase) > 0), locs = [...new Set(batches.map(b => str(b.locationid)).filter(Boolean))].filter(l => adm(u) || !u.loc || nz(l) === nz(u.loc)).sort(),
        items = (d.it || []).map(i => [str(i.itemcode), str(i.itemcode) + ' · ' + str(i.itemdtls)]).filter(x => x[0]).sort((a, b) => a[0].localeCompare(b[0]));
      const loc = v.ccl || (locs.length === 1 ? locs[0] : u.loc && locs.includes(u.loc) ? u.loc : ''), code = v.cci || '';
      const r = v._ccr, cnt = v.cccnt != null && v.cccnt !== '' ? num(v.cccnt) : r ? r.n : null, mult = num(v.ccmult) > 0 ? num(v.ccmult) : 1, S = code ? sys(d, code, loc) : null, counted = cnt != null ? cnt * mult : null;
      let h = H.head('📸', 'Count by camera', 'Photo → AI count → compare with system stock', '#0e7490') + H.load(d)
        + H.card('', `<div class="mb-hint" style="margin-bottom:8px">What do you want to fix first?</div>` + H.seg('mode', [['item', '🏷️ By item'], ['loc', '📍 By location']], 'item')
          + (mode === 'loc' ? H.f('Location', H.sel('ccl', locs, { ph: '— choose the location —' })) + H.f('Item counted in this location', H.sel('cci', items, { ph: '— choose the item —' }))
            : H.f('Item', H.sel('cci', items, { ph: '— choose the item —' })) + H.f('Location of this stock', H.sel('ccl', locs, { ph: locs.length ? 'All locations' : '— no location in stock data —', r: false }))));
      const ready = code && (mode === 'item' || loc);
      if (ready) {
        h += H.card('1 · Photo of the stock', `<div class="mb-hint" style="margin-bottom:8px">Stand back so the whole stack is in the picture, good light, one photo per stack (up to 4). The AI gives an estimate — you check it.</div>` + H.photos('ccph', 4)
          + H.f('Count', H.seg('ccunit', UNITS, 'pallets'))
          + `<div style="margin-top:12px">${H.btn(v._ccbusy ? '⏳ Counting…' : '🤖 Count with AI', 'ccAi', 'p', v._ccbusy ? 'disabled' : '')}</div>`);
        if (r || v.cccnt != null) {
          h += H.card('2 · Check the number', (r ? `<div class="mb-li mx-li"><span class="mx-av" style="--a:#0e7490">🤖</span><div class="d"><b>AI counted ${fmtN(r.n)} ${esc(r.unit)}</b><small>Confidence ${r.conf}%${r.note ? ' · ' + esc(r.note) : ''}</small>${r.hidden ? `<small>Not visible: ${esc(r.hidden)}</small>` : ''}</div></div>` : '')
            + `<div class="mb-hint" style="margin:8px 0 4px">Correct it if the AI is wrong — your number is what counts.</div><div class="mx-step"><button type="button" data-x="ccStep" data-d="-1">−</button><input data-v="cccnt" inputmode="numeric" value="${esc(cnt != null ? cnt : '')}"><button type="button" data-x="ccStep" data-d="1">＋</button></div>`
            + H.f('Units in each counted ' + (v.ccunit === 'cartons' ? 'carton' : v.ccunit === 'units' ? 'unit' : 'pallet') + ' (× — base units of the item)', H.num('ccmult', { val: v.ccmult != null && v.ccmult !== '' ? v.ccmult : '1' }), 'Leave 1 when you count single units. e.g. 56 cartons per pallet → counted pallets × 56.'));
          if (S) { const vd = verdict(counted || 0, S.bal);
            h += H.card('3 · Compared with the system', H.kpis([['Counted', fmtN(counted || 0), counted != null ? '' : 'o'], ['System', fmtN(S.bal)], ['Difference', fmtN((counted || 0) - S.bal), vd[0]]]) + `<div style="margin:8px 0">${H.pill(vd[1], vd[0])}${S.uom ? ' <span class="mb-hint">in ' + esc(S.uom) + '</span>' : ''}</div>`
              + (S.rows.length ? S.rows.slice(0, 8).map(b => H.li({ t: 'Batch ' + str(b.batchcode), s: 'Exp ' + dmy(b.expirydate) + (str(b.locationid) ? ' · ' + str(b.locationid) : ''), v: fmtN(b.totalbalqtybase) })).join('') : '<div class="mb-hint">The system holds no stock of this item' + (loc ? ' in ' + esc(loc) : '') + '.</div>'));
          }
          h += `<div style="margin:4px 0 14px">${H.btn('➕ Add to the count sheet', 'ccAdd', 'p', cnt == null ? 'disabled' : '')}</div>`;
        }
      } else h += H.card('', H.empty('Choose ' + (mode === 'loc' ? 'the location and the item' : 'the item') + ' to start.'));
      if (lines.length) {
        const tot = lines.reduce((s, l) => s + (l.counted - l.sys), 0);
        h += H.card('Count sheet · ' + lines.length + ' line(s)', lines.map((l, i) => H.li({ ic: l.vd === 'g' ? '✓' : l.vd === 'r' ? '▼' : '▲', c: l.vd === 'g' ? '#16a34a' : l.vd === 'r' ? '#dc2626' : '#d97706', t: l.code + (l.desc ? ' · ' + l.desc : ''), s: (l.loc || 'all locations') + ' · counted ' + fmtN(l.counted) + ' vs system ' + fmtN(l.sys) + (l.ai != null ? ' · AI ' + l.ai : ''), p: [l.vd, l.vt], x: 'ccDel', i })).join('') + `<div class="mb-hint" style="margin-top:8px">Net difference: <b>${fmtN(tot)}</b> · tap a line to remove it</div>`)
          + `<div style="margin:4px 0 14px;display:flex;flex-direction:column;gap:8px">${H.btn('✉ Send the count sheet', 'ccMail', 'p')}${H.btn('🗑 Clear sheet', 'ccClear', 's')}</div>`;
      }
      return h;
    },
    onChange(k, val, v) { if (k === 'mode') { v.ccl = ''; v.cci = ''; } if (k === 'cci' || k === 'ccl') { v._ccr = null; v.cccnt = null; v.ccph = []; } },
    act: {
      ccStep(t, v) { const c = v.cccnt != null && v.cccnt !== '' ? num(v.cccnt) : (v._ccr ? v._ccr.n : 0); v.cccnt = String(Math.max(0, c + num(t.dataset.d))); render(); },
      async ccAi(t, v, d) { if (v._ccbusy) return; v._ccbusy = true; render(); try { v._ccr = await aiCount(v, d); v.cccnt = String(v._ccr.n); } catch (e) { toast(e.message || 'The AI could not count', 'error'); } v._ccbusy = false; render(); },
      ccAdd(t, v, d) { const code = v.cci, loc = v.ccl || '', mult = num(v.ccmult) > 0 ? num(v.ccmult) : 1, cnt = v.cccnt != null && v.cccnt !== '' ? num(v.cccnt) : (v._ccr ? v._ccr.n : null); if (!code || cnt == null) return toast('Choose the item and the count first', 'warn');
        const S = sys(d, code, loc), counted = cnt * mult, vd = verdict(counted, S.bal), L = loadLines(); L.push({ code, desc: itemName(d, code), loc, count: cnt, unit: v.ccunit || 'pallets', mult, counted, sys: S.bal, uom: S.uom, vd: vd[0], vt: vd[1], ai: v._ccr ? v._ccr.n : null, conf: v._ccr ? v._ccr.conf : null, at: new Date().toISOString() }); saveLines(L);
        v._ccr = null; v.cccnt = null; v.ccph = []; v.ccmult = ''; toast('Added to the count sheet', 'success'); render(); },
      ccDel(t, v) { const L = loadLines(); L.splice(+t.dataset.i, 1); saveLines(L); render(); },
      ccClear() { if (!confirm('Clear the whole count sheet?')) return; saveLines([]); render(); },
      async ccMail(t, v) { const u = await user(), L = loadLines(); if (!L.length) return; mail([u.myEmail, u.lmEmail].filter(Boolean).join(';'), 'Stock count by camera ' + dmy(today()), mailGrid('Stock count by camera · ' + dmy(today()), ['Item', 'Description', 'Location', 'Counted as', 'Counted (base)', 'System', 'Difference', 'Result', 'AI count', 'AI confidence %'], L.map(l => [l.code, l.desc, l.loc || 'all', fmtN(l.count) + ' ' + l.unit + (l.mult !== 1 ? ' × ' + l.mult : ''), l.counted, l.sys, l.counted - l.sys, l.vt, l.ai != null ? l.ai : '', l.conf != null ? l.conf : '']))); }
    } });
})();
