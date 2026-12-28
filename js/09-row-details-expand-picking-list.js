/* ============================================================
   Click-for-details: any data table row / activity / history entry opens a detail pane
   (skips editing grids, mapping tables, field pickers and anything interactive)
   ============================================================ */
(function installRowDetails() {
  const css = document.createElement('style');
  css.textContent = `table.gd-click tbody tr:not(.gd-skip) td{cursor:pointer;} table.gd-click tbody tr:hover td{background:rgba(37,99,235,.07);}
    .activity-item,.history-item{cursor:pointer;} .activity-item:hover,.history-item:hover{outline:1px solid var(--brand);}
    #gdModal{display:none;position:fixed;inset:0;background:rgba(0,0,0,.5);z-index:100001;align-items:center;justify-content:center;padding:20px;}
    #gdModal.gd-max .gd-card{max-width:96vw;height:94vh;max-height:94vh;} #gdModal .gd-card{background:var(--card);color:inherit;border-radius:10px;max-width:720px;width:100%;max-height:88vh;overflow:hidden;display:flex;flex-direction:column;padding:16px 18px;box-shadow:0 10px 40px rgba(0,0,0,.35);}
    #gdModal .gd-card>:first-child{flex:none}#gdModal #gdBody{flex:1 1 auto;min-height:0;overflow:auto}#gdModal table{width:100%;border-collapse:collapse;} #gdModal td,#gdModal th{border-bottom:1px solid var(--border);padding:6px 8px;text-align:left;vertical-align:top;font-size:13px;word-break:break-word;}
    #gdModal td.gd-k{width:34%;color:var(--gray-500);font-weight:600;} #gdModal tr.gd-hit td{background:rgba(250,204,21,.18);} #gdModal pre{white-space:pre-wrap;word-break:break-word;font-size:13px;margin:0;font-family:inherit;}`;
  document.head.appendChild(css);
  const modal = document.createElement('div'); modal.id = 'gdModal';
  modal.innerHTML = '<div class="gd-card"><div style="display:flex;align-items:center;gap:8px;margin-bottom:10px;"><strong id="gdTitle" style="flex:1;font-size:15px;">Details</strong><button class="ghost small" id="gdMax" type="button">⤢ Expand</button><button class="ghost small" id="gdPrev" type="button">◀</button><button class="ghost small" id="gdNext" type="button">▶</button><button class="success small" id="gdSave" type="button" style="display:none;">💾 Save</button><button class="secondary small" id="gdCopy" type="button">📋 Copy</button><button class="ghost small" id="gdClose" type="button">✖</button></div><div id="gdBody"></div></div>';
  document.body.appendChild(modal);
  const SKIP_TABLE = new Set(['mappingTable', 'inlineEditTable', 'wFefoUploadMapTable', 'incUploadMapTable', 'dtrkTable', 'dtrkDetailTable', 'plDataTable', 'plHistTable', 'dpDataTable', 'dpHistTable', 'mdpImpTable', 'wGRBTable', 'wGRBUpMapTable']);
  const INTERACTIVE = 'input,select,textarea,button,a,label,summary,[contenteditable],[data-action]';
  let cur = { rows: [], idx: 0, col: -1, headers: [], kind: 'table' };
  const txt = el => { const f = el.querySelector('input,select,textarea'); const v = f ? (f.type === 'checkbox' ? (f.checked ? 'Yes' : 'No') : f.value) : el.textContent; return String(v ?? '').replace(/\s+/g, ' ').trim(); };
  const eligibleTable = t => t && !SKIP_TABLE.has(t.id) && !t.closest('.pl-card, #view-fdplan, #view-fdplan-upload, #view-fddemand, #view-demandplan, #dmpDrill, #view-roster, #view-brkplan, #view-locsign, #view-att, #view-g5, #view-rpa, #view-otrules, #view-foc, #view-mgt, #view-mgw, #view-wh3d, #rsBox') && !t.classList.contains('map-table') && !t.closest('[id$="Modal"],#gdModal,.modal');
  function headersOf(t) { const hr = t.tHead && t.tHead.rows.length ? t.tHead.rows[t.tHead.rows.length - 1] : t.rows[0]; return hr ? Array.from(hr.cells).map(c => txt(c)) : []; }
  /* hide / show fields (remembered), hide-empty, search, maximise */
  const LSH = LS_BASE + '_gdhide', LSE = LS_BASE + '_gdhideempty', LSM = LS_BASE + '_gdmax';
  const hiddenOf = k => { try { return new Set(JSON.parse(localStorage.getItem(LSH + ':' + k) || '[]')); } catch (e) { return new Set(); } };
  const saveHidden = (k, set) => { try { localStorage.setItem(LSH + ':' + k, JSON.stringify(Array.from(set))); } catch (e) {} };
  const hideEmptyOn = () => { try { return localStorage.getItem(LSE) === '1'; } catch (e) { return false; } };
  const isMax = () => { try { return localStorage.getItem(LSM) === '1'; } catch (e) { return false; } };
  function harvest() { if (cur.kind !== 'item') return; document.querySelectorAll('#gdBody [data-gdf]').forEach(el => { const f = cur.fields[el.dataset.gdf]; if (f) f.draft = el.value; }); }
  function fieldList() {
    if (cur.kind === 'item') return cur.fields.map((f, i) => ({ key: f.name, label: f.label, value: f.draft !== undefined ? f.draft : f.value, f, i }));
    const tr = cur.rows[cur.idx];
    return Array.from(tr.cells).map((c, i) => { let v = txt(c); const t = c.getAttribute('title'); if (t && t.length > v.length && /…$/.test(v)) v = t; const h = cur.headers[c.cellIndex] || 'Column ' + (i + 1); return { key: h, label: h, value: v, i }; });
  }
  function show() {
    const body = $('gdBody');
    modal.classList.toggle('gd-max', isMax()); $('gdMax').textContent = isMax() ? '⤡ Restore' : '⤢ Expand';
    $('gdSave').style.display = cur.kind === 'item' ? '' : 'none';
    if (cur.kind === 'text') { $('gdTitle').textContent = cur.title; body.innerHTML = `<pre>${escapeHtml(cur.text)}</pre>`; $('gdPrev').style.visibility = $('gdNext').style.visibility = 'hidden'; modal.style.display = 'flex'; return; }
    if (cur.kind === 'table') { $('gdTitle').textContent = `Row ${cur.idx + 1} of ${cur.rows.length}`; $('gdPrev').style.visibility = cur.idx > 0 ? '' : 'hidden'; $('gdNext').style.visibility = cur.idx < cur.rows.length - 1 ? '' : 'hidden'; }
    else if (cur.items && cur.items.length > 1) { $('gdTitle').textContent = `${escapeHtml(cur.title)} — ${cur.iidx + 1} of ${cur.items.length}`; $('gdPrev').style.visibility = cur.iidx > 0 ? '' : 'hidden'; $('gdNext').style.visibility = cur.iidx < cur.items.length - 1 ? '' : 'hidden'; }
    else { $('gdTitle').textContent = cur.title; $('gdPrev').style.visibility = $('gdNext').style.visibility = 'hidden'; }
    const hkey = cur.kind === 'item' ? 'item:' + (cur.listId || '') : 'tbl:' + cur.headers.join('|').slice(0, 240);
    const hidden = hiddenOf(hkey), all = fieldList(), hideEmpty = hideEmptyOn();
    const isEmpty = v => v === null || v === undefined || String(v).trim() === '';
    const shown = all.filter(x => !hidden.has(x.key) && !(hideEmpty && isEmpty(x.value)));
    const hiddenCount = all.length - shown.length;
    const rowHtml = x => {
      const f = x.f;
      const val = cur.kind === 'item' && f.editable ? (String(x.value ?? '').length > 80 || /\n/.test(String(x.value ?? '')) ? `<textarea data-gdf="${x.i}" rows="3" style="width:100%;">${escapeHtml(String(x.value ?? ''))}</textarea>` : `<input data-gdf="${x.i}" type="${f.inputType || 'text'}" value="${escapeHtml(String(x.value ?? ''))}" style="width:100%;">`)
        : `<div style="white-space:pre-wrap;word-break:break-word;${cur.kind === 'item' ? 'color:var(--gray-500);' : ''}">${escapeHtml(String(x.value ?? ''))}</div>`;
      return `<tr class="${cur.kind === 'table' && x.i === cur.col ? 'gd-hit' : ''}" data-flabel="${escapeHtml((x.label + ' ' + x.value).toLowerCase())}"><td class="gd-k">${escapeHtml(x.label)}</td><td>${val}</td><td style="width:28px;"><button type="button" class="ghost tiny" data-gdhide="${escapeHtml(x.key)}" title="Hide this field" style="padding:0 5px;">🙈</button></td></tr>`;
    };
    body.innerHTML = `<div id="gdMsg" class="text-sm" style="margin-bottom:6px;color:var(--gray-500);">${cur.kind === 'item' ? 'All fields of this record. Edit and press Save — grey fields are read-only.' : 'All columns of this row.'}</div>
      <div style="display:flex;flex-wrap:wrap;gap:8px;align-items:center;margin-bottom:8px;">
        <input type="text" id="gdFieldSearch" placeholder="🔎 Find a field or value…" style="margin:0;max-width:260px;" />
        <label class="text-sm" style="display:inline-flex;align-items:center;gap:5px;"><input type="checkbox" id="gdHideEmpty" ${hideEmpty ? 'checked' : ''}/> Hide empty</label>
        <button type="button" id="gdFieldsBtn" class="secondary small">👁 Fields${hiddenCount ? ` (${hiddenCount} hidden)` : ''}</button>
        <button type="button" id="gdShowAll" class="ghost small"${hidden.size || hideEmpty ? '' : ' disabled'}>Show all</button>
        <span class="text-sm" style="color:var(--gray-500);">${shown.length} of ${all.length} field(s)</span>
      </div>
      <div id="gdFieldsPanel" style="display:${cur.panelOpen ? 'grid' : 'none'};grid-template-columns:repeat(auto-fill,minmax(210px,1fr));gap:4px 14px;padding:8px 10px;margin-bottom:8px;border:1px solid var(--border);border-radius:8px;max-height:200px;overflow:auto;">
        ${all.map(x => `<label class="text-sm" style="display:flex;gap:6px;align-items:center;"><input type="checkbox" data-gdshow="${escapeHtml(x.key)}" ${hidden.has(x.key) ? '' : 'checked'}/> ${escapeHtml(x.label)}</label>`).join('')}
      </div>
      <table><tbody>${shown.map(rowHtml).join('') || '<tr><td colspan="3" style="color:var(--gray-500);font-style:italic;">All fields are hidden — use “Fields” or “Show all”.</td></tr>'}</tbody></table><div id="gdAtt" style="margin-top:12px;"></div>`;
    const rerender = () => { harvest(); show(); };
    $('gdFieldSearch').addEventListener('input', e => { const q = e.target.value.trim().toLowerCase(); body.querySelectorAll('tr[data-flabel]').forEach(r => { r.style.display = !q || r.dataset.flabel.includes(q) ? '' : 'none'; }); });
    $('gdHideEmpty').addEventListener('change', e => { try { localStorage.setItem(LSE, e.target.checked ? '1' : '0'); } catch (x) {} rerender(); });
    $('gdFieldsBtn').addEventListener('click', () => { cur.panelOpen = !cur.panelOpen; $('gdFieldsPanel').style.display = cur.panelOpen ? 'grid' : 'none'; });
    $('gdShowAll').addEventListener('click', () => { saveHidden(hkey, new Set()); try { localStorage.setItem(LSE, '0'); } catch (x) {} rerender(); });
    body.querySelectorAll('[data-gdshow]').forEach(cb => cb.addEventListener('change', () => { const h = hiddenOf(hkey); cb.checked ? h.delete(cb.dataset.gdshow) : h.add(cb.dataset.gdshow); saveHidden(hkey, h); rerender(); }));
    body.querySelectorAll('[data-gdhide]').forEach(bt => bt.addEventListener('click', () => { const h = hiddenOf(hkey); h.add(bt.dataset.gdhide); saveHidden(hkey, h); rerender(); }));
    if (cur.kind === 'item' && cur.listId) att_render(document.querySelector('#gdAtt'), cur.listId, [{ id: String(cur.item.id), f: cur.item.fields || {} }]).catch(() => {});
    modal.style.display = 'flex';
  }
  $('gdMax').addEventListener('click', () => { try { localStorage.setItem(LSM, isMax() ? '0' : '1'); } catch (e) {} harvest(); show(); });
  const move = d => { if (cur.kind === 'item' && cur.items && cur.items.length > 1) { const n = cur.iidx + d; if (n < 0 || n >= cur.items.length) return; harvest(); window.gdOpenItem({ ...cur.opts, items: cur.items, index: n }); return; } if (cur.kind !== 'table') return; const n = cur.idx + d; if (n < 0 || n >= cur.rows.length) return; cur.idx = n; cur.col = -1; show(); };
  $('gdPrev').addEventListener('click', () => move(-1)); $('gdNext').addEventListener('click', () => move(1));
  $('gdClose').addEventListener('click', () => { modal.style.display = 'none'; });
  modal.addEventListener('click', e => { if (e.target === modal) modal.style.display = 'none'; });
  document.addEventListener('keydown', e => { if (modal.style.display !== 'flex') return; if (e.key === 'Escape') modal.style.display = 'none'; else if (e.key === 'ArrowLeft') move(-1); else if (e.key === 'ArrowRight') move(1); });
  $('gdSave').addEventListener('click', async () => {
    if (cur.kind !== 'item') return;
    const msg = t => { const m = document.querySelector('#gdMsg'); if (m) m.textContent = t; };
    if (!hasPerm('editor-edit')) { msg('⚠ You do not have permission to edit.'); return; }
    const changes = {};
    harvest();
    cur.fields.forEach((f, i) => { if (!f.editable || f.draft === undefined) return; let v = f.draft; const o = String(f.value ?? ''); if (v === o) return; if (f.inputType === 'number') { if (v === '') v = null; else if (isNaN(Number(v))) return; else v = Number(v); } changes[f.name] = v; });
    if (!Object.keys(changes).length) { msg('No changes to save.'); return; }
    $('gdSave').disabled = true; msg('Saving…');
    try {
      await updateItem(cur.siteId, cur.listId, cur.item.id, changes, getGlobalAccessToken());
      Object.assign(cur.item.fields, changes); cur.fields.forEach(f => { if (f.name in changes) f.value = changes[f.name]; delete f.draft; });
      addActivity('edit', `Updated #${cur.item.id} (${Object.keys(changes).length} field(s)) from details window`);
      if (cur.onSaved) cur.onSaved();
      msg('✅ Saved ' + Object.keys(changes).length + ' field(s).');
    } catch (e) { msg('✘ ' + e.message); }
    finally { $('gdSave').disabled = false; }
  });
  window.gdOpenItem = function (o) {   // o: {siteId,listId,item | items+index,columns:[{name,displayName,type}],names:[...],onSaved,title}
    const items = o.items || null, iidx = o.index || 0; if (items) o = { ...o, item: items[iidx] };
    const opts = { ...o }; delete opts.item;
    const cols = o.columns || [], byName = new Map(cols.map(c => [c.name, c]));
    const allKeys = Object.keys(o.item.fields || {}).filter(k => !k.startsWith('@'));
    const names = (o.names || []).filter(n => allKeys.includes(n) || true).concat(allKeys.filter(k => !(o.names || []).includes(k) && !/^(id)$/i.test(k)).sort((a, b) => a.localeCompare(b)));
    const RO = /^(id|created|modified|author|editor|attachments|contenttype|edit|linktitle|linktitlenomenu|itemchildcount|foldchildcount|appeditor|appauthor)$/i;
    const sys = []; const it = o.item || {};
    if (it.createdDateTime) sys.push({ name: '__created', label: 'Created (system)', value: new Date(it.createdDateTime).toLocaleString(), editable: false });
    if (it.lastModifiedDateTime) sys.push({ name: '__modified', label: 'Modified (system)', value: new Date(it.lastModifiedDateTime).toLocaleString(), editable: false });
    if (it.createdBy && it.createdBy.user) sys.push({ name: '__createdBy', label: 'Created by', value: it.createdBy.user.displayName || it.createdBy.user.email || '', editable: false });
    if (it.lastModifiedBy && it.lastModifiedBy.user) sys.push({ name: '__modBy', label: 'Modified by', value: it.lastModifiedBy.user.displayName || it.lastModifiedBy.user.email || '', editable: false });
    const fields = [{ name: 'ID', label: 'Item ID', value: o.item.id, editable: false }, ...sys].concat(names.map(n => {
      const c = byName.get(n) || {}, v = o.item.fields ? o.item.fields[n] : '';
      const plain = v == null || ['string', 'number'].includes(typeof v);
      const ok = plain && !RO.test(n) && !(typeof UNSUPPORTED_EDIT_TYPES !== 'undefined' && UNSUPPORTED_EDIT_TYPES.has(c.type)) && c.readOnly !== true;
      return { name: n, label: c.displayName || n, value: plain ? v : xlCell(v), editable: ok, inputType: c.type === 'number' || c.type === 'currency' ? 'number' : 'text' };
    }));
    cur = { kind: 'item', title: o.title || `Record #${o.item.id}`, item: o.item, fields, siteId: o.siteId, listId: o.listId, onSaved: o.onSaved, items, iidx, opts };
    show();
  };
  $('gdCopy').addEventListener('click', async () => {
    const t = cur.kind === 'item' ? cur.fields.map(f => `${f.label}: ${f.value ?? ''}`).join('\n') : cur.kind === 'text' ? cur.text : Array.from(cur.rows[cur.idx].cells).map(c => `${cur.headers[c.cellIndex] || ''}: ${txt(c)}`).join('\n');
    try { await navigator.clipboard.writeText(t); $('gdCopy').textContent = '✅ Copied'; } catch (e) { $('gdCopy').textContent = '✘ Copy failed'; }
    setTimeout(() => { $('gdCopy').textContent = '📋 Copy'; }, 1500);
  });
  document.addEventListener('dblclick', e => {
    const tr = e.target.closest && e.target.closest('#dtrkDetailBody tr[data-rid]'); if (!tr || modal.style.display === 'flex') return;
    const rec = dtrk.rows.find(r => r.id === tr.dataset.rid); if (!rec) return;
    window.gdOpenItem({ siteId: dtrk.siteId, listId: dtrk.listId, item: { id: rec.id, fields: rec.f }, columns: dtrk.cols || [], names: Object.keys(rec.f || {}).filter(k => !k.startsWith('@') && !k.startsWith('_')), onSaved: () => {} });
  });
  document.addEventListener('mouseover', e => { const td = e.target.closest && e.target.closest('td'); if (!td) return; const t = td.closest('table'); if (eligibleTable(t)) t.classList.add('gd-click'); });
  document.addEventListener('dblclick', e => {
    if (modal.style.display === 'flex') return;
    const t0 = e.target; if (!t0.closest) return;
    // Record Editor: record cards and the inline grid's ID cell
    const rec = t0.closest('.record-item[data-id]');
    const inl = t0.closest('#inlineEditTable tr[data-id] td.sticky-col');
    if (rec || inl) {
      const id = String((rec || inl.parentElement).dataset.id), it = editorState.items.find(x => String(x.id) === id);
      if (it) { window.gdOpenItem({ siteId: editorState.siteId, listId: editorState.listId, item: it, columns: editorState.columns, names: ed_shownColumns().map(c => c.name), onSaved: () => { try { ed_renderRecordsList(); ed_renderInlineTable(); } catch (x) {} } }); return; }
    }
    const item = t0.closest('.activity-item,.history-item');
    if (item && !t0.closest(INTERACTIVE)) { cur = { kind: 'text', title: item.classList.contains('history-item') ? 'History entry' : 'Activity', text: item.innerText.trim() }; show(); return; }
    /* the page / module already opens its own data-source window for this cell or row → do not stack the generic "Row n of N" viewer on top of it */
    if (t0.closest('[data-dbd],[data-bd],[data-ri],[data-dr],[data-k],[data-rdi],[data-pds],[data-pdm],[data-ose],[data-rkc],[data-open],[data-code],[data-rid],[data-dd],[data-m],[data-hj]')) return;
    const td = t0.closest('td'); if (!td || t0.closest(INTERACTIVE) || td.dataset.loc) return;
    const table = td.closest('table'); if (!eligibleTable(table)) return;
    const tr = td.parentElement; if (tr.closest('thead') || tr.querySelector('input,select,textarea')) return;
    if (tr.dataset.emlId) {
      const it = emlState.allItems.find(x => String(x.id) === tr.dataset.emlId);
      if (it) { window.gdOpenItem({ siteId: emlState.siteId, listId: emlState.listId, item: it, columns: emlState.allColumns, names: emlState.selectedColumns, onSaved: () => { try { eml_renderPreview(); } catch (x) {} } }); return; }
    }
    if (tr.dataset.expId && table.id === 'expDataTable' || tr.dataset.expId) {
      const it = expState.allItems.find(x => String(x.id) === tr.dataset.expId);
      if (it) { window.gdOpenItem({ siteId: expState.siteId, listId: expState.listId, item: it, columns: expState.allColumns, names: expState.selectedColumns, onSaved: () => { try { e_renderPreview(); } catch (x) {} } }); return; }
    }
    const rows = Array.from(table.tBodies).flatMap(b => Array.from(b.rows)).filter(r => (r.cells.length > 1 || r.cells[0].colSpan < 2) && r.style.display !== 'none');
    cur = { kind: 'table', rows, idx: Math.max(0, rows.indexOf(tr)), col: Array.from(tr.cells).indexOf(td), headers: headersOf(table) };
    show();
  });
})();

/* ---------- Expand any table/list: full-screen view with multi-select search ---------- */
(function installTableExpand() {
  const css = document.createElement('style');
  css.textContent = `.tbl-expand-btn{position:absolute;top:4px;right:6px;z-index:20;opacity:.0;transition:opacity .15s;padding:2px 8px;font-size:12px;border-radius:6px;border:1px solid var(--border);background:var(--card);cursor:pointer;} .table-wrap:hover>.tbl-expand-btn,.tbl-expand-wrap:hover>.tbl-expand-btn{opacity:1;} .tbl-expand-btn:focus{opacity:1;}
    #tblExpandOverlay{display:none;position:fixed;inset:0;z-index:100000;background:var(--card);color:inherit;flex-direction:column;} #tblExpandOverlay .te-bar{display:flex;flex-wrap:wrap;gap:10px;align-items:center;padding:10px 14px;border-bottom:1px solid var(--border);} #tblExpandOverlay .te-body{flex:1;overflow:auto;padding:0 14px 14px;} :where(#tblExpandOverlay) :where(table){width:100%;border-collapse:collapse;font-size:13px;} :where(#tblExpandOverlay) :where(th){position:sticky;top:0;background:var(--gray-100);color:var(--gray-700);z-index:3;text-align:left;padding:8px 10px;border-bottom:1px solid var(--gray-300);} :where(#tblExpandOverlay) :where(td){padding:6px 10px;border-bottom:1px solid var(--border);} #tblExpandOverlay .te-combo{min-width:300px;flex:1;max-width:560px;}`;
  css.textContent += '#teSumBar{display:none;flex:none;overflow:hidden;position:relative;background:var(--acc-grad,linear-gradient(120deg,#0f2a5e,#1e40af 60%,#2563eb));color:#fff;border-top:3px solid rgba(255,255,255,.35);box-shadow:0 -6px 18px rgba(0,0,0,.22);padding:0 14px;height:62px}#teSumTrack{position:relative;height:100%;will-change:transform}#teSumTrack .sb-c{position:absolute;top:0;bottom:0;box-sizing:border-box;padding:6px 8px 5px;display:flex;flex-direction:column;justify-content:space-between;border-left:1px solid rgba(255,255,255,.12);min-width:0}#teSumTrack .sb-c.on{background:rgba(255,255,255,.10)}#teSumTrack .sb-v{font-size:16px;font-weight:800;line-height:1.1;font-variant-numeric:tabular-nums;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;color:#fff}#teSumTrack .sb-c:not(.on) .sb-v{opacity:.35;font-weight:600}#teSumTrack .sb-s{width:100%;max-width:100%;margin:0;padding:1px 4px;font-size:11px;border-radius:6px;border:1px solid rgba(255,255,255,.28);background:rgba(255,255,255,.12);color:#fff;cursor:pointer;height:22px}#teSumTrack .sb-s option{color:#0f172a;background:#fff}#teSumTrack .sb-s:hover{background:rgba(255,255,255,.22)}#teSumTrack .sb-sig{font-size:26px;font-weight:800;opacity:.85;line-height:50px;text-align:center;display:block}';
  css.textContent += '#tblExpandOverlay .te-bar{position:relative;z-index:41;} #tblExpandOverlay .te-body{position:relative;z-index:1;} #tblExpandOverlay .combo-list{z-index:100001;} #dtrkFB .combo-list{z-index:1200;}';
  document.head.appendChild(css);
  const ov = document.createElement('div'); ov.id = 'tblExpandOverlay';
  ov.innerHTML = '<div class="te-bar"><strong id="teTitle" style="font-size:15px;">Table</strong><select id="teCol" style="margin:0;width:auto;max-width:220px;"></select><div class="te-combo" id="teCombo"></div><span id="teCount" class="text-sm" style="color:var(--gray-500);"></span><div class="spacer" style="flex:1"></div><button id="teExcel" class="success small" type="button">⬇ Excel</button><button id="teEmail" class="secondary small" type="button">📧 Email</button><button id="tePrint" class="ghost small" type="button">🖨 Print</button><button id="teSumToggle" class="secondary small" type="button" title="Show or hide the summary bar at the bottom of this list">Σ Summary bar: turn on</button><button class="secondary small te-sa" data-op="sum" type="button" title="Sum of every numeric column">Σ Sum — all columns</button><button class="secondary small te-sa" data-op="avg" type="button" title="Average of every numeric column">x̄ Average — all columns</button><button class="secondary small te-sa" data-op="max" type="button" title="Largest value of every numeric / date column">▲ Max — all columns</button><button class="secondary small te-sa" data-op="min" type="button" title="Smallest value of every numeric / date column">▼ Min — all columns</button><button class="secondary small te-sa" data-op="cnt" type="button" title="Number of filled cells of every column"># Count — all columns</button><button class="secondary small te-sa" data-op="dst" type="button" title="Number of different values of every column">◇ Distinct — all columns</button><button class="secondary small te-sa" data-op="" type="button" title="Clear every column summary">✖ Remove all summaries</button><button id="teClose" class="ghost small" type="button">✖ Close</button></div><div id="teExtra" style="display:none;padding:8px 14px;border-bottom:1px solid var(--border);position:relative;z-index:40;background:var(--card);"></div><div class="te-body" id="teBody"></div><div id="teSumBar"><div id="teSumTrack"></div></div>';
  document.body.appendChild(ov);
  const SKIP = new Set(['mappingTable', 'inlineEditTable', 'wFefoUploadMapTable', 'incUploadMapTable', 'plDataTable', 'dpDataTable', 'mdpImpTable', 'wGRBTable', 'wGRBUpMapTable']);
  const ok = t => t && !SKIP.has(t.id) && !t.closest('.pl-card, #flrPop, #flrAct, #view-fdplan, #view-fdplan-upload, #view-fddemand, #view-demandplan, #dmpDrill, #view-roster, #view-brkplan, #view-locsign, #view-att, #view-otrules, #view-foc, #view-mgt, #view-mgw, #view-wh3d, #rsBox') && !t.classList.contains('map-table') && !t.classList.contains('flr-dt') && !t.classList.contains('pd-g') && !t.closest('#tblExpandOverlay,[id$="Modal"],#gdModal,.modal');
  let tbl = null, sel = [], colSel = {}, colOpts = {}, gOpts = new Set();
  const rowsOf = () => Array.from(tbl.tBodies).flatMap(b => Array.from(b.rows));
  const cellText = c => window.orbCellText ? orbCellText(c) : String(c.textContent || '').replace(/\s+/g, ' ').trim();
  const nxOf = hr => new Set(hr ? Array.from(hr.cells).map((c, i) => c.dataset && c.dataset.noexport ? i : -1).filter(i => i >= 0) : []);
  function apply() {
    const colIdx = $('teCol').value === '' ? -1 : parseInt($('teCol').value, 10), set = sel.map(v => v.toLowerCase());
    let shown = 0, total = 0;
    const colF = Object.entries(colSel).filter(([, v]) => v.length).map(([i, v]) => [parseInt(i, 10), v.map(x => x.toLowerCase())]), mt = (t, v, os) => os && os.has(v) ? t === v : t.includes(v);   // a value picked from the list matches the cell exactly; typed text still matches 'contains'
    rowsOf().forEach(r => {
      if (r.cells.length === 1 && r.cells[0].colSpan > 1) return;
      total++;
      let hit = colF.every(([i, vals]) => { const c = r.cells[i]; if (!c) return false; const t = cellText(c).toLowerCase(); return vals.some(v => mt(t, v, colOpts[i])); });
      if (hit && set.length) { const txts = Array.from(r.cells).filter((c, i) => (colIdx < 0 || i === colIdx) && !(c.dataset && c.dataset.noexport)).map(c => cellText(c).toLowerCase()); hit = set.some(v => txts.some(t => mt(t, v, gOpts))); }
      r.style.display = hit ? '' : 'none'; if (hit) shown++;
    });
    $('teCount').textContent = `${shown.toLocaleString()} of ${total.toLocaleString()} row(s)`;
    try { sumUpdate(); } catch (e) {}
  }
  /* ---------- summary row: the user picks Sum / Average / Max / Min / Count / Distinct for every column (calculated on the rows shown) ---------- */
  const SUM_OPS = [['', '— none'], ['sum', 'Σ Sum'], ['avg', 'x̄ Average'], ['max', '▲ Max'], ['min', '▼ Min'], ['cnt', '# Count'], ['dst', '◇ Distinct']], SUM_KEY = 'orbit_te_sum|';
  const numOf = t => { t = String(t).replace(/\s+/g, ' ').trim(); if (!/^[-+(]?\d[\d,]*(\.\d+)?\)?\s?%?$/.test(t) && !/^[-+]?\.\d+$/.test(t)) return null; const neg = /^\(.*\)$/.test(t); const n = parseFloat(t.replace(/[,%()\s]/g, '')); return isFinite(n) ? (neg ? -n : n) : null; };
  const MON = { jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5, jul: 6, aug: 7, sep: 8, oct: 9, nov: 10, dec: 11 };
  const dateOf = t => { t = String(t).trim(); let m = /^(\d{1,2}) ([A-Za-z]{3}) (\d{4})/.exec(t); if (m && m[2].toLowerCase() in MON) return Date.UTC(+m[3], MON[m[2].toLowerCase()], +m[1]); m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})/.exec(t); if (m) return Date.UTC(+m[3], +m[2] - 1, +m[1]); m = /^(\d{4})-(\d{2})-(\d{2})/.exec(t); return m ? Date.UTC(+m[1], +m[2] - 1, +m[3]) : null; };
  const fmtN = n => (Math.round(n * 100) / 100).toLocaleString(undefined, { maximumFractionDigits: 2 });
  const sumKeyOf = i => { const hr = tbl && tbl.tHead && tbl.tHead.rows[0]; return SUM_KEY + $('teTitle').textContent.slice(0, 60) + '|' + (hr && hr.cells[i] ? cellText(hr.cells[i]) : i); };
  const sumGet = i => { try { return localStorage.getItem(sumKeyOf(i)) || ''; } catch (e) { return ''; } }, sumSet = (i, v) => { try { v ? localStorage.setItem(sumKeyOf(i), v) : localStorage.removeItem(sumKeyOf(i)); } catch (e) {} };
  function sumCalc(i, op) {
    const cells = rowsOf().filter(r => r.style.display !== 'none' && !(r.cells.length === 1 && r.cells[0].colSpan > 1)).map(r => r.cells[i]).filter(Boolean).map(c => ({ t: cellText(c) })).filter(x => x.t !== '' && x.t !== '—' && x.t !== '-');
    if (op === 'cnt') return String(cells.length.toLocaleString()); if (op === 'dst') return new Set(cells.map(x => x.t.toLowerCase())).size.toLocaleString();
    const nums = cells.map(x => numOf(x.t)).filter(x => x !== null), isNum = cells.length && nums.length >= cells.length * 0.6;
    if (isNum) { if (!nums.length) return ''; if (op === 'sum') return fmtN(nums.reduce((a, b) => a + b, 0)); if (op === 'avg') return fmtN(nums.reduce((a, b) => a + b, 0) / nums.length); if (op === 'max') return fmtN(Math.max(...nums)); if (op === 'min') return fmtN(Math.min(...nums)); }
    if (op === 'max' || op === 'min') { const ds = cells.map(x => [dateOf(x.t), x.t]).filter(x => x[0] !== null); if (ds.length && ds.length >= cells.length * 0.6) return ds.reduce((a, b) => (op === 'max' ? b[0] > a[0] : b[0] < a[0]) ? b : a)[1]; }
    return 'n/a';
  }
  /* the summary bar sits under the list (pinned to the bottom of the window) and each box lines up under its column */
  const SUMON_KEY = 'orbit_te_sumbar', sumOn = () => { try { return localStorage.getItem(SUMON_KEY) === '1'; } catch (e) { return false; } };
  function sumSetOn(on) { try { localStorage.setItem(SUMON_KEY, on ? '1' : '0'); } catch (e) {} const b = $('teSumBar'); if (b && tbl) b.style.display = on ? 'block' : 'none'; const t = $('teSumToggle'); if (t) t.textContent = 'Σ Summary bar: ' + (on ? 'turn off' : 'turn on'); if (on) { sumUpdate(); setTimeout(sumLayout, 50); } }
  const sumCells = () => Array.from(document.querySelectorAll('#teSumTrack > .sb-c'));
  function sumLayout() {
    const bar = $('teSumBar'), tr = $('teSumTrack'); if (!tbl || !tr || bar.style.display === 'none') return; const hr = tbl.tHead && tbl.tHead.rows[0]; if (!hr) return;
    const cs = sumCells(), body = $('teBody'), x0 = hr.getBoundingClientRect().left;
    cs.forEach((c, i) => { const th = hr.cells[i]; if (!th || th.style.display === 'none') { c.style.display = 'none'; return; } const r = th.getBoundingClientRect(); c.style.display = ''; c.style.width = Math.max(0, r.width) + 'px'; c.style.left = (r.left - x0) + 'px'; });
    tr.style.width = tbl.scrollWidth + 'px'; tr.style.transform = 'translateX(' + (-body.scrollLeft) + 'px)'; bar.style.paddingLeft = getComputedStyle(body).paddingLeft; bar.style.paddingRight = getComputedStyle(body).paddingRight;
  }
  function sumUpdate() {
    if (!tbl) return; sumCells().forEach((td, i) => { const op = td.dataset.op || '', out = td.querySelector('.sb-v'), lab = td.querySelector('.sb-t'); td.classList.toggle('on', !!op); if (out) out.textContent = op ? sumCalc(i, op) : '—'; if (lab) lab.textContent = ''; });
    sumLayout();
  }
  function sumBuild() {
    const bar = $('teSumBar'), tr = $('teSumTrack'); tr.innerHTML = ''; if (!tbl || !tbl.tHead || !tbl.tBodies.length || !tbl.tHead.rows[0]) { bar.style.display = 'none'; return; } const hr = tbl.tHead.rows[0], n = hr.cells.length; if (!n) { bar.style.display = 'none'; return; }
    bar.style.display = sumOn() ? 'block' : 'none'; { const t = $('teSumToggle'); if (t) t.textContent = 'Σ Summary bar: ' + (sumOn() ? 'turn off' : 'turn on'); }
    for (let i = 0; i < n; i++) { const td = document.createElement('div'); td.className = 'sb-c'; const nx = hr.cells[i].dataset && hr.cells[i].dataset.noexport, hash = cellText(hr.cells[i]) === '#';
      if (nx) { td.dataset.skip = '1'; tr.appendChild(td); continue; }
      if (hash) { td.dataset.skip = '1'; td.innerHTML = '<span class="sb-sig" title="Summary of the rows shown">Σ</span>'; tr.appendChild(td); continue; }
      const op = sumGet(i); td.dataset.op = op; td.innerHTML = `<b class="sb-v"></b><select class="sb-s" title="${escapeHtml(cellText(hr.cells[i]))} — choose the summary">${SUM_OPS.map(([v, t]) => `<option value="${v}"${v === op ? ' selected' : ''}>${t}</option>`).join('')}</select>`;
      td.querySelector('select').addEventListener('change', e => { td.dataset.op = e.target.value; sumSet(i, e.target.value); sumUpdate(); }); tr.appendChild(td); }
    try { new MutationObserver(() => sumLayout()).observe(tbl.tHead, { attributes: true, subtree: true, attributeFilter: ['style'] }); } catch (e) {}
    try { new ResizeObserver(() => sumLayout()).observe(tbl); } catch (e) {}
  }
  function sumAll(op) { sumCells().forEach((td, i) => { const sl = td.querySelector('select'); if (!sl) return; let v = op; if (op && op !== 'cnt' && op !== 'dst') { const vis = rowsOf().filter(r => r.style.display !== 'none').map(r => r.cells[i]).filter(Boolean).map(cellText).filter(Boolean), nn = vis.filter(t => numOf(t) !== null).length; if (!vis.length || nn < vis.length * 0.6) v = ''; } sl.value = v; td.dataset.op = v; sumSet(i, v); }); sumUpdate(); }
  function buildCombo() {
    const colIdx = $('teCol').value === '' ? -1 : parseInt($('teCol').value, 10), seen = new Set();
    rowsOf().forEach(r => Array.from(r.cells).forEach((c, i) => { if (colIdx >= 0 && i !== colIdx) return; if (c.dataset && c.dataset.noexport) return; const t = cellText(c); if (t && t.length <= 60 && seen.size < 3000) seen.add(t); }));
    const opts = Array.from(seen).sort((a, b) => a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' })); gOpts = new Set(opts.map(x => x.toLowerCase()));
    const host = $('teCombo'); host.innerHTML = '';
    host.appendChild(buildMultiCombo(sel, opts, arr => { sel = arr; apply(); }, { placeholder: 'Search… pick one or more values (Enter to add typed text)' }));
  }
  function buildColFilters() {   // second header row: one multi-select per column
    const thead = tbl.tHead; if (!thead || !thead.rows.length) return;
    const hr = thead.rows[thead.rows.length - 1], n = hr.cells.length; if (!n) return;
    const fr = document.createElement('tr'); fr.className = 'te-filters';
    const hh = Math.max(30, Math.round(hr.getBoundingClientRect().height) || 34);
    for (let i = 0; i < n; i++) {
      const th = document.createElement('th'); th.style.cssText = `top:${hh}px;padding:3px 4px;font-weight:400;background:var(--gray-50);`;
      if (hr.cells[i].style.display === 'none') th.style.display = 'none'; /*te-filters-hide*/ if (hr.cells[i].dataset && hr.cells[i].dataset.noexport) { fr.appendChild(th); continue; }
      const seen = new Set(); rowsOf().forEach(r => { const c = r.cells[i]; if (!c || (r.cells.length === 1)) return; const t = cellText(c); if (t && t.length <= 80 && seen.size < 5000) seen.add(t); });
      const opts = Array.from(seen).sort((a, b) => a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' })); colOpts[i] = new Set(opts.map(x => x.toLowerCase()));
      th.appendChild(buildMultiCombo([], opts, arr => { colSel[i] = arr; apply(); }, { placeholder: 'Filter…' }));
      fr.appendChild(th);
    }
    thead.appendChild(fr);
  }
  function restoreExtra() { const x = $('teExtra'), fb = document.querySelector('#dtrkFB'), ph = document.querySelector('#dtrkFBHome'); if (fb && ph && x.contains(fb)) ph.parentNode.insertBefore(fb, ph.nextSibling); if (x.dataset.rsm) { x.innerHTML = ''; x.dataset.rsm = ''; } x.style.display = 'none'; ov.dataset.src = ''; }
  function open(table, refresh) {
    if (featBlock('expand')) return;
    if (!refresh) { restoreExtra(); const fb = document.querySelector('#dtrkFB'); if (table.id === 'dtrkTable' && fb) { if (!document.querySelector('#dtrkFBHome')) { const ph = document.createElement('span'); ph.id = 'dtrkFBHome'; fb.parentNode.insertBefore(ph, fb); } $('teExtra').appendChild(fb); $('teExtra').style.display = ''; } ov.dataset.src = table.id || ''; }
    tbl = table.cloneNode(true); tbl.classList.remove('gd-click'); sel = []; colSel = {}; colOpts = {}; tbl.querySelectorAll('select').forEach(x => x.replaceWith(document.createTextNode(x.options[x.selectedIndex] ? x.options[x.selectedIndex].text : ''))); if (!table.dataset.keepInputs) tbl.querySelectorAll('input').forEach(x => x.replaceWith(document.createTextNode(x.type === 'checkbox' ? (x.checked ? '✔' : '') : x.value)));
    const title = (table.closest('.card') && table.closest('.card').querySelector('.card-title') || {}).textContent || document.querySelector('#topbarTitle').textContent;
    $('teTitle').textContent = '⤢ ' + title.trim().replace(/\s+/g, ' ').slice(0, 80);
    const hr = tbl.tHead && tbl.tHead.rows.length ? tbl.tHead.rows[tbl.tHead.rows.length - 1] : tbl.rows[0];
    $('teCol').innerHTML = '<option value="">All columns</option>' + (hr ? Array.from(hr.cells).map((c, i) => `<option value="${i}">${escapeHtml(cellText(c) || 'Column ' + (i + 1))}</option>`).join('') : '');
    $('teBody').innerHTML = ''; $('teBody').appendChild(tbl);
    buildColFilters(); sumBuild(); buildCombo(); apply(); ov.style.display = 'flex'; setTimeout(sumLayout, 60); setTimeout(sumLayout, 400);
  }
  $('teCol').addEventListener('change', () => { sel = []; buildCombo(); apply(); });
  $('teBody').addEventListener('scroll', () => sumLayout()); window.addEventListener('resize', () => setTimeout(sumLayout, 50));
  $('teSumToggle').addEventListener('click', () => sumSetOn(!sumOn()));
  ov.querySelectorAll('.te-sa').forEach(b => b.addEventListener('click', () => { if (b.dataset.op) sumSetOn(true); sumAll(b.dataset.op); }));
  ov.addEventListener('dblclick', e => { const td = e.target.closest && e.target.closest('td[data-loc]'); if (td && typeof dtrk_showCell === 'function') dtrk_showCell(td.dataset.loc, td.dataset.day); });
  window.tableExpandRefresh = id => { if (ov.style.display === 'flex' && ov.dataset.src === id) { const t = document.getElementById(id); if (t) open(t, true); } };
  $('teClose').addEventListener('click', () => { restoreExtra(); $('teSumBar').style.display = 'none'; ov.style.display = 'none'; $('teBody').innerHTML = ''; tbl = null; });
  document.addEventListener('keydown', e => { const mm = document.querySelector('#wMailModal'); if (e.key === 'Escape' && ov.style.display === 'flex' && document.querySelector('#gdModal').style.display !== 'flex' && !(mm && mm.style.display === 'flex') && !(document.querySelector('#fdTripModal') && document.querySelector('#fdTripModal').style.display === 'flex')) $('teClose').click(); });
  $('teExcel').addEventListener('click', () => {
    if (!tbl || typeof XLSX === 'undefined') return;
    const hrs = tbl.tHead ? Array.from(tbl.tHead.rows).filter(r => !r.classList.contains('te-filters')) : [];
    const hr = hrs.length ? hrs[hrs.length - 1] : tbl.rows[0];
    const nxI = nxOf(hr), aoa = [hr ? Array.from(hr.cells).filter((c, i) => !nxI.has(i)).map(cellText) : []].concat(rowsOf().filter(r => r.style.display !== 'none' && !(r.cells.length === 1 && r.cells[0].colSpan > 1)).map(r => Array.from(r.cells).filter((c, i) => !nxI.has(i)).map(c => { const t = cellText(c); return t !== '' && !isNaN(Number(t.replace(/,/g, ''))) && !/^0\d/.test(t) ? Number(t.replace(/,/g, '')) : t; })));
    { const sr = sumRowData(); if (sr) aoa.push(sr); }
    const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), 'List'); XLSX.writeFile(wb, `List_${new Date().toISOString().slice(0, 10)}.xlsx`);
  });
  function sumRowData() { if (!sumOn()) return null; const cs = sumCells(); let any = false; const hr = tbl.tHead.rows[0], nx = nxOf(hr), out = cs.map((td, i) => { if (nx.has(i)) return null; const op = td.dataset.op || ''; if (!op) return ''; any = true; return SUM_OPS.find(x => x[0] === op)[1].replace(/^\S+\s/, '') + ': ' + sumCalc(i, op); }).filter(v => v !== null); return any ? out : null; }
  /* what is currently displayed (visible rows only) — used by Email and Print */
  function tdata() {
    if (!tbl) return null;
    const hrs = tbl.tHead ? Array.from(tbl.tHead.rows).filter(r => !r.classList.contains('te-filters')) : [];
    const hr = hrs.length ? hrs[hrs.length - 1] : tbl.rows[0];
    const nxI = nxOf(hr), headers = hr ? Array.from(hr.cells).filter((c, i) => !nxI.has(i)).map(cellText) : [];
    const val = c => { const t = cellText(c); return t !== '' && /^-?\d{1,3}(,\d{3})*(\.\d+)?$|^-?\d{1,9}(\.\d+)?$/.test(t) && !/^-?0\d/.test(t) ? Number(t.replace(/,/g, '')) : t; };
    const rows = rowsOf().filter(r => r.style.display !== 'none' && !(r.cells.length === 1 && r.cells[0].colSpan > 1)).map(r => Array.from(r.cells).filter((c, i) => !nxI.has(i)).map(val));
    const parts = [];
    if (sel.length) parts.push('Search: ' + sel.join(', ') + ($('teCol').value !== '' ? ' in ' + headers[parseInt($('teCol').value, 10)] : ''));
    Object.entries(colSel).forEach(([i, v]) => { if (v && v.length) parts.push((headers[i] || 'Column ' + (+i + 1)) + ': ' + v.join(', ')); });
    const nRows = rows.length; { const sr = sumRowData(); if (sr) rows.push(sr); }
    return { title: $('teTitle').textContent.replace(/^\s*⤢\s*/, '').trim() || 'List', headers, rows, note: `${nRows} row(s)` + (parts.length ? ' · Filter — ' + parts.join(' · ') : '') };
  }
  window.tableExpandData = tdata;
  $('teEmail').addEventListener('click', () => { const d = tdata(); if (!d || !d.rows.length) { $('teCount').textContent = '⚠ No rows are displayed — nothing to email.'; return; } wMail_open('te'); });
  $('tePrint').addEventListener('click', () => { const d = tdata(); if (!d || !d.rows.length) { $('teCount').textContent = '⚠ No rows are displayed — nothing to print.'; return; } w_printTable(d.title, d.note, d.headers, d.rows); });
  // add a visible "Expand" bar above every table (scanned now and whenever the page changes)
  const barCss = document.createElement('style');
  barCss.textContent = '.tbl-expand-bar{display:flex;justify-content:flex-end;margin:2px 0 4px;} .tbl-expand-bar button{padding:2px 10px;font-size:12px;border-radius:6px;border:1px solid var(--border);background:var(--card);color:inherit;cursor:pointer;} .tbl-expand-bar button:hover{border-color:var(--brand);color:var(--brand);}';
  document.head.appendChild(barCss);
  function findRow(host) {   // nearest button row above the table inside the same card
    let node = host;
    for (let i = 0; i < 5 && node && node.parentElement; i++) {
      for (let sib = node.previousElementSibling; sib; sib = sib.previousElementSibling) {
        const rows = (sib.classList.contains('btn-row') ? [sib] : Array.from(sib.querySelectorAll('.btn-row'))).filter(r => !r.closest('[id$="Modal"],.modal,#tblExpandOverlay,#wFefoFilterPanel') && r.querySelector('button'));
        if (rows.length) return rows[rows.length - 1];
      }
      node = node.parentElement; if (node.classList.contains('card') || node.classList.contains('view')) break;
    }
    return null;
  }
  function scan() {
    document.querySelectorAll('.tbl-expand-inline').forEach(b => { if (b._host && !b._host.isConnected) { const bar = b.parentElement; b.remove(); if (bar && bar.classList.contains('tbl-expand-bar') && !bar.children.length) bar.remove(); } });   // the table was re-drawn — drop its old button
    document.querySelectorAll('table').forEach(t => {
      if (!ok(t)) return;
      const mdpB = t.closest('#mdpPickBody'); if (mdpB && t !== mdpB.querySelector('table')) return;
      const host = t.closest('.table-wrap') || t.parentElement; if (!host || !host.parentElement) return;
      if (host._teBtn && host._teBtn.isConnected) return;
      const special = host.id === 'wFefoResultsWrap' || (t.id === 'fefoResultsTable') ? (document.querySelector('#wFefoExportExcelBtn') || {}).parentElement : null;
      const row = special || findRow(host), bt = document.createElement('button');
      bt.type = 'button'; bt.className = 'secondary small tbl-expand-inline'; bt.textContent = '⤢ Expand'; bt.title = 'Open this list full screen with search';
      bt.addEventListener('click', () => { if (t.closest('#mdpPickBody') && window.mdpTable) { const d = window.mdpTable(); if (d && d.rows.length) { const tb = document.createElement('table'); tb.innerHTML = '<thead><tr>' + d.headers.map(h => '<th>' + escapeHtml(String(h)) + '</th>').join('') + '</tr></thead><tbody>' + d.rows.map(r => '<tr>' + r.map(v => '<td>' + escapeHtml(v == null ? '' : String(v)) + '</td>').join('') + '</tr>').join('') + '</tbody>'; tb.id = 'mdpPickAll'; tb.dataset.title = d.title; open(tb); } return; } const tt = host.querySelector('table'); if (tt) open(tt); });
      if (row) { const close = Array.from(row.querySelectorAll(':scope > button')).find(x => /close/i.test(x.id) || /^\s*[✖✕×x]\s*(close)?\s*$/i.test(x.textContent)); const sp = row.querySelector(':scope > .spacer'); if (close) row.insertBefore(bt, close); else if (sp) row.insertBefore(bt, sp); else row.appendChild(bt); }
      else { const bar = document.createElement('div'); bar.className = 'btn-row tbl-expand-bar'; bar.style.margin = '2px 0 6px'; bar.appendChild(bt); host.parentElement.insertBefore(bar, host); }
      host._teBtn = bt; bt._host = host;
    });
  }
  let st = null; const sched = () => { clearTimeout(st); st = setTimeout(scan, 150); };
  new MutationObserver(sched).observe(document.body, { childList: true, subtree: true });
  scan();
  window.tableExpandOpen = open;
})();

/* ---------- Row numbers (#) on every list — pure CSS counters, so exports/details are untouched and filtering renumbers ---------- */
(function installRowNumbers() {
  const css = document.createElement('style');
  css.textContent = `table.rn-on{counter-reset:rn;} table.rn-on tbody tr{counter-increment:rn;}
    table.rn-on tbody tr::before{content:counter(rn);display:table-cell;box-sizing:border-box;min-width:38px;padding:4px 8px;text-align:center;font-size:12px;color:var(--gray-500);border-bottom:1px solid var(--border);vertical-align:middle;font-variant-numeric:tabular-nums;}
    table.rn-on tfoot tr::before{content:"";display:table-cell;box-sizing:border-box;min-width:38px;border-top:inherit;}
    table.rn-on thead tr::before{content:"#";display:table-cell;box-sizing:border-box;min-width:38px;padding:8px 8px;text-align:center;font-weight:700;font-size:11px;position:sticky;top:0;z-index:6;background:var(--rn-bg,var(--gray-100));color:var(--rn-fg,var(--gray-700));border-bottom:1px solid var(--gray-300);}
    table.rn-on tbody tr.rn-skip::before{content:"";} table.rn-on thead tr.te-filters::before{content:"";background:var(--gray-50);top:34px;} #tblExpandOverlay .te-filters .mcombo{min-width:110px;} #tblExpandOverlay .te-filters .mc-input{font-size:12px;} #dtrkDetailModal,#attModal,#wMailModal,#expEmailModal,#dtrkEmailModal,#userFormModal{z-index:100003 !important;} #gdModal{z-index:100005 !important;}
    @media print{table.rn-on tbody tr::before{color:#555;}}`;
  document.head.appendChild(css);
  const SKIP = new Set(['inlineEditTable']);
  const eligible = t => !SKIP.has(t.id) && !t.classList.contains('map-table') && !t.classList.contains('no-rn') && !t.closest('#gdModal') && t.tHead && t.tHead.rows.length;
  function scanRn() {
    document.querySelectorAll('table').forEach(t => {
      if (!eligible(t)) return;
      const th = t.tHead.rows[0].cells[0];
      if (th) { const cs = getComputedStyle(th); if (cs.backgroundColor && cs.backgroundColor !== 'rgba(0, 0, 0, 0)') { t.style.setProperty('--rn-bg', cs.backgroundColor); t.style.setProperty('--rn-fg', cs.color); } }
      if (!t.classList.contains('rn-on')) t.classList.add('rn-on');
    });
  }
  let h = null; const sched = () => { clearTimeout(h); h = setTimeout(scanRn, 200); };
  new MutationObserver(sched).observe(document.body, { childList: true, subtree: true });
  scanRn();
})();

function w_initUomListPicker() {
  const host = document.querySelector('[data-list-picker="w-uom"]');
  if (!host || wUomState.picker) return;
  wUomState.picker = createListPicker(host, {
    getSiteUrl: () => getGlobalSiteUrl(), getToken: () => getGlobalAccessToken(), initialValue: wUomState.listName || '',
    onChange: wUom_onList,
  });
  try { const saved = localStorage.getItem(LS_BASE + '_wuom_list') || UOM_CONV_DEFAULT.list; if (saved) { wUomState.listName = saved; wUomState.source = 'list'; wUomState.picker.setValue(saved); wUom_loadFromList().catch(() => {}); } } catch (e) {}
}
$('wUomLoadBtn').addEventListener('click', () => wUom_loadFromList());

/* Request builder — converts every order row to Pcs when UOM conversion is active */
function wFefo_buildRequests() {
  const SKU_COL = wFefoState.fileMapping.sku, UOM_COL = wFefoState.fileMapping.uom, QTY_COL = wFefoState.fileMapping.qty;
  const conv = wUom_active();
  const newAcc = () => ({ qty: 0, origMap: new Map(), missing: [] });
  const addRow = (acc, r) => {
    const n = u_toNumber(r[QTY_COL]); if (n === null) return;
    if (!conv) { acc.qty += n; return; }
    const uom = String(r[UOM_COL] ?? '').trim() || '(blank)';
    acc.origMap.set(uom, (acc.origMap.get(uom) || 0) + n);
    const fac = wUom_factor(r[SKU_COL], r[UOM_COL]);
    if (fac == null) { const m = `${r[SKU_COL] ?? '(blank)'}/${uom} ${wUom_has(r[SKU_COL])}`; if (!acc.missing.includes(m) && acc.missing.length < 5) acc.missing.push(m); return; }
    acc.qty += n * fac;
  };
  const fin = acc => ({ qty: wUomRound(acc.qty), origDisplay: conv ? Array.from(acc.origMap).map(([u, q]) => `${u_formatNumber(q)} ${u}`).join(' + ') : '', convMissing: acc.missing });
  const requests = [];
  if (warehouseState.groupByFields.length) {
    for (const g of w_computeGroups()) {
      const first = g.rows[0], acc = newAcc();
      for (const r of g.rows) addRow(acc, r);
      const groupValues = {}; warehouseState.groupByFields.forEach(f => { groupValues[f.column] = first[f.column]; });
      requests.push({ groupKey: g.key, groupDisplay: g.displayKey, groupValues, sku: first[SKU_COL], uom: conv ? 'Pcs' : first[UOM_COL], sourceRowCount: g.count, ...fin(acc) });
    }
  } else {
    const map = new Map();
    for (const r of warehouseState.parsedRows) {
      const sku = r[SKU_COL], uom = r[UOM_COL];
      const key = String(sku || '').trim().toLowerCase();
      if (!map.has(key)) map.set(key, { sku, uom, acc: newAcc(), count: 0 });
      const b = map.get(key); addRow(b.acc, r); b.count++;
    }
    for (const [key, b] of map) {
      requests.push({ groupKey: key, groupDisplay: `${b.sku || '(empty)'}`, groupValues: {}, sku: b.sku, uom: conv ? 'Pcs' : b.uom, sourceRowCount: b.count, ...fin(b.acc) });
    }
  }
  return { requests };
}
/* Allocation wrapper: requests whose rows have no UOM factor are reported as NO UOM */
function wFefo_allocate(requests) {
  const noUom = [], ok = [];
  requests.forEach(r => (r.convMissing && r.convMissing.length && !r.qty) ? noUom.push(r) : ok.push(r));
  const core = wFefo_allocateCore(ok);
  core.results.forEach(r => { if (r.convMissing && r.convMissing.length) r.statusNote = (r.statusNote ? r.statusNote + ' · ' : '') + 'Skipped (no UOM factor): ' + r.convMissing.join(', '); });
  noUom.forEach(r => {
    core.results.push({ ...r, batchCode: '', locationCode: '', prodDate: null, expiryDate: null, qtyAllocated: 0, qtyRemaining: 0, status: 'NO UOM', statusKey: 'nobatch',
      statusNote: 'No UOM conversion factor for: ' + r.convMissing.join(', '), isFirstOfSplit: true, isSplit: false, splitIndex: 1, splitTotal: 1 });
    core.stats.nobatch++; core.stats.totalRows++;
  });
  return core;
}

/* ---------- Consolidated picking list ---------- */
/* item description: the order file's own description column first; the UOM table's text only when it is a real description (not a unit code such as CT / PC / OT) */
function wPick_desc(r) {
  try {
    const gv = r.groupValues || {}; const k = Object.keys(gv).find(x => /desc/i.test(x) && String(gv[x] || '').trim()); if (k) return String(gv[k]).trim();
    const u = String(wUom_desc(r.sku) || '').trim(); return /^(PC|PCS|CT|CTN|CON|OT|BT|PLT|CRATE|EA)$/i.test(u) ? '' : u;
  } catch (e) { return ''; }
}
function wPick_build(unit) {
  const src = wFefo_getVisibleResults().filter(r => r.batchCode && Number(r.qtyAllocated) > 0);
  const map = new Map(); let noFactor = 0;
  for (const r of src) {
    let pcs = Number(r.qtyAllocated);
    if (!wFefoState.resultsUomOn) { const fac = wUom_factor(r.sku, r.uom); if (fac == null) { noFactor++; continue; } pcs *= fac; }
    const key = [r.locationCode, r.rackCode, r.storageLocation, r.pltRack, r.pltPos, r.sku, r.batchCode, r.expiryDate].map(v => String(v ?? '')).join('\u0001');
    let e = map.get(key);
    if (!e) { e = { loc: r.locationCode || '', rc: r.rackCode || '', sl: r.storageLocation || '', rk: r.pltRack || '', ps: r.pltPos || '', sku: r.sku, desc: wPick_desc(r), batch: r.batchCode, exp: r.expiryDate, pcs: 0, groups: new Set() }; map.set(key, e); }
    e.pcs += pcs; e.groups.add(r.groupKey);
  }
  const rows = Array.from(map.values()).sort((a, b) => String(a.loc).localeCompare(String(b.loc)) || String(a.sku).localeCompare(String(b.sku), undefined, { numeric: true }) || (new Date(a.exp) - new Date(b.exp)) || String(a.batch).localeCompare(String(b.batch)));
  rows.forEach(e => {
    const { carton, pallet, cartonUom } = wUom_units(e.sku); let rem = wUomRound(e.pcs); e.pcs = rem; e.pallets = 0; e.cartons = 0; e.note = [];
    e.cartonPcs = carton; e.palletPcs = pallet;
    if (unit === 'pallet') { if (pallet > 0) { e.pallets = Math.floor(rem / pallet + 1e-9); rem = wUomRound(rem - e.pallets * pallet); } else e.note.push('no pallet factor'); }
    if (carton > 0) { e.cartons = Math.floor(rem / carton + 1e-9); rem = wUomRound(rem - e.cartons * carton); if (cartonUom === 'ot') e.note.push('carton = OT'); } else e.note.push('no carton factor');
    e.loose = rem; e.groupCount = e.groups.size;
  });
  return { rows, noFactor };
}
function wPick_q() { return String((document.getElementById('wPickSearch') || {}).value || '').trim().toLowerCase().split(/\s+/).filter(Boolean); }
function wPick_table(unit, all) {
  const B0 = wPick_build(unit), noFactor = B0.noFactor, pal = unit === 'pallet', q = all ? [] : wPick_q();
  const rows = !q.length ? B0.rows : B0.rows.filter(e => { const hay = [e.loc, e.rc, e.sl, e.rk, e.ps, e.sku, e.desc, e.batch, e.exp, (e.note || []).join(' ')].join(' ').toLowerCase(); return q.every(t => hay.includes(t)); });
  const fmtDate = d => { if (!d) return ''; const dt = new Date(d); return isNaN(dt.getTime()) ? String(d) : dt.toISOString().slice(0, 10); };
  const headers = ['Location_Code', 'Rack_Code', 'Storage_Location', 'PLT_Rack_Nr', 'PLT_Position', 'SKU', 'Item_Description', 'Batch_Code', 'Expiry_Date', 'Total Pcs', ...(pal ? ['Pallets'] : []), 'Cartons', 'Loose Pcs', 'Pcs / Carton', ...(pal ? ['Pcs / Pallet'] : []), 'Order Groups', 'Note'];
  const data = rows.map(e => [e.loc, e.rc, e.sl, e.rk, e.ps, e.sku, e.desc || '', e.batch, fmtDate(e.exp), e.pcs, ...(pal ? [e.pallets] : []), e.cartons, e.loose, e.cartonPcs ?? '', ...(pal ? [e.palletPcs ?? ''] : []), e.groupCount, e.note.join(', ')]);
  const sum = i => data.reduce((t, r) => t + (Number(r[i]) || 0), 0);
  const totals = ['TOTAL', '', '', '', '', '', '', '', '', sum(9), ...(pal ? [sum(10)] : []), sum(pal ? 11 : 10), sum(pal ? 12 : 11), '', ...(pal ? [''] : []), '', ''];
  return { headers, data, totals, noFactor, rows };
}
/* tick boxes of the Consolidated Picking List: the lines that are NOT ticked are remembered here (new lines are ticked by default); Send to mobile picking / Deduct from stock use only the ticked lines that are visible */
const wPickOff = new Set(), wPick_key = e => [e.loc, e.rc, e.sl, e.rk, e.ps, e.sku, e.batch, e.exp].map(v => String(v ?? '')).join('¦');
function wPick_cbs(vis) { return [...document.querySelectorAll('#wPickBody tr[data-pk]')].filter(tr => !vis || tr.style.display !== 'none').map(tr => ({ tr, cb: tr.querySelector('.wpk-cb') })).filter(x => x.cb); }
function wPick_selSync() { const all = wPick_cbs(true), n = all.filter(x => x.cb.checked).length, h = document.querySelector('#wPickAll'); if (h) { h.checked = !!all.length && n === all.length; h.indeterminate = n > 0 && n < all.length; }
  const info = document.querySelector('#wPickSelInfo'); if (info) info.textContent = '☑ ' + n + ' of ' + all.length + ' line(s) selected' + (all.length < wPick_cbs(false).length ? ' (filtered rows only)' : ''); ['wPickMobBtn', 'wPickDedBtn'].forEach(id => { const b = document.querySelector('#' + id); if (!b) return; if (!b.dataset.t0) b.dataset.t0 = b.textContent.replace(/\s*\(\d+\)$/, ''); b.textContent = b.dataset.t0 + ' (' + n + ')'; }); }
function wPick_selSet(on) { wPick_cbs(true).forEach(x => { x.cb.checked = on; const k = x.tr.dataset.pk; if (on) wPickOff.delete(k); else wPickOff.add(k); }); wPick_selSync(); }
function wPick_selBar() { if (document.querySelector('#wPickSelBar')) return; const inf = document.querySelector('#wPickInfo'); if (!inf || !inf.parentNode) return; inf.insertAdjacentHTML('afterend', '<div id="wPickSelBar" style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin:6px 0"><button type="button" class="ghost small" id="wPickSelAll">☑ Select all</button><button type="button" class="ghost small" id="wPickSelNone">☐ Unselect all</button><button type="button" class="secondary small" id="wPickDraftBtn" title="Save the ticked lines as a DRAFT plan — nothing is posted; recall it later and post it after the picking is confirmed">💾 Save draft plan</button><button type="button" class="ghost small" id="wPickRecallBtn" title="Open the saved draft plans">📂 Recall draft</button><span id="wPickSelInfo" class="text-sm"></span><span class="text-sm" style="opacity:.75">Send to mobile picking / Deduct from stock use only the ticked lines.</span></div>'); }
document.addEventListener('click', e => { if (e.target.closest('#wPickSelAll')) wPick_selSet(true); else if (e.target.closest('#wPickSelNone')) wPick_selSet(false); });
document.addEventListener('change', e => { const t = e.target; if (!t || !t.classList) return; if (t.id === 'wPickAll') wPick_selSet(t.checked); else if (t.classList.contains('wpk-cb')) { const tr = t.closest('tr'); if (tr && tr.dataset.pk) { if (t.checked) wPickOff.delete(tr.dataset.pk); else wPickOff.add(tr.dataset.pk); } wPick_selSync(); } });
document.addEventListener('orbfr-applied', () => { try { wPick_selSync(); } catch (e) { } });
function wPick_render() {
  if (!wUomState.table.size) { $('wPickInfo').textContent = '⚠ Load the UOM file first — Cartons / Pallets need the conversion factors.'; $('wPickHead').innerHTML = ''; $('wPickBody').innerHTML = ''; return; }
  const unit = $('wPickUnit').value, t = wPick_table(unit);
  const fmt = v => (typeof v === 'number') ? v.toLocaleString(undefined, { maximumFractionDigits: 6 }) : escapeHtml(String(v ?? ''));
  wPick_selBar(); $('wPickHead').innerHTML = '<tr><th style="width:28px"><input type="checkbox" id="wPickAll" data-stc="pk" title="Select / unselect all visible lines"></th>' + t.headers.map(h => `<th>${escapeHtml(h)}</th>`).join('') + '</tr>';
  let nearN = 0;
  $('wPickBody').innerHTML = t.data.map((r, ri) => { const xf = wExp_flag(t.rows[ri] && t.rows[ri].exp); if (xf) nearN++; const pk = wPick_key(t.rows[ri]); return `<tr class="${xf ? 'exp-row-near' : ''}" data-pk="${escapeHtml(pk)}"><td><input type="checkbox" class="wpk-cb" data-stc="pk"${wPickOff.has(pk) ? '' : ' checked'}></td>${r.map((v, i) => { const xc = xf && (i === 5 || i === 8) ? (xf.expired ? 'exp-expired' : 'exp-near') : ''; const tag = xf && i === 8 ? `<span class="exp-tag ${xf.expired ? 'exp' : ''}">${escapeHtml(xf.label)}</span>` : ''; return `<td class="${typeof v === 'number' ? 'fefo-num' : ''} ${xc}">${fmt(v)}${tag}</td>`; }).join('')}</tr>`; }).join('') +
    (t.data.length ? `<tr style="font-weight:700;background:var(--gray-100);"><td></td>${t.totals.map(v => `<td class="${typeof v === 'number' ? 'fefo-num' : ''}">${fmt(v)}</td>`).join('')}</tr>` : '');
  const scope = (wFefo_getFilterSummary() ? ' (visible/filtered rows only)' : '') + (wPick_q().length ? ' · search active' : '');
  $('wPickInfo').textContent = `${t.data.length} picking line(s) consolidated by Location + SKU + Batch across all order groups${scope}.` + (nearN ? ` ⏳ ${nearN} line(s) expire within ${wExp_limit()} days (highlighted).` : '') + (t.noFactor ? ` ⚠ ${t.noFactor} allocation row(s) skipped: no UOM factor.` : ''); wPick_selSync();
}
$('wFefoPickBtn').addEventListener('click', () => { if (!wFefoState.results.length) return; $('wPickCard').style.display = 'block'; wPick_render(); $('wPickCard').scrollIntoView({ behavior: 'smooth', block: 'start' }); });
$('wPickUnit').addEventListener('change', wPick_render);
{ const sb = $('wPickSearch'); if (sb) sb.addEventListener('input', wPick_render); }
$('wPickCloseBtn').addEventListener('click', () => { $('wPickCard').style.display = 'none'; });
/* ---------- Share FEFO list / Picking list by email ---------- */
const wMail = { src: 'fefo' };
function wMail_data() {
  if (wMail.src === 'loc') {
    const m = wLoc_model(); if (!m || !m.rows.length) throw new Error('Open Stock by Location first.');
    return { title: 'Stock Availability by Location (Pcs)', sheet: 'Stock by Location', headers: wLoc_head(m),
      rows: m.rows.map(r => wLoc_arr(m, r)), totalRow: false,
      note: (m.hasDemand ? 'Order demand vs stock' : 'All SKUs') + ' · ' + (wFefoState.locSel.length ? 'Locations: ' + wFefoState.locSel.join(', ') : 'All locations') };
  }
  if (wMail.src === 'ext') {
    const t = window.extMailData && window.extMailData(); if (!t || !t.rows.length) throw new Error('Nothing to email.');
    return { title: t.title, sheet: t.sheet || 'List', headers: t.headers, rows: t.rows, totalRow: false, note: t.note, html: t.html, raw: t.raw, xl: t.xl, images: t.images || null };
  }
  if (wMail.src === 'te') {
    const t = window.tableExpandData && window.tableExpandData(); if (!t || !t.rows.length) throw new Error('No rows are displayed in the expanded list.');
    return { title: t.title, sheet: 'List', headers: t.headers, rows: t.rows, totalRow: false, note: t.note };
  }
  if (wMail.src === 'grb') {
    const t = wGRB_table(); if (!t.data.length) throw new Error('The Good Return balance list is empty.');
    return { title: 'Good Return Balance', sheet: 'Good Return Balance', headers: t.headers, rows: t.data.concat([t.totals]), totalRow: true, note: t.note };
  }
  if (wMail.src === 'pick') {
    if (!wUomState.table.size) throw new Error('Load the UOM file first.');
    const t = wPick_table($('wPickUnit').value);
    if (!t.data.length) throw new Error('The picking list is empty.');
    return { title: 'Consolidated Picking List', sheet: 'Picking List', headers: t.headers, rows: t.data.concat([t.totals]), totalRow: true, note: $('wPickInfo').textContent };
  }
  if (!wFefoState.results.length) throw new Error('Run Lookup Batch (FEFO) first.');
  const d = wFefo_buildTableData(); if (!d.rows.length) throw new Error('No rows match the current filter.');
  const loc = wFefoState.locSel && wFefoState.locSel.length ? ' · Locations: ' + wFefoState.locSel.join(', ') : '';
  const f = wFefo_getFilterSummary();
  return { title: 'FEFO Batch Allocation', sheet: 'FEFO Allocation', headers: d.headers, rows: d.rows, totalRow: false, note: `${d.rows.length} row(s)` + (f ? ' · Filter: ' + f : '') + loc };
}
/* ---- the one professional e-mail layout used by every "share by email" (tables, expanded lists, pages without their own design) ---- */
window.orbCellText = c => { let t; try { t = c.offsetParent !== null && c.innerText != null ? c.innerText : c.textContent; } catch (e) { t = c.textContent; } return String(t || '').replace(/\s+/g, ' ').trim(); };
function orbMailShell(o) {
  const F = 'font-family:Segoe UI,Calibri,Arial,sans-serif;', E = escapeHtml, when = new Date().toLocaleString('en-GB', { day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' });
  const chips = (o.chips || []).filter(Boolean).map(c => `<span style="display:inline-block;margin:0 6px 6px 0;padding:3px 10px;border:1px solid #cfe3ee;background:#f0f9ff;color:#0c4a6e;border-radius:12px;font-size:11.5px;${F}">${E(c)}</span>`).join('');
  return `<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse;background:#eef2f7;"><tr><td align="center" style="padding:18px 10px;"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:${o.width || 980}px;width:100%;border-collapse:collapse;background:#ffffff;border:1px solid #dbe3ec;">` +
    `<tr><td bgcolor="#0f2a47" style="background:#0f2a47;background-image:linear-gradient(120deg,#0f2a47,#0e7490);padding:22px 26px;${F}"><div style="font-size:11px;letter-spacing:1.6px;color:#7dd3fc;font-weight:600;">NFPC · ORBIT${o.area ? ' · ' + E(String(o.area).toUpperCase()) : ''}</div><div style="font-size:22px;font-weight:700;color:#ffffff;margin-top:5px;line-height:1.25;">${E(o.title)}</div>${o.sub ? `<div style="font-size:12.5px;color:#cbd5e1;margin-top:5px;">${E(o.sub)}</div>` : ''}</td></tr>` +
    `<tr><td height="3" style="height:3px;line-height:3px;font-size:0;background:#0e7490;">&nbsp;</td></tr>` +
    (o.msg ? `<tr><td style="padding:16px 26px 0;${F}"><div style="border-left:4px solid #0e7490;background:#f0f9ff;padding:10px 14px;font-size:13px;color:#0f172a;line-height:1.5;white-space:pre-wrap;">${E(o.msg)}</div></td></tr>` : '') +
    (chips ? `<tr><td style="padding:16px 26px 0;${F}">${chips}</td></tr>` : '') +
    `<tr><td style="padding:12px 26px 22px;${F}">${o.inner}</td></tr>` +
    `<tr><td bgcolor="#f8fafc" style="background:#f8fafc;border-top:1px solid #e2e8f0;padding:13px 26px;${F}font-size:11px;color:#64748b;line-height:1.5;">${o.foot ? E(o.foot) + '<br>' : ''}Prepared by ORBIT · ${E(when)}. Figures reflect the data shown on screen at that moment.</td></tr></table></td></tr></table>`;
}
function orbMailTbl(headers, rows, o) {
  o = o || {}; const F = 'font-family:Segoe UI,Calibri,Arial,sans-serif;', maxRows = o.maxRows || 300, nc = headers.length, wide = nc > 14, mid = nc > 8, fs = wide ? 10.5 : mid ? 11.5 : 12.5, pad = wide ? '4px 5px' : mid ? '6px 8px' : '8px 11px';
  const isN = v => typeof v === 'number' || (typeof v === 'string' && /^-?[\d,]+(\.\d+)?%?$/.test(v.trim()) && v.trim() !== '');
  const fmt = v => typeof v === 'number' ? v.toLocaleString(undefined, { maximumFractionDigits: 6 }) : escapeHtml(String(v ?? ''));
  const body = rows.slice(0, maxRows), cut = rows.length - body.length;
  const numCol = headers.map((h, ci) => { const vs = body.map(r => r[ci]).filter(v => v !== '' && v != null); return vs.length > 0 && vs.filter(isN).length / vs.length > .8; });
  const th = c => `padding:${pad};background:#0f2a47;color:#ffffff;font-size:${wide ? 9.5 : 10.5}px;font-weight:700;letter-spacing:.4px;text-transform:uppercase;border:1px solid #1e3a5f;vertical-align:bottom;text-align:${numCol[c] ? 'right' : 'left'};`;
  const trs = body.map((r, i) => { const tot = o.totalRow && i === rows.length - 1, bg = tot ? '#e2e8f0' : (i % 2 ? '#f8fafc' : '#ffffff'); return `<tr>${r.map((v, ci) => `<td style="padding:${pad};font-size:${fs}px;color:#0f172a;background:${bg};border-bottom:1px solid #e5eaf1;${tot ? 'font-weight:700;border-top:2px solid #0f2a47;' : ''}${numCol[ci] ? 'text-align:right;' : ''}${wide ? 'white-space:nowrap;' : ''}">${fmt(v)}</td>`).join('')}</tr>`; }).join('');
  return { cut, shown: body.length, wide, mid, html: `<table role="presentation" cellpadding="0" cellspacing="0" style="border-collapse:collapse;width:100%;${F}"><thead><tr>${headers.map((h, ci) => `<th style="${th(ci)}">${escapeHtml(h)}</th>`).join('')}</tr></thead><tbody>${trs}</tbody></table>` +
    (cut > 0 ? `<div style="margin-top:12px;padding:9px 12px;background:#fffbeb;border:1px solid #fde68a;color:#92400e;font-size:12px;${F}">+ ${cut.toLocaleString()} more row(s) not shown here${o.att ? ' — they are in the attached Excel file.' : '.'}</div>` : '') };
}
function wMail_html(d, maxRows, msg) {
  if (d.html && d.raw) return (msg ? `<p style="font-family:Segoe UI,Arial,sans-serif;white-space:pre-wrap;">${escapeHtml(msg)}</p>` : '') + d.html;
  const att = (typeof $ === 'function' && $('wMailAttach') && $('wMailAttach').checked);
  if (d.html) return orbMailShell({ title: d.title, sub: d.note, msg, inner: d.html, width: 1000 });
  const T = orbMailTbl(d.headers, d.rows, { maxRows, totalRow: d.totalRow, att });
  return orbMailShell({ title: d.title, sub: d.note, msg, inner: T.html, chips: [d.rows.length.toLocaleString() + ' row(s)' + (T.cut > 0 ? ' · first ' + T.shown.toLocaleString() + ' shown' : ''), d.sheet && d.sheet !== d.title && d.sheet !== 'List' ? d.sheet : ''], width: T.wide ? 1200 : T.mid ? 1000 : 860 });
}
function wMail_set(m, t) { const el = $('wMailStatus'); el.className = 'status-msg ' + t; el.textContent = m; }
function wMail_open(src) {
  if (featBlock('email')) return;
  wMail.src = src;
  let m = document.querySelector('#wMailModal');
  if (!m) {
    m = document.createElement('div'); m.id = 'wMailModal';
    m.style.cssText = 'display:none;position:fixed;inset:0;background:rgba(0,0,0,.5);z-index:2147483400;align-items:center;justify-content:center;padding:20px;';
    m.innerHTML = `<div class="card" style="max-width:640px;width:100%;max-height:92vh;overflow:auto;margin:0;">
      <div class="card-header"><div class="card-title" id="wMailTitle">📧 Share by email</div><button id="wMailClose" class="ghost small" type="button">✖ Close</button></div>
      <div class="form-grid">
        <div class="form-group"><label>To <span class="hint">— comma separated</span></label><input type="text" id="wMailTo" placeholder="name@company.com, name2@company.com" /></div>
        <div class="form-group"><label>Cc</label><input type="text" id="wMailCc" /></div>
        <div class="form-group"><label>Subject</label><input type="text" id="wMailSubject" /></div>
        <div class="form-group"><label>Message <span class="hint">— optional, shown above the table</span></label><textarea id="wMailMsg" rows="2"></textarea></div>
        <div class="form-group"><label>Rows shown in the email body</label><select id="wMailRows"><option value="100">First 100</option><option value="300" selected>First 300</option><option value="1000">First 1,000</option></select></div>
        <div class="form-group"><label style="display:inline-flex;align-items:center;gap:6px;"><input type="checkbox" id="wMailAttach" checked /> Attach the full list as Excel</label></div>
      </div>
      <div class="text-sm" style="color:var(--gray-500);margin:6px 0;">Uses exactly what is displayed (current filters and location selection). The browser cannot send mail by itself: you get an Outlook draft (.eml) with the table and Excel file ready to review and Send. Or copy the table and paste it into a new email.</div>
      <div id="wMailStatus" class="status-msg"></div>
      <div class="btn-row" style="margin-top:10px;"><button id="wMailSend" class="success" type="button">🚀 Send now</button><button id="wMailDraft" class="secondary" type="button">📨 Create Outlook draft (.eml)</button><button id="wMailCopy" class="ghost small" type="button">📋 Copy table</button></div></div>`;
    document.body.appendChild(m);
    m.addEventListener('click', e => { if (e.target === m || e.target.id === 'wMailClose') m.style.display = 'none'; });
    const bundle = () => { const d = wMail_data(), msg = $('wMailMsg').value.trim(); return { d, html: wMail_html(d, Number($('wMailRows').value) || 300, msg) }; };
    $('wMailDraft').addEventListener('click', async () => {
      try {
        const to = $('wMailTo').value.trim(); if (!to) { wMail_set('⚠ Enter at least one recipient in "To".', 'warn'); return; }
        const { d, html } = bundle(); const subject = $('wMailSubject').value.trim() || d.title; let attachment = null;
        const stamp = new Date().toISOString().slice(0, 10), base = d.title.replace(/\W+/g, '_');
        if ($('wMailAttach').checked) { if (d.xl) { wMail_set('Building the Excel file…', 'info'); attachment = { format: 'xlsx', fileName: `${base}_${stamp}.xlsx`, dataB64: await d.xl() }; } else { const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([d.headers, ...d.rows]), d.sheet); attachment = { format: 'xlsx', fileName: `${base}_${stamp}.xlsx`, dataB64: await roXlB64(wb, `${base}_${stamp}.xlsx`) }; } }
        const eml = expEmail_buildEml(html, subject, to, $('wMailCc').value.trim(), attachment, d.images);
        const url = URL.createObjectURL(new Blob([eml], { type: 'message/rfc822' })), name = `${base}_${stamp}.eml`;
        const a = document.createElement('a'); a.href = url; a.download = name; document.body.appendChild(a); a.click(); document.body.removeChild(a); setTimeout(() => URL.revokeObjectURL(url), 5000);
        wMail_set(`✅ Draft ${name} downloaded${attachment ? ' with ' + attachment.fileName + ' attached' : ''}. Double-click it to open in Outlook, review and Send.`, 'success');
        addActivity('email', `${d.title} email draft (${d.rows.length} rows)`);
      } catch (e) { wMail_set('✘ ' + e.message, 'error'); }
    });
    $('wMailSend').addEventListener('click', async () => {
      const btn = $('wMailSend'); if (btn.disabled) return;
      try {
        const to = $('wMailTo').value.trim(); if (!to) { wMail_set('⚠ Enter at least one recipient in "To".', 'warn'); return; }
        const { d, html } = bundle(); const subject = $('wMailSubject').value.trim() || d.title; let attachment = null;
        const stamp = new Date().toISOString().slice(0, 10), base = d.title.replace(/\W+/g, '_');
        if ($('wMailAttach').checked) { if (d.xl) { wMail_set('Building the Excel file…', 'info'); attachment = { fileName: `${base}_${stamp}.xlsx`, dataB64: await d.xl() }; } else { const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([d.headers, ...d.rows]), d.sheet); attachment = { fileName: `${base}_${stamp}.xlsx`, dataB64: await roXlB64(wb, `${base}_${stamp}.xlsx`) }; } }
        btn.disabled = true; wMail_set('Sending…', 'info');
        const how = await mailSend_send({ to, cc: $('wMailCc').value.trim(), subject, html, attachment, attachments: d.images || [] });
        wMail_set(`✅ ${d.title}: ${how}.`, 'success'); addActivity('email', `${d.title} e-mail sent to ${to} (${d.rows.length} rows)`);
        try { localStorage.setItem(LS_BASE + '_wmail_to', to); localStorage.setItem(LS_BASE + '_wmail_cc', $('wMailCc').value.trim()); } catch (e) {}
      } catch (e) { wMail_set('✘ ' + e.message, 'error'); } finally { btn.disabled = false; }
    });
    $('wMailCopy').addEventListener('click', async () => {
      try {
        const { d, html: html0 } = bundle(), html = (d.images || []).reduce((h, x) => h.split('cid:' + x.cid).join('data:' + (x.contentType || 'image/png') + ';base64,' + x.dataB64), html0), plain = html.replace(/<img[^>]*>/g, ' ').replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
        if (navigator.clipboard && window.ClipboardItem) await navigator.clipboard.write([new ClipboardItem({ 'text/html': new Blob([html], { type: 'text/html' }), 'text/plain': new Blob([plain], { type: 'text/plain' }) })]); else await navigator.clipboard.writeText(plain);
        wMail_set('✅ Copied. In Outlook choose New Email and paste (Ctrl+V).', 'success');
      } catch (e) { wMail_set('✘ ' + e.message, 'error'); }
    });
  }
  $('wMailSend').textContent = mailSend_label(); $('wMailTo').value = ''; $('wMailCc').value = '';
  try { $('wMailTo').value = localStorage.getItem(LS_BASE + '_wmail_to') || ''; $('wMailCc').value = localStorage.getItem(LS_BASE + '_wmail_cc') || ''; } catch (e) {}
  applyEmailDefaults($('wMailTo'), $('wMailCc'), true);
  let title = src === 'pick' ? 'Consolidated Picking List' : src === 'loc' ? 'Stock Availability by Location' : src === 'grb' ? 'Good Return Balance' : 'FEFO Batch Allocation';
  if (src === 'te' || src === 'ext') { try { title = wMail_data().title; } catch (e) { title = 'List'; } }
  $('wMailTitle').textContent = '📧 Share ' + title + ' by email';
  let subj = `${title} — ${new Date().toISOString().slice(0, 10)}`; if (src === 'ext') { try { const x = window.extMailData && window.extMailData(); if (x && x.subject) subj = x.subject; } catch (e) { } }
  $('wMailSubject').value = subj;
  wMail_set('', 'info'); m.style.display = 'flex';
}
$('wFefoEmailBtn').addEventListener('click', () => { if (!wFefoState.results.length) { wFefo_setStatus('Run Lookup Batch (FEFO) first, then share the list.', 'warn'); return; } wMail_open('fefo'); });
$('wPickEmailBtn').addEventListener('click', () => wMail_open('pick'));
$('wLocEmailBtn').addEventListener('click', () => wMail_open('loc'));
function wPick_stamp() { return new Date().toISOString().slice(0, 19).replace(/[:T]/g, '-'); }
function w_printTable(title, meta, headers, rows, totals, prefix) {
  if (featBlock('print')) return;
  const pf = prefix || (/picking/i.test(title) ? 'PL' : /deliver/i.test(title) ? 'DN' : 'RPT'), no = npDocNo(pf);
  npOpenPrint(npTableDoc({ title, sub: meta, no, prefix: pf, headers, rows, totals: totals || null }), title + ' ' + no);
  try { addActivity('export', `Printed ${title} (${no})`); } catch (e) {}
  return no;
}
$('wPickExcelBtn').addEventListener('click', () => {
  if (!wUomState.table.size) return;
  const t = wPick_table($('wPickUnit').value); if (!t.data.length) return;
  const ws = XLSX.utils.aoa_to_sheet([t.headers, ...t.data.map(r => r.map(xlCell)), t.totals]);
  ws['!cols'] = t.headers.map(h => ({ wch: h === 'Item_Description' ? 38 : Math.max(12, Math.min(28, String(h).length + 4)) }));
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'Picking List');
  XLSX.writeFile(wb, `Picking_List_${$('wPickUnit').value}s_${wPick_stamp()}.xlsx`);
  wFefo_setStatus(`✅ Picking list exported (${t.data.length} lines).`, 'success'); w_logToActivity(`Picking list Excel: ${t.data.length} lines`);
});
$('wPickCsvBtn').addEventListener('click', () => {
  if (!wUomState.table.size) return;
  const t = wPick_table($('wPickUnit').value); if (!t.data.length) return;
  const esc = v => { const s = String(v ?? ''); return /[",\n\r]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s; };
  const blob = new Blob(['\ufeff' + [t.headers, ...t.data, t.totals].map(r => r.map(esc).join(',')).join('\r\n')], { type: 'text/csv;charset=utf-8;' });
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = `Picking_List_${$('wPickUnit').value}s_${wPick_stamp()}.csv`;
  document.body.appendChild(a); a.click(); document.body.removeChild(a); URL.revokeObjectURL(a.href);
});
function wPick_doc(unit, t, no) { return npTableDoc({ title: 'Consolidated Picking List', no, prefix: 'PL', sub: `${unit === 'pallet' ? 'Pallets' : 'Cartons'} · batch list ${wFefoState.batchListName || '—'}`, headers: t.headers, rows: t.data, totals: t.totals, tick: 'Picked', landscape: plPfLoad('wpick').orient === 'landscape', sigs: ['Picked by', 'Checked by', 'Loaded by'], meta: [['Batch list', wFefoState.batchListName || '—'], ['Unit', unit === 'pallet' ? 'Pallets' : 'Cartons'], ['Lines', t.data.length]] }); }
$('wPickPrintBtn').addEventListener('click', () => {
  if (!wUomState.table.size) return;
  const unit = $('wPickUnit').value, t = wPick_table(unit); if (!t.data.length) return;
  const no = npDocNo('PL'); wFefoState.docNo = no;
  npOpenPrint(plPfApply(wPick_doc(unit, t, no), 'wpick'), 'Picking list ' + no);
  wFefo_setStatus(`🖨 Picking list ${no} opened in a new tab — the number is uploaded with the FEFO rows (map “Document_No” when uploading).`, 'success'); w_logToActivity(`Picking list ${no}`);
});


/* ---------- double-click: SKU → item inventory card · quantity → the data behind it ---------- */
(function () {
  const esc = s => escapeHtml(String(s == null ? '' : s)), nf = n => (n === '' || n == null || isNaN(n)) ? '' : Number(n).toLocaleString(undefined, { maximumFractionDigits: 6 });
  const same = (a, b) => !String(b || '').trim() || String(a || '').trim().toLowerCase() === String(b).trim().toLowerCase();
  function ov(title, html) {
    const o = document.createElement('div'); o.style.cssText = 'position:fixed;inset:0;z-index:10050;background:rgba(15,23,42,.55);display:flex;align-items:center;justify-content:center;padding:14px';
    o.innerHTML = `<div style="background:#fff;border-radius:12px;max-width:min(1250px,100%);width:100%;max-height:92vh;display:flex;flex-direction:column;box-shadow:0 20px 60px rgba(0,0,0,.35)"><div style="display:flex;align-items:center;gap:10px;padding:12px 16px;border-bottom:1px solid #e5e7eb"><h3 style="margin:0;flex:1;font-size:15px">${title}</h3><button type="button" class="secondary small" data-x>✕ Close</button></div><div style="padding:12px 16px;overflow:auto">${html}</div></div>`;
    o.addEventListener('click', e => { if (e.target === o || e.target.closest('[data-x]')) o.remove(); }); document.addEventListener('keydown', function k(e) { if (e.key === 'Escape') { o.remove(); document.removeEventListener('keydown', k); } }); document.body.appendChild(o); try { popTools(o); } catch (e) { } return o;
  }
  /* ✉ Email · 📊 Excel · 🖨 Print · ⤴ Share for any pop-up that shows tables (every table of the pop-up, each under its own heading) */
  function popTools(o) {
    const h = o.querySelector('h3'), cx = o.querySelector('[data-x]'); if (!h || !cx || o.querySelector('[data-pt]')) return; const title = () => h.textContent.replace(/\s+/g, ' ').trim();
    const heading = t => { for (let n = t; n && n !== o; n = n.parentElement) { let pv = n.previousElementSibling; while (pv) { if (!pv.querySelector('table,button,select,input') && pv.tagName !== 'TABLE') { const x = (pv.querySelector('b') || pv).textContent.replace(/\s+/g, ' ').trim(); if (x && x.length < 120) return x; } pv = pv.previousElementSibling; } } return ''; };
    const secs = () => [...o.querySelectorAll('table')].map((t, i) => { const rows = [...t.rows].map(r => [...r.cells].map(c => orbCellText(c))).filter(r => r.some(x => x !== '')); return { name: heading(t) || ('Table ' + (i + 1)), headers: rows.length ? rows[0] : [], rows: rows.slice(1) }; }).filter(x => x.headers.length);
    const wbk = S => { const wb = XLSX.utils.book_new(), used = new Set(); S.forEach((x, i) => { let n = (x.name.replace(/[\\/?*\[\]:]/g, ' ').trim() || 'Table ' + (i + 1)).slice(0, 28); let k = n, j = 2; while (used.has(k.toLowerCase())) k = n.slice(0, 26) + ' ' + j++; used.add(k.toLowerCase()); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([x.headers, ...x.rows]), k); }); return wb; };
    const E = x => escapeHtml(String(x == null ? '' : x)), body = S => `<h2 style="font:700 16px Arial;margin:0 0 4px">${E(title())}</h2><div style="font:11px Arial;color:#666;margin-bottom:8px">${E(new Date().toLocaleString())}</div>` + S.map(x => `<div style="font:700 12px Arial;margin:14px 0 4px">${E(x.name)}</div><table style="border-collapse:collapse;font:12px Arial;width:100%"><thead><tr>${x.headers.map(c => `<th style="text-align:left;padding:4px 7px;border:1px solid #999;background:#eef2f7">${E(c)}</th>`).join('')}</tr></thead><tbody>${x.rows.map(r => `<tr>${r.map(c => `<td style="padding:3px 7px;border:1px solid #bbb">${E(c)}</td>`).join('')}</tr>`).join('')}</tbody></table>`).join('');
    const file = () => title().replace(/[^A-Za-z0-9]+/g, '_').replace(/^_|_$/g, '').slice(0, 60) || 'List';
    const act = async k => { const S = secs(); if (!S.length || !S.some(x => x.rows.length)) { try { sectionToast('Nothing to ' + k + '.', 'warn'); } catch (e) { } return; }
      if (k === 'excel') { XLSX.writeFile(wbk(S), file() + '.xlsx'); try { addActivity('export', title()); } catch (e) { } }
      else if (k === 'print') { const html = '<!doctype html><meta charset="utf-8"><title>' + E(title()) + '</title><body style="margin:18px">' + body(S) + '</body>'; if (typeof npOpenPrint === 'function') npOpenPrint(html, title()); else { const w = window.open('', '_blank'); if (w) { w.document.write(html); w.document.close(); w.print(); } } }
      else if (k === 'email') { const m = S.find(x => x.rows.length) || S[0]; window.extMailData = () => { const cu = window.extMailCustom && extMailCustom(); return Object.assign({ title: title(), subject: cu && cu.subject ? cu.subject : title() + ' — ' + new Date().toISOString().slice(0, 10), sheet: m.name.slice(0, 28), headers: m.headers, rows: m.rows, note: S.length > 1 ? S.length + ' tables' : '', html: S.length > 1 ? S.map(x => `<div style="font:700 13px Segoe UI,Calibri,Arial,sans-serif;color:#0f2a47;margin:18px 0 6px;">${E(x.name)}</div>` + orbMailTbl(x.headers, x.rows, { maxRows: 300, att: true }).html).join('') : undefined, xl: async () => roXlB64(wbk(S), file() + '.xlsx') }, cu ? Object.assign({ html: cu.html, raw: !!cu.html, note: '' }, cu.xl ? { xl: cu.xl } : {}) : {}); }; wMail_open('ext'); }
      else if (k === 'share') { const wb = wbk(S), buf = await roXlBuf(wb, file() + '.xlsx'), f = new File([buf], file() + '.xlsx', { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
        try { if (navigator.canShare && navigator.canShare({ files: [f] })) { await navigator.share({ files: [f], title: title() }); return; } } catch (e) { if (e && e.name === 'AbortError') return; }
        const tsv = S.map(x => x.name + '\n' + [x.headers, ...x.rows].map(r => r.join('\t')).join('\n')).join('\n\n'); try { await navigator.clipboard.writeText(title() + '\n\n' + tsv); sectionToast('Copied — paste it into Teams, WhatsApp or e-mail.', 'success'); } catch (e) { sectionToast('Sharing is not available in this browser — use Excel or Email.', 'warn'); } } };
    /* one ☰ Actions button in a row under the title bar (right, under ✕ Close); it opens the standard ORBIT Actions menu (js/37) that lists the real buttons held in .tm-hid */
    const bar = document.createElement('div'); bar.dataset.pt = '1'; bar.style.cssText = 'display:flex;justify-content:flex-end;padding:8px 16px 0';
    bar.innerHTML = `<button type="button" class="secondary small ag-btn" data-acm="1" title="All actions of this list" aria-haspopup="true">☰ Actions ▾</button><div class="tm-hid" style="display:none">${[['email', '✉ Email'], ['excel', '📊 Excel'], ['print', '🖨 Print'], ['share', '⤴ Share']].map(([k, t]) => `<button type="button" data-ptk="${k}">${t}</button>`).join('')}</div>`;
    bar.addEventListener('click', e => { const b = e.target.closest('[data-ptk]'); if (b) { e.stopPropagation(); act(b.dataset.ptk); } });
    const hd = h.closest('.mdl-bar') || h.parentElement; hd.parentNode.insertBefore(bar, hd.nextSibling);
  }
  window.popTools = popTools;
  const tbl = (head, rows, numCols, foot) => `<div style="overflow:auto"><table class="fefo-table" style="width:100%;border-collapse:collapse;font-size:12px"><thead><tr>${head.map(h => `<th style="text-align:left;padding:5px 8px;background:#f1f5f9;position:sticky;top:0">${esc(h)}</th>`).join('')}</tr></thead><tbody>${rows.map(r => `<tr>${r.map((v, i) => `<td style="padding:4px 8px;border-top:1px solid #eef2f7;${numCols.includes(i) ? 'text-align:right;font-family:monospace' : ''}">${esc(v)}</td>`).join('')}</tr>`).join('')}${foot || ''}</tbody></table></div>`;
  /* ledger rows (batch list) that make up one allocation / picking line */
  function ledgerRows(r) {
    const arr = (wFefoState.batchIndex && wFefoState.batchIndex.get(String(r.sku || '').trim().toLowerCase())) || [];
    return arr.filter(b => String(b.batchCode) === String(r.batchCode) && same(b.locationCode, r.locationCode) && same(b.storageLocation, r.storageLocation) && same(b.pltRack, r.pltRack) && same(b.pltPos, r.pltPos));
  }
  function stockSource(r, alloc) {
    const L = ledgerRows(r), tot = L.reduce((a, b) => a + b.qty, 0);
    const rows = L.map(b => [b._id, String(b._date || '').slice(0, 10), b._type, b._ref, b.batchCode, b.rackCode, b.storageLocation, b.pltRack, b.pltPos, String(b.expiryDate || '').slice(0, 10), b._raw + (b._uom ? ' ' + b._uom : ''), nf(b.qty)]);
    ov(`📚 Stock source · <b>${esc(r.sku)}</b> · batch <b>${esc(r.batchCode)}</b>`, `<div class="text-sm" style="margin-bottom:8px">${alloc != null ? `Quantity <b>${nf(alloc)}</b> pcs is taken from ` : ''}${L.length} row(s) of the batch list (SKUs_Movements_Batch_tbl) — available <b>${nf(tot)}</b> pcs.</div>` + (rows.length ? tbl(['ID', 'Trans date', 'Type', 'Ref_Nr', 'Batch_Code', 'Rack_Code', 'Storage_Location', 'PLT_Rack_Nr', 'PLT_Position', 'Expiry', 'Qty_Bal (as stored)', 'Qty (pcs)'], rows, [10, 11], `<tr style="font-weight:700;background:#f1f5f9"><td colspan="11">Total</td><td style="text-align:right;font-family:monospace;padding:4px 8px">${nf(tot)}</td></tr>`) : '<div class="text-sm">No batch-list rows found for this line.</div>'));
  }
  function orderSource(r) {
    const M = wFefoState.fileMapping || {}, SK = M.sku, QC = M.qty, UC = M.uom; let src = null, idxOf = new Map(); try { const g = (w_computeGroups() || []).find(x => x.key === r.groupKey); if (g) src = g.rows; } catch (e) { }
    if (!src && SK && String(r.groupKey) === String(r.sku || '').trim().toLowerCase()) src = (warehouseState.parsedRows || []).filter(x => String(x[SK] ?? '').trim().toLowerCase() === String(r.groupKey));
    if (!src || !src.length) { ov(`📄 Order lines · <b>${esc(r.sku)}</b>`, '<div class="text-sm">The order-file lines of this row are not available (re-run the allocation).</div>'); return; }
    (warehouseState.parsedRows || []).forEach((x, i) => idxOf.set(x, i + 1));
    const conv = (() => { try { return wUom_active(); } catch (e) { return false; } })(), cols = Object.keys(src[0] || {}).filter(k => !k.startsWith('_'));
    const pcs = x => { const n = u_toNumber(x[QC]); if (n === null) return ''; if (!conv) return n; const f = wUom_factor(x[SK], x[UC]); return f == null ? '' : wUomRound(n * f); };
    const tot = src.reduce((a, x) => a + (Number(pcs(x)) || 0), 0), file = (warehouseState.lastFile && (warehouseState.lastFile.name || warehouseState.lastFile)) || wFefoState.fileName || '';
    ov(`📄 Order plan lines · <b>${esc(r.sku)}</b> · ${esc(r.groupDisplay || '')}`,
      `<div class="text-sm" style="margin-bottom:8px">Lines of the uploaded plan${file ? ' <b>' + esc(typeof file === 'string' ? file : '') + '</b>' : ''} that make up this requirement: <b>${src.length}</b> line(s) = <b>${nf(tot)}</b> pcs${r.origDisplay ? ' (' + esc(r.origDisplay) + ')' : ''}${r.qtyAllocated != null ? ' · allocated to this pick line <b>' + nf(r.qtyAllocated) + '</b> pcs' : ''}${r.qtyRemaining ? ' · not covered <b>' + nf(r.qtyRemaining) + '</b>' : ''}.</div>` +
      tbl(['File row #'].concat(cols, [conv ? 'Qty (pcs)' : 'Qty']), src.map(x => [idxOf.get(x) || ''].concat(cols.map(c => x[c]), [pcs(x)])), [cols.length + 1], `<tr style="font-weight:700;background:#f1f5f9"><td colspan="${cols.length + 1}">Total</td><td style="text-align:right;font-family:monospace;padding:4px 8px">${nf(tot)}</td></tr>`));
  }
  function pickSource(e) {
    const k = x => [x.locationCode, x.rackCode, x.storageLocation, x.pltRack, x.pltPos, x.sku, x.batchCode, x.expiryDate].map(v => String(v ?? '')).join('\u0001');
    const key = [e.loc, e.rc, e.sl, e.rk, e.ps, e.sku, e.batch, e.exp].map(v => String(v ?? '')).join('\u0001');
    const A = wFefo_getVisibleResults().filter(r => r.batchCode && Number(r.qtyAllocated) > 0 && k(r) === key);
    const tot = A.reduce((a, r) => a + Number(r.qtyAllocated), 0);
    const L = ledgerRows({ sku: e.sku, batchCode: e.batch, locationCode: e.loc, storageLocation: e.sl, pltRack: e.rk, pltPos: e.ps });
    const ovl = ov(`📋 Picking line source · <b>${esc(e.sku)}</b> · batch <b>${esc(e.batch)}</b>`,
      `<div class="text-sm" style="margin:0 0 6px"><b>Order lines allocated to this pick line</b> (${A.length}) <span style="color:#64748b">— double-click a line to open the order plan lines (uploaded Excel) behind its quantity</span></div>` +
      tbl(['Order group', 'Requested', 'Allocated (pcs)', 'Status'], A.map(r => [r.groupDisplay, nf(r.qty) + (r.origDisplay ? ' · ' + r.origDisplay : ''), nf(r.qtyAllocated), r.status]), [1, 2], `<tr style="font-weight:700;background:#f1f5f9"><td>Total</td><td></td><td style="text-align:right;font-family:monospace;padding:4px 8px">${nf(tot)}</td><td></td></tr>`) +
      `<div class="text-sm" style="margin:14px 0 6px"><b>Stock rows it is taken from</b> (${L.length}) — batch list SKUs_Movements_Batch_tbl</div>` +
      (L.length ? tbl(['ID', 'Trans date', 'Type', 'Ref_Nr', 'Rack_Code', 'Storage_Location', 'PLT_Rack_Nr', 'PLT_Position', 'Qty (pcs)'], L.map(b => [b._id, String(b._date || '').slice(0, 10), b._type, b._ref, b.rackCode, b.storageLocation, b.pltRack, b.pltPos, nf(b.qty)]), [8]) : '<div class="text-sm">No batch-list rows found.</div>'))
    try { const t0 = ovl.querySelector('table'); if (t0) [...t0.tBodies[0].rows].slice(0, A.length).forEach((tr, i) => { tr.style.cursor = 'pointer'; tr.title = 'Double-click: the order plan lines behind this quantity'; tr.addEventListener('dblclick', ev => { ev.stopPropagation(); orderSource(A[i]); }); }); } catch (x) { }
  }
  const hd = td => { try { const th = td.closest('table').tHead.rows[0].cells[td.cellIndex]; return String(th ? th.textContent : '').trim().toLowerCase(); } catch (e) { return ''; } };
  const kindR = h => h === 'sku' ? 'sku' : /requested|ordered/.test(h) ? 'req' : /allocated/.test(h) ? 'alloc' : /remaining/.test(h) ? 'rem' : '';
  const kindP = h => h === 'sku' ? 'sku' : /^(total pcs|pallets|cartons|loose pcs)$/.test(h) ? 'qty' : '';
  document.addEventListener('dblclick', e => {
    const t = e.target; if (!t.closest || t.closest('input,button,select,textarea')) return;
    const rt = t.closest('#wFefoResultsBody td');
    if (rt && rt.parentElement.dataset.ri != null) {
      const r = wFefoState.filteredResults[+rt.parentElement.dataset.ri], c = kindR(hd(rt)); if (!r || !c) return; e.stopPropagation(); e.preventDefault(); try { window.getSelection().removeAllRanges(); } catch (x) { }
      if (c === 'sku') { if (window.STC && STC.itemCard) STC.itemCard(r.sku); } else if (c === 'req' || c === 'rem') orderSource(r); else if (r.batchCode) stockSource(r, r.qtyAllocated);
      return;
    }
    const pt = t.closest('#wPickBody td'); if (!pt || !pt.parentElement.parentElement) return;
    const tr = pt.parentElement, idx = tr.rowIndex - 1, unit = ($('wPickUnit') || {}).value; let T; try { T = wPick_table(unit); } catch (x) { return; } const e0 = T.rows[idx]; if (!e0) return;
    const c = kindP(hd(pt)); if (!c) return; e.stopPropagation(); e.preventDefault(); try { window.getSelection().removeAllRanges(); } catch (x) { }
    if (c === 'sku') { if (window.STC && STC.itemCard) STC.itemCard(e0.sku); } else pickSource(e0);
  }, true);
  document.addEventListener('mouseover', e => { const td = e.target.closest && e.target.closest('#wFefoResultsBody td, #wPickBody td'); if (!td) return; const inR = !!td.closest('#wFefoResultsBody'), k = inR ? kindR(hd(td)) : kindP(hd(td)); td.style.cursor = k ? 'pointer' : ''; if (k && !td.title) td.title = k === 'sku' ? 'Double-click: item inventory card' : 'Double-click: show the data behind this quantity'; });
})();

/* ---------- send the picking list to the mobile pickers, or deduct it from the stock ---------- */
(function () {
  const pad = n => String(n).padStart(2, '0'), nf = n => Number(n).toLocaleString(undefined, { maximumFractionDigits: 3 });
  const say = (t, bad) => { try { wFefo_setStatus(t, bad ? 'error' : 'success'); } catch (e) { } };
  const stampNow = () => { const d = new Date(), M = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'][d.getMonth()]; let h = d.getHours(); const ap = h >= 12 ? 'PM' : 'AM'; h = h % 12 || 12; return `${M} ${d.getDate()}, ${d.getFullYear()} ${h}:${pad(d.getMinutes())} ${ap}`; };
  function build(unit) {
    const T = wPick_table(unit, true), no = npDocNo('PL'), d = new Date(), ts = stampNow(), user = (typeof getCurrentUserValue === 'function' ? getCurrentUserValue() : '');
    const bad = [], rows = [], why = new Map(), cbs = wPick_cbs(true); if (!cbs.length) throw new Error('no list is shown'); const on = new Set(cbs.filter(x => x.cb.checked).map(x => x.tr.dataset.pk));
    T.rows.forEach((e, i) => {
      const pk0 = wPick_key(e); if (!(e.pcs > 0)) { why.set(pk0, 'quantity is 0'); return; } if (!on.has(pk0)) { why.set(pk0, 'not selected'); return; }
      const k = (typeof srkFind === 'function' && (srkFind(e.rc) || srkFind(e.loc))) || {}; const L = (wFefoState.batchIndex && wFefoState.batchIndex.get(String(e.sku).trim().toLowerCase()) || []).find(b => String(b.batchCode) === String(e.batch) && (!e.rk || b.pltRack === e.rk)) || {};
      const code = e.rc || e.loc || k.code || '', sto = e.sl || k.loc || '', r3 = e.rk || k.r3d || '', pos = Math.round(Number(String(e.ps || '').replace(/\D/g, ''))) || 0;
      const m = []; if (!String(code).trim()) m.push('rack code'); if (!String(sto).trim()) m.push('storage location'); if (!pos) m.push('pallet position');
      if (m.length) { bad.push('Line ' + (i + 1) + ' · ' + e.sku + ' / ' + e.batch + ': missing ' + m.join(', ')); why.set(pk0, 'missing ' + m.join(', ')); return; }
      const dt = x => { if (!x) return ''; const v = new Date(x); return isNaN(v) ? '' : v; };
      rows.push({ _pk: pk0, Trans_Date: new Date(d.getFullYear(), d.getMonth(), d.getDate()), Recevied_Trl_Nr: '', User_Name: user, Ref_Nr: no, Action_TimeStamp: ts, Move_Mode: 'Pallet',
        SKU_Code: e.sku, SKU_Dtls: e.desc || '', Batch_Code: e.batch, Qty_Rcvd: 0, Qty_Rlsd: e.pcs, Qty_Bal: -e.pcs, Prod_Date: dt(L.prodDate), Expiry_Date: dt(e.exp),
        Location_Code: code, Location_ID: k.locId || undefined, Storage_Location: sto, PLT_Rack_Nr: r3, PLT_Position: pos, UOM_Base: 'Pcs', UOM_Desc: 'Pcs', Trans_Type: 'SKU Release', Remarks: 'Batch Allocation picking list ' + no });
    });
    return { rows, bad, no, why, on };
  }
  /* the uploaded plan: every FEFO result line (available AND No batch / insufficient) is saved with the picking-list number */
  const PLAN = 'wfefo_plan', PLAN_LIST = 'WH_Pick_Plan_tbl';
  const PF = [['Plan_No', 'Plan / picking-list no.', 'text', ['Title', 'Doc_No', 'Document_No']], ['Plan_File', 'Uploaded plan file', 'text'], ['Plan_Date', 'Plan date', 'date'], ['Line_No', 'Line no.', 'number'], ['Order_Group', 'Order group (customer / route / order)', 'text'], ['Group_Values', 'All group-by values of the plan line', 'text'], ['SKU_Code', 'SKU code', 'text'], ['SKU_Dtls', 'Item description', 'text'], ['Qty_Ordered', 'Ordered (original UOM)', 'text'], ['Qty_Requested', 'Qty requested (pcs)', 'number'], ['Batch_Code', 'Batch code', 'text'], ['Qty_Allocated', 'Qty allocated (pcs)', 'number'], ['Qty_Remaining', 'Qty remaining / short (pcs)', 'number'], ['Alloc_Status', 'FEFO status (OK / INSUFFICIENT / NO BATCH)', 'text'], ['Status_Note', 'Status note', 'text'], ['Location_Code', 'Location code', 'text'], ['Rack_Code', 'Rack code', 'text'], ['Storage_Location', 'Storage location', 'text'], ['PLT_Rack_Nr', 'PLT rack nr (Rack 3D no.)', 'text'], ['PLT_Position', 'PLT position', 'text'], ['Prod_Date', 'Production date', 'date'], ['Expiry_Date', 'Expiry date', 'date'], ['Plan_Action', 'What was done (Sent to mobile picking / Deducted from stock / Not available)', 'text'], ['Saved_At', 'Saved at', 'text']];
  function regPlan() { try { if (typeof utRegister === 'function' && !(window.UT_REG && UT_REG[PLAN])) utRegister(PLAN, { section: 'Warehouse', label: 'Dispatch plan (all lines incl. No batch) → ' + PLAN_LIST, fields: () => PF.map(x => ({ key: x[0], label: x[1], alias: [x[0]].concat(x[3] || []), doc: x[0] === 'Plan_No' })), note: 'Saved when the picking list is sent to mobile picking or deducted from stock: every line of the uploaded plan, including No batch / insufficient lines.' }); } catch (e) { } }
  window.addEventListener('load', regPlan); regPlan();
  /* what happened to ONE plan line: its consolidated picking line (same location + SKU + batch…) was posted / sent, or it was not and why */
  const planKey = r => wPick_key({ loc: r.locationCode || '', rc: r.rackCode || '', sl: r.storageLocation || '', rk: r.pltRack || '', ps: r.pltPos || '', sku: r.sku, batch: r.batchCode, exp: r.expiryDate });
  function planAct(r, toPick, st) { const k = planKey(r); if (st && st.draft && st.draft.has(k)) return '📝 Draft — waiting for picking confirmation'; if (!st) return toPick ? 'Sent to mobile picking' : 'Deducted from stock'; if (st.posted.has(k)) return toPick ? '✔ Sent to mobile picking' : '✔ Posted to inventory (stock deducted)'; return (toPick ? '✖ Not sent yet — ' : '✖ Not posted to inventory yet — ') + (st.why.get(k) || 'not posted'); }
  const pcsOf = x => { let q = Number(x.qtyAllocated) || 0; if (!wFefoState.resultsUomOn) { try { const f = wUom_factor(x.sku, x.uom); if (f != null) q *= f; } catch (e) { } } return q; };
  function planRows(no, toPick, st) {
    const d = new Date(), at = d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()) + ' ' + pad(d.getHours()) + ':' + pad(d.getMinutes()), dd = x => { if (!x) return ''; const v = new Date(x); return isNaN(v) ? '' : v; }, file = (warehouseState.lastFile && warehouseState.lastFile.name) || '';
    return (wFefoState.results || []).map((r, i) => { const gv = r.groupValues || {}, gk = Object.keys(gv), dk = gk.find(k => /desc/i.test(k)), ok = r.batchCode && Number(r.qtyAllocated) > 0;
      return { Plan_No: no, Plan_File: file, Plan_Date: new Date(d.getFullYear(), d.getMonth(), d.getDate()), Line_No: i + 1, Order_Group: r.groupDisplay || '', Group_Values: gk.map(k => k + ': ' + (gv[k] ?? '')).join(' | '), SKU_Code: r.sku || '', SKU_Dtls: (dk && gv[dk]) || (typeof wUom_desc === 'function' ? wUom_desc(r.sku) : '') || '', Qty_Ordered: r.origDisplay || '', Qty_Requested: r.qty, Batch_Code: r.batchCode || '', Qty_Allocated: pcsOf(r), Qty_Remaining: Number(r.qtyRemaining) || 0, Alloc_Status: r.status || '', Status_Note: r.statusNote || '', Location_Code: r.locationCode || '', Rack_Code: r.rackCode || '', Storage_Location: r.storageLocation || '', PLT_Rack_Nr: r.pltRack || '', PLT_Position: r.pltPos || '', Prod_Date: dd(r.prodDate), Expiry_Date: dd(r.expiryDate), Plan_Action: ok ? planAct(r, toPick, st) : 'Not available — not sent' + (toPick ? '' : ' · not posted to inventory'), Saved_At: at }; });
  }
  async function savePlan(no, toPick, say2, st) {
    regPlan(); const c = utGet(PLAN); if (!c.list) utSet(PLAN, { list: PLAN_LIST, map: c.map || {} });
    const rows = planRows(no, toPick, st); if (!rows.length) return { ok: 0, fail: 0 };
    /* every plan field is matched to its column by name (internal or display) — before this only the plan no. was matched (to Title) and all other columns stayed empty */
    try { const cfg0 = utGet(PLAN), lst = cfg0.list || PLAN_LIST, tk = getGlobalAccessToken(), st = getGlobalSiteUrl(), ids = await resolveIds(st, lst, tk), cols = await fetchColumns(ids.siteId, ids.listId, tk), map = Object.assign({}, cfg0.map || {}), nz = t => String(t || '').toLowerCase().replace(/[^a-z0-9]/g, '');
      PF.forEach(x => { const k = x[0], cur = map[k], hit = cols.find(c => nz(c.name) === nz(k) || nz(c.displayName) === nz(k)); if (hit && (!cur || cur === SKIP_VALUE || (k === 'Plan_No' && /^title$/i.test(cur)))) map[k] = hit.name; });
      utSet(PLAN, { list: lst, map }); } catch (e) { }
    return await utPush(PLAN, rows, x => x.Plan_No + '/' + x.Line_No, say2);
  }
  /* the app's own confirm dialog (js/69) — awaited, so ONE question is asked and the answer is used right here (window.confirm would re-click the button and ask again) */
  const ask = (text, danger) => { const L = String(text).split('\n'), first = L[0] || 'Please confirm', rest = L.slice(1).filter(x => x.trim() !== ''); return window.orbAsk ? window.orbAsk({ title: first.length > 90 ? 'Please confirm' : first, label: 'Please confirm', html: (first.length > 90 ? [first].concat(rest) : rest).map(x => escapeHtml(x)).join('<br>'), yes: 'Yes, continue', kind: danger ? 'del' : undefined, icon: 'up' }) : Promise.resolve(window.confirm(text)); };
  async function go(toPick) {
    const unit = ($('wPickUnit') || {}).value; let B; try { B = build(unit); } catch (e) { return say('Open the Consolidated Picking List first (' + e.message + ').', 1); }
    /* lines without a full location no longer block the others: the complete lines are posted, the incomplete ones are saved in the plan as NOT posted (plan = Partly posted) and are shown in 📊 Plan status to be completed and reposted */
    if (!B.rows.length && !B.bad.length) return say('No line is selected — tick the picking lines to ' + (toPick ? 'send' : 'deduct') + ' first (☑ Select all).', 1);
    const tot = B.rows.reduce((t, r) => t + r.Qty_Rlsd, 0), sig = B.rows.map(r => r.SKU_Code + '/' + r.Batch_Code + '/' + r.PLT_Rack_Nr + '/' + r.PLT_Position + '/' + r.Qty_Rlsd).join(';');
    wFefoState.pickSent = wFefoState.pickSent || {}; if (wFefoState.pickSent[sig] && !(await ask('This picking list (' + B.no + ') was already ' + wFefoState.pickSent[sig] + ' in this session. Send it again?'))) return;
    const badTxt = B.bad.length ? `\n\n⚠ ${B.bad.length} line(s) have no full location (rack code / storage location / pallet position) and will NOT be posted now:\n` + B.bad.slice(0, 6).join('\n') + (B.bad.length > 6 ? '\n… +' + (B.bad.length - 6) + ' more' : '') + '\nThey are saved in 📊 Plan status as “Not posted” (plan = Partly posted) — complete them there and repost.' : '';
    const msg = (toPick ? `Send ${B.rows.length} picking line(s) (${nf(tot)} pcs) to the mobile pickers as ${B.no}?\n\nThe stock is NOT deducted now — it is released when the picker confirms.\n\nThe whole uploaded plan (also the No batch / insufficient lines) is saved first.` : `DEDUCT ${B.rows.length} line(s) (${nf(tot)} pcs) from the warehouse stock now as ${B.no}?\n\nThis posts SKU Release rows to the movements table. To let the pickers confirm first, use “Send to mobile picking” instead.`) + badTxt;
    if (!(await ask(msg))) return;
    const bt = $(toPick ? 'wPickMobBtn' : 'wPickDedBtn'); if (bt) bt.disabled = true; say((toPick ? 'Sending… ' : 'Deducting… ') + '0/' + B.rows.length);
    try {
      /* the plan list must be reachable — checked BEFORE posting; the plan itself is saved AFTER, so every plan line can say whether it was posted to the inventory or not yet */
      const ptxt = toPick ? 'send to mobile picking' : 'deduct the stock';
      try { const lst0 = (utGet(PLAN) || {}).list || PLAN_LIST; await resolveIds(getGlobalSiteUrl(), lst0, getGlobalAccessToken()); }
      catch (e) { if (!(await ask('The plan list "' + ((utGet(PLAN) || {}).list || PLAN_LIST) + '" could not be reached: ' + e.message + '\n\nCreate that list (columns: ' + PF.map(x => x[0]).join(', ') + ') or set it in Upload destinations.\n\nContinue and ' + ptxt + ' anyway? (the plan will then NOT be saved)'))) { say('Stopped — the plan list is not available.', 1); return; } }
      if (!toPick) { const c = utGet('wmv'); if (!c.list) utSet('wmv', { list: 'SKUs_Movements_Batch_tbl', map: c.map || {} }); }
      const key = x => x.SKU_Code + '/' + x.Batch_Code + '/' + x.PLT_Position;
      let r; try { r = !B.rows.length ? { ok: 0, fail: 0, okRows: [] } : toPick ? await PTR.push(B.rows, key, (n, t) => say('Sending… ' + n + '/' + t), 'Lacnor Dispatch Planner (FEFO)', 'PK' + B.no.replace(/\D/g, '').slice(2, 14)) : await utPush('wmv', B.rows, key, (n, t) => say('Deducting… ' + n + '/' + t)); }
      catch (e) { r = { ok: 0, fail: B.rows.length, errors: [e.message], okRows: [], err: e }; }
      /* which consolidated lines really went in */
      const posted = new Set((r.okRows || (r.fail ? [] : B.rows)).map(x => x._pk)), why = new Map(B.why), err1 = (r.errors || [])[0] || 'posting failed';
      B.rows.forEach(x => { if (!posted.has(x._pk)) why.set(x._pk, 'posting failed: ' + String(err1).replace(/<[^>]+>/g, '').slice(0, 120)); });
      let pm = '', notP = B.rows.length - posted.size + [...B.why.values()].length;
      if (!r.cancelled && (posted.size || r.fail || B.bad.length)) { say('Saving the plan with the posted / not posted status…'); try { const pr = await savePlan(B.no, toPick, (n, t) => say('Saving the plan… ' + n + '/' + t), { posted, why }); psFresh(B.no); pm = ' Plan (' + pr.ok + ' line(s)) saved in ' + (pr.list || PLAN_LIST) + ' — each line says ' + (toPick ? 'sent / not sent' : 'posted to inventory / not posted yet') + '.' + (pr.fail ? ' ⚠ ' + pr.fail + ' plan line(s) could not be saved: ' + ((pr.errors || [])[0] || '') : ''); } catch (e) { pm = ' ⚠ The plan was NOT saved to "' + PLAN_LIST + '": ' + e.message; } }
      const nTot = posted.size, nNot = notP;
      if (r.fail) say((toPick ? 'Sent ' : 'Posted ') + r.ok + ', failed ' + r.fail + ': ' + err1 + ' · ' + nNot + ' line(s) NOT posted yet.' + pm, 1);
      else { wFefoState.pickSent[sig] = toPick ? 'sent to mobile picking' : 'deducted from stock'; say(toPick ? '✔ ' + r.ok + ' line(s) sent to the mobile pickers (' + (r.pid || B.no) + ', list ' + (r.list || 'WH_Pick_Transit_tbl') + ') — stock is released when the picker confirms.' + (nNot ? ' · ' + nNot + ' line(s) not sent yet.' : '') + pm + ' Follow it in WHs Movements (FEFO) → Pick transit.' : '✔ ' + r.ok + ' line(s) deducted from the warehouse stock (' + B.no + ')' + (nNot ? ' · ⚠ ' + nNot + ' line(s) NOT posted yet (not selected / incomplete location) — the plan is “Partly posted”: open 📊 Plan status (tab 4) to complete them and repost' : ' — plan complete') + '.' + pm); try { addActivity('upload', 'Batch Allocation ' + B.no + ': ' + r.ok + ' line(s) ' + (toPick ? '→ mobile picking' : '→ stock released') + (nNot ? ' · ' + nNot + ' not posted' : '')); } catch (e) { } if (!toPick) { try { wFefoState.batchIndex = null; wFefoState.batchLoadedAt = 0; } catch (e) { } } }
    } catch (e) { say('Failed: ' + e.message, 1); } finally { if (bt) bt.disabled = false; }
  }
  document.addEventListener('click', e => { const b = e.target.closest && e.target.closest('#wPickMobBtn, #wPickDedBtn'); if (b) go(b.id === 'wPickMobBtn'); });
  /* fresh read of a whole list (own copy of the Graph paging loop — does not depend on another file being up to date) */
  async function plRaw(siteId, listId, token) { const out = []; let url = `https://graph.microsoft.com/v1.0/sites/${siteId}/lists/${listId}/items?$expand=fields&$top=999`; while (url) { const r = await fetchWithRetry(url, { headers: { Authorization: `Bearer ${token}` } }, 'fetch items'); if (!r.ok) { let e; try { e = await r.text(); } catch (x) { e = r.statusText; } throw new Error(`Item fetch failed (${r.status}): ${e}`); } const d = await r.json(); if (d.value) out.push(...d.value); url = d['@odata.nextLink'] || null; } return out; }
  async function plDel(siteId, listId, id, token) { const r = await fetchWithRetry(`https://graph.microsoft.com/v1.0/sites/${siteId}/lists/${listId}/items/${id}`, { method: 'DELETE', headers: { Authorization: `Bearer ${token}` } }, 'delete item'); if (!r.ok && r.status !== 204) { let e; try { e = await r.text(); } catch (x) { e = r.statusText; } throw new Error(`HTTP ${r.status}: ${e}`); } }
  /* 📋 Saved plans — reads the saved plan lines back from WH_Pick_Plan_tbl so they can be checked */
  const esc = x => escapeHtml(String(x == null ? '' : x));
  function ov(title, html) {
    const o = document.createElement('div'); o.style.cssText = 'position:fixed;inset:0;z-index:10050;background:rgba(15,23,42,.55);display:flex;align-items:center;justify-content:center;padding:14px';
    o.innerHTML = `<div style="background:#fff;border-radius:12px;max-width:min(1400px,100%);width:100%;max-height:92vh;display:flex;flex-direction:column;box-shadow:0 20px 60px rgba(0,0,0,.35)"><div style="display:flex;align-items:center;gap:10px;padding:12px 16px;border-bottom:1px solid #e5e7eb"><h3 style="margin:0;flex:1;font-size:15px">${title}</h3><button type="button" class="secondary small" data-x>✕ Close</button></div><div style="padding:12px 16px;overflow:auto">${html}</div></div>`;
    o.addEventListener('click', e => { if (e.target === o || e.target.closest('[data-x]')) o.remove(); }); document.body.appendChild(o); return o;
  }
  async function viewPlans() {
    const cfg = utGet(PLAN), list = cfg.list || PLAN_LIST, token = getGlobalAccessToken(), site = getGlobalSiteUrl();
    if (!token || !site) return say('Sign in / set the Site URL first (Settings → Global connection).', 1);
    const o = ov('📋 Saved picking plans · <span style="font-weight:400;color:#64748b">' + esc(list) + '</span>', '<div id="spPlLoad" style="padding:20px;color:#64748b">Reading ' + esc(list) + '…</div>');
    let items; try { const ids = await resolveIds(site, list, token); items = await plRaw(ids.siteId, ids.listId, token); } catch (e) { o.querySelector('#spPlLoad').innerHTML = '<span style="color:#b91c1c">Could not read ' + esc(list) + ': ' + esc(e.message) + '</span>'; return; }
    const map = cfg.map || {}, cols = PF.map(x => ({ k: x[0], l: x[1].split(' (')[0], c: (map[x[0]] && map[x[0]] !== SKIP_VALUE) ? map[x[0]] : x[0] }));
    const rows = items.map(it => { const f = it.fields || {}, r = { _id: +it.id || 0 }; cols.forEach(c => { let v = f[c.c]; if (v == null && f[c.c + 'Value'] != null) v = f[c.c + 'Value']; r[c.k] = v == null ? '' : (/date/i.test(c.k) && /^\d{4}-\d\d-\d\d/.test(String(v)) ? String(v).slice(0, 10) : v); }); return r; });
    rows.sort((a, b) => String(b.Plan_No).localeCompare(String(a.Plan_No)) || (+a.Line_No || 0) - (+b.Line_No || 0));
    const plans = [...new Set(rows.map(r => r.Plan_No))], body = o.firstElementChild.lastElementChild;
    body.innerHTML = `<div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin-bottom:8px"><select id="spPlNo" style="padding:5px 8px"><option value="">All plans (${plans.length})</option>${plans.map(n => `<option>${esc(n)}</option>`).join('')}</select><input id="spPlQ" placeholder="Search SKU / batch / order…" style="padding:5px 8px;min-width:220px"><span id="spPlCnt" class="text-sm" style="color:#64748b"></span><span style="flex:1"></span><button type="button" class="secondary small" id="spPlXl">⬇ Excel</button></div><div id="spPlT" style="max-height:62vh;overflow:auto"></div>`;
    const sel = () => { const n = body.querySelector('#spPlNo').value, q = body.querySelector('#spPlQ').value.trim().toLowerCase(); return rows.filter(r => (!n || r.Plan_No === n) && (!q || cols.some(c => String(r[c.k]).toLowerCase().includes(q)))); };
    const draw = () => { const R = sel(); body.querySelector('#spPlCnt').textContent = R.length + ' of ' + rows.length + ' line(s)'; const sh = R.slice(0, 1500);
      body.querySelector('#spPlT').innerHTML = rows.length ? `<table class="fefo-table" style="width:100%;border-collapse:collapse;font-size:12px"><thead><tr>${cols.map(c => `<th style="text-align:left;padding:5px 8px;background:#f1f5f9;position:sticky;top:0;white-space:nowrap">${esc(c.l)}</th>`).join('')}</tr></thead><tbody>${sh.map(r => `<tr>${cols.map(c => `<td style="padding:4px 8px;border-top:1px solid #eef2f7;white-space:nowrap">${esc(r[c.k])}</td>`).join('')}</tr>`).join('')}</tbody></table>${R.length > sh.length ? `<div class="text-sm" style="padding:6px">Showing the first ${sh.length} — narrow the filter or use Excel.</div>` : ''}` : '<div style="padding:16px;color:#64748b">The list is empty — no plan has been saved yet. (If you expected rows, check the list name / mapping in Upload destinations.)</div>'; };
    body.addEventListener('input', draw); body.addEventListener('change', draw); draw();
    try { window.popTools(o); } catch (e) { }
    body.querySelector('#spPlXl').onclick = () => { const R = sel(); if (typeof a2Export === 'function') a2Export({ title: 'Saved picking plans', sheet: 'Plans', note: list, headers: cols.map(c => c.l), rows: R.map(r => cols.map(c => r[c.k])) }); };
  }
  document.addEventListener('click', e => { if (e.target.closest && e.target.closest('#wPickPlansBtn')) viewPlans(); });
  /* 💾 Save draft plan — the ticked lines are saved to WH_Pick_Plan_tbl as a DRAFT (nothing is posted); recalled later in the Plan status tab and posted once the picking is confirmed */
  /* the Plan status tab re-reads the plan list right after anything was saved / posted from the picking list (before it only refreshed on the first visit or on 🔄 Load plans) */
  function psFresh(no) { try { if (typeof PS === 'undefined') return; PS.loaded = false; if (no) { PS.cur = no; PS.f = 'all'; } if (psRoot() && !PS.loading) psLoad(); } catch (e) { } }
  window.WPSFresh = psFresh;
  async function saveDraft() {
    const unit = ($('wPickUnit') || {}).value; let B; try { B = build(unit); } catch (e) { return say('Open the Consolidated Picking List first (' + e.message + ').', 1); }
    if (!B.on.size) return say('No line is ticked — tick the picking lines to keep in the draft first (☑ Select all).', 1);
    const sig = [...B.on].sort().join(';'); wFefoState.draftSaved = wFefoState.draftSaved || {}; if (wFefoState.draftSaved[sig] && !(await ask('This selection was already saved as draft ' + wFefoState.draftSaved[sig] + '.\n\nSave another draft?'))) return;
    const tot = B.rows.reduce((t, r) => t + r.Qty_Rlsd, 0);
    if (!(await ask('Save ' + B.on.size + ' ticked line(s) as DRAFT plan ' + B.no + '?\n\nNothing is posted to the inventory. Recall it in the “📊 4 · Plan status” tab and post it after the picking is confirmed.' + (B.bad.length ? '\n\n⚠ ' + B.bad.length + ' ticked line(s) still miss a rack code / storage location / position — they can be corrected when the draft is posted.' : '')))) return;
    const bt = document.querySelector('#wPickDraftBtn'); if (bt) bt.disabled = true; say('Saving the draft plan ' + B.no + '…');
    try { const pr = await savePlan(B.no, false, (n, t) => say('Saving the draft… ' + n + '/' + t), { posted: new Set(), why: B.why, draft: B.on });
      if (pr.fail) say('⚠ Draft ' + B.no + ': ' + pr.ok + ' line(s) saved, ' + pr.fail + ' failed: ' + ((pr.errors || [])[0] || ''), 1);
      else { wFefoState.draftSaved[sig] = B.no; say('✔ Draft plan ' + B.no + ' saved (' + pr.ok + ' plan line(s), ' + B.on.size + ' picking line(s) · ' + nf(tot) + ' pcs) in ' + (pr.list || PLAN_LIST) + '. Nothing was posted — recall it with 📂 Recall draft.'); try { addActivity('upload', 'Draft plan ' + B.no + ' saved (' + B.on.size + ' lines)'); } catch (e) { } psFresh(B.no); } }
    catch (e) { say('Draft not saved: ' + e.message, 1); } finally { if (bt) bt.disabled = false; }
  }
  document.addEventListener('click', e => { const t = e.target; if (!t.closest) return; if (t.closest('#wPickDraftBtn')) saveDraft(); else if (t.closest('#wPickRecallBtn')) { PS.f = 'draft'; PS.loaded = false; const tb = document.querySelector('#wTabs button[data-t="plans"]'); if (tb) tb.click(); else { const c = psRoot(); if (c) c.scrollIntoView({ behavior: 'smooth' }); } psLoad().then(() => { const d = PS.plans.find(x => x.draft); if (d) { PS.cur = d.no; PS.f = 'draft'; PS.sel.clear(); psDraw(); } }); } });
  /* ---------- 📊 Plan status — a tab of the Batch Allocation (FEFO) page: every pushed plan from WH_Pick_Plan_tbl with the status of its lines; the lines that are not posted can be corrected and reposted to the inventory ---------- */
  const PS = { rows: [], plans: [], loaded: false, loading: false, cur: '', f: 'pending', q: '', sel: new Set(), ed: {}, busy: false, ids: null, cmap: {}, list: '', msg: '', err: '' };
  const psRoot = () => document.querySelector('#wPlanCard');
  const psSt = r => { const a = String(r.Plan_Action || ''); if (/^📝/.test(a)) return 'draft'; if (/^✔\s*Sent|^Sent to mobile/i.test(a)) return 'sent'; if (/^✔|^Deducted from stock/i.test(a)) return 'posted'; if (/^✖/.test(a)) return 'pending'; return 'na'; };
  const psAct = r => { const s = psSt(r); return s === 'pending' || s === 'draft'; }, psQty = r => psNum((PS.ed[r._id] && PS.ed[r._id].Qty_Allocated != null) ? PS.ed[r._id].Qty_Allocated : r.Qty_Allocated);
  const psNum = v => { const n = parseFloat(String(v == null ? '' : v).replace(/,/g, '')); return isNaN(n) ? 0 : n; };
  const psEff = r => { const e = PS.ed[r._id] || {}, g = k => (e[k] != null ? e[k] : r[k]); return { rc: String(g('Rack_Code') || '').trim(), sl: String(g('Storage_Location') || '').trim(), r3: String(g('PLT_Rack_Nr') || '').trim(), ps: Math.round(psNum(String(g('PLT_Position') || '').replace(/\D/g, ''))) || 0 }; };
  function psGroup() { const m = new Map(); PS.rows.forEach(r => { const o = m.get(r.Plan_No) || { no: r.Plan_No, date: '', file: '', n: 0, posted: 0, pending: 0, na: 0, sent: 0, draft: 0 }; o.n++; o[psSt(r)]++; if (!o.date && r.Plan_Date) o.date = String(r.Plan_Date).slice(0, 10); if (!o.file && r.Plan_File) o.file = r.Plan_File; m.set(r.Plan_No, o); }); return [...m.values()].sort((a, b) => String(b.no).localeCompare(String(a.no))); }
  const psChip = o => o.draft ? '<b style="color:#2563eb">📝 Draft · ' + o.draft + ' waiting</b>' : o.pending ? (o.posted + o.sent ? '<b style="color:#b45309">🟠 Partly posted</b>' : '<b style="color:#dc2626">🔴 Not posted</b>') : (o.posted + o.sent ? '<b style="color:#059669">🟢 Complete</b>' : '<span style="color:#64748b">⚪ Nothing to post</span>');
  async function psLoad() { if (PS.loading) return; PS.loading = true; PS.err = ''; psDraw();
    try { const cfg = utGet(PLAN), list = cfg.list || PLAN_LIST, token = getGlobalAccessToken(), site = getGlobalSiteUrl(); if (!token || !site) throw new Error('Sign in / set the Site URL first (Settings → Global connection).');
      const ids = await resolveIds(site, list, token), items = await plRaw(ids.siteId, ids.listId, token), map = cfg.map || {}, cm = {}; PF.forEach(x => { cm[x[0]] = (map[x[0]] && map[x[0]] !== SKIP_VALUE) ? map[x[0]] : x[0]; });
      PS.rows = items.map(it => { const f = it.fields || {}, r = { _id: +it.id || 0 }; PF.forEach(x => { const c = cm[x[0]]; let v = f[c]; if (v == null && f[c + 'Value'] != null) v = f[c + 'Value']; r[x[0]] = v == null ? '' : (/date/i.test(x[0]) && /^\d{4}-\d\d-\d\d/.test(String(v)) ? String(v).slice(0, 10) : v); }); return r; }).sort((a, b) => (+a.Line_No || 0) - (+b.Line_No || 0));
      PS.ids = ids; PS.cmap = cm; PS.list = list; PS.loaded = true; PS.plans = psGroup(); if (!PS.cur || !PS.plans.some(p => p.no === PS.cur)) { const d0 = PS.plans.find(p => p.draft) || PS.plans.find(p => p.pending) || PS.plans[0] || {}; PS.cur = d0.no || ''; if (d0.draft) PS.f = 'draft'; else if (PS.f === 'draft') PS.f = 'pending'; } PS.sel.clear(); }
    catch (e) { PS.err = e.message; } PS.loading = false; psDraw(); }
  const psVis = () => { const q = PS.q.trim().toLowerCase(); return PS.rows.filter(r => r.Plan_No === PS.cur && (PS.f === 'all' || (PS.f === 'pending' ? psSt(r) === 'pending' : PS.f === 'draft' ? psSt(r) === 'draft' : PS.f === 'posted' ? (psSt(r) === 'posted' || psSt(r) === 'sent') : psSt(r) === 'na')) && (!q || [r.SKU_Code, r.SKU_Dtls, r.Batch_Code, r.Order_Group, r.Rack_Code, r.Storage_Location].join(' ').toLowerCase().includes(q))); };
  function psDraw() { const el = psRoot(); if (!el) return; const b = el.querySelector('.wps-body'); if (!b) return;
    if (PS.loading) { b.innerHTML = '<div style="padding:16px;color:#64748b">⏳ Reading ' + esc(PS.list || PLAN_LIST) + '…</div>'; return; }
    if (PS.err) { b.innerHTML = '<div style="padding:16px;color:#b91c1c">⚠ ' + esc(PS.err) + '</div>'; return; }
    if (!PS.loaded) { b.innerHTML = '<div style="padding:16px;color:#64748b">Press <b>🔄 Load plans</b> to read the pushed plans from the list.</div>'; return; }
    const T = PS.plans, tot = T.reduce((a, p) => { a.n += p.n; a.posted += p.posted + p.sent; a.pending += p.pending; a.draft += p.draft; return a; }, { n: 0, posted: 0, pending: 0, draft: 0 }), th = 'style="text-align:left;padding:5px 8px;background:#f1f5f9;position:sticky;top:0;white-space:nowrap"', td = 'style="padding:4px 8px;border-top:1px solid #eef2f7;white-space:nowrap"';
    const kp = (l, v, c) => `<div style="border:1px solid var(--border,#e5e7eb);border-radius:10px;padding:6px 12px;min-width:120px"><div class="text-sm" style="color:#64748b">${l}</div><div style="font-weight:700;font-size:18px;color:${c || 'inherit'}">${v}</div></div>`;
    const R = psVis(), cur = T.find(p => p.no === PS.cur) || null;
    const inp = (r, k, w) => { const v = (PS.ed[r._id] && PS.ed[r._id][k] != null) ? PS.ed[r._id][k] : r[k], bad = !String(v == null ? '' : v).trim() || (k === 'PLT_Position' && !(Math.round(psNum(String(v).replace(/\D/g, ''))) > 0)) || (k === 'Qty_Allocated' && !(psNum(v) > 0)); return `<input data-psf="${k}" data-id="${r._id}" value="${esc(v)}" style="width:${w}px;padding:3px 5px;margin:0;${bad ? 'border:1.5px solid #dc2626;background:#fef2f2' : ''}">`; };
    b.innerHTML = `<div style="display:flex;gap:10px;flex-wrap:wrap;margin-bottom:10px">${kp('Plans', T.length)}${kp('Plan lines', tot.n)}${kp('✔ Posted / sent', tot.posted, '#059669')}${kp('📝 Draft (waiting)', tot.draft, tot.draft ? '#2563eb' : '')}${kp('✖ Not posted yet', tot.pending, tot.pending ? '#dc2626' : '')}</div>
      <div style="max-height:26vh;overflow:auto;border:1px solid var(--border,#e5e7eb);border-radius:8px;margin-bottom:12px"><table style="width:100%;border-collapse:collapse;font-size:12px"><thead><tr><th ${th}>Plan / picking list</th><th ${th}>Date</th><th ${th}>Uploaded file</th><th ${th}>Lines</th><th ${th}>✔ Posted</th><th ${th}>📝 Draft</th><th ${th}>✖ Not posted</th><th ${th}>Not available</th><th ${th}>Status</th></tr></thead><tbody>${T.map(p => `<tr data-psp="${esc(p.no)}" style="cursor:pointer;${p.no === PS.cur ? 'background:rgba(37,99,235,.10)' : ''}"><td ${td}><b>${esc(p.no)}</b></td><td ${td}>${esc(p.date)}</td><td ${td}>${esc(p.file)}</td><td ${td}>${p.n}</td><td ${td}>${p.posted + p.sent}</td><td ${td}>${p.draft}</td><td ${p.pending ? 'style="padding:4px 8px;border-top:1px solid #eef2f7;color:#dc2626;font-weight:700"' : td}>${p.pending}</td><td ${td}>${p.na}</td><td ${td}>${psChip(p)}</td></tr>`).join('') || `<tr><td colspan="9" style="padding:14px;color:#64748b">No plan has been saved yet.</td></tr>`}</tbody></table></div>
      ${cur ? `<div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin-bottom:8px"><b>${esc(cur.no)}</b> ${psChip(cur)}<select data-psf2="f" style="padding:4px 8px;margin:0">${[['draft', '📝 Draft'], ['pending', '✖ Not posted'], ['posted', '✔ Posted / sent'], ['na', 'Not available'], ['all', 'All lines']].map(([v, l]) => `<option value="${v}"${PS.f === v ? ' selected' : ''}>${l}</option>`).join('')}</select><input data-psf2="q" placeholder="Search SKU, batch, rack…" value="${esc(PS.q)}" style="padding:4px 8px;margin:0;min-width:200px"><span class="text-sm" style="color:#64748b">${R.length} line(s)</span><span style="flex:1"></span><button type="button" class="ghost small" data-psa="all">☑ Select all not posted</button><button type="button" class="ghost small" data-psa="none">☐ Unselect all</button><button type="button" class="danger small" data-psa="repost" id="wPsRepost">🔁 Repost selected (0)</button><button type="button" class="ghost small" data-psa="discard" title="Delete this draft plan from the list (only when nothing of it is posted)">🗑 Discard draft</button><button type="button" class="secondary small" data-psa="xl">⬇ Excel</button></div>
      <div class="text-sm" style="margin-bottom:6px;color:#64748b">Correct the red fields of a draft / not-posted line (picked quantity of a draft, rack code, storage location, rack 3D no., pallet position), tick it and press <b>Confirm picking &amp; post</b> / <b>Repost</b> — a SKU Release entry is posted to the inventory and the line's status here is changed to the result.</div>
      <div style="max-height:46vh;overflow:auto;border:1px solid var(--border,#e5e7eb);border-radius:8px"><table style="width:100%;border-collapse:collapse;font-size:12px"><thead><tr><th ${th}><input type="checkbox" id="wPsAll" data-stc="ps" title="Select / unselect all not-posted lines"></th>${['Line', 'SKU', 'Description', 'Batch', 'Expiry', 'Qty (pcs · picked)', 'Rack code', 'Storage location', 'Rack 3D no.', 'Pos.', 'Status'].map(h => `<th ${th}>${h}</th>`).join('')}</tr></thead><tbody>${R.slice(0, 1500).map(r => { const s = psSt(r), ok = psAct(r) && psNum(r.Qty_Allocated) > 0; return `<tr>${'<td ' + td + '>'}${ok ? `<input type="checkbox" class="wps-cb" data-stc="ps" data-id="${r._id}"${PS.sel.has(r._id) ? ' checked' : ''}>` : ''}</td><td ${td}>${esc(r.Line_No)}</td><td ${td}><b>${esc(r.SKU_Code)}</b></td><td ${td}>${esc(r.SKU_Dtls)}</td><td ${td}>${esc(r.Batch_Code)}</td><td ${td}>${esc(r.Expiry_Date)}</td><td style="padding:4px 8px;border-top:1px solid #eef2f7;text-align:right">${s === 'draft' && ok ? inp(r, 'Qty_Allocated', 70) : esc(nf(psNum(r.Qty_Allocated)))}</td>${ok ? `<td ${td}>${inp(r, 'Rack_Code', 130)}</td><td ${td}>${inp(r, 'Storage_Location', 130)}</td><td ${td}>${inp(r, 'PLT_Rack_Nr', 80)}</td><td ${td}>${inp(r, 'PLT_Position', 50)}</td>` : `<td ${td}>${esc(r.Rack_Code)}</td><td ${td}>${esc(r.Storage_Location)}</td><td ${td}>${esc(r.PLT_Rack_Nr)}</td><td ${td}>${esc(r.PLT_Position)}</td>`}<td style="padding:4px 8px;border-top:1px solid #eef2f7;color:${s === 'pending' ? '#dc2626' : s === 'draft' ? '#2563eb' : s === 'na' ? '#64748b' : '#059669'}">${esc(r.Plan_Action)}</td></tr>`; }).join('') || '<tr><td colspan="12" style="padding:14px;color:#64748b">No line in this view.</td></tr>'}</tbody></table></div>${R.length > 1500 ? '<div class="text-sm" style="padding:6px">Showing the first 1500 lines.</div>' : ''}` : ''}<div id="wPsMsg" class="text-sm" style="margin-top:8px;min-height:18px">${esc(PS.msg)}</div>`;
    psSync(); }
  function psSync() { const el = psRoot(); if (!el) return; const vis = psVis().filter(r => psAct(r) && psNum(r.Qty_Allocated) > 0), n = vis.filter(r => PS.sel.has(r._id)).length, nd = vis.filter(r => PS.sel.has(r._id) && psSt(r) === 'draft').length, h = el.querySelector('#wPsAll'); if (h) { h.checked = !!vis.length && n === vis.length; h.indeterminate = n > 0 && n < vis.length; } const b = el.querySelector('#wPsRepost'); if (b) { b.textContent = (nd ? '✅ Confirm picking & post (' : '🔁 Repost selected (') + n + ')'; b.disabled = !n || PS.busy; } }
  const psMsg = (t, bad) => { PS.msg = t; const m = document.querySelector('#wPsMsg'); if (m) { m.textContent = t; m.style.color = bad ? '#b45309' : ''; } };
  async function psRepost() { if (PS.busy) return; const no = PS.cur, lines = PS.rows.filter(r => r.Plan_No === no && PS.sel.has(r._id) && psAct(r) && psQty(r) > 0); if (!lines.length) return psMsg('Tick the draft / not-posted lines to post first (the quantity must be above 0).', 1);
    const isDraft = lines.some(r => psSt(r) === 'draft');
    const d = new Date(), ts = stampNow(), user = (typeof getCurrentUserValue === 'function' ? getCurrentUserValue() : ''), dt = x => { if (!x) return ''; const v = new Date(x); return isNaN(v) ? '' : v; }, bad = [], G = new Map();
    lines.forEach(r => { const e = psEff(r), k = (typeof srkFind === 'function' && (srkFind(e.rc) || srkFind(r.Location_Code))) || {}, code = e.rc || String(r.Location_Code || '').trim() || k.code || '', sto = e.sl || k.loc || '', r3 = e.r3 || k.r3d || '', m = []; if (!String(code).trim()) m.push('rack code'); if (!String(sto).trim()) m.push('storage location'); if (!e.ps) m.push('pallet position'); if (m.length) { bad.push('Line ' + r.Line_No + ' · ' + r.SKU_Code + ' / ' + r.Batch_Code + ': missing ' + m.join(', ')); return; }
      const key = [code, sto, r3, e.ps, r.SKU_Code, r.Batch_Code, r.Expiry_Date].join('¦'), g = G.get(key) || { key, code, sto, r3, ps: e.ps, k, sku: r.SKU_Code, dtls: r.SKU_Dtls, batch: r.Batch_Code, exp: r.Expiry_Date, prod: r.Prod_Date, q: 0, ids: [] }; g.q += psQty(r); g.ids.push(r._id); if (psQty(r) !== psNum(r.Qty_Allocated)) g.diff = (g.diff || '') + ' (picked ' + nf(psQty(r)) + ' of ' + nf(psNum(r.Qty_Allocated)) + ' pcs)'; G.set(key, g); });
    if (bad.length) { psDraw(); psMsg(bad.length + ' line(s) still miss a rack code / storage location / position — nothing was posted: ' + bad.slice(0, 4).join(' · ') + (bad.length > 4 ? ' …' : ''), 1); return; }
    const rows = [...G.values()].map(g => ({ _pk: g.key, Trans_Date: new Date(d.getFullYear(), d.getMonth(), d.getDate()), Recevied_Trl_Nr: '', User_Name: user, Ref_Nr: no, Action_TimeStamp: ts, Move_Mode: 'Pallet', SKU_Code: g.sku, SKU_Dtls: g.dtls || '', Batch_Code: g.batch, Qty_Rcvd: 0, Qty_Rlsd: g.q, Qty_Bal: -g.q, Prod_Date: dt(g.prod), Expiry_Date: dt(g.exp), Location_Code: g.code, Location_ID: g.k.locId || undefined, Storage_Location: g.sto, PLT_Rack_Nr: g.r3, PLT_Position: g.ps, UOM_Base: 'Pcs', UOM_Desc: 'Pcs', Trans_Type: 'SKU Release', Remarks: 'Batch Allocation picking list ' + no + (isDraft ? ' (draft, picking confirmed)' : ' (reposted)') })), tot = rows.reduce((t, r) => t + r.Qty_Rlsd, 0);
    /* already in the ledger? (best effort — only when the movements are loaded) */
    try { const A = (window.WMVX && WMVX.S && WMVX.S.hist && WMVX.S.hist.all) || [], dup = rows.filter(r => A.some(x => String(x.Ref_Nr || '') === no && /release/i.test(String(x.Trans_Type || '')) && String(x.SKU_Code || '').trim() === String(r.SKU_Code).trim() && String(x.Batch_Code || '').trim() === String(r.Batch_Code).trim())); if (dup.length && !(await ask(dup.length + ' of these lines already have a SKU Release with the reference ' + no + ' in the ledger (same SKU + batch).\n\nPost them again anyway? This would deduct the stock twice.', true))) return psMsg('Stopped — possible duplicates.', 1); } catch (e) { }
    if (!(await ask((isDraft ? 'CONFIRM that the picking is done and POST ' : 'REPOST ') + rows.length + ' line(s) (' + nf(tot) + ' pcs) of ' + no + ' to the inventory now?\n\nA SKU Release entry is posted for each line (the picked quantities you see are used) and the plan status is changed to the result.', true))) return;
    PS.busy = true; psSync(); psMsg('Posting… 0/' + rows.length);
    try { const c = utGet('wmv'); if (!c.list) utSet('wmv', { list: 'SKUs_Movements_Batch_tbl', map: c.map || {} });
      let r; try { r = await utPush('wmv', rows, x => x.SKU_Code + '/' + x.Batch_Code + '/' + x.PLT_Position, (n, t) => psMsg('Posting… ' + n + '/' + t)); } catch (e) { r = { ok: 0, fail: rows.length, errors: [e.message], okRows: [] }; }
      const okS = new Set((r.okRows || (r.fail ? [] : rows)).map(x => x._pk)), err1 = String((r.errors || [])[0] || 'posting failed').replace(/<[^>]+>/g, '').slice(0, 120), at = d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()) + ' ' + pad(d.getHours()) + ':' + pad(d.getMinutes()); let upErr = 0;
      for (const g of G.values()) { const ok = okS.has(g.key), act = ok ? '✔ Posted to inventory (' + (isDraft ? 'picking confirmed ' : 'reposted ') + at + ')' + (g.diff || '') : '✖ Not posted to inventory yet — repost failed: ' + err1;
        for (const id of g.ids) { const row = PS.rows.find(x => x._id === id); if (!row) continue; const F = { Plan_Action: act }; if (ok) { F.Rack_Code = g.code; F.Storage_Location = g.sto; F.PLT_Rack_Nr = g.r3; F.PLT_Position = String(g.ps); } const f = {}; Object.keys(F).forEach(k => { f[PS.cmap[k] || k] = F[k]; });
          try { await updateItem(PS.ids.siteId, PS.ids.listId, id, spCoerceFields(PS.ids.listId, f), getGlobalAccessToken()); Object.assign(row, F); if (ok) delete PS.ed[id]; } catch (e) { upErr++; if (ok) Object.assign(row, F); } } }
      PS.plans = psGroup(); lines.forEach(l => { if (psSt(l) !== 'pending') PS.sel.delete(l._id); });
      try { addActivity('upload', 'Plan ' + no + ' repost: ' + r.ok + ' line(s) posted' + (r.fail ? ', ' + r.fail + ' failed' : '')); } catch (e) { } if (r.ok) { try { wFefoState.batchIndex = null; wFefoState.batchLoadedAt = 0; } catch (e) { } try { if (window.WMVX && WMVX.load) WMVX.load(true); } catch (e) { } }
      PS.busy = false; PS.msg = (r.fail ? '⚠ Posted ' + r.ok + ', failed ' + r.fail + ': ' + err1 : '✔ ' + r.ok + ' line(s) posted to the inventory (' + no + ').') + (upErr ? ' · ⚠ ' + upErr + ' plan line(s) could not be updated in ' + PS.list : ' · plan status updated.'); psDraw(); psMsg(PS.msg, r.fail || upErr);
    } catch (e) { PS.busy = false; psDraw(); psMsg('Failed: ' + e.message, 1); } }
  async function psDiscard() { const no = PS.cur, L = PS.rows.filter(r => r.Plan_No === no); if (!L.length) return; if (L.some(r => psSt(r) === 'posted' || psSt(r) === 'sent')) return psMsg('This plan already has posted / sent lines — it cannot be discarded.', 1); if (!L.some(r => psSt(r) === 'draft')) return psMsg('Only draft plans can be discarded.', 1);
    if (!(await ask('DISCARD draft plan ' + no + '?\n\n' + L.length + ' plan line(s) are deleted from ' + PS.list + '. Nothing was posted to the inventory, so the stock is not affected.', true))) return; PS.busy = true; psMsg('Deleting… 0/' + L.length); let n = 0, f = 0;
    for (const r of L) { try { await plDel(PS.ids.siteId, PS.ids.listId, r._id, getGlobalAccessToken()); n++; } catch (e) { f++; } psMsg('Deleting… ' + (n + f) + '/' + L.length); }
    PS.rows = PS.rows.filter(r => r.Plan_No !== no || f); PS.plans = psGroup(); PS.cur = (PS.plans.find(p => p.draft) || PS.plans[0] || {}).no || ''; PS.sel.clear(); PS.busy = false; psDraw(); try { addActivity('upload', 'Draft plan ' + no + ' discarded'); } catch (e) { } psMsg(f ? '⚠ ' + n + ' deleted, ' + f + ' could not be deleted.' : '✔ Draft ' + no + ' discarded.', f); }
  document.addEventListener('click', e => { const t = e.target; if (!t.closest) return; const el = psRoot(); if (!el) return;
    if (t.closest('#wPlanLoadBtn')) { psLoad(); return; }
    if (t.closest('#wTabs button[data-t="plans"]')) { if (!PS.loaded && !PS.loading) psLoad(); return; }
    if (!el.contains(t)) return; const pr = t.closest('[data-psp]'); if (pr) { PS.cur = pr.dataset.psp; { const pp = PS.plans.find(x => x.no === PS.cur) || {}; PS.f = pp.draft ? 'draft' : pp.pending ? 'pending' : 'all'; } PS.sel.clear(); psDraw(); return; }
    const a = t.closest('[data-psa]'); if (!a) return; const k = a.dataset.psa;
    if (k === 'all' || k === 'none') { psVis().filter(r => psAct(r) && psNum(r.Qty_Allocated) > 0).forEach(r => { if (k === 'all') PS.sel.add(r._id); else PS.sel.delete(r._id); }); psDraw(); }
    else if (k === 'repost') psRepost();
    else if (k === 'discard') psDiscard();
    else if (k === 'xl') { const R = psVis(); if (typeof a2Export === 'function') a2Export({ title: 'Plan status ' + PS.cur, sheet: 'Plan status', note: PS.list, headers: PF.map(x => x[0]), rows: R.map(r => PF.map(x => r[x[0]])) }); } });
  document.addEventListener('change', e => { const t = e.target, el = psRoot(); if (!t || !el || !el.contains(t)) return;
    if (t.id === 'wPsAll') { psVis().filter(r => psAct(r) && psNum(r.Qty_Allocated) > 0).forEach(r => { if (t.checked) PS.sel.add(r._id); else PS.sel.delete(r._id); }); psDraw(); return; }
    if (t.classList.contains('wps-cb')) { const id = +t.dataset.id; if (t.checked) PS.sel.add(id); else PS.sel.delete(id); psSync(); return; }
    if (t.dataset.psf2 === 'f') { PS.f = t.value; psDraw(); return; }
    if (t.dataset.psf) { const id = +t.dataset.id, k = t.dataset.psf; (PS.ed[id] = PS.ed[id] || {})[k] = t.value.trim();
      if (k === 'Rack_Code') { const f = typeof srkFind === 'function' ? srkFind(t.value.trim()) : null, row = PS.rows.find(x => x._id === id); if (f && row) { const ed = PS.ed[id]; if (!String(ed.Storage_Location != null ? ed.Storage_Location : row.Storage_Location || '').trim() && f.loc) ed.Storage_Location = f.loc; if (!String(ed.PLT_Rack_Nr != null ? ed.PLT_Rack_Nr : row.PLT_Rack_Nr || '').trim() && f.r3d) ed.PLT_Rack_Nr = f.r3d; } }
      PS.sel.add(id); psDraw(); } });
  document.addEventListener('input', e => { const t = e.target, el = psRoot(); if (t && el && el.contains(t) && t.dataset.psf2 === 'q') { PS.q = t.value; clearTimeout(psSt._t); psSt._t = setTimeout(() => { psDraw(); const q = psRoot().querySelector('[data-psf2=q]'); if (q) { q.focus(); q.setSelectionRange(q.value.length, q.value.length); } }, 250); } });
})();

/* ---------- print the picking list together with the SKUs that have no batch / are short ---------- */
(function () {
  const E = escapeHtml, nf = n => Number(n).toLocaleString(undefined, { maximumFractionDigits: 6 });
  function noBatch() {
    const m = new Map();
    (wFefoState.results || []).forEach(r => {
      const nb = !r.batchCode, short = Number(r.qtyRemaining) > 1e-9; if (!nb && !short) return;
      const k = String(r.sku || ''), gv = r.groupValues || {}, dk = Object.keys(gv).find(x => /desc/i.test(x)), o = m.get(k) || { sku: r.sku, desc: (dk && gv[dk]) || (typeof wUom_desc === 'function' ? wUom_desc(r.sku) : '') || '', req: 0, got: 0, short: 0, orig: [], st: new Set(), n: 0 };
      o.req += Number(r.qty) || 0; o.got += Number(r.qtyAllocated) || 0; o.short += nb ? (Number(r.qty) || 0) : (Number(r.qtyRemaining) || 0); if (r.origDisplay) o.orig.push(r.origDisplay); o.st.add(nb ? 'NO BATCH' : (r.status || 'INSUFFICIENT')); o.n++; m.set(k, o);
    });
    return [...m.values()];
  }
  function extra(list, no) {
    if (!list.length) return '';
    const th = 'style="text-align:left;padding:5px 7px;border:1px solid #999;background:#fee2e2"', td = 'style="padding:4px 7px;border:1px solid #bbb"', tn = 'style="padding:4px 7px;border:1px solid #bbb;text-align:right"';
    return `<div style="margin:22px 0 6px;font:700 14px Arial;color:#991b1b">⚠ Not available — No batch / short (${list.length} SKU) · ${E(no)}</div><table style="border-collapse:collapse;width:100%;font:12px Arial"><thead><tr>${['#', 'SKU', 'Item description', 'Ordered', 'Requested (pcs)', 'Allocated (pcs)', 'Short (pcs)', 'Status'].map(h => `<th ${th}>${h}</th>`).join('')}</tr></thead><tbody>${list.map((o, i) => `<tr><td ${td}>${i + 1}</td><td ${td}><b>${E(o.sku)}</b></td><td ${td}>${E(o.desc)}</td><td ${td}>${E(o.orig.join(' + '))}</td><td ${tn}>${nf(o.req)}</td><td ${tn}>${nf(o.got)}</td><td ${tn}><b>${nf(o.short)}</b></td><td ${td}>${E([...o.st].join(', '))}</td></tr>`).join('')}</tbody></table>`;
  }
  document.addEventListener('click', e => {
    if (!e.target.closest || !e.target.closest('#wPickPrintNbBtn')) return;
    if (!wUomState.table.size) return; const unit = $('wPickUnit').value, t = wPick_table(unit, true), list = noBatch();
    if (!t.data.length && !list.length) return;
    const no = npDocNo('PL'); wFefoState.docNo = no; let html = plPfApply(wPick_doc(unit, t.data.length ? t : { headers: t.headers, data: [], totals: [] }, no), 'wpick');
    const ex = extra(list, no); if (ex) html = /<\/body>/i.test(html) ? html.replace(/<\/body>/i, ex + '</body>') : html + ex;
    npOpenPrint(html, 'Picking list ' + no + ' + no batch');
    wFefo_setStatus(`🖨 Picking list ${no} opened with ${list.length} No-batch / short SKU(s) listed below the table.`, 'success'); w_logToActivity(`Picking list ${no} (+ ${list.length} no batch)`);
  });
})();

/* the e-mail window always opens IN FRONT of whatever window it was started from (e.g. Source rows) */
(function () {
  const o = window.wMail_open; if (typeof o !== 'function') return;
  window.wMail_open = function () { const r = o.apply(this, arguments);
    const up = () => { const mm = document.querySelector('#wMailModal'); if (!mm) return; let top = 0; [...document.body.children].forEach(x => { if (x === mm || !(x instanceof HTMLElement)) return; const z = parseInt(getComputedStyle(x).zIndex, 10); if (isFinite(z) && z > top && z < 2147483640) top = z; }); mm.style.setProperty('z-index', String(Math.min(2147483645, Math.max(2147483400, top + 1))), 'important'); };
    up(); setTimeout(up, 60); setTimeout(up, 350); return r; };
})();
