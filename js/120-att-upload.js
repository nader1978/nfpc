/* ============================================================
   📋 Daily attendance upload from the Data Upload page.
   Attendance Analytics holds a full year of biometric records and is slow to open; this card on the Data Upload page loads the daily
   Attendance Detail Report into the same attendance data (same rules: add / update or overwrite repeated dates, kept in the browser and
   in SharePoint) WITHOUT drawing the Attendance Analytics page. Attendance Analytics, OT Observations and Warehouse Productivity read the result.
   ============================================================ */
(function () {
  const Q = s => document.querySelector(s), E = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const U = window.ATTUP = { busy: false };
  const can = () => { try { return hasPerm('att') || hasPerm('uploader'); } catch (e) { return true; } };

  function info() {
    const el = Q('#attUpInfo'); if (!el) return;
    try {
      if (typeof at !== 'undefined' && at.rows && at.rows.length) { const d = atDates(); el.innerHTML = `In memory: <b>${plF(at.rows.length)}</b> records · <b>${new Set(at.rows.map(r => r.id)).size}</b> employees · ${atDateLabel(d[0])} → ${atDateLabel(d[d.length - 1])}${at.file ? ' · last file “' + E(at.file) + '”' : ''}${at.loaded ? ' · loaded ' + E(at.loaded) : ''}.`; }
      else el.textContent = 'The attendance already stored (browser / SharePoint) is read when you upload, so the new days are added to it.';
    } catch (e) { el.textContent = ''; }
  }
  function card() {
    const v = Q('#view-uploader'); if (!v) return null; let c = Q('#attUpCard'); if (c) return c;
    c = document.createElement('div'); c.className = 'card'; c.id = 'attUpCard';
    c.innerHTML = `<div class="card-header"><div class="card-title">📋 Daily Attendance <span class="badge role-admin" style="background:#e0f2fe;color:#075985">ATTENDANCE DETAIL REPORT</span></div></div>
<div class="card-desc">Load the daily biometric <b>Attendance Detail Report</b> here — it goes into the same attendance data used by <b>Attendance Analytics</b>, <b>OT Observations</b> and <b>Warehouse Productivity</b>, without opening Attendance Analytics (which is slow because it holds the whole year).</div>
<div class="form-grid"><div class="form-group"><label>When the file has dates already loaded</label><select id="attUpMode"><option value="merge">Add / update (match on date + employee)</option><option value="replace">Replace everything with this file</option></select></div></div>
<div class="dropzone" id="attUpDrop" tabindex="0"><div class="icon">📋</div><div class="primary">Click to browse or drag &amp; drop the Attendance Detail Report</div><div class="secondary">.xlsx / .xls / .csv — the biometric Attendance Detail Report</div><input type="file" id="attUpFile" accept=".xlsx,.xls,.csv" hidden /></div>
<div id="attUpMsg" class="status-msg"></div><div id="attUpInfo" class="text-sm" style="margin-top:6px;color:var(--gray-600)"></div>`;
    const first = v.querySelector('.card'); (first && first.nextSibling) ? first.parentNode.insertBefore(c, first.nextSibling) : v.appendChild(c);
    const dz = c.querySelector('#attUpDrop'), fi = c.querySelector('#attUpFile');
    dz.addEventListener('click', () => fi.click()); dz.addEventListener('keydown', e => { if (e.key === 'Enter') fi.click(); });
    fi.addEventListener('change', e => { const f = e.target.files[0]; e.target.value = ''; if (f) U.upload(f); });
    dz.addEventListener('dragover', e => { e.preventDefault(); dz.classList.add('drag'); }); dz.addEventListener('dragleave', () => dz.classList.remove('drag')); dz.addEventListener('drop', e => { e.preventDefault(); dz.classList.remove('drag'); const f = e.dataTransfer.files[0]; if (f) U.upload(f); });
    return c;
  }
  U.upload = async function (file, mode) {
    if (U.busy) return; const msg = Q('#attUpMsg'); if (!msg) return; U.busy = true; window.__atLite = true;
    try {
      if (typeof atUpload !== 'function') throw new Error('The attendance module is not available.');
      /* the stored attendance must be in memory first, otherwise the new days would replace it */
      if (!at.rows.length) { msg.className = 'status-msg'; msg.textContent = 'Reading the stored attendance…'; try { atLoad(); } catch (e) { } if (!at.rows.length) { try { await atIdbRestore(); } catch (e) { } } if (!at.rows.length && atSpOk()) { try { await atSpSync(true); } catch (e) { } } }
      await atUpload(file, { lite: true, msg, mode: mode || (Q('#attUpMode') || {}).value || 'merge' });
    } catch (e) { msg.className = 'status-msg err'; msg.textContent = '✘ ' + (e.message || e); }
    finally { window.__atLite = false; U.busy = false; info(); }
  };
  const show = () => { if (!can()) return; card(); info(); };
  document.querySelectorAll('.nav-item[data-view="uploader"]').forEach(n => n.addEventListener('click', () => setTimeout(show, 0)));
  setTimeout(show, 1500);
})();
