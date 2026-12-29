/* ============================================================
   ✍ DOCUMENT SIGNING — open a PDF / JPG / PNG / Word / Excel file, place a signature (drawn, typed, uploaded or saved),
   text, date and time stamp anywhere on any page by dragging, and download / save the signed PDF.
   - PDF: the original pages are kept and the marks are added on top (pdf-lib). Other files are turned into pages first
     (Word via mammoth, Excel via SheetJS, both drawn with html2canvas) and the signed result is always a PDF.
   - Saved signatures: this browser + SharePoint (ORBIT_Data/signatures/<user>.json). Signed files: ORBIT_Data/signed-docs/.
   - Libraries are loaded from the CDN only when this page is used.
   ============================================================ */
(function () {
  'use strict';
  const Q = s => document.querySelector(s), esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const CDN = { pdfjs: 'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.min.js', worker: 'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.worker.min.js', pdflib: 'https://cdn.jsdelivr.net/npm/pdf-lib@1.17.1/dist/pdf-lib.min.js', mammoth: 'https://cdn.jsdelivr.net/npm/mammoth@1.6.0/mammoth.browser.min.js', h2c: 'https://cdn.jsdelivr.net/npm/html2canvas@1.4.1/dist/html2canvas.min.js' };
  const D = { tab: 'sign', hist: null, hq: '', herr: '', name: '', kind: '', bytes: null, pages: [], items: [], sel: null, zoom: 1, busy: false, msg: '', pend: null, signed: [], sigs: [], sigLoaded: false };
  const uname = () => { try { return String(currentUser.username || currentUser.email || currentUser.name || 'user').toLowerCase().replace(/[^a-z0-9._-]+/g, '_'); } catch (e) { return 'user'; } };
  const dname = () => { try { return currentUser.name || currentUser.username || ''; } catch (e) { return ''; } };
  const pad = n => String(n).padStart(2, '0'), uid = () => Math.random().toString(36).slice(2, 9);
  const dstr = (d = new Date()) => pad(d.getDate()) + '/' + pad(d.getMonth() + 1) + '/' + d.getFullYear();
  const tstr = (d = new Date()) => { const p = {}; new Intl.DateTimeFormat('en-GB', { timeZone: 'Asia/Dubai', hourCycle: 'h23', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit' }).formatToParts(d).forEach(x => p[x.type] = x.value); return p.day + '/' + p.month + '/' + p.year + ' ' + p.hour + ':' + p.minute + ':' + p.second; };
  const clamp = (v, a, b) => Math.max(a, Math.min(b, v));
  const loadScript = src => new Promise((res, rej) => { if (document.querySelector('script[data-ds="' + src + '"]')) return res(); const s = document.createElement('script'); s.src = src; s.dataset.ds = src; s.onload = () => res(); s.onerror = () => rej(new Error('Could not load ' + src.split('/').slice(-1)[0] + ' (internet / CDN blocked?)')); document.head.appendChild(s); });
  async function lib(k) {
    if (k === 'pdfjs') { if (!window.pdfjsLib) await loadScript(CDN.pdfjs); if (!pdfjsLib.GlobalWorkerOptions.workerSrc) { try { const t = await (await fetch(CDN.worker)).text(); pdfjsLib.GlobalWorkerOptions.workerSrc = URL.createObjectURL(new Blob([t], { type: 'text/javascript' })); } catch (e) { pdfjsLib.GlobalWorkerOptions.workerSrc = CDN.worker; } } }
    else if (k === 'pdflib') { if (!window.PDFLib) await loadScript(CDN.pdflib); }
    else if (k === 'mammoth') { if (!window.mammoth) await loadScript(CDN.mammoth); }
    else if (k === 'h2c') { if (!window.html2canvas) await loadScript(CDN.h2c); }
  }
  const dl = (blob, name) => { const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1500); };
  const u8 = url => { const b = atob(url.split(',')[1]), u = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) u[i] = b.charCodeAt(i); return u; };
  const toBlob = (cv, type, q) => new Promise(r => cv.toBlob(r, type, q));

  /* ---------- SharePoint ---------- */
  const GR = 'https://graph.microsoft.com/v1.0/sites/', encP = p => p.split('/').map(encodeURIComponent).join('/');
  async function spPutBlob(path, blob, mode) {
    const { siteId, token } = await plSp(), cb = mode || 'rename';
    if (blob.size <= 3900000) { const r = await fetchWithRetry(`${GR}${siteId}/drive/root:/${encP(path)}:/content?@microsoft.graph.conflictBehavior=${cb}`, { method: 'PUT', headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/octet-stream' }, body: blob }, 'save'); if (!r.ok) throw new Error('SharePoint HTTP ' + r.status); return r.json(); }
    const s = await fetchWithRetry(`${GR}${siteId}/drive/root:/${encP(path)}:/createUploadSession`, { method: 'POST', headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' }, body: JSON.stringify({ item: { '@microsoft.graph.conflictBehavior': cb } }) }, 'upload session'); if (!s.ok) throw new Error('SharePoint HTTP ' + s.status);
    const url = (await s.json()).uploadUrl, CH = 327680 * 10; let pos = 0, last = null;
    while (pos < blob.size) { const end = Math.min(pos + CH, blob.size), r = await fetch(url, { method: 'PUT', headers: { 'Content-Range': `bytes ${pos}-${end - 1}/${blob.size}` }, body: blob.slice(pos, end) }); if (!r.ok && r.status !== 202) throw new Error('SharePoint upload HTTP ' + r.status); if (r.status !== 202) last = await r.json(); pos = end; }
    return last || {};
  }
  async function spGetText(path) { const { siteId, token } = await plSp(), r = await fetchWithRetry(`${GR}${siteId}/drive/root:/${encP(path)}:/content`, { headers: { Authorization: `Bearer ${token}` } }, 'load'); if (r.status === 404) return null; if (!r.ok) throw new Error('SharePoint HTTP ' + r.status); return r.text(); }
  async function spList(path) { const { siteId, token } = await plSp(), r = await fetchWithRetry(`${GR}${siteId}/drive/root:/${encP(path)}:/children?$top=200&$orderby=lastModifiedDateTime desc`, { headers: { Authorization: `Bearer ${token}` } }, 'list'); if (r.status === 404) return []; if (!r.ok) throw new Error('SharePoint HTTP ' + r.status); return (await r.json()).value || []; }

  /* ---------- saved signatures ---------- */
  const SIGK = () => 'orbit_dsign_sigs_' + uname(), SIGP = () => 'ORBIT_Data/signatures/' + uname() + '.json';
  async function sigsLoad() {
    try { D.sigs = JSON.parse(localStorage.getItem(SIGK()) || '[]'); } catch (e) { D.sigs = []; } drawSide();
    try { const t = await spGetText(SIGP()); if (t) { const sp = JSON.parse(t) || []; const have = new Set(D.sigs.map(s => s.id)); sp.forEach(s => { if (!have.has(s.id)) D.sigs.push(s); }); try { localStorage.setItem(SIGK(), JSON.stringify(D.sigs)); } catch (e) { } } } catch (e) { }
    D.sigLoaded = true; drawSide();
  }
  async function sigsSave() { try { localStorage.setItem(SIGK(), JSON.stringify(D.sigs)); } catch (e) { } try { await spPutBlob(SIGP(), new Blob([JSON.stringify(D.sigs)]), 'replace'); } catch (e) { D.msg = '⚠ signature saved on this device only (' + (e.message || e) + ')'; draw(); } }
  async function signedLoad() { try { D.signed = (await spList('ORBIT_Data/signed-docs')).filter(x => x.file).slice(0, 15); } catch (e) { D.signed = []; } drawSide(); }

  /* ---------- text / signature images ---------- */
  function textImg(text, color, bold) {
    const c = document.createElement('canvas'), x = c.getContext('2d'), fs = 64, f = (bold ? '700 ' : '') + fs + 'px "Segoe UI",Arial,sans-serif', lines = String(text || ' ').split('\n'); x.font = f;
    const wd = Math.max(8, ...lines.map(l => x.measureText(l).width)); c.width = Math.ceil(wd) + 16; c.height = Math.ceil(lines.length * fs * 1.25) + 16; x.font = f; x.fillStyle = color || '#111827'; x.textBaseline = 'top';
    lines.forEach((l, i) => x.fillText(l, 8, 8 + i * fs * 1.25)); return { url: c.toDataURL('image/png'), w: c.width, h: c.height };
  }
  function trim(cv) {
    const x = cv.getContext('2d'), d = x.getImageData(0, 0, cv.width, cv.height).data; let a = cv.width, b = cv.height, c = 0, e = 0;
    for (let j = 0; j < cv.height; j++) for (let i = 0; i < cv.width; i++) if (d[(j * cv.width + i) * 4 + 3] > 8) { if (i < a) a = i; if (i > c) c = i; if (j < b) b = j; if (j > e) e = j; }
    if (c < a || e < b) return null; const p = 6, o = document.createElement('canvas'); o.width = c - a + 1 + p * 2; o.height = e - b + 1 + p * 2; o.getContext('2d').drawImage(cv, a, b, c - a + 1, e - b + 1, p, p, c - a + 1, e - b + 1); return { url: o.toDataURL('image/png'), w: o.width, h: o.height };
  }

  /* ---------- document loading ---------- */
  const A4W = 794, A4H = 1123, VIEWW = 820;
  function msg(t) { D.msg = t; const m = Q('#dsMsg'); if (m) m.textContent = t; }
  async function openFile(file) {
    if (!file) return; const ext = (file.name.split('.').pop() || '').toLowerCase();
    D.busy = true; D.name = file.name; D.pages = []; D.items = []; D.sel = null; D.bytes = null; D.kind = ''; draw(); msg('⏳ Opening ' + file.name + '…');
    try {
      const buf = await file.arrayBuffer();
      if (ext === 'pdf') await openPdf(buf);
      else if (['jpg', 'jpeg', 'png', 'gif', 'webp', 'bmp'].includes(ext)) await openImage(file, buf, ext);
      else if (ext === 'docx') await openDocx(buf);
      else if (['xlsx', 'xls', 'xlsm', 'csv'].includes(ext)) await openSheet(buf, ext);
      else if (ext === 'doc') throw new Error('Old .doc files cannot be read here — save it as .docx or PDF in Word and open that.');
      else throw new Error('This file type is not supported (use PDF, JPG, PNG, Word .docx or Excel).');
      msg(D.pages.length + ' page(s) · drag the marks where you want them, then download or save the signed PDF');
    } catch (e) { D.pages = []; D.kind = ''; msg('⚠ ' + (e.message || e)); }
    D.busy = false; draw();
  }
  async function openPdf(buf) {
    await lib('pdfjs'); D.bytes = new Uint8Array(buf.slice(0)); D.kind = 'pdf'; const pdf = await pdfjsLib.getDocument({ data: new Uint8Array(buf.slice(0)) }).promise, n = Math.min(pdf.numPages, 80);
    for (let i = 1; i <= n; i++) { msg('⏳ Rendering page ' + i + ' / ' + pdf.numPages + '…'); const pg = await pdf.getPage(i), v1 = pg.getViewport({ scale: 1 }), sc = VIEWW / v1.width * Math.min(2, window.devicePixelRatio || 1.5), vp = pg.getViewport({ scale: sc }), cv = document.createElement('canvas'); cv.width = Math.ceil(vp.width); cv.height = Math.ceil(vp.height); await pg.render({ canvasContext: cv.getContext('2d'), viewport: vp }).promise; D.pages.push({ cv, wpt: v1.width, hpt: v1.height, rot: pg.rotate || 0 }); }
    if (pdf.numPages > n) D.pend = 'Only the first ' + n + ' pages are opened.';
  }
  async function openImage(file, buf, ext) {
    D.kind = 'img'; const url = URL.createObjectURL(new Blob([buf], { type: file.type || 'image/' + ext })), im = await new Promise((r, j) => { const i = new Image(); i.onload = () => r(i); i.onerror = () => j(new Error('The image could not be read.')); i.src = url; }), k = Math.min(1, 2400 / Math.max(im.naturalWidth, im.naturalHeight)), cv = document.createElement('canvas'); cv.width = Math.round(im.naturalWidth * k); cv.height = Math.round(im.naturalHeight * k); const x = cv.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, cv.width, cv.height); x.drawImage(im, 0, 0, cv.width, cv.height); URL.revokeObjectURL(url); D.pages.push({ cv, img: true });
  }
  async function sliceToPages(el, w, h) {
    await lib('h2c'); const cv = await html2canvas(el, { scale: 1.6, backgroundColor: '#ffffff', useCORS: true, logging: false, width: w, windowWidth: w }), ph = Math.round(h * 1.6), total = Math.max(1, Math.ceil(cv.height / ph));
    for (let i = 0; i < Math.min(total, 80); i++) { const c = document.createElement('canvas'); c.width = cv.width; c.height = ph; const x = c.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height); x.drawImage(cv, 0, i * ph, cv.width, Math.min(ph, cv.height - i * ph), 0, 0, cv.width, Math.min(ph, cv.height - i * ph)); D.pages.push({ cv: c, img: true }); }
  }
  async function openDocx(buf) {
    await lib('mammoth'); D.kind = 'doc'; const r = await mammoth.convertToHtml({ arrayBuffer: buf }), host = document.createElement('div');
    host.style.cssText = `position:fixed;left:-99999px;top:0;width:${A4W}px;padding:56px 64px;box-sizing:border-box;background:#fff;color:#111;font:14px/1.5 Calibri,Arial,sans-serif`; host.innerHTML = `<style>table{border-collapse:collapse}td,th{border:1px solid #999;padding:3px 6px}img{max-width:100%}p{margin:0 0 8px}</style>` + r.value; document.body.appendChild(host);
    try { await new Promise(r => setTimeout(r, 300)); await sliceToPages(host, A4W, A4H); } finally { host.remove(); }
  }
  async function openSheet(buf, ext) {
    if (typeof XLSX === 'undefined') throw new Error('The Excel reader is not available.'); D.kind = 'sheet'; const wb = XLSX.read(buf, { type: 'array', cellDates: true }), host = document.createElement('div');
    host.style.cssText = `position:fixed;left:-99999px;top:0;width:${A4H}px;padding:36px 40px;box-sizing:border-box;background:#fff;color:#111;font:12px/1.4 Calibri,Arial,sans-serif`;
    host.innerHTML = `<style>table{border-collapse:collapse;margin-bottom:24px}td,th{border:1px solid #9ca3af;padding:2px 6px;white-space:nowrap}h3{margin:0 0 6px;font-size:15px}</style>` + wb.SheetNames.map(n => `<h3>${esc(n)}</h3>` + XLSX.utils.sheet_to_html(wb.Sheets[n], { header: '', footer: '' }).replace(/<\/?(html|head|body)[^>]*>/gi, '')).join(''); document.body.appendChild(host);
    try { await new Promise(r => setTimeout(r, 300)); await sliceToPages(host, A4H, A4W); } finally { host.remove(); }
  }

  /* ---------- items ---------- */
  const pgOf = () => { const box = Q('#dsPages'); if (!box) return 0; const r = box.getBoundingClientRect(), mid = r.top + r.height / 2; let best = 0, bd = 1e9; box.querySelectorAll('.ds-pg').forEach((p, i) => { const q = p.getBoundingClientRect(), d = mid >= q.top && mid <= q.bottom ? 0 : Math.min(Math.abs(q.top - mid), Math.abs(q.bottom - mid)); if (d < bd) { bd = d; best = i; } }); return best; };
  function addItem(o) { if (!D.pages.length) { msg('Open a document first.'); return; } const pg = o.page != null ? o.page : pgOf(), P = D.pages[pg], it = Object.assign({ id: uid(), page: pg, x: 0.3, y: 0.4, w: 0.2, ar: 0.3 }, o); it.page = pg; it.x = clamp(it.x, 0, 1 - it.w); const h = hOf(it, P); it.y = clamp(it.y, 0, Math.max(0, 1 - h)); D.items.push(it); D.sel = it.id; draw(); const e = Q('.ds-it[data-id="' + it.id + '"]'); if (e && e.scrollIntoView) e.scrollIntoView({ block: 'nearest' }); }
  const hOf = (it, P) => it.w * it.ar * (P.cv.width / P.cv.height);
  function addText(text, extra) { const c = (extra && extra.color) || '#111827', b = !!(extra && extra.bold), t = textImg(text, c, b), fs = 0.026, w = t.w / 64 * fs; addItem(Object.assign({ type: 'text', text, color: c, bold: b, url: t.url, cw: t.w, w, ar: t.h / t.w, fs }, extra && extra.page != null ? { page: extra.page } : {})); }
  function updText(it, text, color, bold) { const t = textImg(text, color, bold); it.text = text; it.color = color; it.bold = bold; it.url = t.url; it.cw = t.w; it.w = clamp(t.w / 64 * it.fs, 0.02, 1); it.ar = t.h / t.w; }
  function placeSig(s) { addItem({ type: 'sig', url: s.url, w: 0.22, ar: s.h / s.w, x: 0.55, y: 0.8 }); }
  const sel = () => D.items.find(i => i.id === D.sel);

  /* ---------- rendering ---------- */
  function css() {
    if (Q('#dsCss')) return; const s = document.createElement('style'); s.id = 'dsCss';
    s.textContent = `#view-dsign .ds-bar{display:flex;gap:6px;flex-wrap:wrap;align-items:center;margin-bottom:8px}#view-dsign .ds-main{display:flex;gap:12px;align-items:flex-start}#view-dsign .ds-side{width:230px;flex:none;border:1px solid var(--border,#e2e8f0);border-radius:12px;padding:10px;max-height:78vh;overflow:auto}#view-dsign .ds-pages{flex:1;min-width:0;background:#e5e7eb;border-radius:12px;padding:14px;max-height:78vh;overflow:auto;text-align:center}#view-dsign .ds-pg{position:relative;margin:0 auto 14px;background:#fff;box-shadow:0 2px 10px rgba(0,0,0,.25);display:block}#view-dsign .ds-pg canvas{display:block;width:100%;height:auto}#view-dsign .ds-pn{position:absolute;right:6px;top:-1px;font-size:10px;background:#334155;color:#fff;padding:1px 6px;border-radius:0 0 4px 4px;opacity:.8}#view-dsign .ds-it{position:absolute;cursor:move;touch-action:none;outline:1px dashed transparent;user-select:none}#view-dsign .ds-it:hover{outline-color:#6366f1}#view-dsign .ds-it.sel{outline:2px solid #4f46e5;background:rgba(99,102,241,.06)}#view-dsign .ds-it img{width:100%;display:block;pointer-events:none}#view-dsign .ds-h{position:absolute;right:-7px;bottom:-7px;width:13px;height:13px;border-radius:50%;background:#4f46e5;border:2px solid #fff;cursor:nwse-resize;display:none}#view-dsign .ds-it.sel .ds-h{display:block}#view-dsign .ds-sg{border:1px solid var(--border,#e2e8f0);border-radius:8px;padding:4px;margin-bottom:6px;background:#fff;cursor:pointer;position:relative}#view-dsign .ds-sg:hover{border-color:#6366f1}#view-dsign .ds-sg img{width:100%;height:46px;object-fit:contain;display:block}#view-dsign .ds-sg b{position:absolute;right:4px;top:2px;color:#b91c1c;font-size:12px}#view-dsign .ds-prop textarea{width:260px;height:32px;min-height:32px}#view-dsign .ds-prop{display:flex;gap:8px;align-items:center;flex-wrap:wrap;padding:6px 10px;margin-bottom:8px;border:1px solid var(--border,#e2e8f0);border-radius:10px}#dsSigWin canvas{border:1px dashed #94a3b8;border-radius:8px;background:#fff;touch-action:none;max-width:100%}@media(max-width:900px){#view-dsign .ds-main{flex-direction:column}#view-dsign .ds-side{width:auto}}`;
    document.head.appendChild(s);
  }
  function draw() {
    const v = Q('#dsBody'); if (!v) return; const has = D.pages.length > 0;
    const tabs = `<div class="ds-bar" style="margin-bottom:10px"><button type="button" class="${D.tab === 'sign' ? 'success' : 'ghost'}" data-ds="tab" data-t="sign">✍ Sign a document</button><button type="button" class="${D.tab === 'hist' ? 'success' : 'ghost'}" data-ds="tab" data-t="hist">🕘 History</button></div>`;
    if (D.tab === 'hist') { v.innerHTML = tabs + histHtml(); return; }
    v.innerHTML = tabs + `<div class="ds-bar"><button type="button" class="success" data-ds="open">📂 Open document</button><span class="text-sm" style="opacity:.7">PDF · JPG · PNG · Word (.docx) · Excel</span>
      <span style="flex:1"></span>${has ? `<button type="button" class="ghost small" data-ds="zo">−</button><span class="text-sm">${Math.round(D.zoom * 100)}%</span><button type="button" class="ghost small" data-ds="zi">＋</button><button type="button" class="success" data-ds="dl">⬇ Download signed PDF</button><button type="button" class="secondary" data-ds="sp">☁ Save to SharePoint</button>` : ''}</div>
      ${has ? `<div class="ds-bar"><b class="text-sm">Share the signed PDF:</b><button type="button" class="secondary small" data-ds="mail">✉ E-mail</button><button type="button" class="secondary small" data-ds="print">🖨 Print</button><button type="button" class="secondary small" data-ds="wa" style="color:#15803d">🟢 WhatsApp</button></div>` : ''}
      <div class="ds-bar"><button type="button" class="secondary small" data-ds="sig"${has ? '' : ' disabled'}>✍ Signature…</button><button type="button" class="secondary small" data-ds="txt"${has ? '' : ' disabled'}>＋ Text</button><button type="button" class="secondary small" data-ds="date"${has ? '' : ' disabled'}>📅 Date</button><button type="button" class="secondary small" data-ds="ts"${has ? '' : ' disabled'}>🕒 Date &amp; time</button><button type="button" class="secondary small" data-ds="nm"${has ? '' : ' disabled'}>👤 My name</button><button type="button" class="secondary small" data-ds="stamp"${has ? '' : ' disabled'}>🔖 Signed by + time</button>
      <span id="dsMsg" class="text-sm" style="margin-left:8px;opacity:.85">${esc(D.msg)}</span></div><div id="dsProp"></div>
      <div class="ds-main"><div class="ds-side" id="dsSide"></div><div class="ds-pages" id="dsPages">${has ? '' : `<div style="padding:60px 10px;color:#64748b">${D.busy ? '⏳ Please wait…' : 'Open a document to start. You can sign PDF, JPG / PNG, Word (.docx) and Excel files.<br><br><button type="button" class="success" data-ds="open">📂 Open document</button>'}</div>`}</div></div>`;
    const box = Q('#dsPages'); if (box) D.pages.forEach((P, i) => { const d = document.createElement('div'); d.className = 'ds-pg'; d.dataset.i = i; d.style.width = Math.round(VIEWW * D.zoom) + 'px'; d.appendChild(P.cv); const n = document.createElement('span'); n.className = 'ds-pn'; n.textContent = (i + 1) + ' / ' + D.pages.length; d.appendChild(n); const ov = document.createElement('div'); ov.className = 'ds-ov'; d.appendChild(ov); box.appendChild(d); });
    items(); drawSide(); drawProp();
  }
  function items() {
    document.querySelectorAll('#dsPages .ds-pg').forEach((pg, i) => { const ov = pg.querySelector('.ds-ov'); ov.innerHTML = ''; const P = D.pages[i]; D.items.filter(it => it.page === i).forEach(it => { const e = document.createElement('div'); e.className = 'ds-it' + (it.id === D.sel ? ' sel' : ''); e.dataset.id = it.id; e.style.cssText = `left:${it.x * 100}%;top:${it.y * 100}%;width:${it.w * 100}%`; e.innerHTML = `<img src="${it.url}" alt=""><i class="ds-h"></i>`; ov.appendChild(e); }); });
  }
  function drawSide() {
    const s = Q('#dsSide'); if (!s) return;
    s.innerHTML = `<div style="font-weight:700;margin-bottom:6px">✍ My signatures</div>${D.sigs.map(g => `<div class="ds-sg" data-sg="${esc(g.id)}" title="Click to place on the page"><img src="${g.url}" alt=""><div class="text-sm" style="text-align:center">${esc(g.name || '')}</div><b data-sgx="${esc(g.id)}" title="Delete">✕</b></div>`).join('') || `<div class="text-sm" style="opacity:.7;margin-bottom:6px">${D.sigLoaded ? 'No saved signature yet.' : 'Loading…'}</div>`}<button type="button" class="secondary small" data-ds="sig" style="width:100%"${D.pages.length ? '' : ' disabled'}>＋ New signature</button>
      <div style="font-weight:700;margin:14px 0 6px">☁ Signed files <button type="button" class="ghost small" data-ds="rf" title="Refresh">↻</button></div>${D.signed.map(f => `<div class="text-sm" style="margin-bottom:5px"><a href="${esc(f.webUrl || '#')}" target="_blank" rel="noopener">${esc(f.name)}</a><br><span style="opacity:.6">${esc((f.lastModifiedDateTime || '').slice(0, 10))} · ${Math.round((f.size || 0) / 1024)} KB</span></div>`).join('') || '<div class="text-sm" style="opacity:.7">None yet.</div>'}`;
  }
  function drawProp() {
    const p = Q('#dsProp'); if (!p) return; const it = sel(); if (!it) { p.innerHTML = D.pages.length ? '<div class="text-sm" style="opacity:.7;margin-bottom:6px">Click a mark to select it · drag to move · drag the round handle to resize · Delete key removes it.</div>' : ''; return; }
    p.innerHTML = `<div class="ds-prop"><b>${it.type === 'sig' ? '✍ Signature' : '🔤 Text'}</b>${it.type === 'text' ? `<textarea data-dp="text" rows="1" style="min-width:220px;resize:vertical">${esc(it.text)}</textarea><label class="text-sm">Color <input type="color" data-dp="color" value="${esc(it.color)}"></label><label class="text-sm"><input type="checkbox" data-dp="bold"${it.bold ? ' checked' : ''}> Bold</label>` : ''}<label class="text-sm">Size <input type="range" data-dp="size" min="4" max="70" value="${Math.round(it.w * 100)}"></label><button type="button" class="ghost small" data-ds="all" title="Copy this mark to every page at the same place">⧉ All pages</button><button type="button" class="ghost small" data-ds="dup">⧉ Duplicate</button><button type="button" class="ghost small" style="color:#b91c1c" data-ds="del">🗑 Remove</button></div>`;
  }

  /* ---------- drag / resize ---------- */
  let drag = null;
  document.addEventListener('pointerdown', e => {
    const v = Q('#view-dsign'); if (!v || !v.contains(e.target)) return; const it = e.target.closest && e.target.closest('.ds-it'); if (!it) { if (e.target.closest && e.target.closest('#dsPages') && D.sel) { D.sel = null; items(); drawProp(); } return; }
    const m = D.items.find(x => x.id === it.dataset.id); if (!m) return; const was = D.sel; D.sel = m.id; if (was !== m.id) { document.querySelectorAll('#dsPages .ds-it.sel').forEach(x => x.classList.remove('sel')); it.classList.add('sel'); drawProp(); }
    const pg = it.closest('.ds-pg'), r = pg.getBoundingClientRect(); drag = { m, el: it, mode: e.target.classList.contains('ds-h') ? 'rs' : 'mv', sx: e.clientX, sy: e.clientY, ox: m.x, oy: m.y, ow: m.w, r, L: r.left + m.x * r.width, T: r.top + m.y * r.height }; e.preventDefault();
  });
  window.addEventListener('pointermove', e => {
    if (!drag) return; const { m, el, r } = drag, P = D.pages[m.page], dx = (e.clientX - drag.sx) / r.width, dy = (e.clientY - drag.sy) / r.height;
    if (drag.mode === 'mv') { m.x = clamp(drag.ox + dx, -0.3, 1.1 - m.w); m.y = clamp(drag.oy + dy, -0.3, 1.1); el.style.left = m.x * 100 + '%'; el.style.top = m.y * 100 + '%'; }
    else { m.w = clamp(drag.ow + dx, 0.025, 1 - m.x + 0.2); if (m.type === 'text') m.fs = m.w * 64 / m.cw; el.style.width = m.w * 100 + '%'; }
  });
  window.addEventListener('pointerup', e => {
    if (!drag) return; const { m } = drag; if (drag.mode === 'mv') {
      const els = document.elementsFromPoint(e.clientX, e.clientY).map(x => x.closest && x.closest('#dsPages .ds-pg')).filter(Boolean), tgt = els[0];
      if (tgt && +tgt.dataset.i !== m.page) { const nr = tgt.getBoundingClientRect(); m.page = +tgt.dataset.i; m.x = (drag.L + (e.clientX - drag.sx) - nr.left) / nr.width; m.y = (drag.T + (e.clientY - drag.sy) - nr.top) / nr.height; }
      const P = D.pages[m.page], h = hOf(m, P); m.x = clamp(m.x, 0, 1 - m.w); m.y = clamp(m.y, 0, Math.max(0, 1 - h));
    } else { const P = D.pages[m.page]; m.x = clamp(m.x, 0, 1 - m.w); }
    drag = null; items(); drawProp();
  });
  document.addEventListener('keydown', e => { const v = Q('#view-dsign'); if (!v || !v.classList.contains('active')) return; if ((e.key === 'Delete' || e.key === 'Backspace') && D.sel && !/INPUT|TEXTAREA|SELECT/.test((e.target.tagName || ''))) { D.items = D.items.filter(i => i.id !== D.sel); D.sel = null; items(); drawProp(); e.preventDefault(); } });

  /* ---------- signature window ---------- */
  function sigWin() {
    let w = Q('#dsSigWin'); if (w) w.remove(); w = document.createElement('div'); w.id = 'dsSigWin'; w.dataset.nohc = '1'; w.style.cssText = 'position:fixed;inset:0;z-index:2147483000;background:rgba(15,23,42,.55);display:flex;align-items:center;justify-content:center;padding:16px';
    w.innerHTML = `<div style="background:var(--card,#fff);color:inherit;border-radius:14px;max-width:680px;width:100%;max-height:92vh;overflow:auto;box-shadow:0 20px 60px rgba(0,0,0,.4)"><div style="padding:12px 16px;border-bottom:1px solid var(--border,#e2e8f0);display:flex;align-items:center;gap:8px"><b style="flex:1">✍ Create your signature</b><button type="button" class="ghost small" data-sx="x">✕ Close</button></div>
      <div style="padding:14px 16px"><div class="ds-bar"><button type="button" class="secondary small" data-st="draw">✏ Draw</button><button type="button" class="secondary small" data-st="type">Aa Type</button><button type="button" class="secondary small" data-st="up">🖼 Upload image</button></div>
      <div data-sp="draw"><canvas id="dsCv" width="640" height="220" style="width:100%"></canvas><div class="ds-bar" style="margin-top:6px"><label class="text-sm">Ink <select id="dsInk"><option value="#111827">Black</option><option value="#1d4ed8">Blue</option><option value="#0f766e">Green</option></select></label><label class="text-sm">Pen <input type="range" id="dsPen" min="1" max="8" value="3"></label><button type="button" class="ghost small" data-sx="undo">↶ Undo</button><button type="button" class="ghost small" data-sx="clr">Clear</button><span class="text-sm" style="opacity:.7">draw with mouse, finger or pen</span></div></div>
      <div data-sp="type" style="display:none"><input id="dsTyped" placeholder="Type your name" value="${esc(dname())}" style="width:100%;font-size:16px"><div class="ds-bar" style="margin-top:8px"><label class="text-sm">Style <select id="dsFont"><option value="'Brush Script MT','Segoe Script',cursive">Script</option><option value="'Lucida Handwriting','Segoe Script',cursive">Handwriting</option><option value="'Segoe Print','Comic Sans MS',cursive">Print</option><option value="Georgia,serif">Serif italic</option></select></label><label class="text-sm">Ink <select id="dsInk2"><option value="#111827">Black</option><option value="#1d4ed8">Blue</option><option value="#0f766e">Green</option></select></label></div><canvas id="dsTv" width="640" height="160" style="width:100%;margin-top:6px"></canvas></div>
      <div data-sp="up" style="display:none"><input type="file" id="dsUp" accept="image/*"><div class="ds-bar" style="margin:6px 0"><label class="text-sm"><input type="checkbox" id="dsBg" checked> Transparent background (remove white / paper)</label><label class="text-sm">Sensitivity <input type="range" id="dsTh" min="120" max="250" value="225"></label></div><div class="text-sm" style="opacity:.7;margin:0 0 6px">Photo or scan of your signature on white paper — the preview below shows it on a checkerboard so you can see what is transparent.</div><canvas id="dsUv" width="640" height="200" style="width:100%;background:repeating-conic-gradient(#e5e7eb 0% 25%,#fff 0% 50%) 50%/16px 16px"></canvas></div>
      <div class="ds-bar" style="margin-top:12px;border-top:1px solid var(--border,#e2e8f0);padding-top:10px"><label class="text-sm"><input type="checkbox" id="dsSave" checked> Save this signature for next time</label><input id="dsSName" placeholder="Name (e.g. My signature)" style="width:200px" value="Signature"><span style="flex:1"></span><button type="button" class="success" data-sx="use">✔ Use this signature</button></div></div></div>`;
    document.body.appendChild(w);
    const cv = w.querySelector('#dsCv'), x = cv.getContext('2d'); let strokes = [], cur = null, mode = 'draw', upCv = null;
    const redraw = () => { x.clearRect(0, 0, cv.width, cv.height); strokes.forEach(s => { x.strokeStyle = s.c; x.lineWidth = s.w; x.lineCap = x.lineJoin = 'round'; x.beginPath(); s.p.forEach((q, i) => i ? x.lineTo(q[0], q[1]) : x.moveTo(q[0], q[1])); if (s.p.length === 1) x.lineTo(s.p[0][0] + .1, s.p[0][1]); x.stroke(); }); };
    const pt = e => { const r = cv.getBoundingClientRect(); return [(e.clientX - r.left) * cv.width / r.width, (e.clientY - r.top) * cv.height / r.height]; };
    cv.addEventListener('pointerdown', e => { cv.setPointerCapture(e.pointerId); cur = { c: w.querySelector('#dsInk').value, w: +w.querySelector('#dsPen').value * (cv.width / cv.getBoundingClientRect().width), p: [pt(e)] }; strokes.push(cur); redraw(); e.preventDefault(); });
    cv.addEventListener('pointermove', e => { if (!cur) return; cur.p.push(pt(e)); redraw(); });
    ['pointerup', 'pointercancel'].forEach(n => cv.addEventListener(n, () => { cur = null; }));
    const typed = () => { const tv = w.querySelector('#dsTv'), t = tv.getContext('2d'); t.clearRect(0, 0, tv.width, tv.height); t.fillStyle = w.querySelector('#dsInk2').value; t.textBaseline = 'middle'; let fs = 110; const f = w.querySelector('#dsFont').value, txt = w.querySelector('#dsTyped').value || ' '; const it = /serif/i.test(f) && /Georgia/.test(f) ? 'italic ' : ''; do { t.font = `${it}${fs}px ${f}`; fs -= 4; } while (t.measureText(txt).width > tv.width - 30 && fs > 20); t.fillText(txt, 15, tv.height / 2); };
    const show = m => { mode = m; w.querySelectorAll('[data-sp]').forEach(d => d.style.display = d.dataset.sp === m ? '' : 'none'); if (m === 'type') typed(); };
    w.addEventListener('input', e => { if (['dsTyped', 'dsInk2'].includes(e.target.id)) typed(); });
    let upSrc = null;
    const applyUp = () => { if (!upSrc) return; const tmp = document.createElement('canvas'); tmp.width = upSrc.width; tmp.height = upSrc.height; const tx = tmp.getContext('2d'); tx.drawImage(upSrc, 0, 0);
      if (w.querySelector('#dsBg').checked) { const th = +w.querySelector('#dsTh').value, d = tx.getImageData(0, 0, tmp.width, tmp.height), a = d.data; for (let i = 0; i < a.length; i += 4) { const l = (a[i] * 299 + a[i + 1] * 587 + a[i + 2] * 114) / 1000; a[i + 3] = clamp((th - l) * 9, 0, 255); } tx.putImageData(d, 0, 0); }
      upCv = tmp; const uv = w.querySelector('#dsUv'), c = uv.getContext('2d'); uv.height = Math.max(40, Math.round(uv.width * tmp.height / tmp.width)); c.clearRect(0, 0, uv.width, uv.height); c.drawImage(tmp, 0, 0, uv.width, uv.height); };
    w.addEventListener('input', e => { if (e.target.id === 'dsTh') applyUp(); });
    w.addEventListener('change', e => { if (e.target.id === 'dsFont') typed(); if (e.target.id === 'dsBg') applyUp(); if (e.target.id === 'dsUp' && e.target.files[0]) { const f = e.target.files[0], u = URL.createObjectURL(f), im = new Image(); im.onload = () => { const k = Math.min(1, 1000 / Math.max(im.naturalWidth, im.naturalHeight)), src = document.createElement('canvas'); src.width = Math.round(im.naturalWidth * k); src.height = Math.round(im.naturalHeight * k); const sx = src.getContext('2d'); sx.fillStyle = '#fff'; sx.fillRect(0, 0, src.width, src.height); sx.drawImage(im, 0, 0, src.width, src.height); upSrc = src; URL.revokeObjectURL(u); applyUp(); }; im.src = u; } });
    w.addEventListener('click', e => {
      const st = e.target.closest('[data-st]'); if (st) return show(st.dataset.st); const b = e.target.closest('[data-sx]'); if (!b) return; const a = b.dataset.sx;
      if (a === 'x' || e.target === w) return w.remove(); if (a === 'clr') { strokes = []; redraw(); } if (a === 'undo') { strokes.pop(); redraw(); }
      if (a === 'use') {
        let src = null; if (mode === 'draw') { if (!strokes.length) return alert('Draw your signature first.'); src = cv; } else if (mode === 'type') { if (!(w.querySelector('#dsTyped').value || '').trim()) return alert('Type your name first.'); src = w.querySelector('#dsTv'); } else { if (!upCv) return alert('Choose an image first.'); src = upCv; }
        const t = trim(src); if (!t) return alert('Nothing to use — the signature is empty.'); const g = { id: uid(), name: (w.querySelector('#dsSName').value || 'Signature').trim(), url: t.url, w: t.w, h: t.h, at: new Date().toISOString() };
        if (w.querySelector('#dsSave').checked) { D.sigs.push(g); sigsSave(); } w.remove(); placeSig(g);
      }
    });
  }

  /* ---------- export ---------- */
  async function build() {
    await lib('pdflib'); const { PDFDocument } = PDFLib; let pdf;
    if (D.kind === 'pdf') pdf = await PDFDocument.load(D.bytes, { ignoreEncryption: true }); else pdf = await PDFDocument.create();
    const raster = async (i, P, w, h) => { const jb = await toBlob(P.cv, 'image/jpeg', 0.86), im = await pdf.embedJpg(new Uint8Array(await jb.arrayBuffer())); return im; };
    for (let i = 0; i < D.pages.length; i++) {
      const P = D.pages[i];
      if (D.kind === 'pdf') { if (P.rot) { const w = P.wpt, h = P.hpt, im = await raster(i, P); pdf.removePage(i); const np = pdf.insertPage(i, [w, h]); np.drawImage(im, { x: 0, y: 0, width: w, height: h }); } }
      else { const w = P.cv.width > P.cv.height ? 841.89 : 595.28, h = w * P.cv.height / P.cv.width, im = await raster(i, P), np = pdf.addPage([w, h]); np.drawImage(im, { x: 0, y: 0, width: w, height: h }); }
    }
    for (const it of D.items) {
      const P = D.pages[it.page]; if (!P) continue; const pg = pdf.getPage(it.page), { width, height } = pg.getSize(), im = await pdf.embedPng(u8(it.url)), w = it.w * width, h = w * it.ar; pg.drawImage(im, { x: it.x * width, y: height - it.y * height - h, width: w, height: h });
    }
    return pdf.save();
  }
  const outName = () => D.name.replace(/\.[^.]+$/, '') + '_signed.pdf';
  async function download() { try { msg('⏳ Preparing the signed PDF…'); const b = await build(); dl(new Blob([b], { type: 'application/pdf' }), outName()); logEv('Downloaded', Math.round(b.length / 1024) + ' KB'); msg('✔ Signed PDF downloaded (' + Math.round(b.length / 1024) + ' KB)'); } catch (e) { msg('⚠ ' + (e.message || e)); } }
  async function toSp() {
    try { msg('⏳ Preparing the signed PDF…'); const b = await build(), nm = outName().replace(/[\\/:*?"<>|#%]/g, '_'), it = await spPutBlob('ORBIT_Data/signed-docs/' + new Date().toISOString().slice(0, 10) + '_' + uname() + '_' + nm, new Blob([b], { type: 'application/pdf' })); msg('✔ Saved to SharePoint: ' + (it.name || nm)); logEv('Saved to SharePoint', it.name || nm); signedLoad(); } catch (e) { msg('⚠ Not saved to SharePoint: ' + (e.message || e)); }
  }

  /* ---------- history ---------- */
  const LOGK = () => 'orbit_dsign_log_' + uname();
  const logEv = (action, detail, file) => { try { const l = JSON.parse(localStorage.getItem(LOGK()) || '[]'); l.unshift({ at: new Date().toISOString(), file: file || outName(), action, detail: detail || '' }); localStorage.setItem(LOGK(), JSON.stringify(l.slice(0, 300))); } catch (e) { } };
  async function histLoad() { D.herr = ''; try { D.hist = (await spList('ORBIT_Data/signed-docs')).filter(x => x.file); } catch (e) { D.hist = []; D.herr = 'The signed files could not be read from SharePoint: ' + (e.message || e); } if (D.tab === 'hist') draw(); }
  const isAdm = () => { try { return !!(currentUser.superAdmin || currentUser.builtin || String(currentUser.role || '').toLowerCase() === 'admin'); } catch (e) { return false; } };
  const canDel = f => { if (isAdm()) return true; const m = String(f.name).match(/^(\d{4}-\d\d-\d\d)_([^_]+)_/), cb = f.createdBy && f.createdBy.user && f.createdBy.user.displayName; return !!((m && m[2] === uname()) || (cb && dname() && cb === dname())); };
  async function delFiles(list) {
    if (!list.length) return msg('Select at least one document first.');
    const ok = await spAsk('Delete ' + (list.length === 1 ? 'the signed document “' + list[0].name + '”' : list.length + ' signed documents') + ' from SharePoint?\nIt goes to the SharePoint recycle bin (the site owner can restore it).', 'Delete'); if (!ok) return;
    let n = 0, err = ''; const { siteId, token } = await plSp();
    for (const f of list) { try { const r = await fetchWithRetry(`${GR}${siteId}/drive/items/${f.id}`, { method: 'DELETE', headers: { Authorization: `Bearer ${token}` } }, 'delete'); if (r.ok || r.status === 404) { n++; logEv('Deleted', 'from SharePoint', f.name); D.hist = (D.hist || []).filter(x => x.id !== f.id); } else err = 'HTTP ' + r.status; } catch (e) { err = e.message || String(e); } }
    msg((n ? '🗑 ' + n + ' document(s) deleted. ' : '') + (err ? '⚠ ' + err : '')); draw(); signedLoad();
  }
  function histHtml() {
    const q = (D.hq || '').toLowerCase(), who = f => { const m = String(f.name).match(/^(\d{4}-\d\d-\d\d)_([^_]+)_(.*)$/); return { user: (f.createdBy && f.createdBy.user && f.createdBy.user.displayName) || (m ? m[2] : ''), doc: m ? m[3] : f.name }; };
    const rows = (D.hist || []).map(f => Object.assign({ f }, who(f))).filter(r => !q || (r.user + ' ' + r.doc).toLowerCase().includes(q));
    let lg = []; try { lg = JSON.parse(localStorage.getItem(LOGK()) || '[]'); } catch (e) { }
    const tm = t => t ? tstr(new Date(t)) : '';
    return `<div class="ds-bar"><input data-dh="q" placeholder="Search user / document…" value="${esc(D.hq)}" style="width:260px"><button type="button" class="ghost small" data-ds="hrf">↻ Refresh</button><button type="button" class="ghost small" data-ds="hall">☑ Select all</button><button type="button" class="ghost small" style="color:#b91c1c" data-ds="hdsel">🗑 Delete selected</button><span class="text-sm" style="opacity:.7">${D.hist == null ? '⏳ Reading SharePoint…' : rows.length + ' signed document(s) in ORBIT_Data/signed-docs'}</span></div>${D.herr ? `<div class="text-sm" style="color:#b91c1c;margin-bottom:6px">⚠ ${esc(D.herr)}</div>` : ''}
      <div style="overflow:auto;max-height:46vh;border:1px solid var(--border,#e2e8f0);border-radius:10px;margin-bottom:14px"><table class="g5t-t" style="width:100%"><thead><tr><th>Select</th><th>Saved on (UAE)</th><th>Signed by</th><th>Document</th><th>Size</th><th>Open</th><th>Delete</th></tr></thead><tbody>${rows.map((r, i) => `<tr><td class="c">${canDel(r.f) ? `<input type="checkbox" data-hck="${esc(r.f.id)}">` : ''}</td><td style="white-space:nowrap">${esc(tm(r.f.lastModifiedDateTime))}</td><td>${esc(r.user)}</td><td>${esc(r.doc)}</td><td class="c">${Math.round((r.f.size || 0) / 1024).toLocaleString('en-US')} KB</td><td style="white-space:nowrap"><a href="${esc(r.f.webUrl || '#')}" target="_blank" rel="noopener">Open</a>${r.f['@microsoft.graph.downloadUrl'] ? ` · <a href="${esc(r.f['@microsoft.graph.downloadUrl'])}">Download</a>` : ''}</td><td class="c">${canDel(r.f) ? `<button type="button" class="ghost small" style="color:#b91c1c" data-hd="${esc(r.f.id)}" title="Delete this signed document">🗑 Delete</button>` : '<span style="opacity:.4" title="Only the signer or an administrator can delete">—</span>'}</td></tr>`).join('') || `<tr><td colspan="7" style="text-align:center;padding:16px;color:#64748b">${D.hist == null ? 'Loading…' : 'No signed documents saved to SharePoint yet.'}</td></tr>`}</tbody></table></div>
      <div style="font-weight:700;margin-bottom:4px">My activity on this device <span class="text-sm" style="font-weight:400;opacity:.7">(downloads, e-mails, prints, WhatsApp shares)</span> <button type="button" class="ghost small" data-ds="hclr" style="color:#b91c1c">Clear</button></div>
      <div style="overflow:auto;max-height:30vh;border:1px solid var(--border,#e2e8f0);border-radius:10px"><table class="g5t-t" style="width:100%"><thead><tr><th>When (UAE)</th><th>Document</th><th>Action</th><th>Details</th></tr></thead><tbody>${lg.filter(l => !q || (l.file + ' ' + l.action + ' ' + l.detail).toLowerCase().includes(q)).map(l => `<tr><td style="white-space:nowrap">${esc(tm(l.at))}</td><td>${esc(l.file)}</td><td>${esc(l.action)}</td><td>${esc(l.detail)}</td></tr>`).join('') || '<tr><td colspan="4" style="text-align:center;padding:14px;color:#64748b">Nothing yet.</td></tr>'}</tbody></table></div>`;
  }

  /* ---------- share: e-mail / print / WhatsApp ---------- */
  const pdfBlob = async () => new Blob([await build()], { type: 'application/pdf' });
  async function b64(blob) { const u = new Uint8Array(await blob.arrayBuffer()); let t = ''; for (let i = 0; i < u.length; i += 0x8000) t += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000)); return btoa(t); }
  async function spLink(blob) {
    const nm = outName().replace(/[\\/:*?"<>|#%]/g, '_'), it = await spPutBlob('ORBIT_Data/signed-docs/' + new Date().toISOString().slice(0, 10) + '_' + uname() + '_' + nm, blob); let url = it.webUrl || '';
    try { const { siteId, token } = await plSp(), r = await fetchWithRetry(`${GR}${siteId}/drive/items/${it.id}/createLink`, { method: 'POST', headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' }, body: JSON.stringify({ type: 'view', scope: 'organization' }) }, 'share link'); if (r.ok) { const j = await r.json(); if (j.link && j.link.webUrl) url = j.link.webUrl; } } catch (e) { }
    signedLoad(); return { url, name: it.name || nm };
  }
  async function printIt() {
    try { msg('⏳ Preparing the signed PDF…'); const url = URL.createObjectURL(await pdfBlob()), f = document.createElement('iframe'); f.style.cssText = 'position:fixed;right:0;bottom:0;width:1px;height:1px;border:0;opacity:0'; f.onload = () => { try { f.contentWindow.focus(); f.contentWindow.print(); msg('🖨 Print dialog opened'); logEv('Printed', ''); } catch (e) { window.open(url, '_blank'); } }; f.src = url; document.body.appendChild(f); setTimeout(() => { f.remove(); URL.revokeObjectURL(url); }, 300000); } catch (e) { msg('⚠ ' + (e.message || e)); }
  }
  async function whatsapp() {
    const wnd = window.open('about:blank', '_blank'); const wa = u => { if (wnd && !wnd.closed) wnd.location.href = u; else window.open(u, '_blank', 'noopener'); };
    try {
      msg('⏳ Preparing the signed PDF…'); const blob = await pdfBlob(), file = new File([blob], outName(), { type: 'application/pdf' });
      if (navigator.canShare && navigator.canShare({ files: [file] })) { try { await navigator.share({ files: [file], title: outName(), text: 'Signed document: ' + outName() }); if (wnd) wnd.close(); logEv('Shared (WhatsApp / share sheet)', ''); msg('✔ Shared'); return; } catch (e) { if (e && e.name === 'AbortError') { if (wnd) wnd.close(); return; } } }
      try { msg('⏳ Saving to SharePoint to create a link…'); const L = await spLink(blob); wa('https://wa.me/?text=' + encodeURIComponent('Signed document: ' + L.name + '\n' + L.url)); logEv('WhatsApp (SharePoint link)', L.url); msg('✔ WhatsApp opened with the SharePoint link (people of your organization can open it)'); }
      catch (e) { dl(blob, outName()); wa('https://wa.me/?text=' + encodeURIComponent('Signed document: ' + outName() + ' (attached)')); msg('PDF downloaded — attach it in the WhatsApp chat. (A link could not be created: ' + (e.message || e) + ')'); }
    } catch (e) { if (wnd) wnd.close(); msg('⚠ ' + (e.message || e)); }
  }
  function mailWin() {
    let w = Q('#dsMailWin'); if (w) w.remove(); w = document.createElement('div'); w.id = 'dsMailWin'; w.dataset.nohc = '1'; w.style.cssText = 'position:fixed;inset:0;z-index:2147483000;background:rgba(15,23,42,.55);display:flex;align-items:center;justify-content:center;padding:16px';
    w.innerHTML = `<div style="background:var(--card,#fff);color:inherit;border-radius:14px;max-width:560px;width:100%;max-height:92vh;overflow:auto;box-shadow:0 20px 60px rgba(0,0,0,.4)"><div style="padding:12px 16px;border-bottom:1px solid var(--border,#e2e8f0);display:flex;align-items:center"><b style="flex:1">✉ E-mail the signed PDF</b><button type="button" class="ghost small" data-mx="x">✕ Close</button></div><div style="padding:14px 16px;display:grid;gap:8px"><label class="text-sm">To <input id="dsMTo" placeholder="name@company.com; second@company.com" style="width:100%"></label><label class="text-sm">Cc <input id="dsMCc" style="width:100%"></label><label class="text-sm">Subject <input id="dsMSub" style="width:100%" value="${esc('Signed document: ' + outName())}"></label><label class="text-sm">Message <textarea id="dsMMsg" rows="4" style="width:100%">Please find the signed document attached.\n\nRegards,\n${esc(dname())}</textarea></label><label class="text-sm"><input type="checkbox" id="dsMAtt" checked> Attach the signed PDF (up to about 2.4 MB)</label><label class="text-sm"><input type="checkbox" id="dsMLnk"> Also include a SharePoint link (saved in ORBIT_Data/signed-docs). Used automatically when the PDF is too big to attach.</label><div id="dsMSt" class="text-sm" style="min-height:18px"></div><div style="display:flex;gap:8px;justify-content:flex-end"><button type="button" class="ghost" data-mx="x">Cancel</button><button type="button" class="success" data-mx="send">✉ Send</button></div></div></div>`;
    document.body.appendChild(w); const st = t => { const e = w.querySelector('#dsMSt'); if (e) e.innerHTML = t; };
    w.addEventListener('click', async e => {
      if (e.target === w) return w.remove(); const b = e.target.closest('[data-mx]'); if (!b) return; if (b.dataset.mx === 'x') return w.remove();
      const to = w.querySelector('#dsMTo').value.trim(); if (!to) return st('<span style="color:#b91c1c">Enter at least one e-mail address.</span>');
      b.disabled = true; try {
        st('⏳ Preparing the signed PDF…'); const blob = await pdfBlob(); let html = `<div style="font:14px Segoe UI,Calibri,Arial,sans-serif;color:#111827">${esc(w.querySelector('#dsMMsg').value).replace(/\n/g, '<br>')}</div>`, atts = [], link = null;
        const big = blob.size > 2400000; if (w.querySelector('#dsMAtt').checked && !big) atts = [{ fileName: outName(), dataB64: await b64(blob), contentType: 'application/pdf' }];
        if (w.querySelector('#dsMLnk').checked || big || !atts.length) { st('⏳ Saving to SharePoint for the link…'); link = await spLink(blob); html += `<p style="font:14px Segoe UI,Calibri,Arial,sans-serif">Signed document: <a href="${esc(link.url)}">${esc(link.name)}</a></p>`; }
        st('⏳ Sending…'); await mailSend_send({ to, cc: w.querySelector('#dsMCc').value.trim(), subject: w.querySelector('#dsMSub').value.trim() || outName(), html, attachment: null, attachments: atts });
        logEv('E-mailed', to + (atts.length ? ' · PDF attached' : ' · SharePoint link')); msg('✔ E-mail sent to ' + to + (atts.length ? ' with the PDF attached' : ' with a SharePoint link')); w.remove();
      } catch (er) { st('<span style="color:#b91c1c">⚠ ' + esc(er.message || er) + '</span>'); b.disabled = false; }
    });
  }

  /* ---------- events ---------- */
  function pick() { const i = document.createElement('input'); i.type = 'file'; i.accept = '.pdf,.jpg,.jpeg,.png,.gif,.webp,.bmp,.doc,.docx,.xls,.xlsx,.xlsm,.csv'; i.onchange = () => openFile(i.files[0]); i.click(); }
  function init() {
    const v = Q('#view-dsign'); if (!v || v._i) return; v._i = 1;
    v.addEventListener('click', e => {
      const hd = e.target.closest('[data-hd]'); if (hd) { const f = (D.hist || []).find(x => x.id === hd.dataset.hd); if (f) delFiles([f]); return; }
      const sg = e.target.closest('[data-sg]'), sx = e.target.closest('[data-sgx]');
      if (sx) { e.stopPropagation(); D.sigs = D.sigs.filter(g => g.id !== sx.dataset.sgx); drawSide(); sigsSave(); return; }
      if (sg) { const g = D.sigs.find(x => x.id === sg.dataset.sg); if (g && D.pages.length) placeSig(g); else msg('Open a document first.'); return; }
      const b = e.target.closest('[data-ds]'); if (!b) return; const a = b.dataset.ds;
      if (a === 'hdsel') { const ids = [...document.querySelectorAll('#dsBody [data-hck]:checked')].map(x => x.dataset.hck); delFiles((D.hist || []).filter(f => ids.includes(f.id))); } else if (a === 'hall') { const c = [...document.querySelectorAll('#dsBody [data-hck]')], on = c.some(x => !x.checked); c.forEach(x => x.checked = on); } else if (a === 'tab') { D.tab = b.dataset.t; draw(); if (D.tab === 'hist') histLoad(); else signedLoad(); } else if (a === 'hrf') { D.hist = null; draw(); histLoad(); } else if (a === 'hclr') { try { localStorage.removeItem(LOGK()); } catch (x) { } draw(); } else if (a === 'open') pick(); else if (a === 'sig') sigWin(); else if (a === 'txt') addText('Text here'); else if (a === 'date') addText(dstr()); else if (a === 'ts') addText(tstr()); else if (a === 'nm') addText(dname() || 'Name');
      else if (a === 'stamp') addText('Signed by: ' + (dname() || uname()) + '\n' + tstr(), { bold: true, color: '#1d4ed8' });
      else if (a === 'zi' || a === 'zo') { D.zoom = clamp(D.zoom + (a === 'zi' ? 0.15 : -0.15), 0.4, 2); draw(); }
      else if (a === 'dl') download(); else if (a === 'mail') mailWin(); else if (a === 'print') printIt(); else if (a === 'wa') whatsapp(); else if (a === 'sp') toSp(); else if (a === 'rf') signedLoad();
      else if (a === 'del') { D.items = D.items.filter(i => i.id !== D.sel); D.sel = null; items(); drawProp(); }
      else if (a === 'dup') { const it = sel(); if (it) addItem(Object.assign({}, it, { id: uid(), x: clamp(it.x + 0.03, 0, 1 - it.w), y: it.y + 0.03 })); }
      else if (a === 'all') { const it = sel(); if (it) { D.pages.forEach((P, i) => { if (i !== it.page && !D.items.some(x => x.page === i && x.url === it.url && Math.abs(x.x - it.x) < 0.01 && Math.abs(x.y - it.y) < 0.01)) D.items.push(Object.assign({}, it, { id: uid(), page: i })); }); items(); msg('Copied to all pages.'); } }
    });
    v.addEventListener('input', e => { if (e.target.dataset.dh === 'q') { D.hq = e.target.value; const pos = e.target.selectionStart; draw(); const i = Q('#dsBody [data-dh=q]'); if (i) { i.focus(); try { i.setSelectionRange(pos, pos); } catch (x) { } } return; } const k = e.target.dataset.dp, it = sel(); if (!k || !it) return; if (k === 'text') { updText(it, e.target.value || ' ', it.color, it.bold); items(); } else if (k === 'size') { it.w = clamp(+e.target.value / 100, 0.025, 1); if (it.type === 'text') it.fs = it.w * 64 / it.cw; items(); } });
    v.addEventListener('change', e => { const k = e.target.dataset.dp, it = sel(); if (!k || !it) return; if (k === 'color') { updText(it, it.text, e.target.value, it.bold); items(); } else if (k === 'bold') { updText(it, it.text, it.color, e.target.checked); items(); } });
    v.addEventListener('dragover', e => { e.preventDefault(); });
    v.addEventListener('drop', e => { e.preventDefault(); const f = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0]; if (f) openFile(f); });
  }

  /* ---------- page mount ---------- */
  function mount() {
    css();
    if (!Q('#view-dsign')) { const ref = Q('#view-jdecalc') || Q('#view-users'); const d = document.createElement('div'); d.className = 'view'; d.id = 'view-dsign';
      d.innerHTML = `<div class="card"><div class="card-header"><div class="card-title">✍ Document signing <span class="text-sm" style="font-weight:400;">— open a PDF, image, Word or Excel file, drag your signature, text, date and time stamp where you want them, and download the signed PDF</span></div></div><div id="dsBody" style="padding:4px 2px"></div></div>`;
      if (ref) ref.insertAdjacentElement('afterend', d); else (Q('.view') ? Q('.view').parentNode : document.body).appendChild(d); }
    if (!Q('.nav-item[data-view="dsign"]')) { const ref = Q('.nav-item[data-view="jdecalc"]') || Q('.nav-item[data-view="users"]'); if (ref) { const n = document.createElement('div'); n.className = 'nav-item'; n.dataset.view = 'dsign'; n.dataset.perm = 'exporter'; n.innerHTML = '<span class="icon">✍️</span><span>Document signing</span><span class="badge new">NEW</span>'; ref.insertAdjacentElement('afterend', n); } }
    try { if (typeof VIEW_META !== 'undefined' && !VIEW_META.dsign) VIEW_META.dsign = { title: 'Document signing', sub: 'Sign PDF, image, Word and Excel files — signature, text, date and time stamp' }; } catch (e) { }
    try { const el = Q('.nav-item[data-view="dsign"]'); if (el && typeof navOrig !== 'undefined' && navOrig && !navMeta.dsign) { navMeta.dsign = { el, name: 'Document signing' }; const g = navOrig.groups.find(x => x.items.includes('jdecalc')) || navOrig.groups.find(x => x.items.includes('users')); if (g && !g.items.includes('dsign')) g.items.splice(Math.max(0, g.items.indexOf('jdecalc')) + 1, 0, 'dsign'); navApply(true); } } catch (e) { }
    const nav = Q('.nav-item[data-view="dsign"]');
    if (nav && !nav._ds) { nav._ds = 1; nav.addEventListener('click', () => { if (nav.classList.contains('locked')) return; document.querySelectorAll('.nav-item').forEach(n => n.classList.remove('active')); nav.classList.add('active'); document.querySelectorAll('.view').forEach(v => v.classList.remove('active')); const v = Q('#view-dsign'); if (v) v.classList.add('active'); try { Q('#topbarTitle').textContent = VIEW_META.dsign.title; Q('#topbarSub').textContent = VIEW_META.dsign.sub; } catch (e) { } init(); draw(); if (!D.sigLoaded) sigsLoad(); signedLoad(); }); }
  }
  mount(); init(); draw();
  setInterval(() => { if (!Q('.nav-item[data-view="dsign"]')) mount(); }, 4000);
  window.DSIGN = { D, openFile, addText, build, draw };
})();
