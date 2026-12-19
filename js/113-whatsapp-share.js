/* ============================================================
   💬 Send a report by WhatsApp — from the "Share by email" window of any page.
   · AUTOMATIC SENDING: every user registers his own WhatsApp number once (⚙ My WhatsApp number); "🚀 Send now" then pushes the report from that number to every selected recipient — no chat to open, nothing to attach
     (Meta WhatsApp Business Cloud API for the registered number, or an HTTP gateway URL; the registration stays on this device, one per ORBIT user)
   · the recipients' mobile numbers are looked up (user profile → Employees list → numbers saved on this device) and can be typed / corrected
   · the report goes as an Image (PNG), PDF, Excel or Word file; WhatsApp opens on the recipient's chat with the message ready
   · WhatsApp cannot take a file from a link: the file is shared through the device's share sheet (phone / Windows), copied (image) or downloaded to attach with 📎
   ============================================================ */
(function () {
  'use strict';
  if (window.ORBWA) return;
  const LSB = typeof LS_BASE !== 'undefined' ? LS_BASE : 'app', BK = LSB + '_wa_book', CK = LSB + '_wa_cc', FK = LSB + '_wa_fmt';
  const esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const Q = s => document.querySelector(s);
  const jget = (k, d) => { try { return JSON.parse(localStorage.getItem(k) || 'null') || d; } catch (e) { return d; } };
  const jset = (k, v) => { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) { } };
  const FMT = { png: ['🖼 Image', 'png', 'image/png'], pdf: ['📄 PDF', 'pdf', 'application/pdf'], xlsx: ['📊 Excel', 'xlsx', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'], docx: ['📝 Word', 'docx', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'] };
  const S = { fmt: jget(FK, 'pdf'), rec: [], file: null, busy: false, sent: new Set(), res: {}, sending: false };
  if (!FMT[S.fmt]) S.fmt = 'pdf';

  /* ---------------- mobile numbers ---------------- */
  const keyOf = v => String(v || '').trim().toLowerCase();
  const isMail = v => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(v);
  const ccDef = () => { try { return String(localStorage.getItem(CK) || '971').replace(/\D/g, '') || '971'; } catch (e) { return '971'; } };
  /* → digits with the country code, or '' when it does not look like a mobile number */
  function normPhone(raw, cc) {
    let d = String(raw || '').trim(); if (!d) return ''; const intl = /^(\+|00)/.test(d); d = d.replace(/\D/g, '');
    if (intl) d = d.replace(/^00/, ''); else if (d.startsWith('0')) d = (cc || ccDef()) + d.replace(/^0+/, ''); else if (d.length <= 9) d = (cc || ccDef()) + d;   /* 0501234567 / 501234567 → 971501234567 */
    return d.length >= 8 && d.length <= 15 ? d : '';
  }
  let _emp = null, _empN = -1;
  function empIndex() {
    try { const E = window.AEM && AEM.E; if (!E || !E.emp || !E.emp.length || !E.cols) return null; if (_emp && _empN === E.emp.length) return _emp;
      const cols = E.cols.map(c => c.name), has = re => cols.filter(n => re.test(n) || re.test((E.cols.find(c => c.name === n) || {}).label || '')), mc = has(/mobile|phone|whats|contact/i), ec = has(/e-?mail|mail/i), nc = has(/^(emp(loyee)?_?name|name|full_?name|display_?name)$/i), ic = has(/^(emp_?id|empid|file_?(nr|no)|employee_?(id|no))$/i); if (!mc.length) return null;
      const m = new Map(); E.emp.forEach(o => { const v = o.v || {}; let ph = ''; for (const c of mc) { if (v[c] != null && String(v[c]).trim()) { ph = String(v[c]).trim(); break; } } if (!ph) return; [...ec, ...nc, ...ic].forEach(c => { if (v[c] != null && String(v[c]).trim()) m.set(keyOf(v[c]), ph); }); }); _emp = m; _empN = E.emp.length; return m; } catch (e) { return null; }
  }
  function userOf(tok) { try { const L = (typeof users !== 'undefined' && users.list) || [], k = keyOf(tok); return L.find(u => keyOf(u.email) === k || keyOf(u.username) === k || keyOf(u.displayName) === k || keyOf(u.managerEmail) === k) || null; } catch (e) { return null; } }
  function lookup(tok) {
    const k = keyOf(tok), book = jget(BK, {}); if (!isMail(tok) && /^[+\d][\d\s\-+()]{6,}$/.test(tok)) return { name: tok, phone: tok, src: 'typed' };
    const u = userOf(tok); let name = u ? (u.displayName || u.username) : tok;
    if (book[k]) return { name, phone: book[k], src: 'saved on this device' };
    if (u && u.phone) return { name, phone: u.phone, src: 'user profile' };
    const E = empIndex(); if (E) { for (const x of [k, keyOf(u && u.email), keyOf(u && u.empId), keyOf(u && u.displayName)]) { if (x && E.has(x)) return { name, phone: E.get(x), src: 'Employees list' }; } }
    return { name, phone: '', src: '' };
  }

  /* ---------------- the report as text / picture / pdf / word / excel ---------------- */
  const cell = v => String(v == null ? '' : v).replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
  const isNum = t => /^[\s+\-−]?[\d.,]+\s*(%|[A-Za-z]{0,4})?$/.test(t) && /\d/.test(t);
  const today = () => { const d = new Date(); return d.toLocaleDateString('en-GB'); };
  const baseName = d => String(d.title || 'Report').replace(/[^\w]+/g, '_').replace(/^_+|_+$/g, '') + '_' + new Date().toISOString().slice(0, 10);
  const meName = () => { try { return (currentUser && (currentUser.displayName || currentUser.username)) || ''; } catch (e) { return ''; } };
  function textOf(d, msg) {
    const H = d.headers || [], R = d.rows || [], cap = 8, show = H.slice(0, 5); let t = '*' + (d.title || 'Report') + '* — ' + today() + '\n'; if (d.note) t += cell(d.note).slice(0, 160) + '\n'; if (msg) t += '\n' + msg.trim() + '\n';
    if (R.length) { t += '\n'; R.slice(0, cap).forEach(r => { const c = show.map((h, i) => cell(r[i])).filter(Boolean).join(' | '); t += '• ' + (c.length > 150 ? c.slice(0, 147) + '…' : c) + '\n'; }); if (R.length > cap) t += '… and ' + (R.length - cap) + ' more row(s)\n'; }
    t += '\n_' + R.length + ' row(s) · sent from ORBIT' + (meName() ? ' by ' + meName() : '') + '_'; return t.length > 1700 ? t.slice(0, 1690) + '…' : t;
  }
  /* --- canvas drawing: used by the image and the PDF --- */
  const FONT = '"Segoe UI", Calibri, Arial, sans-serif';
  function layout(d, W, fixed) {
    const c = document.createElement('canvas').getContext('2d'); c.font = '13px ' + FONT; const H = (d.headers || []).map(cell), R = (d.rows || []).slice(0, 300).map(r => H.map((h, i) => cell(r[i])));
    let w = H.map((h, i) => { let m = c.measureText(h).width + 26; R.forEach(r => { m = Math.max(m, Math.min(300, c.measureText(r[i]).width + 22)); }); return Math.min(300, Math.max(56, m)); });
    const avail = W - 32, sum = w.reduce((a, b) => a + b, 0); if (fixed || sum > avail) { const k = avail / sum; w = w.map(x => Math.max(38, x * k)); } return { H, w };
  }
  function fit(c, t, maxW) { if (c.measureText(t).width <= maxW) return t; let a = 0, b = t.length; while (a < b) { const m = (a + b + 1) >> 1; if (c.measureText(t.slice(0, m) + '…').width <= maxW) a = m; else b = m - 1; } return t.slice(0, a) + '…'; }
  function page(d, rows, o) {   /* rows: array of arrays of cell text · o: {W,H,idx,of,more} */
    const L = o.L, W = o.W, hdrH = 78, th = 34, rh = 28, ft = 30, Hh = o.H || (hdrH + th + rows.length * rh + ft + 12), cv = document.createElement('canvas'); cv.width = W; cv.height = Hh; const g = cv.getContext('2d');
    g.fillStyle = '#ffffff'; g.fillRect(0, 0, W, Hh); const gr = g.createLinearGradient(0, 0, W, 0); gr.addColorStop(0, '#0f2a47'); gr.addColorStop(1, '#0e7490'); g.fillStyle = gr; g.fillRect(0, 0, W, hdrH);
    g.fillStyle = '#7dd3fc'; g.font = '600 11px ' + FONT; g.textBaseline = 'alphabetic'; g.fillText('N F P C   ·   O R B I T', 18, 22); g.fillStyle = '#fff'; g.font = '700 24px ' + FONT; g.fillText(fit(g, d.title || 'Report', W - 260), 18, 52);
    g.fillStyle = '#cfe3f5'; g.font = '12.5px ' + FONT; g.fillText(fit(g, (d.note ? cell(d.note) + ' · ' : '') + today(), W - 40), 18, 70); g.textAlign = 'right'; g.fillStyle = '#cfe3f5'; g.fillText((d.rows || []).length + ' row(s)' + (o.of > 1 ? ' · page ' + o.idx + ' / ' + o.of : ''), W - 18, 22); g.textAlign = 'left';
    let y = hdrH + 6; g.fillStyle = '#0f2a47'; g.fillRect(16, y, W - 32, th); let x = 16; g.font = '700 12.5px ' + FONT; g.fillStyle = '#fff'; g.textBaseline = 'middle';
    L.H.forEach((h, i) => { const num = rows.length && rows.slice(0, 40).every(r => !r[i] || isNum(r[i])); g.textAlign = num ? 'right' : 'left'; g.fillText(fit(g, h, L.w[i] - 14), num ? x + L.w[i] - 8 : x + 8, y + th / 2); x += L.w[i]; }); y += th;
    g.font = '13px ' + FONT; rows.forEach((r, ri) => { g.fillStyle = ri % 2 ? '#f1f5f9' : '#ffffff'; g.fillRect(16, y, W - 32, rh); g.strokeStyle = '#e2e8f0'; g.beginPath(); g.moveTo(16, y + rh - .5); g.lineTo(W - 16, y + rh - .5); g.stroke(); x = 16; g.fillStyle = '#0f172a';
      L.H.forEach((h, i) => { const t = r[i] || '', num = isNum(t); g.textAlign = num ? 'right' : 'left'; g.fillText(fit(g, t, L.w[i] - 14), num ? x + L.w[i] - 8 : x + 8, y + rh / 2 + 1); x += L.w[i]; }); y += rh; });
    g.textAlign = 'left'; g.textBaseline = 'alphabetic'; g.fillStyle = '#64748b'; g.font = '11.5px ' + FONT; g.fillText((o.more ? o.more + '   ·   ' : '') + 'Sent from ORBIT' + (meName() ? ' by ' + meName() : '') + ' · ' + new Date().toLocaleString('en-GB'), 18, Hh - 12); return cv;
  }
  const toBlob = (cv, type, q) => new Promise(r => cv.toBlob(r, type, q));
  async function makePng(d) { const R = d.rows || [], cap = 40, L = layout(d, 1400, false), W = Math.max(760, Math.min(1500, Math.round(L.w.reduce((a, b) => a + b, 0) + 32))); const L2 = layout(d, W, false); const rows = R.slice(0, cap).map(r => L2.H.map((h, i) => cell(r[i]))); const cv = page(d, rows, { L: L2, W, idx: 1, of: 1, more: R.length > cap ? 'first ' + cap + ' of ' + R.length + ' rows — send the PDF / Excel for the full list' : '' }); return toBlob(cv, 'image/png'); }
  async function makePdfBytes(d) {
    const W = 1400, H = 990, hdrH = 78, th = 34, rh = 28, ft = 30, per = Math.floor((H - hdrH - th - ft - 16) / rh), R = (d.rows || []).slice(0, 1200), L = layout(d, W, true), pages = Math.max(1, Math.ceil(R.length / per)), jp = [];
    for (let p = 0; p < pages; p++) { const rows = R.slice(p * per, (p + 1) * per).map(r => L.H.map((h, i) => cell(r[i]))); const cv = page(d, rows, { L, W, H, idx: p + 1, of: pages, more: (d.rows || []).length > R.length && p === pages - 1 ? 'first ' + R.length + ' rows' : '' }); const b = await toBlob(cv, 'image/jpeg', .92); jp.push({ w: W, h: H, bytes: new Uint8Array(await b.arrayBuffer()) }); }
    const enc = new TextEncoder(), parts = [], offs = []; let len = 0; const push = u => { parts.push(u); len += u.length; }, str = s => push(enc.encode(s));
    push(new Uint8Array([37, 80, 68, 70, 45, 49, 46, 52, 10, 37, 226, 227, 207, 211, 10])); const obj = (n, f) => { offs[n] = len; str(n + ' 0 obj\n'); f(); str('endobj\n'); };
    obj(1, () => str('<< /Type /Catalog /Pages 2 0 R >>\n')); obj(2, () => str('<< /Type /Pages /Count ' + jp.length + ' /Kids [' + jp.map((_, i) => (3 + i * 3) + ' 0 R').join(' ') + '] >>\n'));
    jp.forEach((j, i) => { const pn = 3 + i * 3, cn = pn + 1, im = pn + 2; obj(pn, () => str('<< /Type /Page /Parent 2 0 R /MediaBox [0 0 842 595] /Resources << /XObject << /Im0 ' + im + ' 0 R >> >> /Contents ' + cn + ' 0 R >>\n')); const cs = 'q 842 0 0 595 0 0 cm /Im0 Do Q'; obj(cn, () => { str('<< /Length ' + cs.length + ' >>\nstream\n' + cs + '\nendstream\n'); });
      obj(im, () => { str('<< /Type /XObject /Subtype /Image /Width ' + j.w + ' /Height ' + j.h + ' /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ' + j.bytes.length + ' >>\nstream\n'); push(j.bytes); str('\nendstream\n'); }); });
    const xr = len, n = 3 + jp.length * 3; str('xref\n0 ' + n + '\n0000000000 65535 f \n'); for (let i = 1; i < n; i++) str(String(offs[i]).padStart(10, '0') + ' 00000 n \n'); str('trailer\n<< /Size ' + n + ' /Root 1 0 R >>\nstartxref\n' + xr + '\n%%EOF');
    const out = new Uint8Array(len); let p = 0; parts.forEach(u => { out.set(u, p); p += u.length; }); return out;
  }
  /* --- Word (.docx) written by hand: a zip without compression --- */
  const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return b => { let c = 0xFFFFFFFF; for (let i = 0; i < b.length; i++) c = t[(c ^ b[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }; })();
  function zip(files) {
    const enc = new TextEncoder(), parts = [], cen = []; let off = 0; const u16 = v => [v & 255, (v >> 8) & 255], u32 = v => [v & 255, (v >>> 8) & 255, (v >>> 16) & 255, (v >>> 24) & 255], dt = new Date(), time = (dt.getHours() << 11) | (dt.getMinutes() << 5) | (dt.getSeconds() >> 1), date = ((dt.getFullYear() - 1980) << 9) | ((dt.getMonth() + 1) << 5) | dt.getDate();
    files.forEach(([name, data]) => { const nb = enc.encode(name), db = typeof data === 'string' ? enc.encode(data) : data, crc = CRC(db); const lh = new Uint8Array([0x50, 0x4b, 3, 4, ...u16(20), ...u16(0x0800), ...u16(0), ...u16(time), ...u16(date), ...u32(crc), ...u32(db.length), ...u32(db.length), ...u16(nb.length), ...u16(0)]); parts.push(lh, nb, db);
      cen.push(new Uint8Array([0x50, 0x4b, 1, 2, ...u16(20), ...u16(20), ...u16(0x0800), ...u16(0), ...u16(time), ...u16(date), ...u32(crc), ...u32(db.length), ...u32(db.length), ...u16(nb.length), ...u16(0), ...u16(0), ...u16(0), ...u16(0), ...u32(0), ...u32(off)]), nb); off += lh.length + nb.length + db.length; });
    let cl = 0; cen.forEach(c => { cl += c.length; }); const end = new Uint8Array([0x50, 0x4b, 5, 6, 0, 0, 0, 0, ...u16(files.length), ...u16(files.length), ...u32(cl), ...u32(off), 0, 0]); const all = parts.concat(cen, [end]); const tot = all.reduce((a, b) => a + b.length, 0), out = new Uint8Array(tot); let p = 0; all.forEach(b => { out.set(b, p); p += b.length; }); return out;
  }
  const xe = s => String(s).replace(/[&<>"\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, c => c === '&' ? '&amp;' : c === '<' ? '&lt;' : c === '>' ? '&gt;' : c === '"' ? '&quot;' : '');
  function makeDocx(d) {
    const H = (d.headers || []).map(cell), R = (d.rows || []).slice(0, 1500).map(r => H.map((h, i) => cell(r[i]))), n = Math.max(1, H.length), sz = n <= 6 ? 20 : n <= 10 ? 18 : n <= 14 ? 16 : 14, tw = Math.floor(15400 / n);
    const run = (t, o) => '<w:r><w:rPr>' + (o.b ? '<w:b/>' : '') + (o.c ? '<w:color w:val="' + o.c + '"/>' : '') + '<w:sz w:val="' + o.sz + '"/></w:rPr><w:t xml:space="preserve">' + xe(t) + '</w:t></w:r>';
    const tc = (t, o) => '<w:tc><w:tcPr><w:tcW w:w="' + tw + '" w:type="dxa"/>' + (o.fill ? '<w:shd w:val="clear" w:color="auto" w:fill="' + o.fill + '"/>' : '') + '</w:tcPr><w:p><w:pPr><w:spacing w:before="20" w:after="20"/>' + (o.r ? '<w:jc w:val="right"/>' : '') + '</w:pPr>' + run(t, o) + '</w:p></w:tc>';
    let b = '<w:p><w:pPr><w:spacing w:after="40"/></w:pPr>' + run('NFPC · ORBIT', { sz: 18, c: '0E7490', b: 1 }) + '</w:p><w:p><w:pPr><w:spacing w:after="40"/></w:pPr>' + run(d.title || 'Report', { sz: 36, c: '0F2A47', b: 1 }) + '</w:p><w:p><w:pPr><w:spacing w:after="160"/></w:pPr>' + run((d.note ? cell(d.note) + ' · ' : '') + today() + ' · ' + (d.rows || []).length + ' row(s)', { sz: 20, c: '64748B' }) + '</w:p>';
    b += '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblBorders>' + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(k => '<w:' + k + ' w:val="single" w:sz="4" w:space="0" w:color="D5DDE8"/>').join('') + '</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>' + H.map(() => '<w:gridCol w:w="' + tw + '"/>').join('') + '</w:tblGrid>';
    b += '<w:tr><w:trPr><w:tblHeader/></w:trPr>' + H.map(h => tc(h, { sz, b: 1, c: 'FFFFFF', fill: '0F2A47' })).join('') + '</w:tr>';
    R.forEach((r, ri) => { b += '<w:tr><w:trPr><w:cantSplit/></w:trPr>' + r.map(t => tc(t, { sz, r: isNum(t), fill: ri % 2 ? 'F1F5F9' : '' })).join('') + '</w:tr>'; });
    b += '</w:tbl><w:p><w:pPr><w:spacing w:before="160"/></w:pPr>' + run('Sent from ORBIT' + (meName() ? ' by ' + meName() : ''), { sz: 16, c: '94A3B8' }) + '</w:p>';
    const doc = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' + b + '<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="360" w:footer="360" w:gutter="0"/></w:sectPr></w:body></w:document>';
    return zip([['[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'],
      ['_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'], ['word/document.xml', doc]]);
  }
  const b64u8 = b => { const s = atob(b), u = new Uint8Array(s.length); for (let i = 0; i < s.length; i++) u[i] = s.charCodeAt(i); return u; };
  async function makeXlsx(d) { const base = baseName(d); let b64; if (d.xl) b64 = await d.xl(); else { const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([d.headers, ...d.rows]), d.sheet || 'Report'); b64 = await roXlB64(wb, base + '.xlsx'); } return new Blob([b64u8(b64)], { type: FMT.xlsx[2] }); }
  async function build(fmt) {
    const d = wMail_data(), name = baseName(d) + '.' + FMT[fmt][1]; let blob;
    if (fmt === 'png') blob = await makePng(d); else if (fmt === 'pdf') blob = new Blob([await makePdfBytes(d)], { type: FMT.pdf[2] }); else if (fmt === 'docx') blob = new Blob([makeDocx(d)], { type: FMT.docx[2] }); else blob = await makeXlsx(d);
    return { d, blob, name, fmt, file: new File([blob], name, { type: FMT[fmt][2] }) };
  }


  /* ---------------- my registered WhatsApp number (one per ORBIT user, kept on this device) ---------------- */
  const meKey = () => { try { return keyOf((typeof orbMyEmail === 'function' && orbMyEmail()) || (currentUser && (currentUser.email || currentUser.username)) || 'user').replace(/[^a-z0-9@._-]/g, '_'); } catch (e) { return 'user'; } };
  const RK = () => LSB + '_wa_reg_' + meKey();
  const getReg = () => jget(RK(), null);
  const regOk = r => !!(r && r.num && ((r.mode === 'gateway' && /^https:\/\//i.test(r.url || '')) || (r.mode !== 'gateway' && r.pid && r.token)));
  const errOf = j => { const e = j && j.error; return e ? ((e.error_user_msg || e.message || 'error') + (e.code ? ' (#' + e.code + (e.error_subcode ? '/' + e.error_subcode : '') + ')' : '')) : ''; };
  const sleep = ms => new Promise(r => setTimeout(r, ms));
  const toB64 = blob => new Promise((ok, no) => { const fr = new FileReader(); fr.onload = () => ok(String(fr.result).split(',')[1] || ''); fr.onerror = () => no(fr.error); fr.readAsDataURL(blob); });
  async function jfetch(url, opt) { let r, j = null, t = ''; try { r = await fetch(url, opt); } catch (e) { throw new Error('Could not reach ' + (url.split('/')[2] || 'the server') + ' — ' + (e.message || 'network / CORS') + '. Check the connection and the registration.'); }
    try { t = await r.text(); j = t ? JSON.parse(t) : {}; } catch (e) { j = { raw: t }; } if (!r.ok) { const m = errOf(j) || (j && (j.message || j.error)) || ('HTTP ' + r.status); const er = new Error(typeof m === 'string' ? m : JSON.stringify(m)); er.code = j && j.error && j.error.code; throw er; } return j; }
  /* Meta Cloud API: upload the file once, then send it to the number */
  async function sendTpl(reg, to, title) {
    const base = 'https://graph.facebook.com/' + (reg.ver || 'v21.0') + '/' + encodeURIComponent(reg.pid), H = { Authorization: 'Bearer ' + reg.token };
    const tp = { name: reg.tpl, language: { code: reg.tplLang || 'en' } }; if (reg.tplVar) tp.components = [{ type: 'body', parameters: [{ type: 'text', text: String(title || 'Report').slice(0, 60) }] }];
    const j = await jfetch(base + '/messages', { method: 'POST', headers: Object.assign({ 'Content-Type': 'application/json' }, H), body: JSON.stringify({ messaging_product: 'whatsapp', to, type: 'template', template: tp }) }); return { id: j.messages && j.messages[0] && j.messages[0].id, how: 'template' };
  }
  /* plain text message (used by the Inbox reply) */
  async function sendText(reg, to, text) {
    if (!regOk(reg)) throw new Error('Register your WhatsApp number first (💬 Send via WhatsApp → ⚙ My WhatsApp number).'); to = normPhone(to) || String(to).replace(/\D/g, '');
    if (reg.mode === 'gateway') { const h = { 'Content-Type': 'application/json' }; if (reg.token) h.Authorization = 'Bearer ' + reg.token; const j = await jfetch(reg.url, { method: 'POST', headers: h, body: JSON.stringify({ from: reg.num, to, message: text }) }); return { id: j && (j.id || j.messageId) }; }
    const j = await jfetch('https://graph.facebook.com/' + (reg.ver || 'v21.0') + '/' + encodeURIComponent(reg.pid) + '/messages', { method: 'POST', headers: { Authorization: 'Bearer ' + reg.token, 'Content-Type': 'application/json' }, body: JSON.stringify({ messaging_product: 'whatsapp', recipient_type: 'individual', to, type: 'text', text: { body: String(text).slice(0, 4000), preview_url: false } }) }); return { id: j.messages && j.messages[0] && j.messages[0].id };
  }
  async function sendCloud(reg, to, f, text, title) {
    /* the Inbox knows who wrote to this number in the last 24 h: outside that window WhatsApp delivers nothing but a template */
    const win = window.ORBINBOX && ORBINBOX.windowOpen ? ORBINBOX.windowOpen(to) : null; if (win === false && reg.tpl) return Object.assign(await sendTpl(reg, to, title), { closed: true });
    const base = 'https://graph.facebook.com/' + (reg.ver || 'v21.0') + '/' + encodeURIComponent(reg.pid), H = { Authorization: 'Bearer ' + reg.token };
    if (!f.mediaId || f.mediaFor !== reg.pid) { const fd = new FormData(); fd.append('messaging_product', 'whatsapp'); fd.append('type', f.file.type); fd.append('file', f.file, f.name);
      const u = await jfetch(base + '/media', { method: 'POST', headers: H, body: fd }); if (!u.id) throw new Error('The file upload gave no media id.'); f.mediaId = u.id; f.mediaFor = reg.pid; }
    const img = f.fmt === 'png', cap = String(text || '').slice(0, 1000), obj = img ? { id: f.mediaId, caption: cap } : { id: f.mediaId, filename: f.name, caption: cap };
    try { const j = await jfetch(base + '/messages', { method: 'POST', headers: Object.assign({ 'Content-Type': 'application/json' }, H), body: JSON.stringify({ messaging_product: 'whatsapp', recipient_type: 'individual', to, type: img ? 'image' : 'document', [img ? 'image' : 'document']: obj }) }); return { id: j.messages && j.messages[0] && j.messages[0].id, how: 'file', warn: win === false }; }
    catch (e) {
      /* outside the 24-hour window WhatsApp only accepts an approved template */
      if ((e.code === 131047 || e.code === 131026 || /re-?engage|24 ?hour|template/i.test(e.message)) && reg.tpl) return sendTpl(reg, to, title);
      throw e; }
  }
  /* own gateway / relay: POST json { from, to, message, fileName, mimeType, fileBase64 } */
  async function sendGateway(reg, to, f, text) {
    const h = { 'Content-Type': 'application/json' }; if (reg.token) h.Authorization = 'Bearer ' + reg.token; if (!f.b64) f.b64 = await toB64(f.blob);
    const j = await jfetch(reg.url, { method: 'POST', headers: h, body: JSON.stringify({ from: reg.num, to, message: text, fileName: f.name, mimeType: f.file.type, fileBase64: f.b64 }) }); return { id: j && (j.id || j.messageId), how: 'file' };
  }
  const sendOne = (reg, to, f, text, title) => reg.mode === 'gateway' ? sendGateway(reg, to, f, text) : sendCloud(reg, to, f, text, title);
  function fromHtml() { const r = getReg(); return regOk(r) ? `📱 Sending from <b>+${esc(normPhone(r.num))}</b> <span class="wa-s">(${r.mode === 'gateway' ? 'gateway' : 'WhatsApp Business Cloud API'})</span> <a href="#" data-wa="reg">change</a>` : `<span style="color:#b45309">⚠ Your WhatsApp number is not registered yet.</span> <button type="button" class="success small" data-wa="reg">⚙ Register my WhatsApp number</button>`; }
  function regDialog(after) {
    css(); const old = Q('#waReg'); if (old) old.remove(); const r = getReg() || { mode: 'cloud', ver: 'v21.0', tplLang: 'en' };
    const m = document.createElement('div'); m.id = 'waReg'; m.dataset.modal = '1'; m.dataset.nohc = '1'; m.dataset.noct = '1'; m.style.zIndex = '2147483640';
    m.innerHTML = `<div class="wa-c" data-nohc data-noct style="width:min(640px,100%)"><div class="wa-h"><b>⚙ My WhatsApp number</b><button type="button" class="ghost small" data-r="x">✖ Close</button></div>
      <div class="wa-s" style="line-height:1.5">Register the WhatsApp number the reports must be sent <b>from</b>. It is kept on this device for <b>${esc(meKey())}</b> only. WhatsApp only allows automatic sending through its <b>Business platform</b>, so the number must be connected there once (see the note at the bottom).</div>
      <label>My WhatsApp number (with country code)</label><input type="tel" id="wrNum" value="${esc(r.num || '')}" placeholder="+971 50 123 4567">
      <label>Connection</label><select id="wrMode" style="width:100%;padding:7px"><option value="cloud"${r.mode !== 'gateway' ? ' selected' : ''}>WhatsApp Business Cloud API (Meta)</option><option value="gateway"${r.mode === 'gateway' ? ' selected' : ''}>My own gateway / relay URL (HTTPS)</option></select>
      <div id="wrCloud"><label>Phone number ID <span class="wa-s" style="font-weight:400">— Meta for Developers → WhatsApp → API Setup</span></label><input type="text" id="wrPid" value="${esc(r.pid || '')}" placeholder="e.g. 109876543210987">
        <label>Access token <span class="wa-s" style="font-weight:400">— permanent token of a System User with whatsapp_business_messaging</span></label><input type="password" id="wrTok" value="${esc(r.token || '')}" autocomplete="off">
        <label>Approved template name <span class="wa-s" style="font-weight:400">— optional: used when the recipient has not written to you in the last 24 h</span></label><div style="display:flex;gap:6px"><input type="text" id="wrTpl" value="${esc(r.tpl || '')}" placeholder="e.g. report_notice" style="flex:1"><input type="text" id="wrLang" value="${esc(r.tplLang || 'en')}" style="width:70px" title="template language code"></div>
        <label style="font-weight:400"><input type="checkbox" id="wrVar"${r.tplVar ? ' checked' : ''}> the template has one variable {{1}} (filled with the report title)</label></div>
      <div id="wrGw" style="display:none"><label>Gateway URL</label><input type="text" id="wrUrl" value="${esc(r.url || '')}" placeholder="https://…"><label>Token (optional, sent as Bearer)</label><input type="password" id="wrGt" value="${esc(r.mode === 'gateway' ? r.token || '' : '')}" autocomplete="off">
        <div class="wa-s">ORBIT POSTs JSON <code>{from, to, message, fileName, mimeType, fileBase64}</code> to this URL.</div></div>
      <div id="wrSt" style="margin:10px 0;min-height:18px;font-size:12.5px"></div>
      <div class="wa-b"><button type="button" class="success" data-r="save">✔ Save</button><button type="button" class="secondary" data-r="test">📨 Save + send a test to my number</button><button type="button" class="ghost small" data-r="clear">🗑 Remove</button></div>
      <div class="wa-s" style="margin-top:10px;line-height:1.5">The token is stored in this browser only, so use a token that can send messages and nothing else. Meta delivers messages from the number registered in the WhatsApp Business account — a number already used in the normal WhatsApp app has to be migrated to the Business platform first.</div></div>`;
    document.body.appendChild(m); const q = s => m.querySelector(s), vis = () => { const g = q('#wrMode').value === 'gateway'; q('#wrCloud').style.display = g ? 'none' : ''; q('#wrGw').style.display = g ? '' : 'none'; }; vis(); q('#wrMode').onchange = vis;
    const read = () => { const g = q('#wrMode').value === 'gateway'; return g ? { mode: 'gateway', num: q('#wrNum').value.trim(), url: q('#wrUrl').value.trim(), token: q('#wrGt').value.trim() } : { mode: 'cloud', num: q('#wrNum').value.trim(), pid: q('#wrPid').value.replace(/\D/g, ''), token: q('#wrTok').value.trim(), ver: 'v21.0', tpl: q('#wrTpl').value.trim(), tplLang: q('#wrLang').value.trim() || 'en', tplVar: q('#wrVar').checked }; };
    const bad = r => !normPhone(r.num) ? 'Enter your WhatsApp number with the country code.' : !regOk(r) ? (r.mode === 'gateway' ? 'The gateway URL must start with https://' : 'Enter the Phone number ID and the access token.') : '';
    const done = () => { m.remove(); if (typeof after === 'function') after(); };
    m.addEventListener('click', async e => { if (e.target === m) return m.remove(); const b = e.target.closest('[data-r]'); if (!b) return; const a = b.dataset.r; if (a === 'x') return m.remove();
      if (a === 'clear') { try { localStorage.removeItem(RK()); } catch (x) { } return done(); }
      const r = read(), er = bad(r); if (er) { q('#wrSt').innerHTML = '<span style="color:#dc2626">' + esc(er) + '</span>'; return; }
      try { r.num = '+' + normPhone(r.num); localStorage.setItem(RK(), JSON.stringify(r)); } catch (x) { }
      if (a === 'save') return done();
      q('#wrSt').textContent = '⏳ Sending a test message…'; try { const f = await build1(); await sendOne(r, normPhone(r.num), f, 'ORBIT test — your WhatsApp number is registered ✔', 'ORBIT test'); q('#wrSt').innerHTML = '<span style="color:#16a34a">✔ Test sent to ' + esc(r.num) + ' — check your WhatsApp. Saved.</span>'; setTimeout(done, 1600); }
      catch (x) { q('#wrSt').innerHTML = '<span style="color:#dc2626">✘ ' + esc(x.message) + '</span><div class="wa-s">Saved anyway — correct the values and test again.</div>'; } });
  }
  /* a tiny text file for the test message (the real reports use build()) */
  async function build1() { const blob = new Blob(['ORBIT test'], { type: 'text/plain' }); return { fmt: 'txt', name: 'ORBIT_test.txt', blob, file: new File([blob], 'ORBIT_test.txt', { type: 'text/plain' }) }; }

  async function sendAll() {
    if (S.sending) return; const reg = getReg(); if (!regOk(reg)) { regDialog(() => { const f = Q('#waFrom'); if (f) f.innerHTML = fromHtml(); }); return; }
    const todo = S.rec.map((r, i) => ({ r, i, n: normPhone(r.phone) })).filter(x => x.r.on && x.n); if (!todo.length) { st('<span style="color:#b45309">⚠ Select at least one recipient with a valid number.</span>'); return; }
    const f = await prepare(); if (!f) return; const text = Q('#waMsg').value, btn = Q('#waSend'); S.sending = true; if (btn) btn.disabled = true; const book = jget(BK, {}); let ok = 0, bad = 0;
    for (const x of todo) { S.res[x.i] = { s: 'wait' }; paint(); st('🚀 Sending to <b>' + esc(x.r.name) + '</b> (' + (ok + bad + 1) + ' of ' + todo.length + ')…');
      try { const o = await sendOne(reg, x.n, f, text, f.d.title); S.res[x.i] = { s: 'ok', how: o.how, warn: o.warn }; if (o.how === 'template') { x.r.on = true; } ok++; book[keyOf(x.r.tok)] = x.r.phone; try { addActivity('whatsapp', (f.d.title || 'Report') + ' → WhatsApp ' + x.r.name + ' (' + FMT[S.fmt][1] + ')'); } catch (e) { } try { window.ORBINBOX && ORBINBOX.logOut({ to: x.n, name: x.r.name, file: o.how === 'template' ? '' : f.name, body: o.how === 'template' ? '(notice template — they had not written in 24 h)' : text, ok: true }); } catch (e) { } }
      catch (e) { S.res[x.i] = { s: 'err', m: e.message }; bad++; try { window.ORBINBOX && ORBINBOX.logOut({ to: x.n, name: x.r.name, file: f.name, body: text, ok: false, err: e.message }); } catch (e2) { } } paint(); await sleep(500); }
    jset(BK, book); S.sending = false; if (btn) btn.disabled = false;
    st((ok ? '<span style="color:#16a34a">✔ ' + ok + ' accepted by WhatsApp</span>' : '') + (ok && bad ? ' · ' : '') + (bad ? '<span style="color:#dc2626">✘ ' + bad + ' failed — see the red notes; fix and press Send again (only unsent ones are repeated).</span>' : '') + (ok && !bad ? ' — from +' + esc(normPhone(reg.num)) + '.' : ''));
    S.rec.forEach((r, i) => { if (S.res[i] && S.res[i].s === 'ok' && S.res[i].how !== 'template') r.on = false; }); paint();
  }

  /* ---------------- the window ---------------- */
  const st = t => { const e = Q('#waStatus'); if (e) { e.innerHTML = t || ''; } };
  function tokens() { const o = [], seen = new Set(); ['#wMailTo', '#wMailCc'].forEach(id => { const e = Q(id); if (e) String(e.value || '').split(/[;,\s]+/).forEach(x => { x = x.trim(); if (x && !seen.has(keyOf(x))) { seen.add(keyOf(x)); o.push(x); } }); }); return o; }
  function resHtml(i, n) { const q = S.res[i]; if (q) { if (q.s === 'wait') return '<span class="wa-s">⏳ sending…</span>'; if (q.s === 'ok') return '<span style="color:#16a34a;font-weight:700">✔ Accepted by WhatsApp</span>' + (q.how === 'template' ? '<div class="wa-s" style="color:#b45309">only your notice template was sent — they have not written to your number in 24 h. When they reply, press Send now again to deliver the file.</div>' : q.warn ? '<div class="wa-s" style="color:#b45309">they have not written in 24 h — WhatsApp may not deliver the file</div>' : '<div class="wa-s">delivery is confirmed on their phone</div>'); return '<span style="color:#dc2626;font-weight:700">✘ Failed</span><div class="wa-s" style="color:#dc2626">' + esc(q.m) + '</div>'; }
    return `<button type="button" class="ghost small" data-wa="open"${n ? '' : ' disabled'} title="open this chat in WhatsApp and send by hand">💬 Open chat</button>${S.sent.has(i) ? ' <span title="opened">✔</span>' : ''}`; }
  function recHtml() {
    return S.rec.map((r, i) => { const n = normPhone(r.phone), bad = r.phone && !n;
      return `<tr data-i="${i}"><td><input type="checkbox" data-wa="on"${r.on ? ' checked' : ''}></td><td><b>${esc(r.name)}</b>${r.name !== r.tok ? `<div class="wa-s">${esc(r.tok)}</div>` : ''}${r.src ? `<div class="wa-s">📱 from ${esc(r.src)}</div>` : ''}</td><td><input type="tel" data-wa="ph" value="${esc(r.phone)}" placeholder="+971 50 123 4567" style="${bad ? 'border-color:#dc2626;' : ''}">${bad ? '<div class="wa-s" style="color:#dc2626">not a valid mobile number</div>' : n ? `<div class="wa-s">→ +${n}</div>` : '<div class="wa-s" style="color:#b45309">no number — type it</div>'}</td><td style="min-width:120px">${resHtml(i, n)}</td></tr>`; }).join('') || '<tr><td colspan="4" class="wa-s" style="padding:12px">No recipient — add one below.</td></tr>';
  }
  function paint() { const t = Q('#waRec'); if (t) t.innerHTML = recHtml(); const f = Q('#waFmt'); if (f) f.innerHTML = Object.keys(FMT).map(k => `<button type="button" data-wa="fmt" data-k="${k}" class="${S.fmt === k ? 'on' : ''}">${FMT[k][0]}</button>`).join(''); }
  async function prepare(force) {
    if (S.busy) return S.file; if (S.file && S.file.fmt === S.fmt && !force) return S.file; S.busy = true; st('⏳ Preparing the ' + FMT[S.fmt][0].replace(/^\S+\s/, '') + ' file…');
    try { S.file = await build(S.fmt); st('✔ <b>' + esc(S.file.name) + '</b> ready (' + Math.max(1, Math.round(S.file.blob.size / 1024)) + ' KB)'); return S.file; } catch (e) { S.file = null; st('<span style="color:#dc2626">✘ Could not prepare the file: ' + esc(e.message || e) + '</span>'); return null; } finally { S.busy = false; }
  }
  const dl = f => { const u = URL.createObjectURL(f.blob), a = document.createElement('a'); a.href = u; a.download = f.name; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(u), 8000); };
  async function copyImg(f) { try { await navigator.clipboard.write([new ClipboardItem({ 'image/png': f.blob })]); return true; } catch (e) { return false; } }
  async function openChat(i) {
    const r = S.rec[i], n = normPhone(r.phone); if (!n) { st('<span style="color:#b45309">⚠ Enter a valid mobile number for ' + esc(r.name) + '.</span>'); return; }
    const f = await prepare(); if (!f) return; const book = jget(BK, {}); book[keyOf(r.tok)] = r.phone; jset(BK, book);
    const text = Q('#waMsg').value; let how = '';
    if (S.fmt === 'png' && await copyImg(f)) how = 'The image is <b>copied</b> — in the chat press <b>Ctrl+V</b> (paste) and Send.'; else { dl(f); how = '<b>' + esc(f.name) + '</b> was downloaded — in the chat click <b>📎 Attach → Document</b> (or drag the file into the chat) and Send.'; }
    window.open('https://wa.me/' + n + '?text=' + encodeURIComponent(text), '_blank', 'noopener'); S.sent.add(i); paint(); st('💬 Chat with <b>' + esc(r.name) + '</b> opened (+' + n + '). ' + how);
    try { addActivity('whatsapp', (f.d.title || 'Report') + ' → WhatsApp ' + r.name + ' (' + FMT[S.fmt][1] + ')'); } catch (e) { }
  }
  async function shareSheet() {
    const f = await prepare(); if (!f) return; const text = Q('#waMsg').value;
    try { if (navigator.canShare && navigator.canShare({ files: [f.file] })) { await navigator.share({ files: [f.file], text, title: f.d.title }); st('✔ Shared — choose WhatsApp and the contact in the share window.'); try { addActivity('whatsapp', (f.d.title || 'Report') + ' shared (' + FMT[S.fmt][1] + ')'); } catch (e) { } return; } } catch (e) { if (e && e.name === 'AbortError') return; }
    dl(f); st('This browser cannot share files directly — <b>' + esc(f.name) + '</b> was downloaded. Open the WhatsApp chat (💬 Open chat) and attach it with 📎.');
  }
  function css() {
    if (Q('#waCss')) return; const s = document.createElement('style'); s.id = 'waCss'; s.textContent = `#waShare{position:fixed;inset:0;background:rgba(15,23,42,.55);z-index:2147483450;display:flex;align-items:center;justify-content:center;padding:16px}
#waShare .wa-c{background:var(--card,#fff);color:var(--text,#0f172a);border-radius:14px;width:min(820px,100%);max-height:94vh;overflow:auto;box-shadow:0 30px 70px -20px rgba(0,0,0,.6);padding:16px 18px;font-size:13px}
#waShare .wa-h{display:flex;align-items:center;gap:10px;margin-bottom:10px}#waShare .wa-h b{flex:1;font-size:16px}
#waShare .wa-s{font-size:11px;color:#64748b;margin-top:2px}#waShare label{font-size:11.5px;font-weight:700;color:#475569;display:block;margin:10px 0 4px}
#waFmt{display:flex;gap:6px;flex-wrap:wrap}#waFmt button{border:1px solid var(--border,#cbd5e1);background:var(--card,#fff);color:inherit;border-radius:999px;padding:6px 14px;cursor:pointer;font-weight:600}#waFmt button.on{background:#16a34a;border-color:#16a34a;color:#fff}
#waShare textarea,#waShare input[type=tel],#waShare input[type=text]{width:100%;box-sizing:border-box;border:1px solid var(--border,#cbd5e1);border-radius:8px;padding:7px 9px;font:inherit;background:var(--card,#fff);color:inherit;margin:0}
#waShare table{width:100%;border-collapse:collapse}#waShare td{padding:6px 6px;border-bottom:1px solid var(--border,#e2e8f0);vertical-align:top}#waShare td:nth-child(3){width:38%}
#waStatus{margin:10px 0;min-height:18px;font-size:12.5px}#waShare .wa-b{display:flex;gap:8px;flex-wrap:wrap;margin-top:8px}`;
    s.textContent = s.textContent.replace(/([^{}]+)\{([^{}]*)\}/g, (m, sel, body) => sel.indexOf('#waShare') < 0 ? m : sel + ',' + sel.split(',').filter(x => x.indexOf('#waShare') >= 0).map(x => x.replace(/#waShare/g, '#waReg')).join(',') + '{' + body + '}');
    document.head.appendChild(s);
  }
  function open() {
    css(); let d; try { d = wMail_data(); } catch (e) { alert('Nothing to send yet — open or load the list first.'); return; }
    const cc = ccDef(); S.file = null; S.sent = new Set(); S.res = {}; S.sending = false; S.rec = tokens().map(t => { const l = lookup(t); return { tok: t, name: l.name, phone: l.phone, src: l.src, on: true }; });
    let m = Q('#waShare'); if (m) m.remove(); m = document.createElement('div'); m.id = 'waShare'; m.dataset.modal = '1'; m.dataset.nohc = '1'; m.dataset.noct = '1'; const mm = Q('#wMailModal'), mmShow = mm ? mm.style.display : ''; if (mm) mm.style.setProperty('display', 'none', 'important'); m.style.zIndex = '2147483600'; const closeWa = () => { m.remove(); if (mm) { mm.style.removeProperty('display'); mm.style.display = mmShow || 'flex'; } };
    m.innerHTML = `<div class="wa-c" data-nohc data-noct><div class="wa-h"><b>💬 Send “${esc(d.title || 'Report')}” by WhatsApp</b><button type="button" class="ghost small" data-wa="x">✖ Close</button></div>
      <div id="waFrom" style="padding:8px 10px;border:1px solid var(--border,#cbd5e1);border-radius:8px;background:rgba(22,163,74,.07)">${fromHtml()}</div>
      <label>Send the report as</label><div id="waFmt"></div>
      <label>Message <span class="wa-s" style="font-weight:400">— sent with the file as its caption</span></label><textarea id="waMsg" rows="6"></textarea>
      <label>Recipients <span class="wa-s" style="font-weight:400">— numbers come from the user profile / Employees list, or type them (saved on this device) · default country code <input type="text" id="waCc" value="${esc(cc)}" style="width:62px;display:inline-block;padding:3px 6px"></span></label>
      <table><tbody id="waRec"></tbody></table>
      <div class="wa-b"><input type="text" id="waAdd" placeholder="Add a recipient: name, e-mail or mobile number" style="flex:1;min-width:220px"><button type="button" class="secondary small" data-wa="add">＋ Add</button></div>
      <div id="waStatus"></div>
      <div class="wa-b"><button type="button" class="success" id="waSend" data-wa="send" style="font-size:14px;padding:9px 18px">🚀 Send now to the selected</button><button type="button" class="secondary" data-wa="reg">⚙ My WhatsApp number</button></div>
      <details style="margin-top:10px"><summary class="wa-s" style="cursor:pointer">Other ways (manual) — open the chat, share sheet, download</summary><div class="wa-b"><button type="button" class="secondary" data-wa="next">💬 Open the next chat</button><button type="button" class="secondary" data-wa="share">📤 Share file (phone / share sheet)</button><button type="button" class="secondary" data-wa="dl">⬇ Download file</button><button type="button" class="ghost small" data-wa="copy" id="waCopy">📋 Copy image</button></div></details>
      <div class="wa-s" style="margin-top:10px;line-height:1.5"><b>Send now</b> uploads the file and sends it from your registered number to every ticked recipient. Someone who has not written to your number in the last 24 hours can only receive your approved notice template (set it in ⚙ My WhatsApp number); the file then follows when they reply.</div></div>`;
    document.body.appendChild(m); Q('#waMsg').value = textOf(d, (Q('#wMailMsg') || {}).value || ''); paint();
    m.addEventListener('click', async e => { const b = e.target.closest('[data-wa]'); if (e.target === m) { closeWa(); return; } if (!b) return; const a = b.dataset.wa;
      if (a === 'x') return closeWa(); if (a === 'fmt') { S.fmt = b.dataset.k; jset(FK, S.fmt); S.file = null; paint(); Q('#waCopy').style.display = S.fmt === 'png' ? '' : 'none'; return prepare(true); }
      if (a === 'send') return sendAll(); if (a === 'reg') { e.preventDefault(); return regDialog(() => { const f = Q('#waFrom'); if (f) f.innerHTML = fromHtml(); }); }
      if (a === 'open') return openChat(+b.closest('tr').dataset.i); if (a === 'share') return shareSheet(); if (a === 'dl') { const f = await prepare(); if (f) dl(f); return; }
      if (a === 'copy') { const f = await prepare(); if (f && f.fmt === 'png') st(await copyImg(f) ? '✔ Image copied — paste it into the chat with Ctrl+V.' : '⚠ The browser did not allow copying — use Download.'); return; }
      if (a === 'next') { const i = S.rec.findIndex((r, k) => r.on && !S.sent.has(k) && normPhone(r.phone)); if (i < 0) { st('No more selected recipients with a valid number.'); return; } return openChat(i); }
      if (a === 'add') { const v = Q('#waAdd').value.trim(); if (!v) return; const l = lookup(v); S.rec.push({ tok: v, name: l.name, phone: l.phone, src: l.src, on: true }); Q('#waAdd').value = ''; paint(); } });
    m.addEventListener('change', e => { const t = e.target, tr = t.closest('tr'); if (t.id === 'waCc') { try { localStorage.setItem(CK, t.value.replace(/\D/g, '') || '971'); } catch (x) { } paint(); return; } if (!tr || !t.dataset.wa) return; const r = S.rec[+tr.dataset.i]; if (t.dataset.wa === 'on') r.on = t.checked; if (t.dataset.wa === 'ph') { r.phone = t.value.trim(); r.src = ''; paint(); } });
    Q('#waCopy').style.display = S.fmt === 'png' ? '' : 'none'; prepare(true);
  }
  /* the button in the "Share by email" window */
  function addBtn() { const row = Q('#wMailModal .btn-row'); if (!row || Q('#wMailWa')) return; const b = document.createElement('button'); b.type = 'button'; b.id = 'wMailWa'; b.className = 'secondary'; b.style.cssText = 'background:#16a34a;color:#fff;border-color:#16a34a'; b.textContent = '💬 Send via WhatsApp'; b.addEventListener('click', open); row.appendChild(b); }
  if (typeof wMail_open === 'function') { const orig = wMail_open; window.wMail_open = function () { const r = orig.apply(this, arguments); try { addBtn(); } catch (e) { } return r; }; }
  window.ORBWA = { register: () => regDialog(), getReg, sendOne, sendText, open, normPhone, lookup, textOf, build, makeDocx, makePdfBytes, makePng };
})();
