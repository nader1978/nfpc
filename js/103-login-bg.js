/* ORBIT login background — NFPC purple aurora with a leaf-green wave line. Pauses when hidden, static when "reduce motion" is on. */
(function () {
  'use strict';
  const scr = document.getElementById('loginScreen'); if (!scr || scr.querySelector('canvas.lbg')) return;
  const cv = document.createElement('canvas'); cv.id = 'loginAurora'; cv.className = 'lbg'; cv.setAttribute('aria-hidden', 'true');
  cv.style.cssText = 'position:absolute;inset:0;width:100%;height:100%;z-index:0;pointer-events:none;display:block';
  const st = document.createElement('style'); st.textContent = 'html[data-login=white] #loginAurora{display:none!important}html:not([data-login=white]) #loginScreen{position:relative;overflow:hidden;background:#24102f!important;background-image:none!important}html:not([data-login=white]) #loginScreen .login-card{position:relative;z-index:1;background:rgba(255,255,255,.94);-webkit-backdrop-filter:blur(10px);backdrop-filter:blur(10px);border-color:rgba(255,255,255,.35);box-shadow:0 24px 70px rgba(20,5,35,.55)}html:not([data-login=white]) body.dark #loginScreen .login-card{background:rgba(32,16,44,.92)}html:not([data-login=white]) #loginScreen .lbg-foot{position:absolute;left:0;right:0;bottom:10px;text-align:center;font:11px system-ui,sans-serif;color:rgba(255,255,255,.55);z-index:1;letter-spacing:.4px}';
  document.head.appendChild(st); scr.insertBefore(cv, scr.firstChild);
  const x = cv.getContext('2d'), RM = matchMedia('(prefers-reduced-motion: reduce)').matches;
  let W = 0, H = 0; const SC = 0.5;   /* half resolution — the glows are soft, this keeps it light on phones */
  const size = () => { W = cv.width = Math.max(2, Math.round(scr.clientWidth * SC)); H = cv.height = Math.max(2, Math.round(scr.clientHeight * SC)); };
  size(); addEventListener('resize', size);
  const BL = [['141,69,171', .0004, 0, .6], ['112,44,140', .0005, 2, .7], ['116,178,54', .00035, 4, .42], ['0,115,47', .0003, 6, .4], ['201,168,220', .00045, 8, .24]];
  const dots = Array.from({ length: 36 }, () => ({ x: Math.random(), y: Math.random(), r: Math.random() * 1.2 + .4, s: Math.random() * 6e-5 + 1e-5, p: Math.random() * 6 }));
  function draw(t) {
    x.fillStyle = '#24102f'; x.fillRect(0, 0, W, H); x.globalCompositeOperation = 'lighter';
    const m = Math.max(W, H);
    BL.forEach(([c, f, o, al]) => { const px = W / 2 + Math.sin(t * f + o) * W * .4, py = H / 2 + Math.cos(t * f * 1.3 + o) * H * .32, r = m * (.5 + .1 * Math.sin(t * f * 2 + o)), g = x.createRadialGradient(px, py, 0, px, py, r); g.addColorStop(0, 'rgba(' + c + ',' + al + ')'); g.addColorStop(1, 'rgba(' + c + ',0)'); x.fillStyle = g; x.fillRect(0, 0, W, H); });
    x.globalCompositeOperation = 'source-over';
    dots.forEach(d => { d.x = (d.x + d.s * 16) % 1; x.fillStyle = 'rgba(255,255,255,' + (.18 + .22 * Math.sin(t / 900 + d.p)) + ')'; x.fillRect(d.x * W, d.y * H, d.r, d.r); });
    [[.8, .5, 'rgba(116,178,54,.7)', 1.6, 1300], [.86, .35, 'rgba(201,168,220,.22)', 1.2, 1800]].forEach(([yy, am, col, lw, sp]) => { x.strokeStyle = col; x.lineWidth = lw; x.beginPath(); for (let i = 0; i <= W; i += 4) { const y = H * yy + Math.sin(i * .012 / SC * .5 + t / sp) * H * .03 * am * 2; i ? x.lineTo(i, y) : x.moveTo(i, y); } x.stroke(); });
  }
  const live = () => scr.offsetParent !== null && !document.hidden;
  function loop(t) { if (live()) { if (cv.width !== Math.round(scr.clientWidth * SC) && scr.clientWidth) size(); draw(t); } requestAnimationFrame(loop); }
  if (RM) { draw(4000); document.addEventListener('visibilitychange', () => draw(4000)); } else requestAnimationFrame(loop);
})();
