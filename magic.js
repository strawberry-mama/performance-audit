/* 魔法特效 · 背景金尘 / 悬浮烛光 / 按钮施法火花 */
(function () {
  'use strict';

  var reduce = window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches;
  var coarse = window.matchMedia && window.matchMedia('(pointer: coarse)').matches;

  /* ───────────── 点击火花（按钮施法） ───────────── */

  var burstLayer = document.getElementById('magicBurst');
  var SPARK_COLORS = ['#ffe7a3', '#f5c96b', '#fff6d8', '#e8b24a', '#ffd98a'];

  function spawnBurst(x, y, count) {
    if (!burstLayer || reduce) return;
    for (var i = 0; i < count; i++) {
      var el = document.createElement('span');
      var ang = Math.random() * Math.PI * 2;
      var dist = 18 + Math.random() * 44;
      el.className = 'magic-spark';
      el.style.left = x + 'px';
      el.style.top = y + 'px';
      el.style.setProperty('--dx', (Math.cos(ang) * dist).toFixed(1) + 'px');
      el.style.setProperty('--dy', (Math.sin(ang) * dist - 8).toFixed(1) + 'px');
      el.style.setProperty('--t', (0.45 + Math.random() * 0.35).toFixed(2) + 's');
      el.style.setProperty('--s', (0.6 + Math.random() * 0.9).toFixed(2));
      el.style.setProperty('--c', SPARK_COLORS[i % SPARK_COLORS.length]);
      burstLayer.appendChild(el);
      (function (node) { setTimeout(function () { if (node.parentNode) node.parentNode.removeChild(node); }, 900); })(el);
    }
  }

  function spawnRing(x, y) {
    if (!burstLayer || reduce) return;
    var ring = document.createElement('span');
    ring.className = 'magic-ring';
    ring.style.left = x + 'px';
    ring.style.top = y + 'px';
    burstLayer.appendChild(ring);
    setTimeout(function () { if (ring.parentNode) ring.parentNode.removeChild(ring); }, 700);
  }

  document.addEventListener('pointerdown', function (e) {
    var target = e.target && e.target.closest ? e.target.closest('.btn, .step-link, .seg__btn, .expand-btn, .text-btn, .link-row') : null;
    if (!target) return;
    var isPrimary = target.classList.contains('btn--primary');
    spawnBurst(e.clientX, e.clientY, isPrimary ? 18 : 10);
    if (isPrimary) spawnRing(e.clientX, e.clientY);
  });

  /* ───────────── 鼠标划过留下的金粉 ───────────── */

  var lastTrail = 0;
  if (!reduce && !coarse && burstLayer) {
    document.addEventListener('pointermove', function (e) {
      var now = performance.now();
      if (now - lastTrail < 46) return;
      lastTrail = now;
      var el = document.createElement('span');
      el.className = 'magic-trail';
      el.style.left = e.clientX + 'px';
      el.style.top = e.clientY + 'px';
      el.style.setProperty('--dx', (Math.random() * 20 - 10).toFixed(1) + 'px');
      el.style.setProperty('--dy', (-10 - Math.random() * 22).toFixed(1) + 'px');
      burstLayer.appendChild(el);
      setTimeout(function () { if (el.parentNode) el.parentNode.removeChild(el); }, 780);
    }, { passive: true });
  }

  /* ───────────── 背景金尘与悬浮烛光 ───────────── */

  var canvas = document.getElementById('magicCanvas');
  if (!canvas || reduce) return;
  var ctx = canvas.getContext('2d');
  if (!ctx) return;

  var W = 0, H = 0, dpr = 1;
  var motes = [], orbs = [], shooting = null, nextShoot = 0;
  var start = performance.now();

  function rnd(a, b) { return a + Math.random() * (b - a); }

  function makeMote(anywhere) {
    return {
      x: rnd(0, W),
      y: anywhere ? rnd(0, H) : rnd(H * 0.15, H + 20),
      r: rnd(0.7, 2.3),
      vy: rnd(8, 26),
      vx: rnd(-5, 5),
      phase: rnd(0, Math.PI * 2),
      twinkle: rnd(0.5, 1.6),
      base: rnd(0.34, 0.85),
      star: Math.random() < 0.14
    };
  }

  function makeOrb(anywhere) {
    return {
      x: rnd(0, W),
      y: anywhere ? rnd(0, H) : rnd(H * 0.2, H * 0.95),
      r: rnd(60, 150),
      vx: rnd(-4, 4),
      vy: rnd(-7, -2),
      phase: rnd(0, Math.PI * 2),
      pulse: rnd(0.3, 0.8)
    };
  }

  function resize() {
    dpr = Math.min(window.devicePixelRatio || 1, 2);
    W = window.innerWidth;
    H = window.innerHeight;
    canvas.width = Math.round(W * dpr);
    canvas.height = Math.round(H * dpr);
    canvas.style.width = W + 'px';
    canvas.style.height = H + 'px';
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);

    var target = Math.max(24, Math.min(64, Math.round((W * H) / 30000)));
    while (motes.length < target) motes.push(makeMote(true));
    if (motes.length > target) motes.length = target;

    var orbTarget = W < 640 ? 3 : 6;
    while (orbs.length < orbTarget) orbs.push(makeOrb(true));
    if (orbs.length > orbTarget) orbs.length = orbTarget;
  }

  function drawStar(x, y, r, alpha) {
    ctx.save();
    ctx.translate(x, y);
    ctx.strokeStyle = 'rgba(255, 233, 170, ' + alpha + ')';
    ctx.lineWidth = 1;
    ctx.beginPath();
    ctx.moveTo(-r * 2.4, 0); ctx.lineTo(r * 2.4, 0);
    ctx.moveTo(0, -r * 2.4); ctx.lineTo(0, r * 2.4);
    ctx.stroke();
    ctx.fillStyle = 'rgba(255, 248, 224, ' + Math.min(1, alpha + 0.2) + ')';
    ctx.beginPath();
    ctx.arc(0, 0, r * 0.65, 0, Math.PI * 2);
    ctx.fill();
    ctx.restore();
  }

  function frame(now) {
    var t = (now - start) / 1000;
    var dt = Math.min(0.05, frame.last ? (now - frame.last) / 1000 : 0.016);
    frame.last = now;

    ctx.clearRect(0, 0, W, H);

    /* 悬浮烛光：几团缓慢上浮的暖光 */
    for (var i = 0; i < orbs.length; i++) {
      var o = orbs[i];
      o.x += o.vx * dt;
      o.y += o.vy * dt;
      if (o.y + o.r < -20) { o.y = H + o.r; o.x = rnd(0, W); }
      if (o.x < -o.r) o.x = W + o.r;
      if (o.x > W + o.r) o.x = -o.r;
      var oa = (0.13 + 0.07 * Math.sin(t * o.pulse + o.phase)) * (0.85 + 0.15 * Math.sin(t * 7.3 + o.phase));
      var g = ctx.createRadialGradient(o.x, o.y, 0, o.x, o.y, o.r);
      g.addColorStop(0, 'rgba(255, 214, 130, ' + oa + ')');
      g.addColorStop(0.45, 'rgba(255, 196, 104, ' + (oa * 0.5) + ')');
      g.addColorStop(1, 'rgba(255, 196, 104, 0)');
      ctx.fillStyle = g;
      ctx.beginPath();
      ctx.arc(o.x, o.y, o.r, 0, Math.PI * 2);
      ctx.fill();
    }

    /* 金尘与星芒 */
    for (var j = 0; j < motes.length; j++) {
      var m = motes[j];
      m.y -= m.vy * dt;
      m.x += (m.vx + Math.sin(t * 0.6 + m.phase) * 6) * dt;
      if (m.y < -12) { m.y = H + 10; m.x = rnd(0, W); }
      if (m.x < -12) m.x = W + 10;
      if (m.x > W + 12) m.x = -10;
      var tw = 0.55 + 0.45 * Math.sin(t * m.twinkle * 1.4 + m.phase);
      var a = m.base * tw;
      if (m.star) {
        drawStar(m.x, m.y, m.r * 0.9, a);
      } else {
        ctx.fillStyle = 'rgba(255, 226, 156, ' + (a * 0.32) + ')';
        ctx.beginPath();
        ctx.arc(m.x, m.y, m.r * 2.8, 0, Math.PI * 2);
        ctx.fill();
        ctx.fillStyle = 'rgba(255, 240, 198, ' + a + ')';
        ctx.beginPath();
        ctx.arc(m.x, m.y, m.r, 0, Math.PI * 2);
        ctx.fill();
      }
    }

    /* 偶尔划过的流星 */
    if (!shooting && now > nextShoot) {
      nextShoot = now + rnd(6000, 12000);
      shooting = {
        x: rnd(W * 0.05, W * 0.65),
        y: rnd(H * 0.04, H * 0.32),
        vx: rnd(360, 520),
        vy: rnd(110, 190),
        life: 0,
        ttl: rnd(0.8, 1.15)
      };
    }
    if (shooting) {
      shooting.life += dt;
      var p = shooting.life / shooting.ttl;
      if (p >= 1) { shooting = null; }
      else {
        var sx = shooting.x + shooting.vx * shooting.life;
        var sy = shooting.y + shooting.vy * shooting.life;
        var tail = 90;
        var grad = ctx.createLinearGradient(sx - tail, sy - tail * (shooting.vy / shooting.vx), sx, sy);
        var sa = Math.sin(p * Math.PI) * 0.7;
        grad.addColorStop(0, 'rgba(255, 230, 170, 0)');
        grad.addColorStop(1, 'rgba(255, 244, 210, ' + sa + ')');
        ctx.strokeStyle = grad;
        ctx.lineWidth = 1.6;
        ctx.beginPath();
        ctx.moveTo(sx - tail, sy - tail * (shooting.vy / shooting.vx));
        ctx.lineTo(sx, sy);
        ctx.stroke();
      }
    }

    requestAnimationFrame(frame);
  }

  resize();
  window.addEventListener('resize', resize);
  requestAnimationFrame(frame);

  document.addEventListener('visibilitychange', function () {
    if (!document.hidden) { frame.last = 0; }
  });
})();
