/* 오도독 PPT — 포인트 GIF 생성기 (gifenc + canvas)
   슬라이드의 카드·배너·도넛·타임라인 위에 얹혀도 이질감이 없도록
   배경색을 그대로 깔고, 얇고 부드러운 선·은은한 발광으로 그립니다.
   첫 프레임은 '완성된 모습'이라 정지 화면(썸네일·편집 화면)에서도 자연스럽습니다. */
window.PPTM = window.PPTM || {};

(function () {
  var BASE = 168;          // 기본 한 변(px)
  var MAX_PIX = 62000;     // 프레임당 픽셀 상한 (인코딩 속도·용량)
  var FRAMES = 24;
  var DELAY = 62;          // ms → 한 바퀴 약 1.5초
  var cache = {};
  var supported = null;

  function hexToRgb(h) {
    h = String(h || '#000000').replace('#', '');
    if (h.length === 3) h = h[0] + h[0] + h[1] + h[1] + h[2] + h[2];
    return [parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16)];
  }
  function rgba(hex, a) {
    var c = hexToRgb(hex);
    return 'rgba(' + c[0] + ',' + c[1] + ',' + c[2] + ',' + (a === undefined ? 1 : a) + ')';
  }
  function rgbaAny(c, a) {
    c = String(c || '#000000');
    if (c.charAt(0) === '#') return rgba(c, a);
    var m = c.match(/rgba?\(([^)]+)\)/);
    if (m) {
      var p = m[1].split(',').map(function (x) { return parseFloat(x); });
      return 'rgba(' + Math.round(p[0]) + ',' + Math.round(p[1]) + ',' + Math.round(p[2]) + ',' + a + ')';
    }
    return c;
  }

  function mix(a, b, t) {
    var x = hexToRgb(a), y = hexToRgb(b);
    return 'rgb(' + Math.round(x[0] + (y[0] - x[0]) * t) + ',' +
      Math.round(x[1] + (y[1] - x[1]) * t) + ',' +
      Math.round(x[2] + (y[2] - x[2]) * t) + ')';
  }
  var easeOut = function (t) { return 1 - Math.pow(1 - t, 3); };
  var easeInOut = function (t) { return t < 0.5 ? 4 * t * t * t : 1 - Math.pow(-2 * t + 2, 3) / 2; };

  /* 가로·세로 비율에 맞춰 캔버스 크기 결정 */
  function canvasSize(opt) {
    var w = opt.w || 1, h = opt.h || 1;
    var aspect = w / h;
    var W, H;
    if (aspect >= 1) { H = BASE; W = BASE * aspect; }
    else { W = BASE; H = BASE / aspect; }
    var px = W * H;
    if (px > MAX_PIX) { var k = Math.sqrt(MAX_PIX / px); W *= k; H *= k; }
    return { W: Math.max(24, Math.round(W)), H: Math.max(24, Math.round(H)) };
  }

  function rr(ctx, x, y, w, h, r) {
    r = Math.max(0, Math.min(r, w / 2, h / 2));
    ctx.beginPath();
    ctx.moveTo(x + r, y);
    ctx.arcTo(x + w, y, x + w, y + h, r);
    ctx.arcTo(x + w, y + h, x, y + h, r);
    ctx.arcTo(x, y + h, x, y, r);
    ctx.arcTo(x, y, x + w, y, r);
    ctx.closePath();
  }

  function starPath(ctx, cx, cy, r, inner) {
    ctx.beginPath();
    for (var i = 0; i < 8; i++) {
      var ang = (Math.PI / 4) * i - Math.PI / 2;
      var rr = i % 2 === 0 ? r : r * inner;
      ctx.lineTo(cx + Math.cos(ang) * rr, cy + Math.sin(ang) * rr);
    }
    ctx.closePath();
  }

  function glow(ctx, cx, cy, r, color, alpha) {
    var g = ctx.createRadialGradient(cx, cy, 0, cx, cy, Math.max(1, r));
    g.addColorStop(0, rgbaAny(color, alpha));
    g.addColorStop(0.55, rgbaAny(color, alpha * 0.35));
    g.addColorStop(1, rgbaAny(color, 0));
    ctx.fillStyle = g;
    ctx.beginPath();
    ctx.arc(cx, cy, Math.max(1, r), 0, Math.PI * 2);
    ctx.fill();
  }

  function drawFrame(ctx, style, opt, p, W, H) {
    var accent = opt.accent || '#1B3668';
    var point = opt.point || '#C83737';
    var point2 = opt.point2 || '#E08A1E';
    var min = Math.min(W, H);
    ctx.clearRect(0, 0, W, H);
    /* 배경은 슬라이드 요소와 같은 색으로 채워 이음새를 없앤다 */
    ctx.fillStyle = opt.bg || '#FFFFFF';
    ctx.fillRect(0, 0, W, H);

    if (style === 'pulse') {
      var c = min / 2;
      var cx = W / 2, cy = H / 2;
      /* 배경에 번지는 색 번짐 */
      var wash = 0.5 - 0.5 * Math.cos(p * Math.PI * 2);
      var g0 = ctx.createRadialGradient(cx, cy, 0, cx, cy, c * 1.05);
      g0.addColorStop(0, rgba(accent, 0.16 * wash));
      g0.addColorStop(1, rgba(accent, 0));
      ctx.fillStyle = g0;
      ctx.fillRect(0, 0, W, H);
      var dotCol = mix(accent, point2, 0.35 + 0.35 * Math.sin(p * Math.PI * 2));
      /* 두 개의 부드러운 파문 */
      for (var i = 0; i < 2; i++) {
        var ph = (p + i * 0.5) % 1;
        var e = easeOut(ph);
        ctx.beginPath();
        ctx.arc(cx, cy, c * (0.16 + e * 0.66), 0, Math.PI * 2);
        ctx.strokeStyle = rgba(accent, 0.30 * (1 - e) * (1 - e));
        ctx.lineWidth = Math.max(1, c * 0.055);
        ctx.stroke();
      }
      var beat = 1 + Math.sin(p * Math.PI * 2) * 0.06;
      glow(ctx, cx, cy, c * 0.52, dotCol, 0.20);
      ctx.beginPath();
      ctx.arc(cx, cy, c * 0.17 * beat, 0, Math.PI * 2);
      ctx.fillStyle = dotCol;
      ctx.fill();

    } else if (style === 'alert') {
      var c2 = min / 2, cx2 = W / 2, cy2 = H / 2;
      var ringPh = (p + 0.5) % 1;
      ctx.beginPath();
      ctx.arc(cx2, cy2, c2 * (0.26 + easeOut(ringPh) * 0.5), 0, Math.PI * 2);
      ctx.strokeStyle = rgba(point, 0.32 * (1 - easeOut(ringPh)));
      ctx.lineWidth = Math.max(1, c2 * 0.05);
      ctx.stroke();
      var bob = Math.sin(p * Math.PI * 2) * c2 * 0.012;
      glow(ctx, cx2, cy2, c2 * 0.5, point, 0.14);
      ctx.beginPath();
      ctx.arc(cx2, cy2 + bob, c2 * 0.27, 0, Math.PI * 2);
      ctx.fillStyle = point;
      ctx.fill();
      ctx.fillStyle = '#FFFFFF';
      ctx.font = '800 ' + Math.round(c2 * 0.34) + 'px Pretendard, Arial, sans-serif';
      ctx.textAlign = 'center';
      ctx.textBaseline = 'middle';
      ctx.fillText('!', cx2, cy2 + bob + c2 * 0.012);

    } else if (style === 'sparkle') {
      var c3 = min / 2, cx3 = W / 2, cy3 = H / 2;
      glow(ctx, cx3, cy3, c3 * 0.66, point2, 0.13);
      var breathe = 0.86 + 0.14 * Math.sin(p * Math.PI * 2);
      var rot = p * Math.PI * 2 * 0.12;
      ctx.save();
      ctx.translate(cx3, cy3);
      ctx.rotate(rot);
      starPath(ctx, 0, 0, c3 * 0.46 * breathe, 0.28);
      ctx.fillStyle = accent;
      ctx.fill();
      ctx.restore();
      var pts = [[0.78, 0.28, point], [0.80, 0.72, point2], [0.20, 0.76, point2]];
      pts.forEach(function (pt, i) {
        var tw = 0.25 + 0.75 * Math.pow(Math.abs(Math.sin((p + i * 0.33) * Math.PI)), 2);
        if (tw < 0.12) return;
        starPath(ctx, pt[0] * W, pt[1] * H, min * 0.055 * (0.6 + tw * 0.5), 0.22);
        ctx.fillStyle = rgba(pt[2], 0.35 + tw * 0.65);
        ctx.fill();
      });

    } else if (style === 'arrow') {
      /* 세 개의 쉐브론이 오른쪽으로 부드럽게 흐른다 */
      var cy4 = H / 2;
      var s = min * 0.5;
      for (var k = 0; k < 3; k++) {
        var pp = (p + k / 3) % 1;
        var a = Math.pow(Math.sin(pp * Math.PI), 1.4);
        var x = W * (0.14 + pp * 0.62);
        ctx.save();
        ctx.globalAlpha = 0.18 + a * 0.82;
        ctx.strokeStyle = k === 1 ? point : accent;
        ctx.lineWidth = Math.max(1, min * 0.062);
        ctx.lineCap = 'round';
        ctx.lineJoin = 'round';
        ctx.beginPath();
        ctx.moveTo(x - s * 0.18, cy4 - s * 0.32);
        ctx.lineTo(x + s * 0.07, cy4);
        ctx.lineTo(x - s * 0.18, cy4 + s * 0.32);
        ctx.stroke();
        ctx.restore();
      }

    } else if (style === 'check') {
      var c5 = min / 2, cx5 = W / 2, cy5 = H / 2;
      var draw = Math.min(1, p / 0.42);
      ctx.beginPath();
      ctx.arc(cx5, cy5, c5 * 0.36, -Math.PI / 2, -Math.PI / 2 + easeOut(draw) * Math.PI * 2);
      ctx.strokeStyle = rgba(accent, 0.55);
      ctx.lineWidth = Math.max(1, c5 * 0.05);
      ctx.lineCap = 'round';
      ctx.stroke();
      var pop = 1 + Math.sin(Math.min(1, p / 0.6) * Math.PI) * 0.05;
      ctx.save();
      ctx.translate(cx5, cy5);
      ctx.scale(pop, pop);
      glow(ctx, 0, 0, c5 * 0.42, accent, 0.16);
      ctx.beginPath();
      ctx.arc(0, 0, c5 * 0.26, 0, Math.PI * 2);
      ctx.fillStyle = accent;
      ctx.fill();
      ctx.strokeStyle = '#FFFFFF';
      ctx.lineWidth = Math.max(1, c5 * 0.058);
      ctx.lineCap = 'round';
      ctx.lineJoin = 'round';
      ctx.beginPath();
      ctx.moveTo(-c5 * 0.11, c5 * 0.005);
      ctx.lineTo(-c5 * 0.03, c5 * 0.085);
      ctx.lineTo(c5 * 0.12, -c5 * 0.085);
      ctx.stroke();
      ctx.restore();

    } else if (style === 'gauge') {
      /* 도넛/게이지: 처음부터 값만큼 채워져 있고, 끝점이 은은하게 숨쉬며
         빛이 한 바퀴 돕니다 (정지 화면에서도 완성된 모습) */
      var val = opt.value === undefined ? 82 : Math.max(0, Math.min(100, opt.value));
      var c6 = min / 2, cx6 = W / 2, cy6 = H / 2;
      /* 웹·PPTX의 도넛과 같은 반지름·두께 (구멍 67%) */
      var r = c6 * 0.835;
      var lw = Math.max(2, c6 * 0.33);
      var track = opt.track || mix(opt.bg || '#FFFFFF', accent, 0.16);
      ctx.beginPath();
      ctx.arc(cx6, cy6, r, 0, Math.PI * 2);
      ctx.strokeStyle = track;
      ctx.lineWidth = lw;
      ctx.stroke();
      var end = -Math.PI / 2 + (val / 100) * Math.PI * 2;
      ctx.beginPath();
      ctx.arc(cx6, cy6, r, -Math.PI / 2, end);
      ctx.strokeStyle = accent;
      ctx.lineWidth = lw;
      ctx.lineCap = 'butt';
      ctx.stroke();
      /* 빛이 도는 하이라이트 */
      var gl = -Math.PI / 2 + p * Math.PI * 2;
      ctx.beginPath();
      ctx.arc(cx6, cy6, r, gl - 0.22, gl + 0.22);
      ctx.strokeStyle = rgba('#FFFFFF', 0.35);
      ctx.lineWidth = lw * 0.42;
      ctx.stroke();
      /* 끝점 펄스 */
      var beat2 = 0.5 + 0.5 * Math.sin(p * Math.PI * 2);
      var ex = cx6 + Math.cos(end) * r, ey = cy6 + Math.sin(end) * r;
      if (val > 0 && val < 100) {
        glow(ctx, ex, ey, lw * (0.9 + beat2 * 0.5), accent, 0.22);
        ctx.beginPath();
        ctx.arc(ex, ey, lw * 0.26, 0, Math.PI * 2);
        ctx.fillStyle = rgba('#FFFFFF', 0.75);
        ctx.fill();
      }


    } else if (style === 'seq') {
      /* 1→2→3 … 마커가 한 칸씩 옮겨가는 순차 모션 */
      var n = Math.max(2, Math.min(5, opt.count || 3));
      var pad = W * 0.04, gap = W * 0.028;
      var cw = (W - pad * 2 - gap * (n - 1)) / n;
      var ch = Math.min(H * 0.52, cw * 0.82);
      var y0 = (H - ch) / 2;
      var pos = p * n;
      var act = Math.floor(pos) % n;
      var frac = pos - Math.floor(pos);
      for (var si = 0; si < n; si++) {
        var sx = pad + si * (cw + gap);
        var on = si === act;
        var glowA = on ? (1 - Math.min(1, frac * 1.5) * 0.55) : 0;
        rr(ctx, sx, y0, cw, ch, Math.min(cw, ch) * 0.18);
        ctx.fillStyle = on ? rgba(accent, 0.16 + 0.74 * glowA) : rgba(accent, 0.10);
        ctx.fill();
        ctx.fillStyle = on ? rgba('#FFFFFF', 0.55 + 0.45 * glowA) : rgba(accent, 0.45);
        ctx.font = '800 ' + Math.round(ch * 0.42) + 'px Pretendard, Arial, sans-serif';
        ctx.textAlign = 'center';
        ctx.textBaseline = 'middle';
        ctx.fillText(String(si + 1), sx + cw / 2, y0 + ch / 2 + ch * 0.02);
        if (on) {
          ctx.beginPath();
          ctx.moveTo(sx + cw / 2, y0 - ch * 0.10);
          ctx.lineTo(sx + cw / 2 - ch * 0.11, y0 - ch * 0.26);
          ctx.lineTo(sx + cw / 2 + ch * 0.11, y0 - ch * 0.26);
          ctx.closePath();
          ctx.fillStyle = rgba(accent, 0.9 * glowA);
          ctx.fill();
        }
      }

    } else if (style === 'checkseq') {
      /* 체크가 위에서부터 하나씩 켜지는 모션 */
      var m = Math.max(2, Math.min(5, opt.count || 3));
      var r0 = Math.min(W * 0.14, H / (m * 2.4));
      var stepy = (H - r0 * 2) / Math.max(1, m - 1);
      var lit = p * m;
      for (var ci = 0; ci < m; ci++) {
        var cy = r0 + ci * stepy;
        var a = Math.max(0, Math.min(1, lit - ci));
        ctx.beginPath();
        ctx.arc(r0 + r0 * 0.9, cy, r0 * 0.52, 0, Math.PI * 2);
        ctx.fillStyle = a > 0 ? rgba(accent, 0.18 + 0.72 * a) : rgba(accent, 0.10);
        ctx.fill();
        if (a > 0) {
          ctx.strokeStyle = rgba('#FFFFFF', 0.95);
          ctx.lineWidth = Math.max(1.2, r0 * 0.11);
          ctx.lineCap = 'round';
          ctx.lineJoin = 'round';
          ctx.beginPath();
          ctx.moveTo(r0 + r0 * 0.72, cy);
          ctx.lineTo(r0 + r0 * 0.86, cy + r0 * 0.16);
          ctx.lineTo(r0 + r0 * 1.12, cy - r0 * 0.18);
          ctx.stroke();
        }
        ctx.fillStyle = rgba(accent, 0.16 + 0.5 * a);
        rr(ctx, r0 * 2.1, cy - r0 * 0.16, W * 0.52 - r0, r0 * 0.32, r0 * 0.16);
        ctx.fill();
      }

    } else if (style === 'spotlight') {
      /* 사진·카드 핵심 위에서 은은하게 퍼지는 스포트라이트 */
      var sxc = W / 2, syc = H / 2;
      var ph2 = (p + 0.5) % 1;
      var rad = Math.min(W, H) * (0.16 + easeOut(ph2) * 0.42);
      ctx.beginPath();
      ctx.arc(sxc, syc, rad, 0, Math.PI * 2);
      ctx.strokeStyle = rgba(point, 0.45 * (1 - easeOut(ph2)));
      ctx.lineWidth = Math.max(1.2, Math.min(W, H) * 0.035);
      ctx.stroke();
      var wash2 = 0.5 - 0.5 * Math.cos(p * Math.PI * 2);
      var gs = ctx.createRadialGradient(sxc, syc, 0, sxc, syc, Math.min(W, H) * 0.7);
      gs.addColorStop(0, rgbaAny(mix(accent, point2, 0.35 + 0.35 * Math.sin(p * Math.PI * 2)), 0.20 * (0.35 + wash2)));
      gs.addColorStop(1, rgba(accent, 0));
      ctx.fillStyle = gs;
      ctx.fillRect(0, 0, W, H);
      glow(ctx, sxc, syc, Math.min(W, H) * 0.34, accent, 0.18);
      var beat3 = 0.6 + 0.4 * Math.cos(p * Math.PI * 2);
      ctx.beginPath();
      ctx.arc(sxc, syc, Math.min(W, H) * 0.055 * beat3, 0, Math.PI * 2);
      ctx.fillStyle = accent;
      ctx.fill();

    } else if (style === 'shimmer') {
      /* 배너·상태 바 위를 지나가는 은은한 빛무리 */
      var bandW = W * 0.42;
      var travel = (p * 1.0) % 1;
      var bx = -bandW + travel * (W + bandW * 2);
      var g2 = ctx.createLinearGradient(bx - bandW, 0, bx + bandW, H);
      g2.addColorStop(0, rgba('#FFFFFF', 0));
      g2.addColorStop(0.34, rgba('#FFFFFF', 0.10));
      g2.addColorStop(0.5, rgba('#FFFFFF', 0.34));
      g2.addColorStop(0.62, rgba('#FFFFFF', 0.10));
      g2.addColorStop(1, rgba('#FFFFFF', 0));
      ctx.fillStyle = g2;
      ctx.fillRect(0, 0, W, H);

    } else if (style === 'flow') {
      /* 타임라인 세로선 위를 내려가는 빛점 */
      var cx7 = W / 2;
      var dot = (p) % 1;
      ctx.strokeStyle = rgba(accent, 0.18);
      ctx.lineWidth = Math.max(1, W * 0.10);
      ctx.beginPath();
      ctx.moveTo(cx7, 0);
      ctx.lineTo(cx7, H);
      ctx.stroke();
      var yy = H * (0.06 + easeInOut(dot) * 0.88);
      glow(ctx, cx7, yy, W * 0.9, accent, 0.30);
      ctx.beginPath();
      ctx.arc(cx7, yy, W * 0.19, 0, Math.PI * 2);
      ctx.fillStyle = accent;
      ctx.fill();
    }
  }

  function canEncode() {
    if (supported !== null) return supported;
    supported = !!(window.gifenc && window.gifenc.GIFEncoder && window.gifenc.quantize && window.gifenc.applyPalette);
    return supported;
  }

  PPTM_GIF = {
    /* GIF data URL 을 만든다 (스타일·색·비율별 캐시) */
    make: function (style, opt) {
      opt = opt || {};
      var size = canvasSize(opt);
      var key = [style, opt.bg, opt.accent, opt.point, opt.point2, opt.value, opt.track, size.W, size.H].join('|');
      if (cache[key]) return cache[key];
      if (!canEncode()) return null;

      var W = size.W, H = size.H;
      var cv = document.createElement('canvas');
      cv.width = W; cv.height = H;
      var ctx = cv.getContext('2d', { willReadFrequently: true });
      var frames = [];
      var all = new Uint8Array(W * H * 4 * FRAMES);
      for (var i = 0; i < FRAMES; i++) {
        drawFrame(ctx, style, opt, i / FRAMES, W, H);
        var data = ctx.getImageData(0, 0, W, H).data;
        frames.push(data);
        all.set(data, i * W * H * 4);
      }
      var palette = window.gifenc.quantize(all, 128, { format: 'rgb565' });
      /* 배경색은 팔레트에서 정확한 값으로 고정 — 슬라이드 배경과 이음새가 생기지 않도록 */
      var bgRgb = hexToRgb(opt.bg || '#FFFFFF');
      var best = 0, bestD = 1e9;
      for (var pi = 0; pi < palette.length; pi += 3) {
        var dd = Math.pow(palette[pi] - bgRgb[0], 2) + Math.pow(palette[pi + 1] - bgRgb[1], 2) + Math.pow(palette[pi + 2] - bgRgb[2], 2);
        if (dd < bestD) { bestD = dd; best = pi; }
      }
      palette[best] = bgRgb[0]; palette[best + 1] = bgRgb[1]; palette[best + 2] = bgRgb[2];
      var enc = window.gifenc.GIFEncoder();
      for (var j = 0; j < FRAMES; j++) {
        var idx = window.gifenc.applyPalette(frames[j], palette, 'rgb565');
        enc.writeFrame(idx, W, H, { palette: palette, delay: DELAY, repeat: 0 });
      }
      enc.finish();
      var bytes = enc.bytes();
      var bin = '';
      for (var k = 0; k < bytes.length; k++) bin += String.fromCharCode(bytes[k]);
      var url = 'data:image/gif;base64,' + btoa(bin);
      cache[key] = { dataUrl: url, size: bytes.length, w: W, h: H };
      return cache[key];
    },
    isSupported: canEncode,
    size: BASE,
    frames: FRAMES,

    /* ── 내가 원하는 효과로 맞춤 GIF 만들기 ─────────
       canvas: 캡처해 둔 영역 이미지, spec: {effect, speed, color, bg}
       effect: blink | pulse | bob | slide | wiggle | border | sparkle | color */
    custom: function (canvas, spec) {
      spec = spec || {};
      if (!canEncode() || !canvas) return null;
      var W = canvas.width, H = canvas.height;
      if (!W || !H) return null;
      var N = spec.speed === 'fast' ? 18 : (spec.speed === 'slow' ? 30 : 24);
      var delay = spec.speed === 'fast' ? 45 : (spec.speed === 'slow' ? 95 : 65);
      var col = spec.color || '#FFD75E';
      var frames = [];
      var all = new Uint8Array(W * H * 4 * N);
      var cv = document.createElement('canvas');
      cv.width = W; cv.height = H;
      var ctx = cv.getContext('2d', { willReadFrequently: true });
      for (var i = 0; i < N; i++) {
        var p = i / N, t = p * Math.PI * 2;
        ctx.save();
        ctx.fillStyle = spec.bg || '#FFFFFF';
        ctx.fillRect(0, 0, W, H);
        var sx = 0, sy = 0, sc = 1, rot = 0, alpha = 1, hue = 0;
        if (spec.effect === 'blink') alpha = 0.30 + 0.70 * (0.5 - 0.5 * Math.cos(t));
        else if (spec.effect === 'pulse') sc = 1 + 0.075 * (0.5 - 0.5 * Math.cos(t));
        else if (spec.effect === 'bob') sy = H * 0.055 * Math.sin(t);
        else if (spec.effect === 'slide') sx = W * 0.10 * Math.sin(t);
        else if (spec.effect === 'wiggle') rot = (Math.PI / 180) * 3.2 * Math.sin(t * 2);
        else if (spec.effect === 'color') hue = 360 * p;
        ctx.globalAlpha = alpha;
        ctx.translate(W / 2 + sx, H / 2 + sy);
        ctx.rotate(rot);
        ctx.scale(sc, sc);
        if (hue && ctx.filter !== undefined) ctx.filter = 'hue-rotate(' + hue.toFixed(0) + 'deg)';
        ctx.drawImage(canvas, -W / 2, -H / 2);
        ctx.restore();

        if (spec.effect === 'border') {
          var a = 0.25 + 0.75 * (0.5 - 0.5 * Math.cos(t));
          ctx.save();
          ctx.strokeStyle = rgba(col, a);
          ctx.lineWidth = Math.max(3, Math.min(W, H) * 0.022);
          rr(ctx, ctx.lineWidth / 2 + 2, ctx.lineWidth / 2 + 2, W - ctx.lineWidth - 4, H - ctx.lineWidth - 4, Math.min(W, H) * 0.12);
          ctx.stroke();
          var gl = ctx.createLinearGradient(0, 0, W, H);
          gl.addColorStop(0, rgba(col, 0.12 * a)); gl.addColorStop(1, rgba(col, 0));
          ctx.fillStyle = gl; ctx.fillRect(0, 0, W, H);
          ctx.restore();
        } else if (spec.effect === 'sparkle') {
          ctx.save();
          var pts = [[0.16, 0.22], [0.82, 0.18], [0.72, 0.78], [0.24, 0.74], [0.5, 0.1]];
          pts.forEach(function (pt, k) {
            var tw = 0.35 + 0.65 * Math.abs(Math.sin(t + k * 1.7));
            var r = Math.min(W, H) * (0.035 + 0.02 * tw);
            ctx.fillStyle = rgba(col, 0.9 * tw);
            var cx = pt[0] * W, cy = pt[1] * H;
            ctx.beginPath();
            for (var q = 0; q < 4; q++) {
              var ang = q * Math.PI / 2;
              ctx.lineTo(cx + Math.cos(ang) * r, cy + Math.sin(ang) * r);
              ctx.lineTo(cx + Math.cos(ang + Math.PI / 4) * r * 0.28, cy + Math.sin(ang + Math.PI / 4) * r * 0.28);
            }
            ctx.closePath(); ctx.fill();
          });
          ctx.restore();
        } else if (spec.effect === 'highlight') {
          ctx.save();
          var bx = -W * 0.6 + p * W * 2.2;
          var g2 = ctx.createLinearGradient(bx - W * 0.3, 0, bx + W * 0.3, H);
          g2.addColorStop(0, rgba(col, 0));
          g2.addColorStop(0.5, rgba(col, 0.45));
          g2.addColorStop(1, rgba(col, 0));
          ctx.fillStyle = g2; ctx.fillRect(0, 0, W, H);
          ctx.restore();
        }
        var data = ctx.getImageData(0, 0, W, H).data;
        frames.push(data);
        all.set(data, i * W * H * 4);
      }
      var palette = window.gifenc.quantize(all, 128, { format: 'rgb565' });
      var enc = window.gifenc.GIFEncoder();
      for (var j = 0; j < N; j++) {
        var idx = window.gifenc.applyPalette(frames[j], palette, 'rgb565');
        enc.writeFrame(idx, W, H, { palette: palette, delay: delay, repeat: 0 });
      }
      enc.finish();
      var bytes = enc.bytes();
      var bin = '';
      for (var k = 0; k < bytes.length; k += 0x8000) {
        bin += String.fromCharCode.apply(null, bytes.subarray(k, k + 0x8000));
      }
      return { dataUrl: 'data:image/gif;base64,' + btoa(bin), size: bytes.length, w: W, h: H };
    }
  };

  /* ── 사진 자체를 부드럽게 깜빡이는 GIF로 ───────── */
  var imgCache = {};
  PPTM_PHOTO_GIF = {
    put: function (src, img) { if (src && img) imgCache[src] = img; },
    ready: function (src) { var i = imgCache[src]; return !!(i && i.complete && i.naturalWidth); },
    make: function (src, opt) {
      opt = opt || {};
      if (!src || !canEncode()) return null;
      var im = imgCache[src];
      if (!im || (im.complete === false)) return null;
      if (!(im.naturalWidth || im.width)) return null;
      var bw = Math.max(160, Math.min(420, Math.round((opt.w || 3) * 96)));
      var iw = im.naturalWidth || im.width, ih = im.naturalHeight || im.height;
      var ar = ih / iw;
      var bh = Math.max(120, Math.round(bw * ar));
      var key = 'P|' + src.slice(-80) + '|' + bw + 'x' + bh;
      if (cache[key]) return cache[key];

      var cv = document.createElement('canvas');
      cv.width = bw; cv.height = bh;
      var ctx = cv.getContext('2d', { willReadFrequently: true });
      var N = 16;
      var frames = [];
      var all = new Uint8Array(bw * bh * 4 * N);
      var cover = Math.max(bw / iw, bh / ih);
      var dw = iw * cover, dh = ih * cover;
      for (var f = 0; f < N; f++) {
        var p = f / N;
        var bright = 1 + 0.10 * (0.5 - 0.5 * Math.cos(p * Math.PI * 2));
        ctx.save();
        ctx.filter = 'brightness(' + bright.toFixed(3) + ') saturate(1.02)';
        ctx.drawImage(im, (bw - dw) / 2, (bh - dh) / 2, dw, dh);
        ctx.restore();
        /* 지나가는 빛무리 */
        var bx = -bw * 0.5 + p * bw * 2;
        var g3 = ctx.createLinearGradient(bx - bw * 0.35, 0, bx + bw * 0.35, bh);
        g3.addColorStop(0, 'rgba(255,255,255,0)');
        g3.addColorStop(0.5, 'rgba(255,255,255,0.13)');
        g3.addColorStop(1, 'rgba(255,255,255,0)');
        ctx.fillStyle = g3;
        ctx.fillRect(0, 0, bw, bh);
        var data = ctx.getImageData(0, 0, bw, bh).data;
        frames.push(data);
        all.set(data, f * bw * bh * 4);
      }
      var palette = window.gifenc.quantize(all, 128, { format: 'rgb565' });
      var enc = window.gifenc.GIFEncoder();
      for (var j = 0; j < N; j++) {
        var idx = window.gifenc.applyPalette(frames[j], palette, 'rgb565');
        enc.writeFrame(idx, bw, bh, { palette: palette, delay: 75, repeat: 0 });
      }
      enc.finish();
      var bytes = enc.bytes();
      var bin = '';
      for (var k = 0; k < bytes.length; k++) bin += String.fromCharCode(bytes[k]);
      var url = 'data:image/gif;base64,' + btoa(bin);
      cache[key] = { dataUrl: url, size: bytes.length, w: bw, h: bh };
      return cache[key];
    }
  };

})();
