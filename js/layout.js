/* 오도독 PPT — 레이아웃 엔진 (웹 미리보기와 PPTX 내보내기가 같은 좌표를 씁니다)
   IMG_8838 / IMG_8839 / IMG_8840 레퍼런스의 구성·여백을 그대로 따릅니다. */
window.PPTM = window.PPTM || {};

(function () {
  var SW = 13.333, SH = 7.5;
  var M = 0.66;
  var RM = 0.76;                 // 오른쪽 여백 (레퍼런스 12.57in)
  var CW = SW - M - RM;          // 11.913
  var RIGHT = SW - RM;           // 12.573

  /* 상단 공통 구조 */
  var CRUMB_Y = 0.16, CRUMB_H = 0.28;
  var BADGE = 0.23, BADGE_GAP = 0.105, BADGE_Y = 0.17;
  var TITLE_Y = 0.42, TITLE_H = 0.54;
  var SUB_Y = 0.97, SUB_H = 0.32;
  var CONTENT_TOP = 1.26;

  /* 하단 공통 구조 */
  var BANNER_Y = 6.02, BANNER_H = 0.52;
  var SOURCE_Y = 6.60;
  var FOOTER_Y = 7.06, FOOTER_H = 0.44;
  var CONTENT_BOTTOM = 5.86;

  PPTM.GEO = { SW: SW, SH: SH, M: M, CW: CW, RIGHT: RIGHT, TOP: CONTENT_TOP,
    badge: { x: M, y: BADGE_Y, size: BADGE, pitch: BADGE + BADGE_GAP } };

  /* 글자 크기 배율 (사용자 설정) — 모든 폰트 크기는 sz()를 거친다 */
  var SCALE = 1;
  function sz(n) { return Math.max(5.5, Math.round(n * SCALE * 2) / 2); }
  var EMHL = '#FFF1B8';
  var EMHL2 = '#FFE98A';

  function inkOf(c) {
    if (!c) return c;
    return lumOf(c) > 0.72 ? PPTM.shade(c, 0.5) : c;
  }

  function lumOf(hex) {
    var h = String(hex || '#FFFFFF').replace('#', '');
    if (h.length === 3) h = h[0] + h[0] + h[1] + h[1] + h[2] + h[2];
    var r = parseInt(h.slice(0, 2), 16) / 255, g = parseInt(h.slice(2, 4), 16) / 255, b = parseInt(h.slice(4, 6), 16) / 255;
    return 0.2126 * r + 0.7152 * g + 0.0722 * b;
  }

  /* ── 요소 생성 ─────────────────────────────── */
  function rect(x, y, w, h, fill, opt) {
    var o = { t: 'rect', x: x, y: y, w: w, h: h, fill: fill || null, line: null, lw: 0.75, round: 0 };
    if (opt) for (var k in opt) o[k] = opt[k];
    return o;
  }
  function line(x, y, w, h, color, lw, dash) {
    return { t: 'line', x: x, y: y, w: w, h: h, color: color, lw: lw || 1, dash: dash || null };
  }
  function text(x, y, w, h, paras, opt) {
    var o = { t: 'text', x: x, y: y, w: w, h: h, paras: paras, align: 'left', valign: 'top', margin: 0 };
    if (opt) for (var k in opt) o[k] = opt[k];
    return o;
  }
  function image(x, y, w, h, src, fit, round) {
    return { t: 'image', x: x, y: y, w: w, h: h, src: src, fit: fit || 'cover', round: round || 0 };
  }
  function placeholder(x, y, w, h, label, round) {
    return { t: 'placeholder', x: x, y: y, w: w, h: h, label: label || '사진', round: round || 0 };
  }

  /* 인라인 편집용 필드 이름 — 미리보기에서 글자를 바로 고친다 */
  function F(el, field) { el.field = field; el.editable = true; return el; }

  /* ── 글자 폭 추정 ──────────────────────────── */
  function charEm(ch) {
    var c = ch.codePointAt(0);
    if (c >= 0xAC00 && c <= 0xD7A3) return 1.0;
    if (c >= 0x1100 && c <= 0x11FF) return 1.0;
    if (c >= 0x3000 && c <= 0x303F) return 1.0;
    if (c >= 0x4E00 && c <= 0x9FFF) return 1.0;
    if (c >= 0xFF00 && c <= 0xFF60) return 0.92;
    if (c === 0x2026) return 0.8;
    if (ch === ' ') return 0.3;
    if (/[A-Z]/.test(ch)) return 0.64;
    if (/[a-z]/.test(ch)) return 0.53;
    if (/[0-9]/.test(ch)) return 0.56;
    if (/[.·,:;!?'"’”“()\[\]{}\-–—/|~*+]/.test(ch)) return 0.32;
    return 0.55;
  }

  function paraLines(p, widthIn) {
    var size = 1;
    var total = '';
    for (var i = 0; i < p.runs.length; i++) {
      var r = p.runs[i];
      size = Math.max(size, r.size || 12);
      total += r.text;
    }
    size = p.size || size;
    var emW = size / 72;
    var avail = widthIn - (p.bullet ? 0.3 : 0.04);
    if (avail <= 0.2) avail = 0.2;
    var lines = 0;
    var raw = String(total).split('\n');
    for (var j = 0; j < raw.length; j++) {
      var wEm = 0;
      for (var ch of raw[j]) wEm += charEm(ch);
      var need = wEm * emW;
      lines += Math.max(1, Math.ceil(need / avail - 0.001));
    }
    return { lines: lines, size: size };
  }

  /* 문단이 실제로 차지하는 가로 길이(인치) — 제목 오른쪽 빈자리 계산용 */
  function textWidthIn(paras) {
    var out = 0;
    (paras || []).forEach(function (p) {
      var size = p.size || 12, em = 0;
      (p.runs || []).forEach(function (r) {
        size = Math.max(size, r.size || 12);
        for (var ch of String(r.text || '')) em += charEm(ch);
      });
      out = Math.max(out, em * size / 72);
    });
    return out;
  }
  PPTM.textWidthIn = textWidthIn;

  function measure(paras, w, h, gapFactor) {
    var total = 0;
    for (var i = 0; i < paras.length; i++) {
      var p = paras[i];
      var info = paraLines(p, w);
      var lh = (info.size / 72) * (p.lineSpacing || gapFactor || 1.34);
      total += info.lines * lh + ((p.spaceBefore || 0) + (p.spaceAfter || 0)) / 72;
    }
    return total;
  }

  function scaleParas(paras, f) {
    return paras.map(function (p) {
      var q = { runs: p.runs.map(function (r) {
        return { text: r.text, color: r.color, bold: r.bold, size: Math.max(6, Math.round((r.size || 12) * f * 2) / 2), italic: r.italic, underline: r.underline, strike: r.strike, w: r.w, hl: r.hl };
      }) };
      ['align', 'valign', 'bullet', 'lineSpacing', 'spaceBefore', 'spaceAfter', 'bulletColor'].forEach(function (k) {
        if (p[k] !== undefined) q[k] = p[k];
      });
      return q;
    });
  }

  function autofit(paras, w, h) {
    var f = 1;
    for (var i = 0; i < 26; i++) {
      if (measure(paras, w) <= h) break;
      f -= 0.035;
      if (f < 0.58) break;
      paras = scaleParas(paras, 1 / (f + 0.035) * f);
    }
    return paras;
  }
  PPTM.measure = measure;

  /* ── 문단 도우미 ───────────────────────────── */
  function P(txt, opt) {
    opt = opt || {};
    return {
      runs: [{ text: String(txt), size: sz(opt.size || 13), bold: !!opt.bold, color: opt.color || null, w: opt.w || 0 }],
      align: opt.align || 'left',
      bullet: !!opt.bullet,
      spaceBefore: opt.spaceBefore || 0,
      spaceAfter: opt.spaceAfter || 0,
      lineSpacing: opt.lineSpacing || 1.34,
      bulletColor: opt.bulletColor || null
    };
  }

  /* **강조** → 굵게 + 포인트 컬러 + 은은한 하이라이트
     opt.num 이면 본문 속 숫자/수치도 굵게 강조한다. */
  function rich(txt, opt) {
    opt = opt || {};
    var base = sz(opt.size || 13);
    var out = { runs: [], align: opt.align, bullet: !!opt.bullet, spaceBefore: opt.spaceBefore || 0, spaceAfter: opt.spaceAfter || 0, lineSpacing: opt.lineSpacing || 1.34 };

    function pushStyle(text, st) {
      if (!text) return;
      out.runs.push({ text: text, bold: !!st.bold, italic: !!st.it, underline: !!st.ul,
        size: base, color: st.hl ? (opt.color || null) : (opt.color || null),
        hl: st.hl ? EMHL2 : null, w: st.bold ? 800 : (opt.w || 0) });
    }

    function pushPlain(s) {
      if (!s) return;
      if (opt.num) {
        var seg = s.split(/(\d[\d,.]*\s*(?:%|％|개|명|건|일|주|개월|시간|분|회|점|배|년|월|mm|cm|kg)?)/);
        for (var q = 0; q < seg.length; q++) {
          if (!seg[q]) continue;
          var isNum = q % 2 === 1;
          out.runs.push({
            text: seg[q], bold: isNum ? true : !!opt.bold, size: base,
            color: isNum ? (opt.onDark ? (opt.emColor || opt.point || '#FFD75E') : inkOf(opt.emColor || opt.point || '#C83737')) : (opt.color || null),
            w: isNum ? 700 : (opt.w || 0)
          });
        }
      } else {
        out.runs.push({ text: s, bold: !!opt.bold, size: base, color: opt.color || null, w: opt.w || 0 });
      }
    }

    /* **굵게**, *기울임*, __밑줄__, ==하이라이트==, ~~취소선~~ */
    var str = String(txt);
    var re = /(\*\*[^*]+\*\*|__[^_]+__|==[^=]+==|~~[^~]+~~|\*[^*]+\*)/g;
    var last = 0, m;
    while ((m = re.exec(str)) !== null) {
      if (m.index > last) pushPlain(str.slice(last, m.index));
      var tok = m[0];
      if (/^\*\*/.test(tok)) {
        out.runs.push({ text: tok.slice(2, -2), bold: true, size: base, color: opt.onDark ? (opt.point || '#FFD75E') : inkOf(opt.point || '#C83737'),
          w: 800, hl: opt.hl === false || opt.onDark ? null : EMHL });
      } else if (/^__/.test(tok)) {
        pushStyle(tok.slice(2, -2), { bold: !!opt.bold, ul: true });
      } else if (/^==/.test(tok)) {
        pushStyle(tok.slice(2, -2), { bold: !!opt.bold, hl: true });
      } else if (/^~~/.test(tok)) {
        out.runs.push({ text: tok.slice(2, -2), bold: false, size: base, color: opt.color || null, strike: true });
      } else {
        pushStyle(tok.slice(1, -1), { bold: !!opt.bold, it: true });
      }
      last = m.index + tok.length;
    }
    if (last < str.length) pushPlain(str.slice(last));
    if (!out.runs.length) out.runs.push({ text: ' ', size: base, color: opt.color || null });
    return out;
  }

  function pad2(n) { return (n < 10 ? '0' : '') + n; }

  /* 표지·엔딩 톤 — 배경이 밝으면 글씨를 어둡게, 어두우면 밝게 */
  function coverTone(theme, deck) {
    var bg = (deck && deck.coverBg) || (deck && deck.colors && deck.colors.cover) || theme.coverBg;
    var light = lumOf(bg) > 0.56;
    return {
      bg: bg,
      light: light,
      text: light ? theme.text : (theme.coverText || '#FFFFFF'),
      muted: light ? theme.muted : (theme.coverMuted || '#CBD5E6'),
      org: light ? theme.muted : (theme.coverMuted || '#CBD5E6'),
      sub: light ? (theme.sub || theme.textSoft) : (theme.coverMuted || '#CBD5E6'),
      bar: theme.point
    };
  }
  PPTM.coverTone = coverTone;

  /* ── 상단 아이콘 배지 (레퍼런스의 5단계 아이콘) ── */
  function iconMarks(kind, x, y, s, color, els) {
    var u = s;
    if (kind === 0) { /* 목록 */
      [0.30, 0.44, 0.58, 0.72].forEach(function (t, i) {
        els.push(rect(x + u * 0.26, y + u * t, u * (i === 0 ? 0.48 : 0.48), u * 0.055, color));
      });
    } else if (kind === 1) { /* 돋보기 */
      els.push({ t: 'ellipse', x: x + u * 0.22, y: y + u * 0.20, w: u * 0.42, h: u * 0.42, fill: { color: '#FFFFFF', transparency: 100 }, line: color, lw: 1.9 });
      els.push(line(x + u * 0.60, y + u * 0.60, u * 0.22, u * 0.22, color, 1.9));
    } else if (kind === 2) { /* 문서 + 화살표 */
      els.push(rect(x + u * 0.28, y + u * 0.20, u * 0.32, u * 0.46, { color: '#FFFFFF', transparency: 100 }, { line: color, lw: 1.5, round: u * 0.04 }));
      els.push(line(x + u * 0.34, y + u * 0.38, u * 0.20, 0, color, 1.2));
      els.push(line(x + u * 0.34, y + u * 0.50, u * 0.14, 0, color, 1.2));
    } else if (kind === 3) { /* 손 */
      [0.30, 0.26, 0.30, 0.36].forEach(function (h, i) {
        els.push(rect(x + u * (0.28 + i * 0.115), y + u * (0.62 - h), u * 0.075, u * h, color, { round: u * 0.035 }));
      });
      els.push(rect(x + u * 0.27, y + u * 0.60, u * 0.46, u * 0.08, color, { round: u * 0.04 }));
    } else { /* 갈림길 (Y) */
      els.push(line(x + u * 0.26, y + u * 0.26, u * 0.22, u * 0.20, color, 1.6));
      els.push(line(x + u * 0.74, y + u * 0.26, -u * 0.22, u * 0.20, color, 1.6));
      els.push(line(x + u * 0.50, y + u * 0.46, 0, u * 0.30, color, 1.6));
    }
  }

  function topBar(ctx, els) {
    var t = ctx.theme, s = ctx.slide;
    /* 맨 위 얇은 라인 + 좌측 포인트 탭 */
    els.push(rect(0, 0, SW, 0.018, t.line));
    els.push(rect(0, 0, 0.10, 0.05, t.accent));
    /* 5단계 아이콘 배지 */
    var active = Math.min(5, Math.max(1, parseInt(s.badge, 10) || 2));
    for (var i = 0; i < 5; i++) {
      var bx = M + i * (BADGE + BADGE_GAP);
      var on = (i + 1) === active;
      var br = rect(bx, BADGE_Y, BADGE, BADGE, on ? t.accent : t.surface, { round: 0.045 });
      br.badgeStep = i + 1;
      br.name = '단계 배지 ' + (i + 1);
      els.push(br);
      if (i === 0) anchor(ctx, 'badge', bx - 0.04, BADGE_Y - 0.04, BADGE + 0.08, BADGE + 0.08, { bg: on ? t.accent : t.surface });
      iconMarks(i, bx, BADGE_Y, BADGE, on ? '#FFFFFF' : t.badgeIcon, els);
    }
    /* 브레드크럼 */
    var cx = M + 5 * (BADGE + BADGE_GAP) + 0.11;
    var runs = [{ text: '┃ ', size: sz(10.5), bold: true, color: t.accent }];
    if (s.section) runs.push({ text: s.section, size: sz(10.5), bold: true, color: t.text });
    if (s.topic) runs.push({ text: '   ' + s.topic, size: sz(10.5), bold: false, color: t.muted });
    els.push(text(cx, CRUMB_Y, RIGHT - cx, CRUMB_H, [{ runs: runs, align: 'left', lineSpacing: 1.25 }], { valign: 'middle' }));

    /* 제목 */
    if (s.title) {
      var tp = [rich(s.title, { size: 30, bold: true, w: 800, color: t.text, point: t.point, lineSpacing: 1.08 })];
      tp = autofit(tp, CW, TITLE_H);
      els.push(F(text(M, TITLE_Y, CW, TITLE_H, tp, { valign: 'middle' }), 'title'));
    }
    /* 부제 — 제목 바로 아래, 네이비 굵게 */
    if (s.subtitle) {
      var subColor = t.sub || (t.id === 'dark' ? t.textSoft : '#2C4E86');
      var sp = [rich(String(s.subtitle).replace(/\n/g, ' · '), { size: 16, bold: true, w: 700, color: subColor, point: t.point, lineSpacing: 1.12 })];
      sp = autofit(sp, CW, SUB_H);
      els.push(F(text(M, SUB_Y, CW, SUB_H, sp, { valign: 'middle' }), 'subtitle'));
    }
  }

  /* ── 하단 공통 (배너 · 각주 · 푸터) ─────────── */
  function bottomBar(ctx, els, opt) {
    var t = ctx.theme, s = ctx.slide;
    opt = opt || {};

    if (s.banner) {
      els.push(rect(M, BANNER_Y, CW, BANNER_H, t.accent, { round: 0.11 }));
      anchor(ctx, 'banner', M, BANNER_Y, CW, BANNER_H, { bg: t.accent, style: 'shimmer' });
      var bStyle = motionStyle(ctx, 'shimmer');
      var wide = !!(s.motion && s.motion.on) && bStyle === 'shimmer';
      if (wide) els.push(motionEl(M, BANNER_Y, CW, BANNER_H, ctx, t.accent, 'shimmer'));
      var darkBar = lumOf(t.accent) < 0.5;
      var bText = darkBar ? '#FFFFFF' : '#FFFFFF';
      var bPoint = darkBar ? '#FFD75E' : '#FFE38A';
      var bp = [rich(s.banner, { size: 15, bold: true, color: bText, point: bPoint, num: true, onDark: true })];
      var btw = CW - 0.5, btx = M + 0.25;
      if (s.motion && s.motion.on && !wide) {
        btw = CW - 1.1; btx = M + 0.9;
        els.push(motionEl(M + 0.2, BANNER_Y + 0.06, 0.40, 0.40, ctx, t.accent, bStyle));
      }
      bp = autofit(bp, btw, BANNER_H - 0.08);
      els.push(F(text(btx, BANNER_Y + 0.04, btw, BANNER_H - 0.08, bp, { align: 'center', valign: 'middle' }), 'banner'));
    }

    if (s.source) {
      var fp = [P(s.source, { size: 9.5, color: t.muted })];
      fp = autofit(fp, CW, 0.24);
      els.push(F(text(M, SOURCE_Y, CW, 0.22, fp, { valign: 'middle' }), 'source'));
    }

    /* 푸터 바 */
    els.push(rect(0, FOOTER_Y, SW, FOOTER_H, t.footer));
    var org = ctx.deck.org || ctx.deck.title || '';
    if (org) {
      var op = [P(String(org).toUpperCase(), { size: 9.5, bold: true, color: t.footerText, spacing: 1.2 })];
      op = autofit(op, 9.5, 0.24);
      els.push(F(text(M, FOOTER_Y + 0.02, 9.5, FOOTER_H - 0.04, op, { valign: 'middle' }), 'deck.org'));
    }
    var page = pad2(ctx.index + 1) + ' / ' + pad2(ctx.total);
    els.push(text(RIGHT - 2.2, FOOTER_Y + 0.02, 2.2, FOOTER_H - 0.04,
      [P(page, { size: 9.5, bold: true, color: t.footerText, align: 'right' })], { valign: 'middle' }));

    return opt.contentBottom || CONTENT_BOTTOM;
  }

  /* 슬라이드 종류에 어울리는 기본 GIF (사용자가 'auto'를 고른 경우) */
  function motionStyle(ctx, fallback) {
    var m = ctx.slide.motion || {};
    if (m.style && m.style !== 'auto') return m.style;
    return fallback || 'pulse';
  }

  function motionEl(x, y, w, h, ctx, bg, style, extra) {
    var o = {
      t: 'motion', x: x, y: y, w: w, h: h,
      style: style || motionStyle(ctx, 'pulse'),
      bg: bg || ctx.theme.bg,
      key: null
    };
    if (extra) for (var k in extra) o[k] = extra[k];
    return o;
  }

  function anchor(ctx, name, x, y, w, h, extra) {
    if (!ctx.anchors) ctx.anchors = {};
    var a = { x: x, y: y, w: w, h: h };
    if (extra) for (var k in extra) a[k] = extra[k];
    ctx.anchors[name] = a;
  }

  /* ── 사진 ─────────────────────────────────── */
  function photoEl(s, idx, x, y, w, h, label) {
    var p = (s.photos && s.photos[idx]) || null;
    if (!p || !p.dataUrl) {
      var ph = placeholder(x, y, w, h, label || '사진 추가', 0.05);
      ph.photoIdx = idx;
      ph.name = label || ('사진 ' + (idx + 1));
      return ph;
    }
    var el = image(x, y, w, h, p.dataUrl, s.photoFit || 'cover', 0.05);
    if (p.blink) el.blink = true;
    el.photoIdx = idx;
    el.name = label || ('사진 ' + (idx + 1));
    return el;
  }

  function photoCaption(x, y, w, caption, t, field) {
    if (!caption) return [];
    return [
      rect(x, y, w, 0.34, { color: '#101A2E', transparency: 18 }),
      F(text(x + 0.12, y + 0.02, w - 0.24, 0.30, [P(caption, { size: 9.5, bold: true, color: '#FFFFFF' })], { valign: 'middle' }), field || 'caption')
    ];
  }

  /* 태그 알약 칩 */
  function tagChips(x, yBottom, w, tags, t, els) {
    if (!tags || !tags.length) return 0;
    var h = 0.28, gapX = 0.08, rowGap = 0.08;
    var rows = [];
    var cur = [], curW = 0;
    tags.forEach(function (tag) {
      var tw = Math.min(w, (String(tag).length * 0.105) + 0.36);
      if (curW + tw > w && cur.length) { rows.push(cur); cur = []; curW = 0; }
      cur.push({ text: tag, w: tw });
      curW += tw + gapX;
    });
    if (cur.length) rows.push(cur);
    var totalH = rows.length * h + (rows.length - 1) * rowGap;
    var y0 = yBottom - totalH;
    rows.forEach(function (row, ri) {
      var cx = x, y = y0 + ri * (h + rowGap);
      row.forEach(function (tg) {
        els.push(rect(cx, y, tg.w, h, t.chipBg, { line: t.chipLine, lw: 0.75, round: h / 2 }));
        els.push(text(cx, y, tg.w, h, [P(tg.text, { size: 10, bold: true, color: t.text, align: 'center' })], { align: 'center', valign: 'middle' }));
        cx += tg.w + gapX;
      });
    });
    return totalH;
  }

  /* ── 레이아웃들 ───────────────────────────── */
  var L = {};

  L.cover = function (ctx, els) {
    var t = ctx.theme, s = ctx.slide;
    var hasPhoto = s.photos && s.photos[0] && s.photos[0].dataUrl;
    var ct = coverTone(t, ctx.deck);
    els.push(rect(0, 0, SW, SH, ct.bg));
    var textW = CW - 1.0;

    /* 우측 기하학 포인트 그래픽 (모두 개별 도형) */
    var deco1 = ct.light ? { color: t.accent, transparency: 88 } : { color: PPTM.tint(t.accent, 0.16), transparency: 0 };
    var deco2 = ct.light ? { color: t.point, transparency: 84 } : { color: PPTM.tint(t.accent, 0.06), transparency: 22 };
    els.push({ t: 'ellipse', x: SW - 4.6, y: 0.35, w: 4.2, h: 4.2, fill: deco1 });
    els.push({ t: 'ellipse', x: SW - 3.1, y: 3.9, w: 2.7, h: 2.7, fill: deco2 });
    els.push(rect(SW - 5.15, 0, 0.14, SH, { color: t.point, transparency: ct.light ? 70 : 45 }));
    els.push(rect(0, SH - 0.10, SW, 0.10, t.point));

    if (hasPhoto) {
      els.push(image(SW - 4.6, 0.9, 3.9, 5.4, s.photos[0].dataUrl, 'cover', 0.10));
      textW = SW - 4.6 - M - 0.55;
    }

    /* 상단 로고 + 기관 */
    els.push(rect(M, 0.60, 0.26, 0.26, t.point));
    var org = ctx.deck.org || '';
    if (org) {
      els.push(F(text(M + 0.40, 0.58, 6.4, 0.30,
        [P(String(org).toUpperCase(), { size: 10.5, bold: true, color: ct.org, spacing: 1.6 })], { valign: 'middle' }), 'deck.org'));
    }

    /* 행사/발표 배지 */
    var badge = s.section || 'PRESENTATION';
    var bw = Math.min(4.6, 0.38 + badge.length * 0.125);
    els.push(rect(M, 1.62, bw, 0.36, { color: t.accent, transparency: ct.light ? 92 : 62 }, { line: t.point, lw: 1.1, round: 0.18 }));
    els.push(text(M, 1.62, bw, 0.36, [P(badge, { size: 10, bold: true, color: ct.light ? t.text : t.coverText, align: 'center', spacing: 1.2 })], { align: 'center', valign: 'middle' }));

    /* 포인트 바 + 큰 제목 */
    els.push(rect(M, 2.28, 1.45, 0.11, t.point));
    var tp = [rich(s.title || '발표 제목', { size: 44, bold: true, w: 800, color: ct.text, point: t.point2, onDark: !ct.light })];
    tp = autofit(tp, textW, 1.9);
    els.push(F(text(M, 2.52, textW, 1.9, tp, { valign: 'top' }), 'title'));

    if (s.subtitle) {
      var sp = [rich(String(s.subtitle).replace(/\n/g, ' · '), { size: 18, bold: false, color: ct.sub, point: t.point2, hl: false, onDark: !ct.light })];
      sp = autofit(sp, textW, 0.9);
      var tH = Math.min(1.9, measure(tp, textW));
      els.push(F(text(M, 2.52 + tH + 0.28, textW, 0.9, sp, { valign: 'top' }), 'subtitle'));
    }

    /* 발표자 · 소속 · 날짜 */
    var pres = s.presenter || '';
    if (pres) {
      els.push(rect(M, 5.86, 0.05, 0.52, t.point));
      els.push(text(M + 0.20, 5.82, textW, 0.34,
        [P(pres, { size: 14, bold: true, color: ct.text })], { valign: 'middle' }));
      if (s.date) {
        els.push(text(M + 0.20, 6.16, textW, 0.28,
          [P(s.date, { size: 11, color: ct.muted })], { valign: 'middle' }));
      }
    } else if (s.date) {
      els.push(text(M, 5.9, textW, 0.3, [P(s.date, { size: 11, color: ct.muted })], { valign: 'middle' }));
    }
    if (s.source) {
      els.push(F(text(M, 6.62, textW, 0.26, [P(s.source, { size: 9.5, color: ct.muted })], { valign: 'middle' }), 'source'));
    }
  };

  /* 엔딩 — 감사합니다 */
  L.thanks = function (ctx, els) {
    var t = ctx.theme, s = ctx.slide;
    var ct = coverTone(t, ctx.deck);
    els.push(rect(0, 0, SW, SH, ct.bg));
    els.push({ t: 'ellipse', x: 0.3, y: 4.55, w: 2.9, h: 2.9, fill: { color: t.accent, transparency: ct.light ? 88 : 58 } });
    els.push({ t: 'ellipse', x: SW - 3.4, y: 0.45, w: 2.9, h: 2.9, fill: { color: t.point, transparency: ct.light ? 86 : 76 } });
    els.push(rect(0, SH - 0.10, SW, 0.10, t.point));

    els.push(rect(M, 1.34, 1.45, 0.11, t.point));
    var tp = [rich(s.title || '감사합니다', { size: 54, bold: true, w: 800, color: ct.text, point: t.point2, onDark: !ct.light })];
    tp = autofit(tp, CW - 0.4, 1.5);
    els.push(F(text(M, 1.56, CW - 0.4, 1.5, tp, { valign: 'top' }), 'title'));

    if (s.subtitle) {
      var sp = [rich(String(s.subtitle).replace(/\n/g, ' · '), { size: 20, bold: true, color: ct.sub, point: t.point2, hl: false, onDark: !ct.light })];
      sp = autofit(sp, CW - 0.4, 0.9);
      els.push(F(text(M, 3.20, CW - 0.4, 0.9, sp, { valign: 'top' }), 'subtitle'));
    }

    var lines = [];
    if (s.presenter) lines.push(s.presenter);
    if (ctx.deck.org) lines.push(String(ctx.deck.org).toUpperCase());
    if (s.date) lines.push(s.date);
    if (lines.length) {
      els.push(line(M, 4.62, CW * 0.42, 0, ct.muted, 1));
      els.push(F(text(M, 4.76, CW - 0.4, 0.4, [P(lines[0], { size: 14, bold: true, color: ct.text })], { valign: 'middle' }), 'presenter'));
      if (lines[1]) els.push(F(text(M, 5.14, CW - 0.4, 0.3, [P(lines[1], { size: 11, color: ct.org, spacing: 1.2 })], { valign: 'middle' }), 'deck.org'));
      if (lines[2]) els.push(F(text(M, 5.44, CW - 0.4, 0.3, [P(lines[2], { size: 11, color: ct.muted })], { valign: 'middle' }), 'date'));
    }
    if (s.source) {
      els.push(F(text(M, 6.62, CW, 0.26, [P(s.source, { size: 9.5, color: ct.muted })], { valign: 'middle' }), 'source'));
    }
    if (s.motion && s.motion.on) {
      els.push(motionEl(RIGHT - 0.95, 4.85, 0.85, 0.85, ctx, coverTone(t, ctx.deck).bg, motionStyle(ctx, 'pulse')));
    }
  };

  L.agenda = function (ctx, els) {
    var t = ctx.theme, s = ctx.slide;
    topBar(ctx, els);
    var bottom = bottomBar(ctx, els);
    var items = s.items.length ? s.items : s.bullets.map(function (b) { return { head: b, body: '' }; });
    if (!items.length) return;
    var cols = items.length > 4 ? 2 : 1;
    var rows = Math.ceil(items.length / cols);
    var gap = 0.5;
    var colW = (CW - gap * (cols - 1)) / cols;
    var rowH = Math.min(0.92, (bottom - CONTENT_TOP - 0.2) / rows);
    items.forEach(function (it, i) {
      var c = Math.floor(i / rows), r = i % rows;
      var x = M + c * (colW + gap);
      var y = CONTENT_TOP + 0.12 + r * rowH;
      els.push(text(x, y, 0.86, rowH - 0.12, [P(pad2(i + 1), { size: 24, bold: true, w: 800, color: t.pointText || t.point })], { valign: 'middle' }));
      var tp = [rich(it.head, { size: 17, bold: true, color: t.text, point: t.point })];
      tp = autofit(tp, colW - 0.95, rowH - 0.5);
      els.push(F(text(x + 0.92, y + (it.body ? 0.02 : 0), colW - 0.98, it.body ? 0.4 : rowH - 0.12, tp, { valign: it.body ? 'top' : 'middle' }), 'item.' + i + '.head'));
      if (it.body) {
        els.push(F(text(x + 0.92, y + 0.42, colW - 0.98, 0.32, [P(it.body, { size: 12, color: t.muted })], { valign: 'top' }), 'item.' + i + '.body'));
      }
      els.push(line(x, y + rowH - 0.1, colW, 0, t.line, 0.9));
    });
    if (s.motion && s.motion.on) els.push(motionEl(RIGHT - 0.52, 0.6, 0.46, 0.46, ctx, t.bg, motionStyle(ctx, 'pulse')));
  };

  function bulletParas(s, t, size) {
    return s.items.map(function (it) {
      var p = rich(it.head + (it.body ? ': ' + it.body : ''), { size: size, color: t.textSoft, point: t.point, bullet: true, num: true });
      p.bullet = true;
      p.spaceAfter = size * 0.85;
      p.bulletColor = t.accent;
      return p;
    });
  }

  function bodyRegion(ctx, els, o) {
    /* 사진 배치에 따라 본문 영역을 정한다 */
    var s = ctx.slide, t = ctx.theme, pos = s.photoPos || 'right';
    var hasPhoto = s.photos && s.photos[0] && s.photos[0].dataUrl;
    var top = CONTENT_TOP, bottom = o.bottom;
    if (!hasPhoto || pos === 'none') return { x: M, y: top, w: CW, h: bottom - top };
    if (pos === 'right' || pos === 'left') {
      var pw = 3.80, gap = 0.42;
      var tw = CW - pw - gap;
      var px = pos === 'right' ? M + tw + gap : M;
      var tx = pos === 'right' ? M : M + pw + gap;
      els.push(photoEl(s, 0, px, top, pw, Math.min(3.76, bottom - top), '사진 추가'));
      anchor(ctx, 'photo1', px, top, pw, Math.min(3.76, bottom - top), { style: 'blink', photo: 0 });
      return { x: tx, y: top, w: tw, h: bottom - top };
    }
    if (pos === 'top') {
      var ph = 2.5;
      els.push(photoEl(s, 0, M, top, CW, ph, '사진 추가'));
      return { x: M, y: top + ph + 0.3, w: CW, h: bottom - top - ph - 0.3 };
    }
    if (pos === 'bottom') {
      var bh = 2.4;
      els.push(photoEl(s, 0, M, bottom - bh, CW, bh, '사진 추가'));
      return { x: M, y: top, w: CW, h: bottom - top - bh - 0.3 };
    }
    if (pos === 'full') {
      els.splice(1, 0, image(0, 0, SW, SH, s.photos[0].dataUrl, 'cover'));
      els.splice(2, 0, rect(0, 0, SW, SH, { color: t.bg, transparency: 18 }));
      return { x: M, y: top, w: CW, h: bottom - top };
    }
    if (pos === 'only') {
      els.push(photoEl(s, 0, M, top, CW, bottom - top, '사진 추가'));
      return null;
    }
    return { x: M, y: top, w: CW, h: bottom - top };
  }

  L.bullets = function (ctx, els) {
    var t = ctx.theme, s = ctx.slide;
    topBar(ctx, els);
    var bottom = bottomBar(ctx, els);
    var area = bodyRegion(ctx, els, { bottom: bottom });
    if (!area) return;
    var items = s.items.length ? s.items : s.bullets.map(function (b) { return { head: b, body: '' }; });
    if (items.length <= 5) {
      var rowH = Math.min(1.28, (area.h - 0.06) / items.length);
      var y0 = area.y + Math.max(0, (area.h - rowH * items.length) / 2);
      items.forEach(function (it, i) {
        var y = y0 + i * rowH;
        els.push(rect(area.x, y + (it.body ? 0.19 : rowH / 2 - 0.06), 0.11, 0.11, t.accent));
        var hp = [rich(it.head, { size: 16.5, bold: true, color: t.text, point: t.point })];
        if (it.body) {
          hp = autofit(hp, area.w - 0.5, 0.5);
          els.push(F(text(area.x + 0.34, y + 0.04, area.w - 0.42, 0.46, hp, { valign: 'middle' }), 'item.' + i + '.head'));
          var bp0 = [rich(it.body, { size: 13, color: t.textSoft, point: t.point, lineSpacing: 1.42, num: true })];
          bp0 = autofit(bp0, area.w - 0.5, Math.max(0.3, rowH - 0.58));
          els.push(F(text(area.x + 0.34, y + 0.5, area.w - 0.42, Math.max(0.3, rowH - 0.56), bp0, { valign: 'top' }), 'item.' + i + '.body'));
        } else {
          hp = autofit(hp, area.w - 0.5, rowH - 0.16);
          els.push(F(text(area.x + 0.34, y + 0.04, area.w - 0.42, rowH - 0.12, hp, { valign: 'middle' }), 'item.' + i + '.head'));
        }
        if (i < items.length - 1) els.push(line(area.x, y + rowH - 0.04, area.w, 0, t.line, 0.9));
      });
    } else {
      var size = items.length >= 8 ? 12 : 13.5;
      var paras = bulletParas({ items: items }, t, size);
      paras = autofit(paras, area.w, area.h);
      els.push(text(area.x, area.y + 0.04, area.w, area.h - 0.04, paras, { valign: 'top' }));
    }
    if (s.motion && s.motion.on && !s.banner) els.push(motionEl(area.x + area.w - 0.5, area.y - 0.1, 0.46, 0.46, ctx, t.bg, motionStyle(ctx, 'pulse')));
  };

  /* 카드 1장 그리기 (레퍼런스 카드 그대로) */
  function drawCard(ctx, els, it, x, y, w, h, idx) {
    var t = ctx.theme;
    els.push(rect(x, y, w, h, t.surface, { round: 0.09 }));
    anchor(ctx, 'card' + (idx + 1), x + w - 0.72, y + 0.18, 0.52, 0.52, { bg: t.surface, style: 'sparkle' });
    anchor(ctx, 'cardbox' + (idx + 1), x, y, w, h, { bg: t.surface, style: 'pulse' });
    var chipColor = idx === 1 ? t.point : t.accent;
    var chipInk = lumOf(chipColor) > 0.66 ? t.text : '#FFFFFF';
    var chip = it.icon && it.icon !== '▪' ? it.icon : (idx === 1 ? '!' : '↓');
    els.push(rect(x + 0.28, y + 0.30, 0.34, 0.34, chipColor, { round: 0.05 }));
    els.push(text(x + 0.28, y + 0.30, 0.34, 0.34, [P(chip, { size: 14, bold: true, color: chipInk, align: 'center' })], { align: 'center', valign: 'middle' }));

    var tagsH = (it.tags && it.tags.length) ? (0.28 + 0.08) : 0;
    var headY = y + 0.78;
    var headH = 0.80;
    var hp = [rich(it.head, { size: 16.5, bold: true, color: t.text, point: t.point })];
    hp = autofit(hp, w - 0.56, headH);
    els.push(F(text(x + 0.28, headY, w - 0.56, headH, hp, { valign: 'top' }), 'item.' + idx + '.head'));

    var bodyTop = headY + 0.84;
    var tagsBottom = y + h - 0.22;
    var bodyBottom = tagsBottom - tagsH;
    if (it.body) {
      var maxBodyH = Math.max(0.34, bodyBottom - bodyTop);
      var bp = [rich(it.body, { size: 12.5, color: t.textSoft, point: t.point, lineSpacing: 1.45, num: true })];
      bp = autofit(bp, w - 0.56, maxBodyH);
      var naturalH = Math.min(maxBodyH, measure(bp, w - 0.56) + 0.10);
      els.push(F(text(x + 0.28, bodyTop, w - 0.56, naturalH, bp, { valign: 'top' }), 'item.' + idx + '.body'));
    }
    if (it.tags && it.tags.length) {
      tagChips(x + 0.28, tagsBottom, w - 0.56, it.tags, t, els);
    }
  }

  L.cards = function (ctx, els) {
    var t = ctx.theme, s = ctx.slide;
    topBar(ctx, els);
    var bottom = bottomBar(ctx, els);
    var area = bodyRegion(ctx, els, { bottom: bottom });
    if (!area) return;
    var items = s.items.slice(0, 4);
    if (!items.length) return;
    var n = items.length === 4 ? 2 : Math.min(3, Math.max(2, items.length));
    var gap = 0.48;
    var cardW = (area.w - gap * (n - 1)) / n;
    var rows = Math.ceil(items.length / n);
    var cardH = Math.min((area.h - gap * (rows - 1)) / rows, rows === 1 ? 3.6 : 2.8);
    items.forEach(function (it, i) {
      var c = i % n, r = Math.floor(i / n);
      var x = area.x + c * (cardW + gap);
      var y = area.y + r * (cardH + gap);
      drawCard(ctx, els, it, x, y, cardW, cardH, i);
    });
    if (s.motion && s.motion.on && !s.banner) els.push(motionEl(area.x + area.w - 0.52, area.y - 0.14, 0.46, 0.46, ctx, t.bg, motionStyle(ctx, 'sparkle')));
  };

  L.steps = function (ctx, els) {
    var t = ctx.theme, s = ctx.slide;
    topBar(ctx, els);
    var bottom = bottomBar(ctx, els);
    var items = s.items.slice(0, 5);
    if (!items.length) return;
    var n = items.length;
    var gap = 0.4;
    var colW = (CW - gap * (n - 1)) / n;
    var y0 = CONTENT_TOP + Math.max(0.3, (bottom - CONTENT_TOP - 2.7) / 2);
    items.forEach(function (it, i) {
      var x = M + i * (colW + gap);
      els.push(text(x, y0 - 0.36, colW, 0.26, [P('STEP ' + pad2(i + 1), { size: 9.5, bold: true, color: t.muted })], { valign: 'middle' }));
      if (i < n - 1) els.push(line(x + 0.47, y0 + 0.46, colW + gap - 0.5, 0, t.line, 1.5));
      els.push({ t: 'ellipse', x: x + 0.04, y: y0, w: 0.88, h: 0.88, fill: t.accent });
      els.push(text(x + 0.04, y0, 0.88, 0.88, [P(String(i + 1), { size: 22, bold: true, color: '#FFFFFF', align: 'center' })], { align: 'center', valign: 'middle' }));
      var hp = [rich(it.head, { size: 17.5, bold: true, color: t.text, point: t.point })];
      hp = autofit(hp, colW, 1.0);
      els.push(F(text(x, y0 + 1.14, colW, 1.0, hp, { valign: 'top' }), 'item.' + i + '.head'));
      if (it.body) {
        var bp = [rich(it.body, { size: 12.5, color: t.muted, point: t.point, lineSpacing: 1.45, num: true })];
        bp = autofit(bp, colW, Math.max(0.5, bottom - (y0 + 2.2)));
        els.push(F(text(x, y0 + 2.22, colW, Math.max(0.5, bottom - (y0 + 2.2)), bp, { valign: 'top' }), 'item.' + i + '.body'));
      }
    });
    if (s.motion && s.motion.on && !s.banner) els.push(motionEl(RIGHT - 0.52, CONTENT_TOP + 0.06, 0.46, 0.46, ctx, t.bg, motionStyle(ctx, 'arrow')));
  };

  L.quote = function (ctx, els) {
    var t = ctx.theme, s = ctx.slide;
    topBar(ctx, els);
    var bottom = bottomBar(ctx, els);
    var line1 = (s.items[0] && s.items[0].head) || s.title || '';
    els.push(rect(M, CONTENT_TOP + 0.55, 0.1, 2.4, t.point));
    var tp = [rich(line1, { size: 34, bold: true, color: t.text, point: t.point, lineSpacing: 1.3 })];
    tp = autofit(tp, CW - 1.2, 2.4);
    els.push(F(text(M + 0.55, CONTENT_TOP + 0.5, CW - 1.1, 2.5, tp, { valign: 'middle' }), s.items.length ? 'item.0.head' : 'title'));
    if (s.subtitle) {
      els.push(F(text(M + 0.55, CONTENT_TOP + 3.2, CW - 1.1, 0.5, [P(s.subtitle, { size: 12.5, color: t.muted })], { valign: 'top' }), 'subtitle'));
    }
    if (s.motion && s.motion.on && !s.banner) els.push(motionEl(M + 0.55, CONTENT_TOP + 3.25, 0.5, 0.5, ctx, t.bg, motionStyle(ctx, 'pulse')));
  };

  L.table = function (ctx, els) {
    var t = ctx.theme, s = ctx.slide;
    topBar(ctx, els);
    var bottom = bottomBar(ctx, els);
    var tb = s.table || { headers: ['구분', '내용'], rows: [] };
    var all = [tb.headers].concat(tb.rows);
    var nCol = tb.headers.length;
    var weights = [];
    for (var c = 0; c < nCol; c++) {
      var mx = 4;
      all.forEach(function (r) {
        var cellText = r[c] || '';
        var len = 0;
        for (var ch of String(cellText)) len += charEm(ch);
        mx = Math.max(mx, Math.min(26, len));
      });
      weights.push(c === 0 ? mx * 1.05 : mx);
    }
    var sum = weights.reduce(function (a, b) { return a + b; }, 0);
    var colW = weights.map(function (w) { return (w / sum) * CW; });
    /* 표 글씨는 본문과 균형이 맞게 크게 — 넘치면 그때만 조금 줄인다 */
    var avail = bottom - CONTENT_TOP - 0.12;
    var nRows = Math.max(1, all.length);
    var rowH = Math.min(0.92, Math.max(0.42, avail / nRows));
    function cellWidthEm(txt) {
      var wEm = 0;
      for (var ch of String(txt || '')) wEm += charEm(ch);
      return wEm;
    }
    function cellFits(txt, colIn, size, bold) {
      var usable = Math.max(0.30, colIn - 0.26);
      var lines = Math.max(1, Math.ceil((cellWidthEm(txt) * size / 72) / usable - 0.02));
      return lines * size * 1.30 / 72 + 0.10 <= rowH + 0.001;
    }
    var ts0 = s.tableStyle || {};
    var userBody = ts0.bodySize ? Math.max(9, Math.min(22, Number(ts0.bodySize))) : 0;
    var headSize, bodySize = userBody || 16;
    if (!userBody) {
      while (bodySize > 10.5 && tb.rows.some(function (r) {
        return r.some(function (c, ci) { return !cellFits(c, colW[ci], bodySize, ci === 0); });
      })) bodySize -= 0.5;
    }
    headSize = Math.min(22, Math.max(userBody ? userBody + 1 : 17, 12));
    while (headSize > 13 && tb.headers.some(function (h, ci) { return !cellFits(h, colW[ci], headSize, true); }) && !userBody) headSize -= 0.5;
    var tableH = rowH * all.length;
    var tableY = CONTENT_TOP + 0.13 + Math.max(0, Math.min(0.42, (avail - tableH) / 4));
    els.push({
      t: 'table', x: M, y: tableY, w: CW, h: tableH,
      headers: tb.headers, rows: tb.rows, colW: colW, rowH: rowH,
      headSize: sz(headSize), bodySize: sz(bodySize),
      style: s.tableStyle || {}
    });
    if (s.motion && s.motion.on && !s.banner) els.push(motionEl(RIGHT - 0.5, CONTENT_TOP - 0.12, 0.44, 0.44, ctx, t.bg, motionStyle(ctx, 'pulse')));
  };

  /* 사진 1장 + 비교 카드 2개 + 결론 배너 (IMG_8838) */
  L.compare = function (ctx, els) {
    var t = ctx.theme, s = ctx.slide;
    topBar(ctx, els);
    var bottom = bottomBar(ctx, els);

    var pw = 3.80, py = CONTENT_TOP, ph = 3.76;
    els.push(photoEl(s, 0, M, py, pw, ph, '사진 추가'));
    anchor(ctx, 'photo1', M, py, pw, ph, { style: 'blink', photo: 0 });
    if (s.photos && s.photos[0] && s.photos[0].caption) {
      photoCaption(M, py + ph - 0.34, pw, s.photos[0].caption, t, 'photo.0.caption').forEach(function (e) { els.push(e); });
    }

    var items = s.items.slice(0, 2);
    var gap = 0.48;
    var cx = M + pw + 0.55;
    var cardW = (RIGHT - cx - gap) / 2;
    var cardH = 2.82;
    var cy = CONTENT_TOP + 0.14;
    items.forEach(function (it, i) {
      drawCard(ctx, els, it, cx + i * (cardW + gap), cy, cardW, cardH, i);
    });
    if (s.motion && s.motion.on && !s.banner) {
      els.push(motionEl(cx + cardW * 2 - 0.48, cy - 0.12, 0.44, 0.44, ctx, t.bg, motionStyle(ctx, 'sparkle')));
    }
    return bottom;
  };

  /* 요약 박스 + 도넛 3개 + 결론 배너 (IMG_8839) */
  L.stats = function (ctx, els) {
    var t = ctx.theme, s = ctx.slide;
    topBar(ctx, els);
    var bottom = bottomBar(ctx, els);

    var sbx = M, sby = CONTENT_TOP + 0.18, sbw = 3.74, sbh = 3.62;
    els.push(rect(sbx, sby, sbw, sbh, t.surface, { round: 0.09 }));
    anchor(ctx, 'summary', sbx, sby, sbw, sbh, { bg: t.surface, style: 'pulse' });
    var sm = s.summary || { title: '요약', body: '', note: '' };
    els.push(F(text(sbx + 0.30, sby + 0.28, sbw - 0.60, 0.36, [P(sm.title, { size: 15, bold: true, color: t.text })], { valign: 'middle' }), 'summary.title'));
    if (sm.body) {
      var bp = [rich(sm.body, { size: 12.5, color: t.textSoft, point: t.point, lineSpacing: 1.5, num: true })];
      bp = autofit(bp, sbw - 0.60, 1.85);
      els.push(F(text(sbx + 0.30, sby + 0.76, sbw - 0.60, 1.9, bp, { valign: 'top' }), 'summary.body'));
    }
    if (sm.note) {
      els.push(line(sbx + 0.30, sby + sbh - 0.64, sbw - 0.60, 0, t.line, 0.9));
      els.push(F(text(sbx + 0.30, sby + sbh - 0.58, sbw - 0.60, 0.46, [P(sm.note, { size: 10, color: t.muted })], { valign: 'top' }), 'summary.note'));
    }

    var stats = s.stats.slice(0, 3);
    var areaX = sbx + sbw + 0.46;
    var areaW = RIGHT - areaX;
    var cellW = areaW / Math.max(1, stats.length);
    var d = Math.min(1.80, cellW - 0.55);
    var dy = CONTENT_TOP + 0.30;
    var gStyle = s.motion && s.motion.on ? motionStyle(ctx, 'gauge') : null;
    stats.forEach(function (st, i) {
      var cx = areaX + i * cellW + cellW / 2;
      els.push({
        t: 'donut', x: cx - d / 2, y: dy, w: d, h: d, value: st.value,
        color: t.accent, track: t.surfaceAlt
      });
      anchor(ctx, 'donut' + (i + 1), cx - d / 2, dy, d, d, { bg: t.bg, style: 'gauge', value: st.value, track: t.surfaceAlt });
      if (gStyle === 'gauge') {
        els.push(motionEl(cx - d / 2, dy, d, d, ctx, t.bg, 'gauge', { value: st.value, track: t.surfaceAlt }));
      }
      var vlen = String(st.value).length;
      var pctSize = vlen >= 3 ? Math.min(28, Math.round(d * 15.5))
        : (vlen === 2 ? Math.min(31, Math.round(d * 17)) : Math.min(34, Math.round(d * 18.5)));
      els.push(text(cx - d / 2, dy, d, d,
        [P(st.value + '%', { size: pctSize, bold: true, w: 800, color: t.text, align: 'center' })],
        { align: 'center', valign: 'middle' }));
      var lp = [rich(st.label, { size: 12, color: t.muted, point: t.point, align: 'center', lineSpacing: 1.45, num: true })];
      lp = autofit(lp, cellW - 0.26, 0.9);
      els.push(F(text(cx - cellW / 2 + 0.13, dy + d + 0.20, cellW - 0.26, 0.9, lp, { align: 'center', valign: 'top' }), 'stat.' + i + '.label'));
    });
    if (s.caption) {
      els.push(F(text(areaX, dy + d + 1.06, areaW, 0.3,
        [P(s.caption, { size: 10, color: t.muted, align: 'center' })], { align: 'center', valign: 'middle' }), 'caption'));
    }
    if (s.motion && s.motion.on && gStyle !== 'gauge') {
      els.push(motionEl(sbx + sbw - 0.66, sby + 0.14, 0.5, 0.5, ctx, t.surface, gStyle));
    }
    return bottom;
  };

  /* 사진 2장 + 세로 타임라인 + 상태 바 (IMG_8840) */
  L.timeline = function (ctx, els) {
    var t = ctx.theme, s = ctx.slide;
    topBar(ctx, els);

    var py = CONTENT_TOP + 0.06, ph = 2.86, pw = 2.92, gapP = 0.22;
    els.push(photoEl(s, 0, M, py, pw, ph, '사진 1'));
    els.push(photoEl(s, 1, M + pw + gapP, py, pw, ph, '사진 2'));
    anchor(ctx, 'photo1', M, py, pw, ph, { style: 'blink', photo: 0 });
    anchor(ctx, 'photo2', M + pw + gapP, py, pw, ph, { style: 'blink', photo: 1 });
    if (s.photos && s.photos[0] && s.photos[0].caption) {
      photoCaption(M, py + ph - 0.34, pw, s.photos[0].caption, t).forEach(function (e) { els.push(e); });
    }
    if (s.photos && s.photos[1] && s.photos[1].caption) {
      photoCaption(M + pw + gapP, py + ph - 0.34, pw, s.photos[1].caption, t, 'photo.1.caption').forEach(function (e) { els.push(e); });
    }

    var items = s.items.slice(0, 5);
    var lineX = M + pw * 2 + gapP + 0.42;
    var tx = lineX + 0.34;
    var tw = RIGHT - tx;
    var n = Math.max(1, items.length);
    var span = Math.min(3.3, (CONTENT_BOTTOM - 0.4) - (py + 0.1));
    var rowH = span / n;
    var firstC = py + rowH * 0.34 + 0.06;
    var lastC = py + (n - 1) * rowH + rowH * 0.34 + 0.06;

    anchor(ctx, 'timeline', lineX - 0.22, firstC - 0.12, 0.44, (lastC - firstC) + 0.36, { bg: t.bg, style: 'flow' });
    els.push(line(lineX, firstC, 0, lastC - firstC, t.line, 1.8));
    if (s.motion && s.motion.on && motionStyle(ctx, 'flow') === 'flow' && items.length > 1) {
      els.push(motionEl(lineX - 0.17, firstC - 0.08, 0.34, (lastC - firstC) + 0.32, ctx, t.bg, 'flow'));
    }
    items.forEach(function (it, i) {
      var y = py + i * rowH;
      var tone = it.tone || '';
      if (!tone) {
        if (/\?\s*$/.test(it.head) || /!/.test(it.head)) tone = 'danger';
        else if (/허혈|절제|수술|합병|위험/.test(it.body || '')) tone = 'warn';
      }
      var ring = tone === 'danger' ? t.point : tone === 'warn' ? t.point2 : t.surfaceAlt;
      var ds = 0.24;
      var cyNode = y + rowH * 0.34;
      els.push({ t: 'ellipse', x: lineX - ds / 2, y: cyNode, w: ds, h: ds, fill: tone === 'danger' ? t.point : tone === 'warn' ? '#FFFFFF' : '#FFFFFF', line: ring, lw: tone === 'danger' ? 0 : 2.4 });
      if (tone === 'danger') {
        els.push({ t: 'ellipse', x: lineX - ds / 2, y: cyNode, w: ds, h: ds, fill: '#FFFFFF', line: t.point, lw: 3.2 });
        els.push({ t: 'ellipse', x: lineX - 0.07, y: cyNode + 0.05, w: 0.14, h: 0.14, fill: t.point });
      }
      var hp = [P(it.head.replace(/!$/, ''), { size: 10.5, bold: true, color: tone === 'danger' ? (t.pointText || t.point) : t.muted })];
      els.push(F(text(tx, y + rowH * 0.06, tw, 0.24, hp, { valign: 'middle' }), 'item.' + i + '.head'));
      var bp = [rich(it.body, { size: 13, bold: tone === 'danger', color: tone === 'danger' ? (t.pointText || t.point) : t.text, point: t.point, num: true })];
      bp = autofit(bp, tw, rowH - 0.28);
      els.push(F(text(tx, y + rowH * 0.30, tw, rowH - 0.26, bp, { valign: 'top' }), 'item.' + i + '.body'));
    });

    /* 하단 상태 바 */
    var sy = BANNER_Y - 0.06, sh = 0.52;
    if (s.status) {
      els.push(rect(M, sy, CW, sh, t.surface, { round: 0.09 }));
      var badge = s.status.label || '환자 상태';
      var bw = Math.max(1.05, 0.34 + badge.length * 0.115);
      els.push(rect(M + 0.22, sy + (sh - 0.28) / 2, bw, 0.28, t.accent, { round: 0.14 }));
      els.push(F(text(M + 0.22, sy + (sh - 0.28) / 2, bw, 0.28, [P(badge, { size: 10, bold: true, color: '#FFFFFF', align: 'center' })], { align: 'center', valign: 'middle' }), 'status.label'));
      els.push(F(text(M + bw + 0.38, sy + 0.04, CW - bw - 0.60, sh - 0.08, [P(s.status.text, { size: 12.5, color: t.textSoft })], { valign: 'middle' }), 'status.text'));
    }
    if (s.motion && s.motion.on) {
      var tlStyle = motionStyle(ctx, 'flow');
      if (tlStyle === 'shimmer' && s.status) {
        els.push(motionEl(M, sy, CW, sh, ctx, t.surface, 'shimmer'));
      } else if (tlStyle !== 'flow') {
        els.push(motionEl(tx + tw - 0.46, py - 0.08, 0.44, 0.44, ctx, t.bg, tlStyle));
      }
    }

    /* 각주 · 푸터 */
    if (s.source) {
      var fp = [P(s.source, { size: 9.5, color: t.muted })];
      els.push(text(M, SOURCE_Y, CW, 0.22, autofit(fp, CW, 0.24), { valign: 'middle' }));
    }
    els.push(rect(0, FOOTER_Y, SW, FOOTER_H, t.footer));
    var org = ctx.deck.org || ctx.deck.title || '';
    if (org) {
      els.push(text(M, FOOTER_Y + 0.02, 9.5, FOOTER_H - 0.04,
        autofit([P(String(org).toUpperCase(), { size: 9.5, bold: true, color: t.footerText, spacing: 1.2 })], 9.5, 0.24),
        { valign: 'middle' }));
    }
    els.push(text(RIGHT - 2.2, FOOTER_Y + 0.02, 2.2, FOOTER_H - 0.04,
      [P(pad2(ctx.index + 1) + ' / ' + pad2(ctx.total), { size: 9.5, bold: true, color: t.footerText, align: 'right' })], { valign: 'middle' }));
  };

  /* 사진 카드 2열 — 연한 박스 안에 사진 + 굵은 제목 + 연한 설명 (IMG_8885) */
  L.photocards = function (ctx, els) {
    var t = ctx.theme, s = ctx.slide;
    topBar(ctx, els);
    var bottom = bottomBar(ctx, els);
    var box = (ctx.deck && ctx.deck.colors && ctx.deck.colors.surface) || (t.id === 'dark' ? t.surface : '#F4F6F9');
    var gap = 0.34;
    var cw = (CW - gap) / 2;
    var ch = Math.max(2.6, Math.min(4.42, bottom - CONTENT_TOP - 0.02));
    var y = CONTENT_TOP + 0.06;
    var pad = 0.24;
    var photoH = Math.min(2.95, ch - 1.28);
    for (var i = 0; i < 2; i++) {
      var x = M + i * (cw + gap);
      els.push(rect(x, y, cw, ch, box, { round: 0.10 }));
      anchor(ctx, 'card' + (i + 1), x + cw - 0.68, y + 0.14, 0.48, 0.48, { bg: box, style: 'sparkle' });
      anchor(ctx, 'cardbox' + (i + 1), x, y, cw, ch, { bg: box, style: 'pulse' });
      var ph = photoH;
      els.push(photoEl(s, i, x + pad, y + pad, cw - pad * 2, ph, '사진 ' + (i + 1)));
      anchor(ctx, 'photo' + (i + 1), x + pad, y + pad, cw - pad * 2, ph, { style: 'blink', photo: i });
      var cap = s.photos && s.photos[i] && s.photos[i].caption;
      if (cap) photoCaption(x + pad, y + pad + ph - 0.34, cw - pad * 2, cap, t, 'photo.' + i + '.caption').forEach(function (e) { els.push(e); });
      var it = (s.items && s.items[i]) || { head: '', body: '' };
      var hy = y + pad + ph + 0.20;
      var hp = [rich(it.head, { size: 17, bold: true, color: t.text, point: t.point })];
      hp = autofit(hp, cw - pad * 2, 0.36);
      els.push(F(text(x + pad, hy, cw - pad * 2, 0.36, hp, { valign: 'middle' }), 'item.' + i + '.head'));
      if (it.body) {
        var bp = [rich(it.body, { size: 12, color: t.muted, point: t.point, lineSpacing: 1.4, num: true })];
        bp = autofit(bp, cw - pad * 2, Math.max(0.3, ch - (hy - y) - 0.34));
        els.push(F(text(x + pad, hy + 0.40, cw - pad * 2, Math.max(0.3, ch - (hy - y) - 0.34), bp, { valign: 'top' }), 'item.' + i + '.body'));
      }
    }
  };

  /* 사진 2장 + 순차 이동 다이어그램 + 단계 설명 (IMG_8852) */
  L.flowdiag = function (ctx, els) {
    var t = ctx.theme, s = ctx.slide;
    topBar(ctx, els);
    var bottom = bottomBar(ctx, els);
    var box = (ctx.deck && ctx.deck.colors && ctx.deck.colors.surface) || (t.id === 'dark' ? t.surface : '#F4F6F9');
    var py = CONTENT_TOP + 0.04, ph = 3.30, pw = 2.84, gapP = 0.18;
    els.push(photoEl(s, 0, M, py, pw, ph, '사진 1'));
    els.push(photoEl(s, 1, M + pw + gapP, py, pw, ph, '사진 2'));
    anchor(ctx, 'photo1', M, py, pw, ph, { style: 'blink', photo: 0 });
    anchor(ctx, 'photo2', M + pw + gapP, py, pw, ph, { style: 'blink', photo: 1 });
    if (s.photos && s.photos[0] && s.photos[0].caption) {
      photoCaption(M, py + ph - 0.34, pw, s.photos[0].caption, t, 'photo.0.caption').forEach(function (e) { els.push(e); });
    }
    if (s.photos && s.photos[1] && s.photos[1].caption) {
      photoCaption(M + pw + gapP, py + ph - 0.34, pw, s.photos[1].caption, t, 'photo.1.caption').forEach(function (e) { els.push(e); });
    }
    var panelX = M + pw * 2 + gapP + 0.32;
    var panelW = RIGHT - panelX;
    var panelY = py, panelH = 3.44;
    els.push(rect(panelX, panelY, panelW, panelH, box, { round: 0.10 }));
    anchor(ctx, 'summary', panelX, panelY, panelW, panelH, { bg: box, style: 'pulse' });
    var items = s.items && s.items.length ? s.items : [{ head: 'A', body: '' }, { head: 'B', body: '' }];
    var n = 5;
    var pillW = Math.min(0.66, (panelW - 0.9) / n - 0.34);
    var pgap = (panelW - 0.74 - pillW * n) / (n - 1);
    var rowY = panelY + 0.62;
    var pillH = 1.10;
    var hot = Math.min(n - 1, Math.max(0, items.length));
    for (var i = 0; i < n; i++) {
      var px = panelX + 0.37 + i * (pillW + pgap);
      var on = i === hot;
      els.push(rect(px, rowY, pillW, pillH, on ? t.accent : { color: t.accent, transparency: 94 }, { round: pillW / 2, line: on ? null : t.line, lw: 0.8 }));
      var lab = i < items.length ? (items[i].head || '').replace(/[*_~]/g, '').slice(0, 2) : '';
      if (lab) {
        els.push(text(px, rowY - 0.34, pillW, 0.26, [P(lab, { size: 10, bold: true, color: on ? t.accent : t.muted, align: 'center' })], { align: 'center', valign: 'middle' }));
      }
      if (on) els.push({ t: 'ellipse', x: px + pillW / 2 - 0.065, y: rowY + pillH / 2 - 0.065, w: 0.13, h: 0.13, fill: t.point });
    }
    if (s.motion && s.motion.on) {
      var hotX = panelX + 0.37 + hot * (pillW + pgap);
      els.push(motionEl(hotX + pillW / 2 - 0.18, rowY + pillH / 2 - 0.18, 0.36, 0.36, ctx, t.accent, 'pulse'));
    }
    var stepY = rowY + pillH + 0.34;
    items.slice(0, 3).forEach(function (it, k) {
      var yy = stepY + k * 0.52;
      els.push({ t: 'ellipse', x: panelX + 0.37, y: yy, w: 0.28, h: 0.28, fill: k === 0 ? t.accent : t.point });
      els.push(text(panelX + 0.37, yy, 0.28, 0.28, [P(String(k + 1), { size: 10, bold: true, color: '#FFFFFF', align: 'center' })], { align: 'center', valign: 'middle' }));
      var sp = [rich(it.body || it.head, { size: 11.5, color: t.textSoft, point: t.point, num: true })];
      sp = autofit(sp, panelW - 1.0, 0.44);
      els.push(F(text(panelX + 0.74, yy - 0.05, panelW - 0.90, 0.44, sp, { valign: 'middle' }), 'item.' + k + '.body'));
    });
    /* 사진 아래 캡션 줄 */
    if (s.status && s.status.text) {
      els.push(rect(M, py + ph + 0.22, pw * 2 + gapP, 0.52, t.surface, { round: 0.09 }));
      els.push(text(M + 0.18, py + ph + 0.26, pw * 2 + gapP - 0.36, 0.44, [P(s.status.text, { size: 11.5, color: t.textSoft })], { valign: 'middle' }));
    }
  };

  /* 사이드 목차 + 학회 본문 (IMG_8896) */
  L.paper = function (ctx, els) {
    var t = ctx.theme, s = ctx.slide;
    topBar(ctx, els);
    var bottom = bottomBar(ctx, els);
    var sbx = M, sby = CONTENT_TOP + 0.05, sbw = 2.55, sbh = bottom - sby - 0.02;
    els.push(rect(sbx, sby, sbw, sbh, t.surface, { round: 0.02 }));
    var toc = (s.toc && s.toc.length) ? s.toc : ['1. 연구 배경', '2. 대상과 방법', '3. 결과', '4. 고찰', '5. 결론'];
    var active = parseInt(s.tocIndex, 10) || 0;
    toc.slice(0, 6).forEach(function (line, i) {
      var y = sby + 0.24 + i * 0.62;
      if (y + 0.4 > sby + sbh) return;
      if (i === active) {
        els.push(rect(sbx, y, 0.055, 0.40, t.point));
        els.push(rect(sbx + 0.055, y, sbw - 0.055, 0.40, { color: t.point, transparency: 90 }));
      }
      var tp = [P(String(line), { size: 10.5, bold: i === active, color: i === active ? (t.pointText || t.point) : t.muted, lineSpacing: 1.35 })];
      tp = autofit(tp, sbw - 0.34, 0.4);
      els.push(F(text(sbx + 0.24, y, sbw - 0.34, 0.40, tp, { valign: 'middle' }), 'toc.' + i));
    });
    anchor(ctx, 'summary', sbx, sby, sbw, sbh, { bg: t.surface, style: 'pulse' });

    var bx = sbx + sbw + 0.52;
    var bw = RIGHT - bx;
    var items = s.items.slice(0, 5);
    var refsH = (s.refs && s.refs.length) ? 0.30 + s.refs.length * 0.19 : 0;
    var bodyTop = CONTENT_TOP + 0.18;
    var bodyBottom = bottom - 0.25 - refsH;
    var n = Math.max(1, items.length);
    var rowH = (bodyBottom - bodyTop) / n;
    var gap = Math.min(1.6, Math.max(1.4, Number(ctx.deck.lineGap) || 1.55));
    items.forEach(function (it, i) {
      var y = bodyTop + i * rowH;
      els.push(rect(bx - 0.26, y + 0.11, 0.085, 0.085, t.accent));
      var txt = it.head + (it.body ? ' ' + it.body : '');
      var bp = [rich(txt, { size: 14.5, color: t.text, point: t.point, lineSpacing: gap, num: true })];
      bp = autofit(bp, bw - 0.34, rowH - 0.08);
      els.push(F(text(bx, y + 0.02, bw - 0.2, rowH - 0.06, bp, { valign: 'top' }), 'item.' + i + '.head'));
    });
    if (s.refs && s.refs.length) {
      var ry = bottom - 0.12 - refsH;
      els.push(line(bx, ry, bw, 0, t.line, 0.8));
      s.refs.forEach(function (r, i) {
        els.push(text(bx, ry + 0.10 + i * 0.19, bw, 0.18,
          [P(String(r), { size: 8, color: t.muted, lineSpacing: 1.2 })], { valign: 'middle' }));
      });
    }
  };

  /* 사진 2·3·4장 폼 — 제목 + 소제목 + 더 작은 제목 + 사진 슬롯 */
  L.photogrid = function (ctx, els) {
    var t = ctx.theme, s = ctx.slide;
    topBar(ctx, els);
    var bottom = bottomBar(ctx, els);
    var headTop = SUB_Y + SUB_H + 0.02;
    if (s.subhead) {
      var hp = [P(s.subhead, { size: 12.5, bold: true, color: t.muted, spacing: 1.2 })];
      hp = autofit(hp, CW, 0.28);
      els.push(F(text(M, headTop, CW, 0.30, hp, { valign: 'middle' }), 'subhead'));
      headTop += 0.40;
    }
    var n = (s.photos || []).length;
    if (!n) n = Math.max(2, Math.min(4, parseInt(s.photoCount, 10) || 2));
    n = Math.max(2, Math.min(4, n));
    var gap = 0.22;
    var areaTop = Math.max(CONTENT_TOP, headTop);
    var areaH = Math.max(1.2, bottom - areaTop);
    var cols = n === 4 ? 2 : n;
    var rows = n === 4 ? 2 : 1;
    var cw = (CW - gap * (cols - 1)) / cols;
    var ch = (areaH - gap * (rows - 1)) / rows;
    for (var i = 0; i < n; i++) {
      var r = Math.floor(i / cols), c = i % cols;
      var x = M + c * (cw + gap);
      var y = areaTop + r * (ch + gap);
      els.push(photoEl(s, i, x, y, cw, ch, '사진 ' + (i + 1)));
      anchor(ctx, 'photo' + (i + 1), x, y, cw, ch, { style: 'blink', photo: i });
      var cap = s.photos && s.photos[i] && s.photos[i].caption;
      if (cap) photoCaption(x, y + ch - 0.34, cw, cap, t, 'photo.' + i + '.caption').forEach(function (e) { els.push(e); });
    }
  };

  /* DRPI 18장 — 원본 배치(절대좌표 spec)를 그대로 그린다.
     spec 좌표는 960x540pt 기준을 72로 나눈 인치 값이다. */
  L.drpi = function (ctx, els) {
    var s = ctx.slide, t = ctx.theme;
    var spec = s.spec || [];
    if (!spec.length) { return L.bullets(ctx, els); }
    spec.forEach(function (sp, si) {
      if (sp.t === 'rect') {
        var fill = sp.fill ? { color: sp.fill } : null;
        var opt = null;
        if (sp.line) opt = { line: sp.line, lw: sp.lw || 0.75 };
        els.push(rect(sp.x, sp.y, Math.max(0.01, sp.w), Math.max(0.01, sp.h), fill, opt));
      } else if (sp.t === 'text') {
        var runs = sp.runs.map(function (r) {
          return { text: r[0], size: r[1], bold: !!r[2], color: r[3] || t.text, w: r[2] ? 800 : 0 };
        });
        var align = sp.align === 'c' ? 'center' : (sp.align === 'r' ? 'right' : 'left');
        var p = { runs: runs, align: align, lineSpacing: 1.0, spaceBefore: 0, spaceAfter: 0 };
        var el = text(sp.x, sp.y, sp.w, Math.max(sp.h, 0.12), [p], { align: align, valign: 'top' });
        el.nowrap = true;
        F(el, 'spec.' + si + '.text');
        els.push(el);
      } else if (sp.t === 'img') {
        var ph = (s.photos || [])[sp.idx] || {};
        var src = ph.dataUrl || ph.src || '';
        var im;
        if (src) {
          im = image(sp.x, sp.y, sp.w, sp.h, src, s.photoFit || 'cover', 0);
          if (ph.blink) im.blink = true;
          im.name = '사진 ' + (sp.idx + 1);
        } else {
          im = placeholder(sp.x, sp.y, sp.w, sp.h, '사진 ' + (sp.idx + 1), 0);
          im.name = '사진 ' + (sp.idx + 1);
        }
        im.photoIdx = sp.idx;
        els.push(im);
        anchor(ctx, 'photo' + (sp.idx + 1), sp.x, sp.y, sp.w, sp.h, { style: 'blink', photo: sp.idx });
      } else if (sp.t === 'gif') {
        var g = image(sp.x, sp.y, sp.w, sp.h, sp.src, 'cover', 0);
        g.gif = true;
        g.name = '포인트 GIF';
        els.push(g);
      }
    });
  };

  /* ── 자유 요소 (사용자가 직접 추가한 사진·GIF·영상·연한 박스·도형·글자) ── */
  function freeEl(f, theme, deck) {
    var o = null;
    if (f.t === 'image' || f.t === 'gif') {
      if (!f.src) return null;
      o = image(f.x, f.y, f.w, f.h, f.src, f.fit || 'cover', f.round === undefined ? 0.04 : f.round);
      if (f.t === 'gif') o.gif = true;
    } else if (f.t === 'video') {
      o = { t: 'video', x: f.x, y: f.y, w: f.w, h: f.h, src: f.src, poster: f.poster || '', fit: f.fit || 'cover', round: 0.04 };
    } else if (f.t === 'card') {
      o = {
        t: 'card', x: f.x, y: f.y, w: f.w, h: f.h,
        fill: f.fill || ((theme.id === 'dark') ? theme.surface : '#F4F6F9'),
        round: 0.09, title: f.title || '', body: f.body || '',
        titleColor: f.titleColor || theme.text, bodyColor: f.bodyColor || theme.muted,
        pad: 0.26
      };
    } else if (f.t === 'shape') {
      var col = f.color || theme.accent;
      if (f.shape === 'ring') {
        o = { t: 'ellipse', x: f.x, y: f.y, w: f.w, h: f.h, fill: { color: theme.bg, transparency: 100 }, line: col, lw: f.lw || 4 };
      } else if (f.shape === 'arrow') {
        o = { t: 'arrow', x: f.x, y: f.y, w: f.w, h: f.h, color: col };
      } else if (f.shape === 'badge') {
        o = { t: 'badge', x: f.x, y: f.y, w: f.w, h: f.h, text: f.text || 'NEW', fill: { color: f.fill || col, transparency: f.transparency || 0 }, color: f.textColor || '#FFFFFF' };
      } else if (f.shape === 'round') {
        o = { t: 'rect', x: f.x, y: f.y, w: f.w, h: f.h, fill: { color: f.fill || theme.surface, transparency: f.transparency || 0 }, line: f.line || null, lw: f.lw === undefined ? 1 : f.lw, round: 0.14 };
      } else if (f.shape === 'square') {
        o = { t: 'rect', x: f.x, y: f.y, w: f.w, h: f.h, fill: { color: f.fill || col, transparency: f.transparency === undefined ? 20 : f.transparency }, line: f.line || null, lw: f.lw === undefined ? 0 : f.lw, round: 0 };
      } else {
        o = { t: 'rect', x: f.x, y: f.y, w: f.w, h: f.h, fill: { color: col, transparency: f.transparency === undefined ? 88 : f.transparency }, line: f.line || null, lw: f.lw || 0, round: f.round || 0 };
      }
    } else if (f.t === 'freeform') {
      o = {
        t: 'freeform', x: f.x, y: f.y, w: f.w, h: f.h, path: f.path || [],
        color: f.color || theme.point, lw: f.lw === undefined ? 3 : f.lw, dash: f.dash || 'solid', fill: f.fill || null
      };
    } else if (f.t === 'line') {
      o = {
        t: 'line', x: f.x, y: f.y, w: f.w, h: f.h, color: f.color || theme.accent,
        lw: f.lw === undefined ? 1.5 : f.lw, dash: f.dash || 'solid'
      };
    } else if (f.t === 'text') {
      o = {
        t: 'text', x: f.x, y: f.y, w: f.w, h: f.h,
        paras: [P(f.text || '글자를 입력하세요', { size: f.size || 16, bold: !!f.bold, color: f.color || theme.text, align: f.align || 'left', lineSpacing: 1.3 })],
        align: f.align || 'left', valign: 'middle'
      };
      o.freeText = true;
    }
    if (o && f.rot) o.rot = f.rot;
    return o;
  }
  PPTM.freeEl = freeEl;

  /* ── 진입점 ───────────────────────────────── */
  PPTM.buildSlide = function (deck, slide, index, total, theme) {
    SCALE = (deck && deck.fontScale) || 1;
    EMHL = theme.emHl || '#FFF1B8';
    var ctx = { deck: deck, slide: slide, theme: theme, index: index, total: total, anchors: {} };
    var els = [];
    var fn = L[slide.kind] || L.bullets;
    els.push(rect(0, 0, SW, SH, theme.bg));
    els[0].bg = true;
    els[0].lock = true;
    fn(ctx, els);

    /* GIF 포커스가 어느 슬라이드에서든 눈에 띄게 — 배너 빛스침만 있고
       눈에 띄는 포커스가 없으면 제목 오른쪽에 반짝임을 붙인다. */
    if (slide.motion && slide.motion.on && slide.kind !== 'drpi') {
      var strong = false;
      for (var mi = 0; mi < els.length; mi++) {
        var e2 = els[mi];
        if (e2.t !== 'motion') continue;
        if (e2.w > 6 && e2.h < 1.2) continue;      /* 배너 전체 빛스침은 약하다 */
        if (e2.w * e2.h >= 0.30) { strong = true; break; }
      }
      if (!strong) {
        var mst = (slide.motion.style && slide.motion.style !== 'auto') ? slide.motion.style : 'sparkle';
        var sz = 0.80, spot = null;
        var isCover = (slide.kind === 'cover' || slide.kind === 'thanks');
        var bgBase = isCover ? coverTone(theme, deck).bg : theme.bg;
        var tEl = null;
        els.forEach(function (e3) { if (e3.t === 'text' && e3.field === 'title' && !e3.hidden) tEl = e3; });
        if (isCover) {
          /* 표지·엔딩은 장식이 없는 빈 배경에 또렷한 펄스로 */
          mst = 'pulse';
          sz = 0.92;
          spot = { x: SW - 5.95, y: 0.82, bg: bgBase };
        } else if (tEl) {
          var tw2 = Math.min(tEl.w, textWidthIn(tEl.paras));
          var sx = tEl.x + tw2 + 0.26;
          if (sx + sz <= RIGHT - 0.04) spot = { x: sx, y: tEl.y + tEl.h / 2 - sz / 2, bg: bgBase };
        }
        if (!spot) spot = { x: RIGHT - 2.62, y: FOOTER_Y + 0.02, bg: theme.footer };
        els.push(motionEl(spot.x, spot.y, spot.w || sz, spot.h || sz, ctx, spot.bg, mst));
      }
    }
    /* 자유 요소 — 레이아웃 위에 얹힌다 */
    (slide.free || []).forEach(function (f) {
      var el = freeEl(f, theme, deck);
      if (!el) return;
      el.free = true;
      el.freeId = f.id;
      el.name = f.name || ({ card: '연한 박스 카드', video: '영상', image: '사진', gif: 'GIF', text: '글자' }[f.t] || '도형');
      els.push(el);
    });
    /* 어느 위치든 얹는 자유 사진 */
    (slide.overlays || []).forEach(function (o) {
      var im = {
        t: 'image', x: o.x, y: o.y, w: o.w, h: o.h || o.w / (o.ratio || 1.4),
        src: o.dataUrl, fit: 'cover', round: 0.03, overlay: true
      };
      els.push(im);
    });
    /* 내가 만든 맞춤 GIF (영역 지정) */
    (slide.fxGifs || []).forEach(function (g) {
      els.push({
        t: 'image', x: g.x, y: g.y, w: g.w, h: g.h, src: g.dataUrl,
        fit: 'contain', round: 0, fxId: g.id, name: '맞춤 GIF'
      });
    });
    /* 사용자가 직접 찍은 GIF 위치 */
    (slide.gifs || []).forEach(function (g) {
      els.push({
        t: 'motion', x: g.x, y: g.y, w: g.w || 0.52, h: g.h || 0.52,
        style: g.style || 'pulse', bg: g.bg || theme.bg, value: g.value, track: g.track, count: g.count
      });
    });
    /* 요소별 직접 이동·확대·회전 (자유 요소는 자기 좌표를 그대로 쓴다) */
    els.forEach(function (el, i) {
      el.id = i;
      if (el.free) return;
      var xf = slide.elx && slide.elx[i];
      if (!xf) return;
      if (xf.cx !== undefined) {
        el.w = Math.max(0.12, xf.w === undefined ? el.w : xf.w);
        el.h = Math.max(0.12, xf.h === undefined ? el.h : xf.h);
        el.x = xf.cx - el.w / 2;
        el.y = xf.cy - el.h / 2;
      } else {
        var sc = xf.s || 1;
        var cx = el.x + el.w / 2 + (xf.dx || 0);
        var cy = el.y + el.h / 2 + (xf.dy || 0);
        el.w = Math.max(0.12, el.w * sc);
        el.h = Math.max(0.12, el.h * sc);
        el.x = cx - el.w / 2;
        el.y = cy - el.h / 2;
      }
      if (xf.rot) el.rot = xf.rot;
    });
    /* 같은 카드/배너/사진 안의 요소를 한 묶음으로 — 클릭하면 블록째 선택·이동 */
    (function grouping() {
      var regions = [];
      Object.keys(ctx.anchors || {}).forEach(function (k) {
        if (k === 'badge' || k === 'timeline') return;
        var a = ctx.anchors[k];
        if (!a || a.w < 0.3 || a.h < 0.3) return;
        var name = k.replace(/^cardbox(\d+)$/, 'card$1');
        regions.push({ name: name, a: a });
      });
      regions.forEach(function (rg) {
        var members = els.filter(function (el) {
          if (el.free || el.lock || el.group) return false;
          if (el.photoIdx !== undefined) return false;
          if (el.fxId) return false;
          var cx = el.x + el.w / 2, cy = el.y + el.h / 2;
          return cx >= rg.a.x - 0.02 && cx <= rg.a.x + rg.a.w + 0.02 && cy >= rg.a.y - 0.02 && cy <= rg.a.y + rg.a.h + 0.02;
        });
        if (members.length < 2) return;
        var main = members[0];
        members.forEach(function (m) {
          if (m.t === 'rect' && (main.t !== 'rect' || m.w * m.h > main.w * main.h)) main = m;
        });
        if (/^photo/.test(rg.name)) {
          var im = members.filter(function (m) { return m.t === 'image' || m.t === 'placeholder'; })[0];
          if (im) main = im;
        }
        var labels = { card1: '카드 1', card2: '카드 2', card3: '카드 3', card4: '카드 4', summary: '요약 박스', banner: '결론 배너', photo1: '사진 1', photo2: '사진 2', donut1: '도넛 1', donut2: '도넛 2', donut3: '도넛 3' };
        members.forEach(function (m) { m.group = rg.name; m.groupMain = main.id; });
        if (!main.name) main.name = labels[rg.name] || rg.name;
      });
    })();

    /* 도형·선 모양 덮어쓰기 (미리보기에서 고른 색·굵기·점선) */
    (function () {
      var sfx = slide.styleFx || {};
      els.forEach(function (el, i) {
        var fx = sfx[i];
        if (!fx) return;
        if (el.t === 'rect' || el.t === 'ellipse' || el.t === 'card' || el.t === 'badge') {
          if (fx.fill) el.fill = { color: fx.fill, transparency: fx.transparency || 0 };
          if (fx.fillTrans !== undefined) {
            var baseFill = (el.fill && (el.fill.color || el.fill)) || theme.surface;
            el.fill = { color: baseFill, transparency: fx.fillTrans };
          }
          if (fx.line !== undefined) el.line = fx.line;
          if (fx.lineNone) el.line = null;
          if (fx.lw !== undefined) el.lw = fx.lw;
          if (fx.dash && fx.dash !== 'none') el.dash = fx.dash;
          if (fx.dash === 'none') el.line = null;
        }
        if (el.t === 'line' || el.t === 'arrow' || el.t === 'freeform') {
          if (fx.color) el.color = fx.color;
          if (fx.lw !== undefined) el.lw = fx.lw;
          if (fx.dash !== undefined) el.dash = fx.dash;
          if (fx.lineNone) el.hidden = true;
        }
        if (el.t === 'card' && fx.color) el.titleColor = fx.color;
        if (el.t === 'text' && fx.color) {
          el.paras.forEach(function (p) { p.runs.forEach(function (r) { r.color = fx.color; }); });
        }
        if (el.t === 'rect' && fx.fill && el.group === 'banner') {
          var darkBar = lumOf(fx.fill) < 0.56;
          els.forEach(function (m) {
            if (m.group !== 'banner' || m.t !== 'text') return;
            m.paras.forEach(function (p) {
              p.runs.forEach(function (r) {
                if (r.color === '#FFFFFF' || r.color === '#FFD75E' || r.color === '#FFE38A' || !r.color) {
                  r.color = darkBar ? '#FFFFFF' : '#12203A';
                }
              });
            });
          });
        }
        if (fx.rot !== undefined) el.rot = fx.rot;
        if (fx.flipX) el.flipX = true;
        if (fx.flipY) el.flipY = true;
        if (fx.roundRatio !== undefined && (el.t === 'rect' || el.t === 'card' || el.t === 'badge')) {
          el.round = (fx.roundRatio / 100) * Math.min(el.w, el.h) / 2;
        }
      });
      var hide = slide.hide || {};
      els.forEach(function (el, i) { if (hide[i]) el.hidden = true; });
    })();

    /* 글자 서식 (B·I·U·크기·하이라이트·정렬) */
    (function () {
      var fxMap = slide.textFx || {};
      els.forEach(function (el, i) {
        if (el.t !== 'text') return;
        el.editable = !!el.field || !!el.freeText || el.overlayText;
        var fx = fxMap[i];
        if (!fx) return;
        el.paras.forEach(function (p) {
          if (fx.align) p.align = fx.align;
          p.runs.forEach(function (r) {
            if (fx.b) { r.bold = true; if (!r.w || r.w < 800) r.w = 800; }
            if (fx.i) r.italic = true;
            if (fx.u) r.underline = true;
            if (fx.size) r.size = Math.max(5.5, Math.round((r.size || 12) * fx.size * 2) / 2);
            if (fx.hl) r.hl = fx.hl;
            if (fx.color) r.color = fx.color;
          });
        });
      });
    })();
    var bg = (slide.kind === 'cover' || slide.kind === 'thanks') ? coverTone(theme, deck).bg : theme.bg;
    if (slide.bgColor) bg = slide.bgColor;
    return { bg: bg, elements: els, ctx: ctx, anchors: ctx.anchors };
  };

  PPTM.LAYOUTS = [
    { id: 'auto', name: '자동 (내용에 맞춤)' },
    { id: 'cover', name: '표지 (발표용)' },
    { id: 'thanks', name: '엔딩 (감사합니다)' },
    { id: 'agenda', name: '목차 / 아젠다' },
    { id: 'bullets', name: '일반 본문' },
    { id: 'cards', name: '카드 2~3열' },
    { id: 'steps', name: '단계 / 프로세스' },
    { id: 'table', name: '비교표' },
    { id: 'quote', name: '핵심 메시지' },
    { id: 'compare', name: '사진 + 비교 카드 (배너)' },
    { id: 'stats', name: '요약 + 도넛 지표 (배너)' },
    { id: 'timeline', name: '사진 2장 + 타임라인' },
    { id: 'photocards', name: '사진 카드 2열 (연한 박스)' },
    { id: 'flowdiag', name: '사진 + 순차 이동 다이어그램' },
    { id: 'paper', name: '사이드 목차 + 학회 본문' },
    { id: 'photogrid', name: '사진 2·3·4장 (제목·소제목)' },
    { id: 'drpi', name: 'DRPI 원본 배치 (18장)' }
  ];

  PPTM.PHOTO_POS = [
    { id: 'right', name: '오른쪽 사진 / 왼쪽 글' },
    { id: 'left', name: '왼쪽 사진 / 오른쪽 글' },
    { id: 'top', name: '위 사진 / 아래 글' },
    { id: 'bottom', name: '아래 사진 / 위 글' },
    { id: 'full', name: '배경 사진' },
    { id: 'only', name: '사진 단독' }
  ];

  PPTM.MOTIONS = [
    { id: 'auto', name: '자동 (슬라이드에 맞춤)' },
    { id: 'pulse', name: '부드러운 펄스' },
    { id: 'gauge', name: '도넛 채워짐' },
    { id: 'sparkle', name: '반짝임' },
    { id: 'arrow', name: '화살표 흐름' },
    { id: 'shimmer', name: '빛 스침' },
    { id: 'seq', name: '순차 이동 (1→2→3)' },
    { id: 'checkseq', name: '체크 순차 점등' },
    { id: 'spotlight', name: '스포트라이트' },
    { id: 'flow', name: '타임라인 흐름' },
    { id: 'check', name: '체크 팝' },
    { id: 'alert', name: '주의 ! 펄스' }
  ];
})();
