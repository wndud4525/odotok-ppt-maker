/* 오도독 PPT — 앱 상태와 UI */
(function () {
  var state = { deck: null, theme: null, index: 0, reorder: false, anchors: {}, pickGif: false,
    built: null, sel: [], keepRatio: true, tplMode: 'add', pendingPhoto: null, gesture: null, clipboard: null, pickFx: false, fxRegion: null, drawFree: false, eyedropper: null, hist: [], future: [] };
  var $ = function (id) { return document.getElementById(id); };

  function setStatus(msg, bad) {
    var el = $('statusMsg');
    if (!el) return;
    el.textContent = msg || '';
    el.style.color = bad ? '#C83737' : '';
  }

  /* ── 되돌리기 · 다시 실행 ─────────────────── */
  var histTimer = null;
  function markHistory() {
    if (!state.deck) return;
    var cur = JSON.stringify(state.deck);
    if (state.hist.length && state.hist[state.hist.length - 1] === cur) return;
    state.hist.push(cur);
    if (state.hist.length > 25) state.hist.shift();
    state.future = [];
    updateUndoBtns();
  }
  function markHistorySoon() {
    if (histTimer) return;
    histTimer = setTimeout(function () { histTimer = null; }, 600);
    markHistory();
  }
  function undo() {
    if (!state.hist.length) { setStatus('되돌릴 작업이 없습니다'); return; }
    state.future.push(JSON.stringify(state.deck));
    state.deck = JSON.parse(state.hist.pop());
    state.sel = []; state.index = Math.min(state.index, state.deck.slides.length - 1);
    renderAll(); updateUndoBtns();
    setStatus('되돌렸습니다');
  }
  function redo() {
    if (!state.future.length) { setStatus('다시 실행할 작업이 없습니다'); return; }
    state.hist.push(JSON.stringify(state.deck));
    state.deck = JSON.parse(state.future.pop());
    state.sel = []; state.index = Math.min(state.index, state.deck.slides.length - 1);
    renderAll(); updateUndoBtns();
    setStatus('다시 실행했습니다');
  }
  function updateUndoBtns() {
    if ($('btnUndo')) $('btnUndo').disabled = !state.hist.length;
    if ($('btnRedo')) $('btnRedo').disabled = !state.future.length;
  }

  function safeName(s) {
    return String(s || '오도독_발표자료').replace(/[\\/:*?"<>|]/g, '').replace(/\s+/g, '_').slice(0, 60) || '오도독_발표자료';
  }

  /* ── 사진 원본 그대로 저장 (원본 해상도 · 파일명 유지) ── */
  function origNameOf(el) {
    var s = currentSlide();
    var p = (el && el.photoIdx !== undefined) ? (s.photos || [])[el.photoIdx] : null;
    var src = (el && el.src) || (p && (p.dataUrl || p.src)) || '';
    var name = (p && p.name) || '';
    if (!name && src && !/^data:/.test(src)) name = src.split('?')[0].split('/').pop();
    if (!name) {
      var ext = 'jpg';
      var m = /^data:image\/([a-z0-9.+-]+)/i.exec(src);
      if (m) ext = m[1] === 'jpeg' ? 'jpg' : m[1].replace('svg+xml', 'svg');
      name = '사진_' + ((el && el.photoIdx !== undefined ? el.photoIdx : 0) + 1) + '.' + ext;
    }
    return name;
  }

  function saveSrc(src, name) {
    if (!src) return;
    if (!/^data:/.test(src)) {
      var a = document.createElement('a');
      a.href = src; a.download = name || ''; a.rel = 'noopener';
      document.body.appendChild(a); a.click();
      setTimeout(function () { if (a.parentNode) a.parentNode.removeChild(a); }, 2000);
      return;
    }
    var fallback = function () {
      var a3 = document.createElement('a'); a3.href = src; a3.download = name || '사진.jpg';
      document.body.appendChild(a3); a3.click();
      setTimeout(function () { if (a3.parentNode) a3.parentNode.removeChild(a3); }, 2000);
    };
    try {
      fetch(src).then(function (r) { return r.blob(); }).then(function (b) {
        var u = URL.createObjectURL(b);
        var a2 = document.createElement('a');
        a2.href = u; a2.download = name || '사진.jpg';
        document.body.appendChild(a2); a2.click();
        setTimeout(function () { URL.revokeObjectURL(u); if (a2.parentNode) a2.parentNode.removeChild(a2); }, 4000);
      }).catch(fallback);
    } catch (e) { fallback(); }
  }

  function saveSelectionOriginals() {
    var els = selEls();
    var targets = els.filter(function (e) { return !!e.src; });
    if (!targets.length) {
      targets = els.map(function (e) {
        if (e.photoIdx === undefined) return null;
        var p = (currentSlide().photos || [])[e.photoIdx];
        return p ? { src: p.dataUrl || p.src, photoIdx: e.photoIdx } : null;
      }).filter(Boolean);
    }
    if (!targets.length) { setStatus('먼저 사진을 클릭해 선택하세요', true); return; }
    targets.forEach(function (e, i) {
      setTimeout(function () { saveSrc(e.src, origNameOf(e)); }, i * 280);
    });
    setStatus('원본 사진 ' + targets.length + '장을 저장합니다 · 사진 위에서 오른쪽 버튼을 눌러도 [이미지를 다른 이름으로 저장]이 됩니다');
  }

  /* ── 이미지 읽기 (아이폰 사진 → 축소된 data URL) ── */
  function readImage(file) {
    return new Promise(function (resolve, reject) {
      if (/gif$/i.test(file.type)) {
        /* 움직이는 GIF는 원본 그대로 (canvas를 거치면 정지 이미지가 된다) */
        var rg = new FileReader();
        rg.onerror = reject;
        rg.onload = function () {
          var im = new Image();
          im.onload = function () {
            try { if (window.PPTM_PHOTO_GIF) PPTM_PHOTO_GIF.put(rg.result, im); } catch (e) {}
            resolve({ dataUrl: rg.result, w: im.naturalWidth || 600, h: im.naturalHeight || 400,
              name: file.name, caption: '', gif: true });
          };
          im.onerror = function () { resolve({ dataUrl: rg.result, w: 600, h: 400, name: file.name, caption: '', gif: true }); };
          im.src = rg.result;
        };
        rg.readAsDataURL(file);
        return;
      }
      var fr = new FileReader();
      fr.onerror = reject;
      fr.onload = function () {
        var img = new Image();
        img.onerror = reject;
        img.onload = function () {
          var max = 1600;
          var w = img.naturalWidth || img.width, h = img.naturalHeight || img.height;
          if (Math.max(w, h) > max) {
            var k = max / Math.max(w, h);
            w = Math.round(w * k); h = Math.round(h * k);
          }
          var cv = document.createElement('canvas');
          cv.width = w; cv.height = h;
          var ctx = cv.getContext('2d');
          ctx.fillStyle = '#FFFFFF';
          ctx.fillRect(0, 0, w, h);
          ctx.drawImage(img, 0, 0, w, h);
          var mime = /png|webp/i.test(file.type) ? 'image/jpeg' : 'image/jpeg';
          var out = cv.toDataURL(mime, 0.88);
          try { if (window.PPTM_PHOTO_GIF) PPTM_PHOTO_GIF.put(out, cv); } catch (e) {}
          resolve({ dataUrl: out, w: w, h: h, name: file.name, caption: '' });
        };
        img.src = fr.result;
      };
      fr.readAsDataURL(file);
    });
  }

  /* ── 렌더 ─────────────────────────────────── */
  function scrollToPreview() {
    if (window.innerWidth >= 1080) return;
    setTimeout(function () {
      var el = $('previewFrame');
      var y = el.getBoundingClientRect().top + window.pageYOffset - 72;
      window.scrollTo({ top: Math.max(0, y), behavior: 'smooth' });
    }, 100);
  }

  /* ── 색 조합 (주영님이 직접 고르는 4가지 색) ── */
  var COLOR_SLOTS = [
    { key: 'accent', label: '메인 포인트', hint: '제목 · 배너 · 도넛',
      chips: ['#1B3668', '#0E4C92', '#123A63', '#2C4E86', '#0E6B5C', '#7A2B62', '#3F3128', '#12141A'] },
    { key: 'point', label: '보조 강조', hint: '경고 · 타임라인 · GIF',
      chips: ['#C83737', '#D9633F', '#E08A1E', '#D9A24A', '#6A45C4', '#D0468C', '#0E9F87', '#8A94A6'] },
    { key: 'surface', label: '카드 배경', hint: '카드 · 요약박스 · 상태바',
      chips: ['#F3F5F8', '#EEF2F7', '#F5EAD7', '#E9F5F1', '#EFE8DA', '#F7E5F0', '#1C2029', '#FBFCFE'] },
    { key: 'bg', label: '슬라이드 배경', hint: '전체 바탕색',
      chips: ['#FFFFFF', '#FDFBF6', '#F7FAF9', '#FBF7FB', '#12141A', '#F5F3EE', '#FFFDF7', '#FFFFFF'] },
    { key: 'footer', label: '푸터 바', hint: '맨 아래 기관 줄',
      chips: ['#EEF2F7', '#E3EAF4', '#F1E4CE', '#EDF7F4', '#F1EBDF', '#F8E8F3', '#191D26', '#FFFFFF'] },
    { key: 'cover', label: '표지·엔딩 배경', hint: '흰색도 가능 · 글씨색 자동',
      chips: ['#FFFFFF', '#1B3668', '#0E5A3E', '#0E6B5C', '#3F3128', '#12141A', '#A8724A', '#D0468C'] }
  ];

  function currentColors() {
    var t = state.theme || PPTM.makeTheme(state.deck);
    var c = state.deck.colors || {};
    return {
      accent: c.accent || t.accent,
      point: c.point || t.point,
      surface: c.surface || t.surface,
      bg: c.bg || t.bg,
      footer: c.footer || t.footer,
      cover: c.cover || t.coverBg
    };
  }

  function renderColorBox() {
    var host = $('colorBox');
    if (!host) return;
    var cur = currentColors();
    var html = '';
    COLOR_SLOTS.forEach(function (slot) {
      html += '<div class="crow"><div class="clab"><b>' + slot.label + '</b><span>' + slot.hint + '</span></div>' +
        '<label class="swatch"><input type="color" data-color="' + slot.key + '" value="' + cur[slot.key] + '"></label></div>' +
        '<div class="chips sm">' + slot.chips.map(function (c) {
          return '<button type="button" class="chipcol' + (c.toLowerCase() === String(cur[slot.key]).toLowerCase() ? ' on' : '') +
            '" style="background:' + c + '" title="' + c + '" data-chip-color="' + slot.key + '" data-val="' + c + '"></button>';
        }).join('') + '</div>';
    });
    host.innerHTML = html;
  }

  function setColor(key, val) {
    state.deck.colors = state.deck.colors || {};
    state.deck.colors[key] = val;
    state.deck.accent = null;
    state.theme = PPTM.makeTheme(state.deck);
    renderColorBox();
    renderList();
    renderPreview();
  }

  function currentSlide() {
    return state.deck.slides[state.index];
  }

  function renderPreview(animate) {
    var frame = $('previewFrame');
    var built = PPTM.buildSlide(state.deck, currentSlide(), state.index, state.deck.slides.length, state.theme);
    var tr = state.deck.transition || { type: 'fade', speed: 'med' };
    var dur = tr.speed === 'slow' ? 720 : (tr.speed === 'fast' ? 260 : 460);
    state.anchors = built.anchors || {};
    if (state.built && state.built.ctx && built.ctx && state.built.ctx.slide !== built.ctx.slide) state.sel = [];
    state.built = built;
    frame.classList.toggle('picking', !!(state.pickGif || state.pickFx));
    frame.classList.add('editing');
    var cv = PPTM.mountSlide(frame, built, state.theme, {
      anim: animate ? (tr.type || 'none') : 'none',
      dur: dur
    });
    frame.style.setProperty('--hp', state.theme.accent);
    buildHotspots(frame, cv);
    if (state.sel && state.sel.length) renderSelection();
    else { var lay = $('selLayer'); if (lay) lay.innerHTML = ''; updateEditBar(); }
    $('pageLabel').textContent = (state.index + 1) + ' / ' + state.deck.slides.length;
    $('prevBtn').disabled = state.index === 0;
    $('nextBtn').disabled = state.index >= state.deck.slides.length - 1;
  }

  function renderList() {
    var host = $('slideList');
    host.innerHTML = '';
    $('slideCount').textContent = state.deck.slides.length + '장';
    state.deck.slides.forEach(function (s, i) {
      var btn = document.createElement('button');
      btn.className = 'slide-item' + (i === state.index ? ' on' : '');
      btn.type = 'button';
      btn.dataset.idx = i;

      var th = document.createElement('div');
      th.className = 'thumb';
      var built = PPTM.buildSlide(state.deck, s, i, state.deck.slides.length, state.theme);
      var canvas = PPTM.renderSlide(built, state.theme, { thumb: true, noGif: true });
      var k = 96 / 1280;
      canvas.style.transform = 'scale(' + k + ')';
      canvas.style.transformOrigin = 'top left';
      th.appendChild(canvas);

      var meta = document.createElement('div');
      meta.className = 'meta';
      var b = document.createElement('b');
      b.textContent = String(i + 1).padStart(2, '0') + '. ' + (s.title || '(제목 없음)');
      var sp = document.createElement('span');
      var lname = (PPTM.LAYOUTS.filter(function (l) { return l.id === s.kind; })[0] || { name: '본문' }).name;
      sp.textContent = lname + (s.photos && s.photos.length ? ' · 사진' : '');
      meta.appendChild(b); meta.appendChild(sp);

      btn.appendChild(th); btn.appendChild(meta);

      if (state.reorder) {
        var mv = document.createElement('div');
        mv.style.cssText = 'display:flex;flex-direction:column;gap:3px;margin-left:auto;flex:0 0 auto';
        [['▲', -1], ['▼', 1]].forEach(function (pair) {
          var b2 = document.createElement('button');
          b2.type = 'button';
          b2.textContent = pair[0];
          b2.style.cssText = 'border:1px solid #DFE5EE;background:#fff;font-size:9px;padding:2px 4px;line-height:1';
          b2.dataset.move = pair[1];
          mv.appendChild(b2);
        });
        btn.appendChild(mv);
      }
      host.appendChild(btn);
    });
  }

  function renderThemes() {
    var host = $('themeList');
    host.innerHTML = '';
    Object.keys(PPTM.THEMES).forEach(function (id) {
      var t = PPTM.THEMES[id];
      var btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'theme-btn' + (state.deck.themeId === id ? ' on' : '');
      btn.dataset.theme = id;
      var sw = document.createElement('span');
      sw.className = 'sw';
      t.swatches.forEach(function (c) {
        var i = document.createElement('i');
        i.style.background = c;
        sw.appendChild(i);
      });
      var label = document.createElement('span');
      label.textContent = t.name;
      btn.appendChild(sw); btn.appendChild(label);
      host.appendChild(btn);
    });
  }

  function bodyText(s) {
    if (s.items && s.items.length) {
      return s.items.map(function (it) {
        var line = it.head || '';
        if (it.body) line += ' | ' + it.body;
        if (it.tags && it.tags.length) line += ' [' + it.tags.join(', ') + ']';
        return line;
      }).join('\n');
    }
    return (s.bullets || []).join('\n');
  }

  function tableText(tb) {
    if (!tb) return '';
    var lines = ['| ' + tb.headers.join(' | ') + ' |'];
    tb.rows.forEach(function (r) { lines.push('| ' + r.join(' | ') + ' |'); });
    return lines.join('\n');
  }

  function statsText(stats) {
    return stats.map(function (s) { return s.value + ' | ' + s.label; }).join('\n');
  }

  /* ── GIF 위치(구역/차트/좌표) ───────────────── */
  function gifStyleList(sel) {
    return PPTM.MOTIONS.filter(function (m) { return m.id !== 'auto'; }).map(function (m) {
      return '<option value="' + m.id + '"' + (m.id === sel ? ' selected' : '') + '>' + m.name + '</option>';
    }).join('');
  }

  function addGif(g) {
    var s = currentSlide();
    s.gifs = s.gifs || [];
    g.id = 'g' + Date.now() + Math.floor(Math.random() * 99);
    s.gifs.push(g);
    state.pickGif = false;
    renderPreview();
    renderEditor();
    setStatus('GIF를 놓았습니다 · ' + (g.style || 'pulse'));
  }

  function addGifFromAnchor(name) {
    var a = state.anchors[name];
    if (!a) { setStatus('이 슬라이드에는 ' + name + ' 구역이 없습니다', true); return; }
    addGif({
      x: a.x, y: a.y, w: a.w, h: a.h,
      style: a.style || (document.getElementById('gifStyle') || { value: 'pulse' }).value,
      bg: a.bg, value: a.value, track: a.track, label: name
    });
  }

  function addGifAt(x, y) {
    var s = currentSlide();
    var chosen = null, best = null;
    Object.keys(state.anchors).forEach(function (k) {
      if (/cardbox|summary$/.test(k)) return;
      var a = state.anchors[k];
      if (x >= a.x && x <= a.x + a.w && y >= a.y && y <= a.y + a.h) {
        if (!best || (a.w * a.h) < (best.w * best.h)) best = a;
      }
    });
    var styleEl = $('gifStyle'), sizeEl = $('gifSize');
    var size = sizeEl ? parseFloat(sizeEl.value) : 0.52;
    if (best) {
      addGif({ x: best.x + best.w / 2 - Math.min(size, best.w) / 2,
        y: best.y + best.h / 2 - Math.min(size, best.h) / 2,
        w: best.style === 'gauge' ? best.w : Math.min(size, best.w),
        h: best.style === 'gauge' ? best.h : Math.min(size, best.h),
        style: styleEl && styleEl.value !== 'auto' ? styleEl.value : (best.style || 'pulse'),
        bg: best.bg, value: best.value, track: best.track });
    } else {
      addGif({ x: Math.max(0, Math.min(13.333 - size, x - size / 2)),
        y: Math.max(0, Math.min(7.5 - size, y - size / 2)),
        w: size, h: size,
        style: styleEl ? styleEl.value : 'pulse',
        bg: state.theme.bg });
    }
  }

  /* ── 슬라이드에 어울리는 움직임 추천 ───────── */
  function recommendations(s) {
    var recs = [];
    var n = (s.items || []).length;
    if (s.kind === 'stats') {
      recs.push({ label: '도넛 게이지가 차오르기', style: 'gauge', anchor: 'donut1' });
      recs.push({ label: '도넛 숫자 펄스', style: 'pulse', anchor: 'donut2' });
    } else if (s.kind === 'timeline') {
      recs.push({ label: '타임라인 단계가 하나씩 점등', style: 'checkseq', anchor: 'timeline' });
      recs.push({ label: '빛점이 아래로 흐르기', style: 'flow', anchor: 'timeline' });
      if (s.photos && s.photos.length) recs.push({ label: '사진 부드러운 깜빡임', style: 'blink', photo: 0 });
    } else if (s.kind === 'compare') {
      recs.push({ label: '사진 부드러운 깜빡임', style: 'blink', photo: 0 });
      recs.push({ label: '카드 핵심 스포트라이트', style: 'spotlight', anchor: 'card1' });
      recs.push({ label: '비교 카드 순차 이동', style: 'seq', anchor: 'card1' });
    } else if (s.kind === 'cards' || s.kind === 'steps' || s.kind === 'agenda') {
      recs.push({ label: '순차 이동 1→2→3', style: 'seq' });
      recs.push({ label: '체크가 하나씩 켜지기', style: 'checkseq' });
      recs.push({ label: '카드 반짝임', style: 'sparkle', anchor: 'card1' });
    } else if (s.kind === 'table') {
      recs.push({ label: '행 순차 점등', style: 'checkseq' });
      recs.push({ label: '표 위 스포트라이트', style: 'spotlight' });
    } else if (s.kind === 'quote') {
      recs.push({ label: '핵심 문장 스포트라이트', style: 'spotlight' });
    } else if (s.kind === 'cover') {
      recs.push({ label: '부드러운 펄스', style: 'pulse' });
    } else {
      recs.push({ label: '스포트라이트 포인트', style: 'spotlight' });
      recs.push({ label: '체크 순차 점등', style: 'checkseq' });
    }
    if (s.banner) recs.push({ label: '결론 배너 빛 스침', style: 'shimmer', anchor: 'banner' });
    return recs.slice(0, 4).map(function (r) { r.count = n; return r; });
  }

  function applyRecommendation(btn) {
    var s = currentSlide();
    var style = btn.dataset.style;
    if (style === 'blink') {
      var pi = parseInt(btn.dataset.photo || '0', 10);
      if (!s.photos[pi]) { setStatus('먼저 사진을 넣어 주세요', true); return; }
      s.photos[pi].blink = true;
      renderEditor(); renderPreview(); renderList();
      setStatus('사진에 부드러운 깜빡임을 넣었습니다');
      return;
    }
    var name = btn.dataset.anchor;
    var a = name ? state.anchors[name] : null;
    var count = (s.items || []).length || 3;
    if (!a) {
      a = { x: 11.4, y: 1.35, w: 1.2, h: 0.8, bg: state.theme.bg };
    }
    var g = { style: style, bg: a.bg, value: a.value, track: a.track, count: count, label: name || '' };
    if (style === 'seq') {
      g.w = Math.max(1.8, Math.min(4.2, a.w - 0.3)); g.h = 0.52;
      g.x = a.x + (a.w - g.w) / 2; g.y = a.y + a.h - 0.95;
      if (g.y < 0.3) g.y = a.y + 0.3;
    } else if (style === 'checkseq') {
      g.w = 0.8; g.h = Math.max(1.1, Math.min(2.6, a.h - 0.2));
      g.x = Math.max(0.2, a.x - 0.12); g.y = a.y + 0.12;
    } else if (style === 'spotlight') {
      g.w = Math.min(1.3, a.w); g.h = g.w;
      g.x = a.x + (a.w - g.w) / 2; g.y = a.y + (a.h - g.h) / 2;
    } else if (style === 'gauge') {
      g.w = a.w; g.h = a.h; g.x = a.x; g.y = a.y;
    } else if (style === 'shimmer' && a.w > 4) {
      g.w = a.w; g.h = a.h; g.x = a.x; g.y = a.y;
    } else {
      g.w = Math.min(0.54, a.w); g.h = g.w;
      g.x = a.x + a.w - g.w - 0.16; g.y = a.y + 0.16;
    }
    addGif(g);
  }

  /* 미리보기 위 구역 호버 → 색 강조 + 클릭으로 움직임 넣기 */
  var HS_NAMES = { banner: '＋ 결론 배너 움직임', card1: '＋ 카드 1 움직임', card2: '＋ 카드 2 움직임',
    card3: '＋ 카드 3 움직임', card4: '＋ 카드 4 움직임', donut1: '＋ 도넛 1 채워짐', donut2: '＋ 도넛 2 채워짐',
    donut3: '＋ 도넛 3 채워짐', timeline: '＋ 타임라인 움직임', summary: '＋ 요약 박스 펄스',
    photo1: '＋ 사진 깜빡임', photo2: '＋ 사진 2 깜빡임', badge: '＋ 배지 펄스' };
  var HS_STYLE = { banner: 'shimmer', card1: 'sparkle', card2: 'sparkle', card3: 'sparkle', card4: 'sparkle',
    donut1: 'gauge', donut2: 'gauge', donut3: 'gauge', timeline: 'flow', summary: 'pulse', badge: 'pulse' };

  function buildHotspots(frame, canvas) {
    var pct = (canvas.clientWidth || 1280) / 13.333;
    Object.keys(state.anchors || {}).forEach(function (key) {
      if (/cardbox/.test(key)) return;
      var a = state.anchors[key];
      if (!a || a.w <= 0 || a.h <= 0) return;
      var b = document.createElement('button');
      b.type = 'button';
      b.className = 'hotspot' + (/photo/.test(key) ? ' ph' : '') + (/donut/.test(key) ? ' circle' : '');
      b.style.left = (a.x * 96 / 1280 * 100) + '%';
      b.style.top = (a.y * 96 / 720 * 100) + '%';
      b.style.width = (a.w * 96 / 1280 * 100) + '%';
      b.style.height = (a.h * 96 / 720 * 100) + '%';
      b.dataset.anchor = key;
      var tag = document.createElement('span');
      tag.className = 'hs-tag';
      tag.textContent = HS_NAMES[key] || '＋ 움직임';
      b.appendChild(tag);
      if (/photo/.test(key)) {
        var pp = currentSlide().photos[a.photo || 0];
        if (pp && pp.blink) tag.textContent = '✓ 사진 깜빡임 (끄기)';
      }
      b.addEventListener('click', function (e) {
        e.stopPropagation();
        if (state.pickGif) { addGifAt(a.x + 0.2, a.y + 0.2); return; }
        if (/photo/.test(key)) {
          var p0 = currentSlide().photos[a.photo || 0];
          if (!p0) { setStatus('먼저 사진을 넣어 주세요', true); return; }
          p0.blink = !p0.blink;
          renderPreview(); renderEditor(); renderList();
          setStatus(p0.blink ? '사진에 깜빡임을 넣었습니다' : '사진 깜빡임을 껐습니다');
          return;
        }
        var btn = { dataset: { style: HS_STYLE[key] || 'pulse', anchor: key } };
        applyRecommendation(btn);
      });
      frame.appendChild(b);
    });
  }

  function pad2(n) { return (n < 10 ? '0' : '') + n; }

  /* ── 발표 모드 (F5처럼 전체화면 슬라이드쇼) ── */
  function showRender(i, animate) {
    if (!state.deck) return;
    if (i < 0 || i >= state.deck.slides.length) return;
    state.index = i;
    var frame = $('showStage');
    var built = PPTM.buildSlide(state.deck, state.deck.slides[i], i, state.deck.slides.length, state.theme);
    var tr = state.deck.transition || { type: 'fade', speed: 'med' };
    var dur = tr.speed === 'slow' ? 720 : (tr.speed === 'fast' ? 260 : 460);
    PPTM.mountSlide(frame, built, state.theme, { anim: animate ? (tr.type || 'none') : 'none', dur: dur });
    $('showPage').textContent = pad2(i + 1) + ' / ' + pad2(state.deck.slides.length);
    $('pageLabel').textContent = (i + 1) + ' / ' + state.deck.slides.length;
    if ($('showPrev')) $('showPrev').disabled = i === 0;
    if ($('showNext')) $('showNext').disabled = i >= state.deck.slides.length - 1;
  }

  function openShow() {
    if (!state.deck) return;
    $('showMode').hidden = false;
    showRender(state.index, false);
    try { if (document.documentElement.requestFullscreen) document.documentElement.requestFullscreen(); } catch (e) {}
  }

  function closeShow() {
    $('showMode').hidden = true;
    try { if (document.fullscreenElement) document.exitFullscreen(); } catch (e) {}
    renderList(); renderPreview(); renderEditor();
  }

  function showStep(d) {
    if ($('showMode').hidden) return;
    var i = state.index + d;
    if (i < 0 || i >= state.deck.slides.length) return;
    showRender(i, true);
  }

  function addOverlay(img) {
    var s = currentSlide();
    s.overlays = s.overlays || [];
    var w = 3.4;
    var ratio = (img.h || 1) / (img.w || 1) || 0.7;
    s.overlays.push({ id: 'o' + Date.now(), dataUrl: img.dataUrl, x: (13.333 - w) / 2, y: 1.6, w: w, h: w * ratio, ratio: ratio });
    renderPreview(); renderEditor(); renderList();
    setStatus('자유 사진을 얹었습니다 · 아래에서 위치·크기를 조절하세요');
  }

  /* ── 작업 폼 자동 저장 (localStorage) ── */
  var SAVE_KEY = 'odotok_ppt_form_v1';
  function deckForSave() {
    try { return JSON.stringify({ v: 1, deck: state.deck, raw: $('rawInput') ? $('rawInput').value : '', index: state.index }); }
    catch (e) { return null; }
  }
  function saveLocal() {
    if (!state.deck) return;
    var data = deckForSave();
    if (!data) return;
    try { localStorage.setItem(SAVE_KEY, data); }
    catch (e) {
      /* 사진이 커서 저장이 안 되면 사진을 뺀 사본으로 */
      try {
        var slim = JSON.parse(JSON.stringify(state.deck));
        slim.slides.forEach(function (sl) { (sl.photos || []).forEach(function (ph) { ph.dataUrl = ''; }); (sl.overlays || []).forEach(function (o) { o.dataUrl = ''; }); });
        localStorage.setItem(SAVE_KEY, JSON.stringify({ v: 1, deck: slim, raw: $('rawInput').value, index: state.index, noPhotos: true }));
      } catch (e2) {}
    }
  }
  function loadLocal() {
    try {
      var raw = localStorage.getItem(SAVE_KEY);
      if (!raw) return null;
      var o = JSON.parse(raw);
      return o && o.deck ? o : null;
    } catch (e) { return null; }
  }
  function resetLocal() {
    try { localStorage.removeItem(SAVE_KEY); } catch (e) {}
    setStatus('저장된 폼을 지웠습니다 · 예시로 다시 시작합니다');
  }

  /* ── 기본 예시 사진 (템플릿에 바로 들어가는 깔끔한 샘플) ── */
  var defaultPhotoCache = {};
  function defaultPhoto(variant) {
    var v = (variant || 0) % 4;
    if (defaultPhotoCache[v]) return JSON.parse(JSON.stringify(defaultPhotoCache[v]));
    var cv = document.createElement('canvas');
    cv.width = 1200; cv.height = 900;
    var ctx = cv.getContext('2d');
    var pal = [
      ['#E9EFF6', '#C3D4E7', '#F6F2E9', '#8FA6C2'],
      ['#EDF3EE', '#C7DDD1', '#F6EFE2', '#8FB8A4'],
      ['#F6EFE5', '#E3CEB4', '#EEF2F6', '#C2A17A'],
      ['#EEF0F5', '#D2D8E3', '#F4EAEA', '#AEB7C8']
    ][v];
    var g = ctx.createLinearGradient(0, 0, 1200, 900);
    g.addColorStop(0, pal[0]); g.addColorStop(0.55, pal[1]); g.addColorStop(1, pal[2]);
    ctx.fillStyle = g; ctx.fillRect(0, 0, 1200, 900);
    /* 부드러운 보케 */
    var dots = [[240, 210, 210, .30], [880, 300, 300, .26], [620, 700, 380, .20], [1040, 760, 240, .22], [140, 760, 260, .18]];
    dots.forEach(function (d) {
      var rg = ctx.createRadialGradient(d[0], d[1], 0, d[0], d[1], d[2]);
      rg.addColorStop(0, 'rgba(255,255,255,' + d[3] + ')');
      rg.addColorStop(1, 'rgba(255,255,255,0)');
      ctx.fillStyle = rg; ctx.beginPath(); ctx.arc(d[0], d[1], d[2], 0, Math.PI * 2); ctx.fill();
    });
    /* 바닥 면 + 얕은 그림자 */
    ctx.fillStyle = 'rgba(255,255,255,.22)';
    ctx.fillRect(0, 640, 1200, 260);
    var sg = ctx.createLinearGradient(0, 600, 0, 900);
    sg.addColorStop(0, 'rgba(40,60,90,0)'); sg.addColorStop(1, 'rgba(40,60,90,' + (v === 2 ? .16 : .10) + ')');
    ctx.fillStyle = sg; ctx.fillRect(0, 600, 1200, 300);
    /* 작은 포인트 오브제 */
    ctx.fillStyle = pal[3];
    ctx.globalAlpha = .55;
    ctx.beginPath(); ctx.ellipse(820, 630, 120, 58, -0.18, 0, Math.PI * 2); ctx.fill();
    ctx.globalAlpha = 1;
    defaultPhotoCache[v] = { dataUrl: cv.toDataURL('image/jpeg', 0.9), w: 1200, h: 900, name: '기본 사진', caption: '', sample: true };
    return JSON.parse(JSON.stringify(defaultPhotoCache[v]));
  }

  /* ── 원클릭 템플릿 ───────────────────────── */
  var TEMPLATES = [
    { id: 'cover', name: '발표 표지', desc: '제목 · 발표자 · 날짜' },
    { id: 'compare', name: '사진 + 비교 카드', desc: '사진 1 + 카드 2 + 배너' },
    { id: 'stats', name: '요약 + 도넛 3', desc: '요약 박스 + 지표 3 + 배너' },
    { id: 'timeline', name: '사진 2 + 타임라인', desc: '사진 2 + 세로 타임라인 + 상태바' },
    { id: 'photocards', name: '사진 카드 2열', desc: '연한 박스에 사진 · 굵은 제목 · 설명' },
    { id: 'flowdiag', name: '사진 + 순차 이동', desc: '사진 2 + 이동 다이어그램 + 단계' },
    { id: 'photos2', name: '사진 2장 폼', desc: '제목 · 소제목 · 더 작은 제목 + 사진 2장' },
    { id: 'photos3', name: '사진 3장 폼', desc: '제목 · 소제목 · 더 작은 제목 + 사진 3장' },
    { id: 'photos4', name: '사진 4장 폼', desc: '제목 · 소제목 · 더 작은 제목 + 2×2 사진 4장' },
    { id: 'table', name: '비교표', desc: '표 + 결론 배너' },
    { id: 'paper', name: '사이드 목차 + 학회 본문', desc: '왼쪽 목차 1~5 + 넓은 본문 + 참고문헌' },
    { id: 'blank', name: '빈 슬라이드', desc: '제목 + 본문부터 시작' },
    { id: 'thanks', name: '감사합니다', desc: '엔딩 슬라이드' }
  ];

  function templateSlide(id) {
    var s = PPTM.newSlide('bullets');
    s.autoKind = false;
    s.motion = { on: true, style: 'auto' };
    s.section = id === 'cover' ? 'PRESENTATION' : '본문';
    var today = new Date();
    var ds = today.getFullYear() + '. ' + (today.getMonth() + 1) + '. ' + today.getDate();
    if (id === 'cover') {
      s.kind = 'cover'; s.title = '발표 제목을 입력하세요';
      s.subtitle = '한 줄 부제를 입력하세요';
      s.presenter = '이름 · 소속'; s.date = ds;
    } else if (id === 'compare') {
      s.kind = 'compare'; s.title = '무엇을 비교할까요?'; s.subtitle = '두 가지 가능성을 나란히 봅니다';
      s.photos = [defaultPhoto(0)]; s.photoFit = 'cover';
      s.photos[0].caption = '사진 캡션';
      s.items = [
        { head: '왼쪽 카드 제목', body: '설명을 두 줄 정도로 적어 주세요. 핵심만 남깁니다.', tags: ['태그', '태그'], icon: '↓' },
        { head: '오른쪽 카드 제목', body: '다른 쪽 설명을 적습니다. 차이를 분명히 보여 주세요.', tags: ['태그', '태그'], icon: '!' }
      ];
      s.banner = '그래서 **이렇게 판단**합니다'; s.source = '출처를 적어 주세요';
    } else if (id === 'stats') {
      s.kind = 'stats'; s.title = '숫자로 보는 핵심'; s.subtitle = '세 가지 지표로 정리했습니다';
      s.summary = { title: '요약 제목', body: '이 지표가 무엇을 뜻하는지 두 줄로 설명합니다.', note: '미리 가 아니라, 결과를 본 뒤 판단합니다' };
      s.stats = [{ value: 100, label: '첫 번째 지표 설명' }, { value: 82, label: '두 번째 지표 설명' }, { value: 92, label: '세 번째 지표 설명' }];
      s.caption = '지표 기준을 적어 주세요';
      s.banner = '목표를 **1단계 발견**으로 정했습니다';
    } else if (id === 'timeline') {
      s.kind = 'timeline'; s.title = '경과와 판단'; s.subtitle = '시점별로 무엇이 달라졌는지 봅니다';
      s.photos = [defaultPhoto(0), defaultPhoto(1)];
      s.photos[0].caption = '사진 캡션'; s.photos[1].caption = '사진 캡션';
      s.items = [{ head: 'POD 0', body: '입실' }, { head: 'POD 1', body: '첫 변화' }, { head: 'POD 6', body: '중재' }, { head: 'POD 11!', body: '핵심 판단' }];
      s.status = { label: '환자 상태', text: '한 줄 요약을 적어 주세요' };
      s.source = '※ 원내 정보는 재가명화됨';
    } else if (id === 'photocards') {
      s.kind = 'photocards'; s.title = '사진으로 보는 핵심'; s.subtitle = '두 장면을 나란히 놓고 봅니다';
      s.photos = [defaultPhoto(0), defaultPhoto(2)];
      s.items = [
        { head: '첫 번째 장면', body: '무엇이 보이는지 한 줄로 적습니다.' },
        { head: '두 번째 장면', body: '다른 점을 한 줄로 적습니다.' }
      ];
      s.banner = '같은 기준으로 **나란히** 봅니다';
      s.source = '사진 출처를 적어 주세요';
    } else if (id === 'flowdiag') {
      s.kind = 'flowdiag'; s.title = '어떻게 바뀌었나'; s.subtitle = '순서대로 짚어 봅니다';
      s.photos = [defaultPhoto(1), defaultPhoto(3)];
      s.items = [{ head: 'D', body: '첫 단계에서 확인한 것' }, { head: 'E', body: '두 번째 단계에서 바꾼 것' }, { head: 'N', body: '세 번째 단계에서 기록한 것' }];
      s.banner = '바뀐 지점을 **기록**하는 기준을 만들었습니다';
      s.status = { label: '기준', text: '같은 자리에서 다시 확인합니다' };
    } else if (id === 'table') {
      s.kind = 'table'; s.title = '구분해서 보기'; s.subtitle = '같은 듯 다른 두 가지';
      s.table = { headers: ['구분', 'A', 'B'], rows: [['시작', '첫 번째 값', '두 번째 값'], ['경계', '첫 번째 값', '두 번째 값'], ['대응', '첫 번째 값', '두 번째 값']] };
      s.tableStyle = { preset: 'zebra', bw: 1, bc: '#DCE3ED', headBold: true, firstColBold: true };
      s.banner = '구분이 어려우면 **기록부터** 남깁니다';
    } else if (id === 'paper') {
      s.kind = 'paper'; s.title = 'IAPI의 위험 요인'; s.subtitle = '문헌 고찰로 정리합니다';
      s.section = 'REVIEW'; s.topic = '문헌 고찰';
      s.toc = ['1. 연구 배경', '2. 대상과 방법', '3. 결과', '4. 고찰', '5. 결론'];
      s.tocIndex = 0;
      s.items = [
        { head: 'IAPI는 수술 후 48~72시간 안에 흔히 발생합니다.' },
        { head: '건강한 피부에서 더 깊은 조직으로 진행되며, 체중·나이·BMI·성별이 위험에 영향을 줍니다.' },
        { head: '4시간 이상의 수술은 IAPI의 중요한 위험 요인입니다.' },
        { head: '특히 척추 수술의 복와위 자세에서 앙와위보다 취약합니다.' }
      ];
      s.refs = [
        '1. Shi C, et al. J Wound Care. 2023;32(6):351-7.',
        '2. Chen Y, et al. Int Wound J. 2024;14:41-50.',
        '3. Joyce Black. AORN News. 2020.'
      ];
      s.source = '※ 문헌은 예시입니다 · 실제 인용으로 바꿔 주세요';
    } else if (id === 'photos2' || id === 'photos3' || id === 'photos4') {
      var pn = parseInt(id.slice(-1), 10) || 2;
      s.kind = 'photogrid'; s.autoKind = false;
      s.title = '사진으로 보는 ' + pn + '장면';
      s.subtitle = '소제목 — 이 슬라이드에서 보여 줄 한 줄';
      s.subhead = '더 작은 제목 · 사진 ' + pn + '장';
      s.photos = [];
      for (var pi = 0; pi < pn; pi++) {
        var dp = defaultPhoto(pi % 4);
        dp.caption = '';
        s.photos.push(dp);
      }
      s.photoFit = 'cover';
      s.motion = { on: false, style: 'auto' };
    } else if (id === 'thanks') {
      s.kind = 'thanks'; s.title = '감사합니다'; s.subtitle = '질문은 편하게 받겠습니다';
      s.presenter = '이름 · 소속'; s.date = '';
    } else {
      s.kind = 'bullets'; s.autoKind = true; s.title = '새 슬라이드'; s.subtitle = '핵심 문장을 한 줄로';
      s.motion = { on: false, style: 'auto' };
      s.items = [{ head: '첫 번째 내용', body: '' }, { head: '두 번째 내용', body: '' }];
      s.bullets = ['첫 번째 내용', '두 번째 내용'];
    }
    PPTM.finalize(s);
    return s;
  }

  function addTemplate(id) {
    markHistory();
    var s = templateSlide(id);
    s.section = (currentSlide() && currentSlide().section) || (id === 'cover' ? 'PRESENTATION' : '본문');
    PPTM.finalize(s);
    state.deck.slides.splice(state.index + 1, 0, s);
    state.index += 1;
    state.sel = [];
    renderAll();
    setStatus('템플릿을 추가했습니다 · 글자만 바꿔 쓰세요');
  }

  function applyTemplateToCurrent(id) {
    markHistory();
    var s = currentSlide();
    var tpl = templateSlide(id);
    s.kind = tpl.kind;
    s.autoKind = tpl.autoKind;
    s.elx = {}; s.styleFx = {}; s.hide = {}; s.textFx = {};
    Object.keys(tpl).forEach(function (k) {
      if (['id', 'kind', 'autoKind', 'title', 'subtitle'].indexOf(k) >= 0) return;
      var v = s[k];
      var empty = v === undefined || v === null || v === '' || (Array.isArray(v) && !v.length);
      if (empty && tpl[k] !== undefined) s[k] = JSON.parse(JSON.stringify(tpl[k]));
    });
    PPTM.finalize(s);
    state.sel = [];
    renderAll();
    setStatus('이 슬라이드를 템플릿 폼으로 바꿨습니다 · 내용은 그대로 두었어요');
  }

  function openTpl(mode) {
    state.tplMode = mode;
    $('tplTitle').firstChild.nodeValue = mode === 'apply' ? '템플릿으로 바꾸기 ' : '슬라이드 추가 ';
    $('tplSub').textContent = mode === 'apply'
      ? '지금 슬라이드의 구성을 고른 폼으로 바꿉니다 (내용은 유지)'
      : '고른 폼이 지금 슬라이드 바로 뒤에 들어갑니다';
    renderTplGrid();
    $('tplModal').hidden = false;
  }

  function closeTpl() { $('tplModal').hidden = true; }

  function renderTplGrid() {
    var host = $('tplGrid');
    host.innerHTML = '';
    TEMPLATES.forEach(function (tp) {
      var btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'tplcard';
      btn.dataset.tpl = tp.id;
      var th = document.createElement('div');
      th.className = 'tplthumb';
      try {
        var slide = templateSlide(tp.id);
        var deck = { themeId: state.deck.themeId, org: state.deck.org, title: state.deck.title, font: state.deck.font, colors: state.deck.colors, fontScale: 1 };
        var built = PPTM.buildSlide(deck, slide, 0, 1, state.theme);
        var cv = PPTM.renderSlide(built, state.theme, { thumb: true, noGif: true });
        var scale = 0.182;
        cv.style.transform = 'scale(' + scale + ')';
        th.appendChild(cv);
      } catch (e) { /* 썸네일 실패는 무시 */ }
      var meta = document.createElement('div');
      meta.className = 'tplmeta';
      meta.innerHTML = '<b>' + esc(tp.name) + '</b><span>' + esc(tp.desc) + '</span>';
      btn.appendChild(th); btn.appendChild(meta);
      host.appendChild(btn);
    });
  }

  function chooseTpl(id) {
    closeTpl();
    if (state.tplMode === 'apply') applyTemplateToCurrent(id);
    else addTemplate(id);
  }

  /* ── 선택 · 이동 · 크기 · 회전 · 정렬 ─────── */
  function builtEl(id) { return state.built && state.built.elements[id]; }
  function selEls() { return (state.sel || []).map(builtEl).filter(Boolean); }
  function cgroupOf(el) {
    if (!el) return null;
    var s = currentSlide();
    var gs = s.cgroups || [];
    for (var i = 0; i < gs.length; i++) {
      if (gs[i].members.indexOf(el.id) >= 0) return gs[i];
    }
    return null;
  }
  function groupOf(el) {
    if (!el) return [];
    var cg = cgroupOf(el);
    if (cg) return cg.members.map(builtEl).filter(Boolean);
    if (!el.group || !state.built) return [el];
    var out = state.built.elements.filter(function (m) { return m.group === el.group; });
    return out.length ? out : [el];
  }
  function pickOf(el) {
    if (!el) return null;
    var cg = cgroupOf(el);
    if (cg) return builtEl(cg.main) || el;
    return el.group ? (builtEl(el.groupMain) || el) : el;
  }
  function textsForSel() {
    var out = [];
    selEls().forEach(function (e) {
      groupOf(e).forEach(function (m) { if (m.t === 'text' && out.indexOf(m) < 0) out.push(m); });
    });
    return out;
  }
  function totalRects() {
    var rects = [];
    selEls().forEach(function (e) {
      groupOf(e).forEach(function (m) {
        if (!rects.some(function (r) { return r.id === m.id; })) {
          rects.push({ id: m.id, x: m.x, y: m.y, w: m.w, h: m.h, rot: m.rot || 0 });
        }
      });
    });
    return rects;
  }
  function pxPerIn() { return (($('previewFrame').clientWidth || 800) / 13.333); }
  function clamp(v, a, b) { return Math.max(a, Math.min(b, v)); }
  function freeById(id) {
    var s = currentSlide();
    return (s.free || []).filter(function (f) { return f.id === id; })[0];
  }
  function slideEl(id) {
    var frame = $('previewFrame');
    return frame ? frame.querySelector('[data-el="' + id + '"]') : null;
  }

  function badgeAt(x, y) {
    var b = PPTM.GEO && PPTM.GEO.badge;
    if (!b) return 0;
    for (var i = 0; i < 5; i++) {
      var bx = b.x + i * b.pitch;
      if (x >= bx - 0.02 && x <= bx + b.size + 0.02 && y >= b.y - 0.02 && y <= b.y + b.size + 0.02) return i + 1;
    }
    return 0;
  }

  function freeSpot(w, h) {
    var s = currentSlide();
    var n = (s.free || []).length % 6;
    return {
      x: clamp(0.7 + (n % 3) * 4.05, 0.2, Math.max(0.2, 13.333 - w - 0.2)),
      y: clamp(1.35 + Math.floor(n / 3) * 2.95, 0.2, Math.max(0.2, 7.5 - h - 0.2))
    };
  }

  function normHex(c) {
    var h = String(c || '#000000');
    if (/^#[0-9a-fA-F]{6}$/.test(h)) return h;
    if (/^#[0-9a-fA-F]{3}$/.test(h)) return '#' + h[1] + h[1] + h[2] + h[2] + h[3] + h[3];
    return '#1B3668';
  }

  function shapeColorOf(el) {
    var s = currentSlide();
    var fx = (s.styleFx || {})[el.id] || {};
    if (fx.color) return fx.color;
    if (fx.fill) return fx.fill;
    if (el.t === 'line' || el.t === 'arrow') return el.color || state.theme.point;
    if (el.line && (!el.fill || el.fill.transparency === 100)) return el.line;
    return (el.fill && el.fill.color) || (el.line) || state.theme.accent;
  }

  function applyShapeStyle(key, val) {
    var els = selEls();
    if (!els.length) return;
    markHistorySoon();
    var s = currentSlide();
    s.styleFx = s.styleFx || {};
    els.forEach(function (el) {
      if (['rect', 'ellipse', 'line', 'arrow', 'card', 'badge', 'freeform'].indexOf(el.t) < 0) return;
      var fx = s.styleFx[el.id] = s.styleFx[el.id] || {};
      var isLine = (el.t === 'line' || el.t === 'freeform' || el.t === 'arrow');
      if (key === 'linecolor') {
        if (isLine) fx.color = val; else { fx.line = val; fx.lineNone = false; }
      } else if (key === 'fillcolor') {
        fx.fill = val;
        if (fx.fillTrans === undefined || fx.fillTrans >= 100) fx.fillTrans = 0;
      } else if (key === 'fillmode') {
        if (val === 'none') fx.fillTrans = 100;
        else if (val === 'soft') fx.fillTrans = 55;
        else fx.fillTrans = 0;
      } else if (key === 'dash') {
        if (val === 'none') { fx.dash = 'none'; fx.lineNone = true; }
        else { fx.dash = val; fx.lineNone = false; }
      } else if (key === 'flipx') { fx.flipX = !fx.flipX; }
      else if (key === 'flipy') { fx.flipY = !fx.flipY; }
      else if (key === 'round') { fx.roundRatio = Number(val) || 0; }
      else if (key === 'lw') {
        fx.lw = parseFloat(val) || 1;
      } else if (key === 'textcolor') {
        groupOf(el).forEach(function (m) {
          if (m.t !== 'text') return;
          var tfx = s.styleFx[m.id] = s.styleFx[m.id] || {};
          tfx.color = val;
        });
      }
    });
    renderPreview(); renderList(); scheduleSave();
  }

  function applyPickedColor(kind, hex) {
    if (!hex) return;
    if (kind === 'line') applyShapeStyle('linecolor', hex);
    else if (kind === 'fill') { applyShapeStyle('fillcolor', hex); applyShapeStyle('fillmode', 'solid'); }
    else if (kind === 'text') applyShapeStyle('textcolor', hex);
    state.eyedropper = null;
    setStatus('색을 뽑았습니다 · ' + hex);
  }

  function pickColor(kind) {
    if (window.EyeDropper) {
      try {
        var ed = new window.EyeDropper();
        ed.open().then(function (r) { applyPickedColor(kind, r.sRGBHex); }).catch(function () {});
        return;
      } catch (e) {}
    }
    state.eyedropper = kind;
    setStatus('미리보기에서 색을 뽑을 곳을 클릭하세요');
  }

  function rgb2hex(c) {
    return '#' + [c[0], c[1], c[2]].map(function (v) {
      return ('0' + Math.max(0, Math.min(255, v)).toString(16)).slice(-2);
    }).join('').toUpperCase();
  }

  function sampleAt(clientX, clientY) {
    var frame = $('previewFrame');
    var r = frame.getBoundingClientRect();
    var kind = state.eyedropper;
    if (!window.html2canvas) { state.eyedropper = null; return; }
    window.html2canvas(frame, { scale: 1, backgroundColor: null, logging: false }).then(function (cv) {
      var x = Math.round((clientX - r.left) / r.width * cv.width);
      var y = Math.round((clientY - r.top) / r.height * cv.height);
      try {
        var px = cv.getContext('2d').getImageData(Math.max(0, Math.min(cv.width - 1, x)), Math.max(0, Math.min(cv.height - 1, y)), 1, 1).data;
        applyPickedColor(kind, rgb2hex(px));
      } catch (e) { setStatus('색을 읽지 못했습니다', true); }
    });
  }

  function makeBlinkGif() {
    if (!selEls().length && !(state.fxTarget && state.fxTarget.index === state.index)) {
      setStatus('먼저 도형을 선택하세요', true); return;
    }
    var t = $('fxText');
    if (t) t.value = '부드럽게 깜빡';
    makeEffectGif('blink');
  }

  function textFxFor(id, create) {
    var s = currentSlide();
    s.textFx = s.textFx || {};
    if (create) s.textFx[id] = s.textFx[id] || {};
    return s.textFx[id];
  }

  function clearSel() {
    if (state.sel && state.sel.length) state.fxTarget = { ids: state.sel.slice(), index: state.index };
    state.sel = [];
    var lay = $('selLayer');
    if (lay) lay.innerHTML = '';
    updateEditBar();
  }

  function selectEl(id, add) {
    if (add) {
      var i = state.sel.indexOf(id);
      if (i >= 0) state.sel.splice(i, 1); else state.sel.push(id);
    } else {
      state.sel = [id];
    }
    renderSelection();
  }

  function renderSelection() {
    var layer = $('selLayer');
    if (!layer) return;
    layer.innerHTML = '';
    var els = selEls();
    if (!els.length) { updateEditBar(); return; }
    var K = pxPerIn();
    els.forEach(function (el) {
      var b = document.createElement('div');
      b.className = 'selbox' + (els.length > 1 ? ' multi' : '');
      b.style.left = (el.x * K) + 'px';
      b.style.top = (el.y * K) + 'px';
      b.style.width = Math.max(4, el.w * K) + 'px';
      b.style.height = Math.max(4, el.h * K) + 'px';
      if (el.rot) b.style.transform = 'rotate(' + el.rot + 'deg)';
      b.dataset.el = el.id;
      ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'].forEach(function (dir) {
        var h = document.createElement('i');
        h.className = 'hs hs-' + dir;
        h.dataset.dir = dir;
        h.dataset.el = el.id;
        b.appendChild(h);
      });
      var rh = document.createElement('i');
      rh.className = 'hs hs-rot';
      rh.dataset.rot = '1';
      rh.dataset.el = el.id;
      b.appendChild(rh);
      var tag = document.createElement('span');
      tag.className = 'sel-tag';
      tag.textContent = el.name || ({ text: '글자', image: '사진', card: '카드' }[el.t]) || '요소';
      tag.style.top = el.rot ? '-20px' : '-20px';
      b.appendChild(tag);
      layer.appendChild(b);
    });
    if (els.length > 1) {
      var x0 = Math.min.apply(null, els.map(function (e) { return e.x; }));
      var y0 = Math.min.apply(null, els.map(function (e) { return e.y; }));
      var x1 = Math.max.apply(null, els.map(function (e) { return e.x + e.w; }));
      var y1 = Math.max.apply(null, els.map(function (e) { return e.y + e.h; }));
      var g = document.createElement('div');
      g.className = 'selgroup';
      g.style.left = (x0 * K - 4) + 'px';
      g.style.top = (y0 * K - 4) + 'px';
      g.style.width = ((x1 - x0) * K + 8) + 'px';
      g.style.height = ((y1 - y0) * K + 8) + 'px';
      layer.appendChild(g);
    }
    updateEditBar();
  }

  function updateEditBar() {
    var bar = $('editBar');
    if (!bar) return;
    var els = selEls();
    var texts = textsForSel();
    bar.querySelectorAll('[data-fmt]').forEach(function (b) { b.disabled = !texts.length; });
    bar.querySelectorAll('[data-align]').forEach(function (b) { b.disabled = !texts.length; });
    ['centerx', 'centery'].forEach(function (k) {
      var b = bar.querySelector('[data-selact="' + k + '"]'); if (b) b.disabled = !els.length;
    });
    ['mcenter', 'distribute', 'mtop'].forEach(function (k) {
      var b = bar.querySelector('[data-selact="' + k + '"]'); if (b) b.disabled = els.length < 2;
    });
    var edit = $('ebEdit'); if (edit) edit.disabled = texts.length !== 1;
    var del = bar.querySelector('[data-selact="delEl"]'); if (del) del.disabled = !els.length;
    var cp = bar.querySelector('[data-selact="copy"]'); if (cp) cp.disabled = !els.length;
    var pst = bar.querySelector('[data-selact="paste"]'); if (pst) pst.disabled = !(state.clipboard && state.clipboard.items.length);
    var grp = bar.querySelector('[data-selact="group"]'); if (grp) grp.disabled = els.length < 2;
    var ug = bar.querySelector('[data-selact="ungroup"]');
    if (ug) ug.disabled = !(els.length && cgroupOf(els[0]));
    var photo = $('ebPhoto');
    if (photo) photo.disabled = !(els.length === 1 && (els[0].photoIdx !== undefined || (els[0].free && /image|gif/.test(els[0].t))));
    var saveOrig = $('ebSaveOrig');
    if (saveOrig) saveOrig.disabled = !els.some(function (e) { return !!e.src || e.photoIdx !== undefined; });
    var fx = texts.length === 1 ? (textFxFor(texts[0].id, false) || {}) : {};
    ['b', 'i', 'u', 'hl'].forEach(function (k) {
      var b = bar.querySelector('[data-fmt="' + k + '"]');
      if (b) b.classList.toggle('on', !!fx[k]);
    });
    bar.querySelectorAll('[data-align]').forEach(function (b) {
      b.classList.toggle('on', texts.length === 1 && (fx.align || 'left') === b.dataset.align);
    });
    var ratio = $('ebRatio'); if (ratio) ratio.classList.toggle('on', !!state.keepRatio);
    var el0 = els.length === 1 ? els[0] : null;
    var shapeable = !!(el0 && ['rect', 'ellipse', 'line', 'arrow', 'card', 'badge', 'freeform'].indexOf(el0.t) >= 0);
    var sb = $('ebShape');
    if (sb) {
      sb.dataset.off = shapeable ? '0' : '1';
      sb.querySelectorAll('input,select,button').forEach(function (i) { i.disabled = !shapeable; });
      if (shapeable) {
        var sfx = (currentSlide().styleFx || {})[el0.id] || {};
        var isLine = (el0.t === 'line' || el0.t === 'freeform' || el0.t === 'arrow');
        var lineCol = sfx.line || el0.color || el0.line || (el0.fill && el0.fill.color) || state.theme.accent;
        $('shapeLine').value = normHex(lineCol);
        var fillCol = sfx.fill || (el0.fill && (el0.fill.color || el0.fill)) || state.theme.surface;
        $('shapeFillColor').value = normHex(fillCol);
        var tr = sfx.fillTrans !== undefined ? sfx.fillTrans : (el0.fill && el0.fill.transparency) || 0;
        $('shapeFillMode').value = tr >= 100 ? 'none' : (tr > 0 ? 'soft' : 'solid');
        var lwNow = sfx.lw !== undefined ? sfx.lw : (el0.lw || 1);
        var lwSel = $('shapeLw');
        if (!Array.prototype.some.call(lwSel.options, function (o) { return Number(o.value) === Number(lwNow); })) {
          var o = document.createElement('option'); o.value = String(lwNow); o.textContent = lwNow + 'pt'; lwSel.appendChild(o);
        }
        lwSel.value = String(lwNow);
        var dashNow = sfx.lineNone ? 'none' : (sfx.dash || el0.dash || (el0.line || isLine ? 'solid' : 'none'));
        if (['solid', 'dash', 'sysDot', 'none'].indexOf(dashNow) < 0) dashNow = 'solid';
        $('shapeDash').value = dashNow;
        if ($('shapeRound')) {
          var rrNow = sfx.roundRatio !== undefined ? sfx.roundRatio : (el0.round && el0.t === 'rect' ? Math.round(el0.round / (Math.min(el0.w, el0.h) / 2) * 100) : 0);
          $('shapeRound').value = String(Math.max(0, Math.min(50, rrNow)));
          $('shapeRound').disabled = (el0.t === 'line' || el0.t === 'freeform' || el0.t === 'arrow');
        }
        $('shapeFillMode').disabled = isLine;
        $('shapeFillColor').disabled = isLine;
        $('eyeFill').disabled = isLine;
        var stEl = $('shapeText');
        if (stEl) {
          var textsIn = groupOf(el0).filter(function (m) { return m.t === 'text'; });
          stEl.disabled = !textsIn.length;
          $('eyeText').disabled = !textsIn.length;
          if (textsIn.length) {
            var r0 = textsIn[0].paras[0] && textsIn[0].paras[0].runs[0];
            stEl.value = normHex((r0 && r0.color) || state.theme.text);
          }
        }
      }
    }
    var hint = $('ebHint');
    if (hint) {
      hint.textContent = !els.length
        ? '슬라이드에서 요소를 클릭 → 이동·크기·회전 · 더블클릭하면 글자 수정'
        : (els.length > 1
          ? els.length + '개 선택 · [묶어 가운데] [좌우 간격 균등] [윗줄 맞추기]'
          : (els[0].name || '요소') + ' 선택 · 끌어서 이동 · 모서리로 크기 · 위 동그라미로 회전');
    }
  }

  function updateCtx() {
    var m = $('ctxMenu');
    if (!m) return;
    var n = state.sel.length;
    var cg = n ? cgroupOf(selEls()[0]) : null;
    var set = function (k, on) { var b = m.querySelector('[data-ctx="' + k + '"]'); if (b) b.disabled = !on; };
    set('copy', n > 0);
    set('paste', !!(state.clipboard && state.clipboard.items.length));
    set('group', n > 1);
    set('ungroup', !!cg);
    set('delete', n > 0);
  }

  function setGeom(id, r) {
    var el = builtEl(id);
    if (!el) return;
    var s = currentSlide();
    var isLine = el.t === 'line';
    r.w = isLine ? Math.max(0, r.w) : Math.max(0.12, r.w);
    r.h = isLine ? Math.max(0, r.h) : Math.max(0.12, r.h);
    r.x = clamp(r.x, -r.w * 0.6, 13.333 - r.w * 0.4);
    r.y = clamp(r.y, -r.h * 0.6, 7.5 - r.h * 0.4);
    if (el.fxId) {
      var fg = (currentSlide().fxGifs || []).filter(function (g) { return g.id === el.fxId; })[0];
      if (fg) { fg.x = r.x; fg.y = r.y; fg.w = r.w; fg.h = r.h; }
    } else if (el.free) {
      var f = freeById(el.freeId);
      if (!f) return;
      f.x = r.x; f.y = r.y; f.w = r.w; f.h = r.h; f.rot = r.rot || 0;
    } else {
      s.elx = s.elx || {};
      s.elx[id] = { cx: r.x + r.w / 2, cy: r.y + r.h / 2, w: r.w, h: r.h, rot: r.rot || 0 };
    }
    el.x = r.x; el.y = r.y; el.w = r.w; el.h = r.h; el.rot = r.rot || 0;
  }

  function showGuides(vx, hy) {
    var layer = $('selLayer');
    if (!layer) return;
    layer.querySelectorAll('.guide').forEach(function (g) { g.remove(); });
    var K = pxPerIn();
    if (vx !== null && vx !== undefined) {
      var v = document.createElement('div');
      v.className = 'guide v';
      v.style.left = (vx * K) + 'px';
      layer.appendChild(v);
    }
    if (hy !== null && hy !== undefined) {
      var h = document.createElement('div');
      h.className = 'guide h';
      h.style.top = (hy * K) + 'px';
      layer.appendChild(h);
    }
  }

  function startGesture(e, el, mode, dir) {
    markHistory();
    var K = pxPerIn();
    state.gesture = {
      mode: mode, id: el.id, dir: dir || '', moved: false,
      sx: e.clientX, sy: e.clientY,
      items: (function () {
        var out = [];
        var base = (state.sel.length > 1 ? selEls() : [el]);
        base.forEach(function (b) {
          groupOf(b).forEach(function (it) {
            if (!out.some(function (o) { return o.id === it.id; })) {
              out.push({ id: it.id, x: it.x, y: it.y, w: it.w, h: it.h, rot: it.rot || 0, node: slideEl(it.id) });
            }
          });
        });
        return out.length ? out : [{ id: el.id, x: el.x, y: el.y, w: el.w, h: el.h, rot: el.rot || 0, node: slideEl(el.id) }];
      })(),
      el: { x: el.x, y: el.y, w: el.w, h: el.h, rot: el.rot || 0 },
      K: K
    };
    window.addEventListener('pointermove', onGestureMove);
    window.addEventListener('pointerup', onGestureUp);
  }

  function onGestureMove(e) {
    var g = state.gesture;
    if (!g) return;
    var K = g.K;
    var dx = (e.clientX - g.sx) / K;
    var dy = (e.clientY - g.sy) / K;
    if (!g.moved && Math.abs(dx) * K < 3 && Math.abs(dy) * K < 3) return;
    g.moved = true;
    if (g.mode === 'move') {
      var p = g.items[0];
      var cx = p.x + p.w / 2 + dx, cy = p.y + p.h / 2 + dy;
      var vx = null, hy = null;
      if (Math.abs(cx - 6.6665) < 0.14) { dx += 6.6665 - cx; vx = 6.6665; }
      if (Math.abs(cy - 3.75) < 0.14) { dy += 3.75 - cy; hy = 3.75; }
      g.items.forEach(function (it) {
        var nx = it.x + dx, ny = it.y + dy;
        if (it.node) { it.node.style.left = (nx * 96) + 'px'; it.node.style.top = (ny * 96) + 'px'; }
      });
      var box = $('selLayer').querySelector('.selbox[data-el="' + g.id + '"]');
      if (box) { box.style.left = ((g.el.x + dx) * K) + 'px'; box.style.top = ((g.el.y + dy) * K) + 'px'; }
      showGuides(vx, hy);
      g.delta = { dx: dx, dy: dy };
    } else if (g.mode === 'resize') {
      var b = g.el, dir = g.dir;
      var nx = b.x, ny = b.y, nw = b.w, nh = b.h;
      if (dir.indexOf('e') >= 0) nw = Math.max(0.2, b.w + dx);
      if (dir.indexOf('s') >= 0) nh = Math.max(0.2, b.h + dy);
      if (dir.indexOf('w') >= 0) { nw = Math.max(0.2, b.w - dx); nx = b.x + (b.w - nw); }
      if (dir.indexOf('n') >= 0) { nh = Math.max(0.2, b.h - dy); ny = b.y + (b.h - nh); }
      var ratioOn = (dir.length === 2) && (e.shiftKey ? !state.keepRatio : state.keepRatio);
      if (ratioOn && b.w > 0 && b.h > 0) {
        var ratio = b.w / b.h;
        if (Math.abs(nw - b.w) > Math.abs(nh - b.h)) nh = nw / ratio;
        else nw = nh * ratio;
      }
      var fx = nw / (b.w || 1), fy = nh / (b.h || 1);
      g.rects = g.items.map(function (it) {
        var rx = nx + (it.x - b.x) * fx, ry = ny + (it.y - b.y) * fy;
        var rw = Math.max(0.08, it.w * fx), rh = Math.max(0.08, it.h * fy);
        if (it.node) {
          it.node.style.left = (rx * 96) + 'px'; it.node.style.top = (ry * 96) + 'px';
          it.node.style.width = (rw * 96) + 'px'; it.node.style.height = (rh * 96) + 'px';
        }
        return { id: it.id, x: rx, y: ry, w: rw, h: rh, rot: it.rot };
      });
      var rb = $('selLayer').querySelector('.selbox[data-el="' + g.id + '"]');
      if (rb) {
        rb.style.left = (nx * K) + 'px'; rb.style.top = (ny * K) + 'px';
        rb.style.width = (nw * K) + 'px'; rb.style.height = (nh * K) + 'px';
      }
    } else if (g.mode === 'rotate') {
      var frame = $('previewFrame').getBoundingClientRect();
      var cx2 = frame.left + (g.el.x + g.el.w / 2) * Kpx(g);
      var cy2 = frame.top + (g.el.y + g.el.h / 2) * Kpx(g);
      var ang = Math.atan2(e.clientY - cy2, e.clientX - cx2) * 180 / Math.PI + 90;
      if (e.shiftKey) ang = Math.round(ang / 15) * 15;
      else ang = Math.round(ang);
      g.rot = ang;
      var rnode = g.items[0].node;
      if (rnode) rnode.style.transform = 'rotate(' + ang + 'deg)';
      var rbox = $('selLayer').querySelector('.selbox[data-el="' + g.id + '"]');
      if (rbox) rbox.style.transform = 'rotate(' + ang + 'deg)';
    }
  }
  function Kpx(g) { return (($('previewFrame').clientWidth || 800) / 13.333) * 96 / 96; }

  function onGestureUp() {
    var g = state.gesture;
    window.removeEventListener('pointermove', onGestureMove);
    window.removeEventListener('pointerup', onGestureUp);
    state.gesture = null;
    if (!g) return;
    showGuides(null, null);
    if (!g.moved) return;
    if (g.mode === 'move' && g.delta) {
      g.items.forEach(function (it) {
        setGeom(it.id, { x: it.x + g.delta.dx, y: it.y + g.delta.dy, w: it.w, h: it.h, rot: it.rot });
      });
    } else if (g.mode === 'resize' && g.rects) {
      commitMany(g.rects, true);
    } else if (g.mode === 'rotate') {
      var it0 = g.items[0];
      setGeom(g.id, { x: it0.x, y: it0.y, w: it0.w, h: it0.h, rot: g.rot || 0 });
    }
    renderPreview();
    renderList();
    renderEditor();
    scheduleSave();
  }

  function commitMany(rects) {
    rects.forEach(function (r) { setGeom(r.id, r); });
    renderPreview(); renderList(); renderEditor(); scheduleSave();
  }

  function alignSel(kind) {
    var els = selEls();
    if (!els.length) return;
    var mains = els.map(function (e) { return { id: e.id, x: e.x, y: e.y, w: e.w, h: e.h }; });
    var moves = mains.map(function (r) { return { id: r.id, dx: 0, dy: 0 }; });
    if (kind === 'centerx') {
      mains.forEach(function (r, i) { moves[i].dx = (13.333 - r.w) / 2 - r.x; });
    } else if (kind === 'centery') {
      mains.forEach(function (r, i) { moves[i].dy = (7.5 - r.h) / 2 - r.y; });
    } else if (kind === 'mcenter') {
      var x0 = Math.min.apply(null, mains.map(function (r) { return r.x; }));
      var x1 = Math.max.apply(null, mains.map(function (r) { return r.x + r.w; }));
      var y0 = Math.min.apply(null, mains.map(function (r) { return r.y; }));
      var y1 = Math.max.apply(null, mains.map(function (r) { return r.y + r.h; }));
      var dx = (13.333 - (x1 - x0)) / 2 - x0;
      var dy = (7.5 - (y1 - y0)) / 2 - y0;
      moves.forEach(function (m) { m.dx = dx; m.dy = dy; });
    } else if (kind === 'mtop') {
      var minY = Math.min.apply(null, mains.map(function (r) { return r.y; }));
      mains.forEach(function (r, i) { moves[i].dy = minY - r.y; });
    } else if (kind === 'distribute') {
      if (mains.length < 3) { setStatus('3개 이상 선택하면 간격을 균등하게 맞춥니다', true); return; }
      var order = mains.slice().sort(function (a, b) { return a.x - b.x; });
      var left = order[0].x;
      var right = order[order.length - 1].x + order[order.length - 1].w;
      var sumW = order.reduce(function (n, r) { return n + r.w; }, 0);
      var gap = (right - left - sumW) / (order.length - 1);
      var cur = left;
      order.forEach(function (r) {
        var mv = moves.filter(function (m) { return m.id === r.id; })[0];
        if (mv) mv.dx = cur - r.x;
        cur += r.w + gap;
      });
    }
    moves.forEach(function (mv) {
      if (!mv.dx && !mv.dy) return;
      var el = builtEl(mv.id);
      if (!el) return;
      groupOf(el).forEach(function (m) {
        setGeom(m.id, { x: m.x + mv.dx, y: m.y + mv.dy, w: m.w, h: m.h, rot: m.rot || 0 });
      });
    });
    renderPreview(); renderList(); renderEditor(); scheduleSave();
    setStatus(kind === 'distribute' ? '좌우 간격을 균등하게 맞췄습니다' : '정렬했습니다');
  }

  function applyFmt(key) {
    var texts = textsForSel();
    if (!texts.length) { setStatus('먼저 글자를 클릭해 선택하세요', true); return; }
    texts.forEach(function (el) {
      var fx = textFxFor(el.id, true);
      if (key === 'b') fx.b = !fx.b;
      else if (key === 'i') fx.i = !fx.i;
      else if (key === 'u') fx.u = !fx.u;
      else if (key === 'plus') fx.size = clamp((fx.size || 1) * 1.08, 0.7, 2.6);
      else if (key === 'minus') fx.size = clamp((fx.size || 1) / 1.08, 0.7, 2.6);
      else if (key === 'hl') fx.hl = fx.hl ? null : '#FFE98A';
    });
    markHistory(); renderPreview(); renderList(); scheduleSave();
  }

  function applyAlign(a) {
    var texts = textsForSel();
    if (!texts.length) { setStatus('먼저 글자를 클릭해 선택하세요', true); return; }
    texts.forEach(function (el) { textFxFor(el.id, true).align = a; });
    markHistory(); renderPreview(); renderList(); scheduleSave();
  }

  /* ── 미리보기에서 바로 글자 수정 ───────────── */
  function getField(path) {
    var s = currentSlide();
    if (path === 'deck.org') return state.deck.org || '';
    if (path === 'deck.title') return state.deck.title || '';
    if (path.indexOf('item.') === 0) {
      var p = path.split('.'); var it = (s.items || [])[parseInt(p[1], 10)] || {};
      return it[p[2]] || '';
    }
    if (path.indexOf('photo.') === 0) {
      var pp = path.split('.'); var ph = (s.photos || [])[parseInt(pp[1], 10)] || {};
      return ph[pp[2]] || '';
    }
    if (path.indexOf('stat.') === 0) {
      var sp = path.split('.'); var st = (s.stats || [])[parseInt(sp[1], 10)] || {};
      return sp[2] === 'label' ? (st.label || '') : String(st.value === undefined ? '' : st.value);
    }
    if (path.indexOf('summary.') === 0) return (s.summary || {})[path.split('.')[1]] || '';
    if (path.indexOf('status.') === 0) return (s.status || {})[path.split('.')[1]] || '';
    if (path.indexOf('table.h') === 0) {
      var hi = parseInt(path.slice(7), 10);
      return s.table && s.table.headers ? (s.table.headers[hi] || '') : '';
    }
    if (/^table\.r\d+c\d+$/.test(path)) {
      var m = path.match(/^table\.r(\d+)c(\d+)$/);
      if (!s.table || !s.table.rows) return '';
      var row = s.table.rows[parseInt(m[1], 10)] || [];
      return row[parseInt(m[2], 10)] || '';
    }
    if (path.indexOf('free.') === 0) {
      var fp = path.split('.'); var f = freeById(fp[1]);
      return f ? (f.text || '') : '';
    }
    if (path.indexOf('spec.') === 0) {
      var sp0 = path.split('.');
      var it0 = (s.spec || [])[parseInt(sp0[1], 10)];
      return it0 && it0.runs ? it0.runs.map(function (r) { return r[0]; }).join('') : '';
    }
    return s[path] || '';
  }

  function setField(path, val) {
    markHistorySoon();
    var s = currentSlide();
    val = String(val === undefined || val === null ? '' : val).replace(/\s+$/, '');
    if (path === 'deck.org') {
      state.deck.org = val;
      if ($('deckOrg')) $('deckOrg').value = val;
    } else if (path === 'deck.title') {
      state.deck.title = val;
    } else if (path.indexOf('item.') === 0) {
      var p = path.split('.'); var i = parseInt(p[1], 10);
      s.items = s.items || [];
      s.items[i] = s.items[i] || { head: '', body: '' };
      s.items[i][p[2]] = val;
      if (s.autoKind) s.kind = PPTM.inferKind(s);
      PPTM.finalize(s);
    } else if (path.indexOf('photo.') === 0) {
      var pp = path.split('.'); var ph = (s.photos || [])[parseInt(pp[1], 10)];
      if (ph) ph[pp[2]] = val;
    } else if (path.indexOf('stat.') === 0) {
      var sp = path.split('.'); var st = (s.stats || [])[parseInt(sp[1], 10)];
      if (st) st.label = val;
    } else if (path.indexOf('summary.') === 0) {
      s.summary = s.summary || { title: '', body: '', note: '' };
      s.summary[path.split('.')[1]] = val;
    } else if (path.indexOf('status.') === 0) {
      s.status = s.status || { label: '상태', text: '' };
      s.status[path.split('.')[1]] = val;
    } else if (path.indexOf('table.h') === 0) {
      if (s.table && s.table.headers) s.table.headers[parseInt(path.slice(7), 10)] = val;
    } else if (/^table\.r\d+c\d+$/.test(path)) {
      var m = path.match(/^table\.r(\d+)c(\d+)$/);
      if (s.table && s.table.rows) {
        var row = s.table.rows[parseInt(m[1], 10)];
        if (row) row[parseInt(m[2], 10)] = val;
      }
    } else if (path.indexOf('free.') === 0) {
      var fp = path.split('.'); var f = freeById(fp[1]);
      if (f) f.text = val;
    } else if (path.indexOf('spec.') === 0) {
      var sp = path.split('.');
      var it = (s.spec || [])[parseInt(sp[1], 10)];
      if (it && it.runs && it.runs.length) {
        var fr = it.runs[0];
        it.runs = [[val, fr[1], !!fr[2], fr[3]]];
      }
    } else {
      s[path] = val;
      if (path === 'title' && state.index === 0) state.deck.title = val;
    }
    renderPreview(); renderList();
    if ($('inlineEdit').hidden) renderEditor();
    scheduleSave();
  }

  function openInline(field, x, y, w, h, fontSize, fontWeight) {
    var ed = $('inlineEdit'), ta = $('inlineInput');
    ed.hidden = false;
    ed.style.left = Math.max(0, x) + 'px';
    ed.style.top = Math.max(0, y) + 'px';
    ed.style.width = Math.max(180, w) + 'px';
    ed.style.height = Math.max(46, h) + 'px';
    ta.style.fontSize = Math.max(11, fontSize) + 'px';
    ta.style.fontWeight = fontWeight || '400';
    ta.value = getField(field);
    ta.dataset.field = field;
    setTimeout(function () { ta.focus(); ta.select(); }, 20);
  }

  function startInline(el) {
    if (!el || el.t !== 'text') return false;
    var field = el.field || (el.freeText ? 'free.' + el.freeId + '.text' : null);
    if (!field) return false;
    var K = pxPerIn();
    var r = el.paras[0] && el.paras[0].runs[0];
    openInline(field, el.x * K, el.y * K, el.w * K, el.h * K,
      ((r && r.size) || 13) * K / 72,
      (r && (r.bold || r.w >= 800)) ? '800' : '400');
    return true;
  }

  function startInlineCell(node) {
    var field = node.dataset.field;
    if (!field) return;
    var fr = $('previewFrame').getBoundingClientRect();
    var r = node.getBoundingClientRect();
    var cs = window.getComputedStyle(node);
    openInline(field, r.left - fr.left, r.top - fr.top, r.width, r.height,
      parseFloat(cs.fontSize) || 14, cs.fontWeight);
  }

  function commitInline() {
    var ed = $('inlineEdit'), ta = $('inlineInput');
    if (ed.hidden) return;
    var field = ta.dataset.field;
    ed.hidden = true;
    if (field) setField(field, ta.value);
  }

  function cancelInline() { $('inlineEdit').hidden = true; }

  /* ── 자유 요소 ───────────────────────────── */
  function addFreeElement(f) {
    markHistory();
    var s = currentSlide();
    s.free = s.free || [];
    f.id = 'f' + Date.now() + Math.floor(Math.random() * 999);
    s.free.push(f);
    state.sel = [];
    renderPreview(); renderEditor(); renderList(); scheduleSave();
    var be = (state.built.elements || []).filter(function (e) { return e.freeId === f.id; })[0];
    if (be) selectEl(be.id, false);
    setStatus((f.name || '요소') + '를 추가했습니다 · 끌어 옮기고 위 툴바에서 색·굵기를 바꾸세요');
  }

  function readVideo(file) {
    return new Promise(function (resolve, reject) {
      var fr = new FileReader();
      fr.onerror = reject;
      fr.onload = function () {
        var url = fr.result;
        var v = document.createElement('video');
        v.muted = true; v.playsInline = true; v.preload = 'auto'; v.src = url;
        var done = false;
        var finish = function (poster) {
          if (done) return;
          done = true;
          resolve({ dataUrl: url, poster: poster || '', w: v.videoWidth || 1280, h: v.videoHeight || 720, name: file.name });
        };
        v.onloadeddata = function () {
          try { v.currentTime = Math.min(0.15, (v.duration || 1) / 8); } catch (e) { finish(''); }
        };
        v.onseeked = function () {
          try {
            var cv = document.createElement('canvas');
            cv.width = v.videoWidth || 1280; cv.height = v.videoHeight || 720;
            cv.getContext('2d').drawImage(v, 0, 0, cv.width, cv.height);
            finish(cv.toDataURL('image/jpeg', 0.82));
          } catch (e) { finish(''); }
        };
        v.onerror = function () { finish(''); };
        setTimeout(function () { finish(''); }, 4000);
      };
      fr.readAsDataURL(file);
    });
  }

  function replaceSelectedPhoto() {
    var el = selEls()[0];
    if (!el) return;
    if (el.free && /image|gif/.test(el.t)) {
      state.pendingPhoto = { freeId: el.freeId };
      $('photoReplace').click();
    } else if (el.photoIdx !== undefined) {
      state.pendingPhoto = { photoIdx: el.photoIdx };
      $('photoReplace').click();
    }
  }

  /* ── 복사 · 붙여넣기 · 묶기 ─────────────────── */
  function serialFree(el) {
    if (el.free) {
      var f = freeById(el.freeId);
      return f ? JSON.parse(JSON.stringify(f)) : null;
    }
    var base = { x: el.x, y: el.y, w: el.w, h: el.h, rot: el.rot || 0 };
    if (el.t === 'image') {
      base.t = 'image'; base.src = el.src; base.fit = el.fit; base.round = el.round; base.name = '사진';
      return base;
    }
    if (el.t === 'video') {
      base.t = 'video'; base.src = el.src; base.poster = el.poster; base.name = '영상';
      return base;
    }
    if (el.t === 'card') {
      base.t = 'card'; base.title = el.title; base.body = el.body;
      base.fill = el.fill && (el.fill.color || el.fill); base.name = '연한 박스 카드';
      return base;
    }
    if (el.t === 'text') {
      var txt = el.paras.map(function (p) { return p.runs.map(function (r) { return r.text; }).join(''); }).join('\n');
      var r0 = el.paras[0] && el.paras[0].runs[0];
      base.t = 'text'; base.text = txt; base.size = (r0 && r0.size) || 14;
      base.bold = !!(r0 && (r0.bold || r0.w >= 600)); base.color = r0 && r0.color;
      base.align = (el.paras[0] && el.paras[0].align) || 'left'; base.name = '글자';
      return base;
    }
    if (el.t === 'line') {
      base.t = 'line'; base.color = el.color; base.lw = el.lw; base.dash = el.dash; base.name = '선';
      return base;
    }
    if (el.t === 'badge') {
      base.t = 'shape'; base.shape = 'badge'; base.text = el.text;
      base.fill = el.fill && (el.fill.color || el.fill); base.name = '배지';
      return base;
    }
    if (el.t === 'arrow') {
      base.t = 'shape'; base.shape = 'arrow'; base.color = el.color; base.name = '화살표';
      return base;
    }
    if (el.t === 'rect') {
      base.t = 'shape';
      base.shape = el.round ? 'round' : 'square';
      base.fill = el.fill && (el.fill.color || el.fill);
      if (el.fill && el.fill.transparency) base.transparency = el.fill.transparency;
      base.line = el.line; base.lw = el.lw; base.round = el.round; base.name = '도형';
      return base;
    }
    if (el.t === 'ellipse') {
      base.t = 'shape'; base.shape = 'ring'; base.color = el.line || (el.fill && el.fill.color);
      base.lw = el.lw || 3; base.name = '원';
      return base;
    }
    return null;
  }

  function copySelection() {
    var els = selEls();
    if (!els.length) return;
    var members = [];
    els.forEach(function (e) {
      groupOf(e).forEach(function (m) { if (!members.some(function (x) { return x.id === m.id; })) members.push(m); });
    });
    var items = [];
    members.forEach(function (m) { var f = serialFree(m); if (f) items.push(f); });
    if (!items.length) { setStatus('이 요소는 복사할 수 없어요 (표·차트는 편집 패널에서 바꿔 주세요)', true); return; }
    var x0 = Math.min.apply(null, items.map(function (f) { return f.x; }));
    var y0 = Math.min.apply(null, items.map(function (f) { return f.y; }));
    state.clipboard = { items: items, x: x0, y: y0, w: Math.max.apply(null, items.map(function (f) { return f.w; })) };
    setStatus(items.length + '개를 복사했습니다 · 다른 슬라이드에서도 붙여넣기 됩니다');
  }

  function pasteClipboard() {
    var cb = state.clipboard;
    markHistory();
    if (!cb || !cb.items.length) { setStatus('복사한 요소가 없습니다', true); return; }
    var s = currentSlide();
    s.free = s.free || [];
    var ox = 0.35, oy = 0.35;
    var ids = [];
    cb.items.forEach(function (it) {
      var f = JSON.parse(JSON.stringify(it));
      f.id = 'f' + Date.now() + Math.floor(Math.random() * 9999);
      f.x = clamp(it.x - cb.x + ox + (s.free.length % 3) * 0.05, 0, 12.9);
      f.y = clamp(it.y - cb.y + oy + (s.free.length % 3) * 0.05, 0, 7.3);
      f.name = f.name || '붙여넣은 요소';
      s.free.push(f);
      ids.push(f.id);
    });
    renderPreview();
    var builtIds = ids.map(function (fid) {
      var be = (state.built.elements || []).filter(function (e) { return e.freeId === fid; })[0];
      return be ? be.id : null;
    }).filter(function (v) { return v !== null; });
    if (builtIds.length > 1) {
      s.cgroups = s.cgroups || [];
      s.cgroups.push({ id: 'cg' + Date.now(), main: builtIds[0], members: builtIds });
      state.sel = [builtIds[0]];
    } else if (builtIds.length === 1) {
      state.sel = [builtIds[0]];
    }
    renderSelection(); renderEditor(); renderList(); scheduleSave();
    setStatus(builtIds.length + '개를 붙여넣었습니다 · 함께 끌어 옮길 수 있어요');
  }

  function groupSelection() {
    markHistory();
    var els = selEls();
    if (els.length < 2) { setStatus('두 개 이상 선택한 뒤 묶을 수 있어요', true); return; }
    var ids = [];
    els.forEach(function (e) {
      groupOf(e).forEach(function (m) { if (ids.indexOf(m.id) < 0) ids.push(m.id); });
    });
    var s = currentSlide();
    s.cgroups = s.cgroups || [];
    if (s.cgroups.some(function (g) { return g.members.join(',') === ids.join(','); })) {
      setStatus('이미 묶여 있는 요소입니다');
      return;
    }
    s.cgroups.push({ id: 'cg' + Date.now(), main: ids[0], members: ids });
    state.sel = [ids[0]];
    renderSelection(); renderEditor(); scheduleSave();
    setStatus(ids.length + '개를 한 묶음으로 묶었습니다 · 클릭하면 함께 선택됩니다');
  }

  function ungroupSelection() {
    markHistory();
    var s = currentSlide();
    var cgs = s.cgroups || [];
    var removed = 0;
    selEls().forEach(function (e) {
      var cg = cgroupOf(e);
      if (cg) { s.cgroups = s.cgroups.filter(function (g) { return g !== cg; }); removed += 1; }
    });
    if (!removed) { setStatus('해제할 묶음이 없습니다 (템플릿 기본 카드는 이미 한 덩어리예요)', true); return; }
    renderPreview(); renderSelection(); renderEditor(); scheduleSave();
    setStatus('묶음을 풀었습니다');
  }

  function deleteSelection() {
    markHistory();
    var els = selEls();
    if (!els.length) return;
    var members = [];
    els.forEach(function (e) {
      groupOf(e).forEach(function (m) { if (!members.some(function (x) { return x.id === m.id; })) members.push(m); });
    });
    var s = currentSlide();
    var n = 0;
    members.forEach(function (e) {
      if (e.fxId) { s.fxGifs = (s.fxGifs || []).filter(function (g) { return g.id !== e.fxId; }); n++; }
      else if (e.free) { s.free = (s.free || []).filter(function (f) { return f.id !== e.freeId; }); n++; }
      else { s.hide = s.hide || {}; s.hide[e.id] = true; n++; }
    });
    state.sel = [];
    renderPreview(); renderEditor(); renderList(); scheduleSave();
    if (n) setStatus(n + '개를 지웠습니다 · 편집 패널에서 되살릴 수 있어요');
  }

  /* ── 영역 + 효과 문장 → 맞춤 GIF ───────────── */
  function parseFx(text) {
    var t = String(text || '').toLowerCase();
    var effect = 'pulse';
    if (/깜빡|깜박|페이드|fade|blink/.test(t)) effect = 'blink';
    else if (/펄스|커졌|커지|작아|pulse|scale/.test(t)) effect = 'pulse';
    else if (/통통|둥실|상하|위아래|bounce|bob/.test(t)) effect = 'bob';
    else if (/좌우|흔들|회전|wiggle|shake|rotate/.test(t)) effect = 'wiggle';
    else if (/이동|슬라이드|오른쪽|왼쪽|slide|move/.test(t)) effect = 'slide';
    else if (/테두리|보더|border|outline/.test(t)) effect = 'border';
    else if (/반짝|스파클|sparkle|glitter/.test(t)) effect = 'sparkle';
    else if (/색|컬러|color|hue/.test(t)) effect = 'color';
    else if (/빛|스침|하이라이트|highlight|shine/.test(t)) effect = 'highlight';
    var speed = /빠르|빨리|fast/.test(t) ? 'fast' : (/천천|느리|slow/.test(t) ? 'slow' : 'med');
    var color = /빨강|레드|red/.test(t) ? '#D93A3A'
      : /노랑|옐로|yellow/.test(t) ? '#E5B32A'
      : /파랑|블루|blue/.test(t) ? '#2F6BFF'
      : /초록|그린|green/.test(t) ? '#20A06A'
      : /보라|퍼플|purple/.test(t) ? '#7A4BC9'
      : /흰|화이트|white/.test(t) ? '#FFFFFF' : null;
    return { effect: effect, speed: speed, color: color };
  }

  function currentFxLabel(text, spec) {
    var names = { blink: '깜빡임', pulse: '펄스', bob: '상하', slide: '이동', wiggle: '흔들', border: '테두리', sparkle: '반짝', color: '색변화', highlight: '빛스침' };
    return (text || '효과') + ' → ' + (names[spec.effect] || spec.effect) + ' · ' + spec.speed;
  }

  function makeEffectGif() {
    if (!window.html2canvas || !window.PPTM_GIF || !PPTM_GIF.custom) {
      setStatus('이 브라우저에서는 맞춤 GIF를 만들 수 없습니다', true); return;
    }
    var txtEl = $('fxText');
    var text = txtEl ? txtEl.value : '';
    var spec = parseFx(text);
    var els = selEls();
    if (!els.length && state.fxTarget && state.fxTarget.index === state.index && state.built) {
      els = state.fxTarget.ids.map(builtEl).filter(Boolean);
    }
    var region = null, hideIds = [];
    if (els.length) {
      var members = [];
      els.forEach(function (e) { groupOf(e).forEach(function (m) { if (members.indexOf(m) < 0) members.push(m); }); });
      var x0 = Math.min.apply(null, members.map(function (m) { return m.x; }));
      var y0 = Math.min.apply(null, members.map(function (m) { return m.y; }));
      var x1 = Math.max.apply(null, members.map(function (m) { return m.x + m.w; }));
      var y1 = Math.max.apply(null, members.map(function (m) { return m.y + m.h; }));
      region = { x: x0, y: y0, w: x1 - x0, h: y1 - y0 };
      hideIds = members.map(function (m) { return m.id; });
    } else if (state.fxRegion) {
      region = state.fxRegion;
    } else {
      setStatus('요소를 선택하거나 [▦ 영역 찍기]로 영역을 먼저 잡아 주세요', true); return;
    }
    if (region.w < 0.2 || region.h < 0.2) { setStatus('영역이 너무 작습니다', true); return; }
    var moving = ['slide', 'bob', 'wiggle', 'pulse'].indexOf(spec.effect) >= 0;
    var basePad = moving ? Math.max(14, Math.min(46, Math.min(region.w, region.h) * 96 * 0.09)) : 7;
    setStatus('맞춤 GIF를 만드는 중…');
    var s = currentSlide();
    var made = buildSlideNode(s, state.index);
    var host = document.createElement('div');
    host.style.cssText = 'position:fixed;left:-22000px;top:0;width:1280px;height:720px;overflow:hidden;background:#fff;';
    host.appendChild(made.frame);
    document.body.appendChild(host);
    var finish = function (full) {
      try {
        var sw = Math.max(8, Math.round(region.w * 96)), sh = Math.max(8, Math.round(region.h * 96));
        var sx = Math.round(region.x * 96), sy = Math.round(region.y * 96);
        var bg = '#FFFFFF';
        try {
          var px = full.getContext('2d').getImageData(Math.max(0, Math.min(full.width - 1, sx - 5)), Math.max(0, Math.min(full.height - 1, sy - 5)), 1, 1).data;
          bg = 'rgb(' + px[0] + ',' + px[1] + ',' + px[2] + ')';
        } catch (e) {}
        var src = document.createElement('canvas');
        src.width = sw; src.height = sh;
        src.getContext('2d').drawImage(full, sx, sy, sw, sh, 0, 0, sw, sh);
        var pad = basePad;
        var W = sw + pad * 2, H = sh + pad * 2;
        var padded = document.createElement('canvas');
        padded.width = W; padded.height = H;
        var pc = padded.getContext('2d');
        pc.fillStyle = bg; pc.fillRect(0, 0, W, H);
        pc.drawImage(src, pad, pad);
        var maxPix = 230000;
        if (W * H > maxPix) {
          var k = Math.sqrt(maxPix / (W * H));
          var alt = document.createElement('canvas');
          alt.width = Math.max(8, Math.round(W * k)); alt.height = Math.max(8, Math.round(H * k));
          alt.getContext('2d').drawImage(padded, 0, 0, alt.width, alt.height);
          padded = alt; W = alt.width; H = alt.height; pad *= k;
        }
        var gif = PPTM_GIF.custom(padded, {
          effect: spec.effect, speed: spec.speed,
          color: spec.color || state.theme.point, bg: bg, pad: pad
        });
        host.remove();
        if (!gif) { setStatus('GIF를 만들지 못했습니다', true); return; }
        if (hideIds.length) {
          s.hide = s.hide || {};
          hideIds.forEach(function (id) { s.hide[id] = true; });
        }
        s.fxGifs = s.fxGifs || [];
        s.fxGifs.push({
          id: 'fx' + Date.now(), label: currentFxLabel(text, spec),
          x: Math.max(-0.2, region.x - pad / 96), y: Math.max(-0.2, region.y - pad / 96),
          w: W / 96, h: H / 96, dataUrl: gif.dataUrl
        });
        state.sel = []; state.fxRegion = null;
        renderPreview(); renderEditor(); renderList(); scheduleSave();
        setStatus('맞춤 GIF를 넣었습니다 · 웹·발표 모드·PPTX 모두에 들어갑니다');
      } catch (err) {
        host.remove();
        setStatus('GIF를 만들지 못했습니다: ' + err.message, true);
      }
    };
    setTimeout(function () {
      if (document.fonts && document.fonts.ready) {
        document.fonts.ready.then(function () {
          window.html2canvas(made.frame, { scale: 1, backgroundColor: made.built.bg, width: 1280, height: 720, logging: false, useCORS: true })
            .then(finish).catch(function (err) { host.remove(); setStatus('캡처 실패: ' + err.message, true); });
        });
      } else {
        window.html2canvas(made.frame, { scale: 1, backgroundColor: made.built.bg, width: 1280, height: 720, logging: false, useCORS: true })
          .then(finish).catch(function (err) { host.remove(); setStatus('캡처 실패: ' + err.message, true); });
      }
    }, 180);
  }

  /* ── 사진 편집 (자르기·보정·부분 블러/모자이크) ── */
  var PE = { base: null, adj: null, view: null, regions: [], crop: null, drag: null, region: null, target: null };

  function openPhotoEditor() {
    var el = selEls()[0];
    if (!el) return;
    var target = null, src = '';
    if (el.photoIdx !== undefined) {
      var ph = (currentSlide().photos || [])[el.photoIdx];
      if (!ph) return;
      target = { photoIdx: el.photoIdx }; src = ph.dataUrl;
    } else if (el.free && /image|gif/.test(el.t)) {
      var fr = freeById(el.freeId);
      target = { freeId: el.freeId }; src = fr && fr.src;
    }
    if (!src || /^data:image\/gif/.test(src)) { setStatus('GIF는 자르기·보정할 수 없어요 (정지 사진으로 바꾼 뒤 편집)', true); return; }
    PE.target = target;
    var im = new Image();
    im.onload = function () {
      var max = 1200;
      var k = Math.min(1, max / Math.max(im.naturalWidth, im.naturalHeight));
      var w = Math.max(2, Math.round(im.naturalWidth * k)), h = Math.max(2, Math.round(im.naturalHeight * k));
      PE.base = document.createElement('canvas'); PE.base.width = w; PE.base.height = h;
      PE.base.getContext('2d').drawImage(im, 0, 0, w, h);
      PE.adj = document.createElement('canvas'); PE.adj.width = w; PE.adj.height = h;
      PE.view = document.createElement('canvas'); PE.view.width = w; PE.view.height = h;
      PE.regions = []; PE.crop = { x: 0, y: 0, w: w, h: h };
      var cv = $('photoCanvas');
      cv.width = w; cv.height = h; cv.style.width = '100%';
      $('phBright').value = 0; $('phSat').value = 0; $('phSharp').value = 0;
      $('phBlurOn').checked = false; $('phPixel').value = 16; $('phBrush').value = 30;
      PE.hist = []; PE.future = [];
      if ($('phUndo')) $('phUndo').disabled = true;
      if ($('phRedo')) $('phRedo').disabled = true;
      $('photoModal').hidden = false;
      renderPhoto(); setCropBox();
    };
    im.onerror = function () { setStatus('사진을 열지 못했습니다', true); };
    im.src = src;
  }

  function setCropBox() {
    var cv = $('photoCanvas'), box = $('cropRect');
    if (!cv || !PE.crop) return;
    var r = cv.getBoundingClientRect();
    box.style.left = (PE.crop.x / cv.width * r.width) + 'px';
    box.style.top = (PE.crop.y / cv.height * r.height) + 'px';
    box.style.width = (PE.crop.w / cv.width * r.width) + 'px';
    box.style.height = (PE.crop.h / cv.height * r.height) + 'px';
  }

  function blurRadius(src, w, h, r) {
    var tmp = new Uint8ClampedArray(src.length), out = new Uint8ClampedArray(src.length);
    var x, y, dx, dy, i;
    for (y = 0; y < h; y++) for (x = 0; x < w; x++) {
      var sr = 0, sg = 0, sb = 0, n = 0;
      for (dx = -r; dx <= r; dx++) {
        var xx = Math.min(w - 1, Math.max(0, x + dx)); i = (y * w + xx) * 4;
        sr += src[i]; sg += src[i + 1]; sb += src[i + 2]; n++;
      }
      i = (y * w + x) * 4; tmp[i] = sr / n; tmp[i + 1] = sg / n; tmp[i + 2] = sb / n; tmp[i + 3] = src[i + 3];
    }
    for (y = 0; y < h; y++) for (x = 0; x < w; x++) {
      var tr = 0, tg = 0, tb = 0, m = 0;
      for (dy = -r; dy <= r; dy++) {
        var yy = Math.min(h - 1, Math.max(0, y + dy)); i = (yy * w + x) * 4;
        tr += tmp[i]; tg += tmp[i + 1]; tb += tmp[i + 2]; m++;
      }
      i = (y * w + x) * 4; out[i] = tr / m; out[i + 1] = tg / m; out[i + 2] = tb / m; out[i + 3] = src[i + 3];
    }
    return out;
  }

  function applyRegion(d, w, reg, mode, size) {
    var x0 = Math.max(0, Math.floor(reg.x)), y0 = Math.max(0, Math.floor(reg.y));
    var x1 = Math.min(w, Math.ceil(reg.x + reg.w)), y1 = Math.min(d.length / 4 / w, Math.ceil(reg.y + reg.h));
    var rw = x1 - x0, rh = y1 - y0;
    if (rw < 2 || rh < 2) return;
    var sub = new Uint8ClampedArray(rw * rh * 4);
    for (var y = 0; y < rh; y++) for (var x = 0; x < rw; x++) {
      var si = ((y0 + y) * w + (x0 + x)) * 4, di = (y * rw + x) * 4;
      sub[di] = d[si]; sub[di + 1] = d[si + 1]; sub[di + 2] = d[si + 2]; sub[di + 3] = d[si + 3];
    }
    var res;
    if (mode === 'mosaic') {
      res = new Uint8ClampedArray(sub.length);
      var blk = Math.max(4, size);
      for (var by = 0; by < rh; by += blk) for (var bx = 0; bx < rw; bx += blk) {
        var rr = 0, gg = 0, bb = 0, cnt = 0;
        for (var yy = by; yy < Math.min(rh, by + blk); yy++) for (var xx = bx; xx < Math.min(rw, bx + blk); xx++) {
          var ii = (yy * rw + xx) * 4; rr += sub[ii]; gg += sub[ii + 1]; bb += sub[ii + 2]; cnt++;
        }
        rr /= cnt; gg /= cnt; bb /= cnt;
        for (var yy2 = by; yy2 < Math.min(rh, by + blk); yy2++) for (var xx2 = bx; xx2 < Math.min(rw, bx + blk); xx2++) {
          var jj = (yy2 * rw + xx2) * 4; res[jj] = rr; res[jj + 1] = gg; res[jj + 2] = bb; res[jj + 3] = 255;
        }
      }
    } else {
      res = blurRadius(sub, rw, rh, Math.max(2, Math.round(size / 4)));
    }
    for (var y3 = 0; y3 < rh; y3++) for (var x3 = 0; x3 < rw; x3++) {
      var si2 = ((y0 + y3) * w + (x0 + x3)) * 4, di2 = (y3 * rw + x3) * 4;
      d[si2] = res[di2]; d[si2 + 1] = res[di2 + 1]; d[si2 + 2] = res[di2 + 2];
    }
  }

  function renderPhoto() {
    if (!PE.base) return;
    var w = PE.base.width, h = PE.base.height;
    var img = PE.base.getContext('2d').getImageData(0, 0, w, h);
    var d = img.data;
    var bright = Number($('phBright').value) * 2.55;
    var sat = 1 + Number($('phSat').value) / 100;
    var sharp = Number($('phSharp').value) / 100;
    for (var i = 0; i < d.length; i += 4) {
      var r = d[i] + bright, g = d[i + 1] + bright, b = d[i + 2] + bright;
      if (sat !== 1) {
        var lum = 0.299 * r + 0.587 * g + 0.114 * b;
        r = lum + (r - lum) * sat; g = lum + (g - lum) * sat; b = lum + (b - lum) * sat;
      }
      d[i] = r; d[i + 1] = g; d[i + 2] = b;
    }
    if (sharp > 0.01) {
      var bl = blurRadius(new Uint8ClampedArray(d), w, h, 1);
      for (var q = 0; q < d.length; q += 4) {
        d[q] += (d[q] - bl[q]) * sharp * 1.5;
        d[q + 1] += (d[q + 1] - bl[q + 1]) * sharp * 1.5;
        d[q + 2] += (d[q + 2] - bl[q + 2]) * sharp * 1.5;
      }
    }
    var mode = $('phBlurMode').value, size = Number($('phPixel').value);
    PE.regions.forEach(function (rg) { applyRegion(d, w, rg, mode, size); });
    PE.adj.getContext('2d').putImageData(img, 0, 0);
    var viewCtx = PE.view.getContext('2d');
    viewCtx.clearRect(0, 0, w, h);
    viewCtx.drawImage(PE.adj, 0, 0);
    var out = $('photoCanvas');
    var octx = out.getContext('2d');
    octx.clearRect(0, 0, out.width, out.height);
    octx.drawImage(PE.view, 0, 0);
    if (PE.region) {
      octx.save();
      octx.strokeStyle = '#FFD75E'; octx.lineWidth = 2;
      octx.setLineDash([6, 4]);
      octx.strokeRect(PE.region.x, PE.region.y, PE.region.w, PE.region.h);
      octx.restore();
    }
  }

  function applyPhotoEdit() {
    if (!PE.view || !PE.crop) return;
    markHistory();
    var c = PE.crop;
    var out = document.createElement('canvas');
    out.width = Math.max(8, Math.round(c.w));
    out.height = Math.max(8, Math.round(c.h));
    out.getContext('2d').drawImage(PE.view, c.x, c.y, c.w, c.h, 0, 0, out.width, out.height);
    var url = out.toDataURL('image/jpeg', 0.92);
    var s = currentSlide(), t = PE.target || {};
    if (t.freeId) {
      var fr = freeById(t.freeId);
      if (fr) { fr.src = url; fr.t = 'image'; }
    } else if (t.photoIdx !== undefined) {
      var old = s.photos[t.photoIdx] || {};
      s.photos[t.photoIdx] = { dataUrl: url, w: out.width, h: out.height, name: 'edited.jpg', caption: old.caption || '' };
    }
    PE.base = null;
    $('photoModal').hidden = true;
    renderPreview(); renderEditor(); renderList(); scheduleSave();
    setStatus('사진을 편집했습니다 · 웹·발표 모드·PPTX에 반영됩니다');
  }

  function resetPhoto() {
    $('phBright').value = 0; $('phSat').value = 0; $('phSharp').value = 0;
    $('phBlurOn').checked = false;
    PE.regions = [];
    PE.region = null;
    if (PE.base) PE.crop = { x: 0, y: 0, w: PE.base.width, h: PE.base.height };
    setCropBox(); renderPhoto();
  }

  function bindPhotoEditor() {
    var cv = $('photoCanvas');
    if (!cv || cv.dataset.bound) return;
    cv.dataset.bound = '1';
    var pt = function (e) {
      var r = cv.getBoundingClientRect();
      return { x: (e.clientX - r.left) / r.width * cv.width, y: (e.clientY - r.top) / r.height * cv.height };
    };
    cv.addEventListener('pointerdown', function (e) {
      if (!PE.base) return;
      e.preventDefault();
      var p = pt(e);
      if ($('phBlurOn').checked) {
        PE.region = { x: p.x, y: p.y, w: 0, h: 0 };
        PE.drag = { type: 'region', x0: p.x, y0: p.y };
      } else {
        PE.drag = { type: 'crop', x0: p.x, y0: p.y };
      }
      window.addEventListener('pointermove', onMove);
      window.addEventListener('pointerup', onUp);
    });
    function onMove(e) {
      var p = pt(e);
      if (!PE.drag) return;
      if (PE.drag.type === 'region') {
        PE.region = {
          x: Math.max(0, Math.min(PE.drag.x0, p.x)), y: Math.max(0, Math.min(PE.drag.y0, p.y)),
          w: Math.abs(p.x - PE.drag.x0), h: Math.abs(p.y - PE.drag.y0)
        };
        renderPhoto();
      } else {
        PE.crop = {
          x: Math.max(0, Math.min(PE.drag.x0, p.x)), y: Math.max(0, Math.min(PE.drag.y0, p.y)),
          w: Math.abs(p.x - PE.drag.x0), h: Math.abs(p.y - PE.drag.y0)
        };
        setCropBox();
      }
    }
    function onUp() {
      if (PE.drag && PE.drag.type === 'region' && PE.region) {
        if (PE.region.w > 6 && PE.region.h > 6) { if (window.PE_SNAP) window.PE_SNAP(); PE.regions.push(PE.region); }
        PE.region = null;
        renderPhoto();
      } else if (PE.drag && PE.drag.type === 'crop') {
        if (PE.crop.w < 8 || PE.crop.h < 8) PE.crop = { x: 0, y: 0, w: PE.base.width, h: PE.base.height };
        setCropBox();
      }
      PE.drag = null;
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onUp);
    }
    ['phBright', 'phSat', 'phSharp', 'phPixel', 'phBlurMode'].forEach(function (id) {
      var el = $(id);
      if (el) el.addEventListener('change', function () { if (window.PE_SNAP) window.PE_SNAP(); });
      if (el) el.addEventListener('input', function () {
        clearTimeout(PE.timer);
        PE.timer = setTimeout(renderPhoto, 140);
      });
    });
    function snapPE() {
      if (!PE.base) return;
      PE.hist = PE.hist || []; PE.future = [];
      PE.hist.push(JSON.stringify({ r: PE.regions, c: PE.crop, b: $('phBright').value, s: $('phSat').value, h: $('phSharp').value }));
      if (PE.hist.length > 12) PE.hist.shift();
      updatePE();
    }
    function restorePE(str) {
      var o = JSON.parse(str);
      PE.regions = o.r; PE.crop = o.c;
      $('phBright').value = o.b; $('phSat').value = o.s; $('phSharp').value = o.h;
      setCropBox(); renderPhoto(); updatePE();
    }
    function updatePE() {
      if ($('phUndo')) $('phUndo').disabled = !(PE.hist && PE.hist.length);
      if ($('phRedo')) $('phRedo').disabled = !(PE.future && PE.future.length);
    }
    window.PE_SNAP = snapPE;
    if ($('phUndo')) $('phUndo').addEventListener('click', function () {
      if (!(PE.hist && PE.hist.length)) { resetPhoto(); return; }
      PE.future = PE.future || [];
      PE.future.push(JSON.stringify({ r: PE.regions, c: PE.crop, b: $('phBright').value, s: $('phSat').value, h: $('phSharp').value }));
      restorePE(PE.hist.pop());
    });
    if ($('phRedo')) $('phRedo').addEventListener('click', function () {
      if (!(PE.future && PE.future.length)) return;
      PE.hist = PE.hist || [];
      PE.hist.push(JSON.stringify({ r: PE.regions, c: PE.crop, b: $('phBright').value, s: $('phSat').value, h: $('phSharp').value }));
      restorePE(PE.future.pop());
    });
    if ($('phReset')) $('phReset').addEventListener('click', resetPhoto);
    if ($('phCancel')) $('phCancel').addEventListener('click', function () { $('photoModal').hidden = true; PE.base = null; });
    if ($('phApply')) $('phApply').addEventListener('click', applyPhotoEdit);
    if ($('photoModal')) $('photoModal').addEventListener('click', function (e) { if (e.target === this) { this.hidden = true; PE.base = null; } });
    window.addEventListener('resize', function () { if (!$('photoModal').hidden) setCropBox(); });
  }

  function doSelAct(act, btn) {
    if (act === 'centerx' || act === 'centery' || act === 'mcenter' || act === 'distribute' || act === 'mtop') alignSel(act);
    else if (act === 'ratio') { state.keepRatio = !state.keepRatio; updateEditBar(); }
    else if (act === 'flipx') applyShapeStyle('flipx');
    else if (act === 'flipy') applyShapeStyle('flipy');
    else if (act === 'copy') copySelection();
    else if (act === 'paste') pasteClipboard();
    else if (act === 'group') groupSelection();
    else if (act === 'freeDraw') {
      state.drawFree = !state.drawFree;
      state.pickFx = false;
      setStatus(state.drawFree ? '미리보기 위에 마우스로 선을 그리세요 (한 번 그리면 끝)' : '자유형 그리기를 껐습니다');
      renderPreview();
    } else if (act === 'fxPick') {
      state.pickFx = !state.pickFx;
      renderPreview(); renderEditor();
      if (state.pickFx) setStatus('미리보기에서 GIF로 만들 영역을 드래그하세요');
    } else if (act === 'fxMake') {
      makeEffectGif();
    } else if (act === 'delFx') {
      var s = currentSlide();
      s.fxGifs.splice(parseInt(btn.dataset.idx, 10), 1);
      renderPreview(); renderEditor(); renderList(); scheduleSave();
    }
    else if (act === 'ungroup') ungroupSelection();
    else if (act === 'editText') { var el = selEls()[0]; if (el) startInline(el); }
    else if (act === 'replacePhoto') replaceSelectedPhoto();
    else if (act === 'saveOrig') saveSelectionOriginals();
    else if (act === 'photoEdit') openPhotoEditor();
    else if (act === 'delEl') deleteSelection();
  }

  function renderEditor() {
    var s = currentSlide();
    var host = $('editor');
    if (s.kind === 'drpi') { host.innerHTML = drpiEditorHtml(s); return; }
    var opts = PPTM.LAYOUTS.map(function (l) {
      var sel = (l.id === 'auto' && s.autoKind) || (l.id === s.kind && !s.autoKind) ? ' selected' : '';
      return '<option value="' + l.id + '"' + sel + '>' + l.name + '</option>';
    }).join('');
    var posOpts = PPTM.PHOTO_POS.map(function (p) {
      return '<option value="' + p.id + '"' + (s.photoPos === p.id ? ' selected' : '') + '>' + p.name + '</option>';
    }).join('');
    var motionOpts = PPTM.MOTIONS.map(function (m) {
      return '<option value="' + m.id + '"' + (s.motion.style === m.id ? ' selected' : '') + '>' + m.name + '</option>';
    }).join('');

    var photos = (s.photos || []).map(function (p, i) {
      var psrc = p.dataUrl || p.src || '';
      return '<div class="photo-thumb"><img src="' + psrc + '" alt="">' +
        '<button type="button" data-act="delPhoto" data-idx="' + i + '" aria-label="사진 삭제">✕</button>' +
        (psrc ? '<button type="button" class="saveone" data-act="savePhoto" data-idx="' + i + '" title="원본 그대로 저장">⤓</button>' : '') +
        '</div>';
    }).join('');

    var html = '';
    html += '<div class="sec-title"><span>슬라이드 ' + (state.index + 1) + ' 편집</span>' +
      '<span style="display:flex;gap:5px">' +
      '<button class="mini" data-act="up">▲ 위로</button>' +
      '<button class="mini" data-act="down">▼ 아래로</button>' +
      '<button class="mini" data-act="dup">복제</button>' +
      '<button class="mini" data-act="del">삭제</button>' +
      '</span></div>';

    html += '<div class="frow c2">' +
      '<label>레이아웃<select data-field="kind">' + opts + '</select></label>' +
      '<label>사진 배치<select data-field="photoPos">' + posOpts + '</select></label>' +
      '</div>' +
      '<button type="button" class="mini wide" data-act="tplApply" style="margin-top:6px">🧩 템플릿 카드로 이 슬라이드 구성 바꾸기</button>';

    html += '<div class="frow c2">' +
      '<label>대분류 (좌측 상단)<input data-field="section" value="' + esc(s.section) + '" placeholder="예: 관찰"></label>' +
      '<label>소분류<input data-field="topic" value="' + esc(s.topic) + '" placeholder="예: 피부 및 조직/개창"></label>' +
      '</div>';

    var badgeOpts = [1, 2, 3, 4, 5].map(function (n) {
      return '<option value="' + n + '"' + ((parseInt(s.badge, 10) || 2) === n ? ' selected' : '') + '>' + n + '단계</option>';
    }).join('');
    html += '<div class="frow c2">' +
      '<label>상단 단계 배지<select data-field="badge">' + badgeOpts + '</select></label>' +
      '<label>도넛 아래 캡션<input data-field="statsCaption" value="' + esc(s.caption) + '" placeholder="예: 전문가 합의회의 동의율"></label>' +
      '</div>';

    html += '<div class="frow"><label>제목<input data-field="title" value="' + esc(s.title) + '"></label></div>';
    html += '<div class="frow"><label>부제 / 핵심 문장<input data-field="subtitle" value="' + esc(String(s.subtitle || '').replace(/\n/g, ' · ')) + '"></label></div>';

    if (s.kind === 'photogrid') {
      html += '<div class="frow"><label>더 작은 제목<input data-field="subhead" value="' + esc(s.subhead || '') + '" placeholder="예: 사진 2장 · 좌우 비교"></label></div>';
    }
    if (s.kind === 'drpi') {
      html += '<p class="hint">DRPI 원본 배치 슬라이드입니다. 미리보기에서 <b>글자를 더블클릭</b>하면 그 자리에서 고치고, <b>사진을 클릭</b>하면 위 툴바에서 [사진 바꾸기]·[⤓ 원본 저장]을 쓸 수 있습니다.</p>';
    }

    if (s.kind === 'cover' || s.kind === 'thanks') {
      html += '<div class="frow c2">' +
        '<label>발표자 · 소속<input data-field="presenter" value="' + esc(s.presenter) + '" placeholder="예: 유효정 · 서울대병원"></label>' +
        '<label>날짜<input data-field="date" value="' + esc(s.date) + '" placeholder="예: 2026. 11. 29"></label>' +
        '</div>';
    }

    if (s.kind === 'table' || (s.table && s.table.rows.length)) {
      html += '<div class="frow"><label>표 (한 줄에 한 행, <code>|</code>로 칸 구분)<textarea data-field="table">' + esc(tableText(s.table)) + '</textarea></label></div>';
      var ts = s.tableStyle || {};
      var presets = [['basic', '기본 헤더 채움'], ['zebra', '교차 줄무늬'], ['minimal', '미니멀 가로선'], ['grid', '전체 격자']];
      html += '<div class="block"><h4>표 양식 · 테두리</h4>' +
        '<div class="frow c2">' +
        '<label>양식<select data-field="tableStyle.preset">' + presets.map(function (pr) {
          return '<option value="' + pr[0] + '"' + ((ts.preset || 'zebra') === pr[0] ? ' selected' : '') + '>' + pr[1] + '</option>';
        }).join('') + '</select></label>' +
        '<label>테두리 굵기<select data-field="tableStyle.bw">' +
          [[0, '없음'], [0.5, '얇게 0.5pt'], [1, '보통 1pt'], [2, '굵게 2pt']].map(function (b) {
            return '<option value="' + b[0] + '"' + (Number(ts.bw === undefined ? 1 : ts.bw) === b[0] ? ' selected' : '') + '>' + b[1] + '</option>';
          }).join('') + '</select></label></div>' +
        '<div class="frow c2">' +
        '<label>테두리 색<input type="color" data-field="tableStyle.bc" value="' + (ts.bc || '#DCE3ED') + '"></label>' +
        '<label>헤더 배경<input type="color" data-field="tableStyle.headFill" value="' + (ts.headFill || state.theme.accent) + '"></label></div>' +
        '<div class="frow c2">' +
        '<label>본문 글씨 크기<select data-field="tableStyle.bodySize">' +
          [11, 11.5, 12, 12.5, 13, 13.5, 14, 14.5, 15, 15.5, 16, 17, 18].map(function (n) {
            return '<option value="' + n + '"' + (Number(ts.bodySize || 16) === n ? ' selected' : '') + '>' + n + 'pt</option>';
          }).join('') + '</select></label>' +
        '<label>본문 정렬<select data-field="tableStyle.bodyAlign">' +
          [['left', '왼쪽'], ['center', '가운데'], ['right', '오른쪽']].map(function (al) {
            return '<option value="' + al[0] + '"' + ((ts.bodyAlign || 'left') === al[0] ? ' selected' : '') + '>' + al[1] + '</option>';
          }).join('') + '</select></label></div>' +
        '<div class="frow c2">' +
        '<label>헤더 정렬<select data-field="tableStyle.headAlign">' +
          [['left', '왼쪽'], ['center', '가운데'], ['right', '오른쪽']].map(function (al) {
            return '<option value="' + al[0] + '"' + ((ts.headAlign || 'center') === al[0] ? ' selected' : '') + '>' + al[1] + '</option>';
          }).join('') + '</select></label><span></span></div>' +
        '<div class="frow c3">' +
        '<label>헤더 글씨<input type="color" data-field="tableStyle.headText" value="' + (ts.headText || '#FFFFFF') + '"></label>' +
        '<label>본문 행 배경<input type="color" data-field="tableStyle.bodyFill" value="' + (ts.bodyFill || state.theme.bg) + '"></label>' +
        '<label>줄무늬 색<input type="color" data-field="tableStyle.stripeFill" value="' + (ts.stripeFill || state.theme.surface) + '"></label></div>' +
        '<div class="frow c2">' +
        '<label class="toggle"><input type="checkbox" data-field="tableStyle.headBold"' + (ts.headBold !== false ? ' checked' : '') + '> 첫 줄 굵게</label>' +
        '<label class="toggle"><input type="checkbox" data-field="tableStyle.firstColBold"' + (ts.firstColBold !== false ? ' checked' : '') + '> 첫 열 굵게</label></div>' +
        '<div class="rowbtns"><button type="button" class="mini" data-act="rowAdd">＋ 행</button>' +
        '<button type="button" class="mini" data-act="rowDel">－ 행</button>' +
        '<button type="button" class="mini" data-act="colAdd">＋ 열</button>' +
        '<button type="button" class="mini" data-act="colDel">－ 열</button></div></div>';
    } else {
      html += '<div class="frow"><label>본문 (한 줄에 항목 하나 · <code>제목 | 내용 [태그, 태그]</code>)<textarea data-field="body" placeholder="항목1 | 설명 [태그1, 태그2]&#10;항목2 | 설명">' + esc(bodyText(s)) + '</textarea></label></div>';
    }

    if (s.kind === 'table' || s.table) {
      html += '<div class="frow"><label>본문 (표 대신 쓸 항목)' +
        '<textarea data-field="body" style="min-height:64px">' + esc(bodyText(s)) + '</textarea></label></div>';
    }

    if (s.kind === 'stats') {
      var sm = s.summary || { title: '', body: '', note: '' };
      html += '<div class="block"><h4>요약 박스 · 지표</h4>' +
        '<div class="frow"><label>박스 제목<input data-field="summary.title" value="' + esc(sm.title) + '"></label></div>' +
        '<div class="frow"><label>박스 본문<textarea data-field="summary.body" style="min-height:60px">' + esc(sm.body) + '</textarea></label></div>' +
        '<div class="frow"><label>박스 각주<input data-field="summary.note" value="' + esc(sm.note) + '"></label></div>' +
        '<div class="frow"><label>도넛 지표 (값 | 설명, 최대 3개)<textarea data-field="stats">' + esc(statsText(s.stats)) + '</textarea></label></div>' +
        '</div>';
    }

    if (s.kind === 'timeline') {
      var st = s.status || { label: '환자 상태', text: '' };
      html += '<div class="block"><h4>하단 상태 바</h4>' +
        '<div class="frow c2"><label>배지<input data-field="status.label" value="' + esc(st.label) + '"></label>' +
        '<label>내용<input data-field="status.text" value="' + esc(st.text) + '"></label></div>' +
        '<p class="hint">타임라인 항목은 <code>POD 0: 입실</code>처럼 <code>시점 | 내용</code>으로 쓰고, 위험 시점은 <code>POD 11!</code>처럼 느낌표를 붙입니다.</p>' +
        '</div>';
    }

    html += '<div class="frow"><label>결론 배너 (<code>&gt;</code> 문장 · 굵게는 <code>**강조**</code>)<input data-field="banner" value="' + esc(s.banner) + '"></label></div>';
    html += '<div class="frow"><label>출처 / 각주<input data-field="source" value="' + esc(s.source) + '"></label></div>';

    html += '<div class="block"><h4>사진</h4><div class="photo-row">' + photos +
      '<label class="upload">+ 사진 추가<input type="file" accept="image/*" id="photoInput" multiple></label></div>' +
      '<div class="frow c2">' +
      '<label class="toggle" style="margin-top:6px"><input type="checkbox" data-field="blink1"' + (s.photos[0] && s.photos[0].blink ? ' checked' : '') + '> 사진 깜빡임 (부드러운 강조)</label>' +
      (s.photos.length > 1 ? '<label class="toggle" style="margin-top:6px"><input type="checkbox" data-field="blink2"' + (s.photos[1] && s.photos[1].blink ? ' checked' : '') + '> 사진 2 깜빡임</label>' : '<span></span>') +
      '</div>' +
      '<div class="frow c2">' +
      '<label>사진 맞춤<select data-field="photoFit">' +
      '<option value="cover"' + (s.photoFit === 'cover' ? ' selected' : '') + '>채우기 (잘라서 꽉)</option>' +
      '<option value="contain"' + (s.photoFit === 'contain' ? ' selected' : '') + '>맞추기 (전체 보이게)</option>' +
      '</select></label>' +
      '<label>캡션 (첫 사진)<input data-field="caption" value="' + esc((s.photos[0] && s.photos[0].caption) || '') + '" placeholder="예: DTPI (Coccyx)"></label>' +
      '</div>' +
      ((s.photos.length > 1) ? '<div class="frow"><label>캡션 (둘째 사진)<input data-field="caption2" value="' + esc((s.photos[1] && s.photos[1].caption) || '') + '"></label></div>' : '') +
      ((s.kind === 'photogrid') ? (s.photos || []).map(function (p, i) {
        return '<div class="frow"><label>사진 ' + (i + 1) + ' 캡션<input data-field="pcaption' + i + '" value="' + esc(p.caption || '') + '"></label></div>';
      }).join('') : '') +
      '</div>';

    var anchorBtns = Object.keys(state.anchors || {}).filter(function (k) { return !/cardbox/.test(k); }).map(function (k) {
      var names = { banner: '결론 배너', card1: '카드 1', card2: '카드 2', card3: '카드 3', card4: '카드 4',
        donut1: '도넛 1', donut2: '도넛 2', donut3: '도넛 3', timeline: '타임라인', badge: '상단 배지', summary: '요약 박스' };
      return '<button type="button" class="mini" data-act="gifAnchor" data-anchor="' + k + '">' + (names[k] || k) + '</button>';
    }).join('');
    var gifRows = (s.gifs || []).map(function (g, i) {
      var names = { banner: '결론 배너', card1: '카드 1', card2: '카드 2', card3: '카드 3', card4: '카드 4',
        donut1: '도넛 1', donut2: '도넛 2', donut3: '도넛 3', timeline: '타임라인', badge: '상단 배지', summary: '요약 박스' };
      return '<div class="gifrow"><b>' + (names[g.label] || '좌표 ' + g.x.toFixed(1) + ', ' + g.y.toFixed(1)) + '</b>' +
        '<select data-gifstyle="' + i + '">' + gifStyleList(g.style) + '</select>' +
        '<button type="button" class="mini" data-act="delGif" data-idx="' + i + '">✕</button></div>';
    }).join('');

    var recHtml = recommendations(s).map(function (r) {
      return '<button type="button" class="recbtn" data-act="rec" data-style="' + r.style + '"' +
        (r.anchor ? ' data-anchor="' + r.anchor + '"' : '') +
        (r.photo !== undefined ? ' data-photo="' + r.photo + '"' : '') +
        '>추천 · ' + r.label + '</button>';
    }).join('');

    var ovRows = (s.overlays || []).map(function (o, i) {
      return '<div class="ovrow"><b>사진 ' + (i + 1) + '</b>' +
        '<label>X<input type="number" step="0.1" data-ov="' + i + '" data-k="x" value="' + (+o.x).toFixed(1) + '"></label>' +
        '<label>Y<input type="number" step="0.1" data-ov="' + i + '" data-k="y" value="' + (+o.y).toFixed(1) + '"></label>' +
        '<label>폭<input type="number" step="0.1" data-ov="' + i + '" data-k="w" value="' + (+o.w).toFixed(1) + '"></label>' +
        '<button type="button" class="mini" data-act="delOv" data-idx="' + i + '">✕</button></div>';
    }).join('');
    html += '<details class="adv"><summary>고급 설정 — 자유 사진 · 도형 · 자유형 · 맞춤 GIF · 움직임</summary>';
    html += '<div class="block"><h4>자유 사진 (어느 위치든)</h4>' +
      '<div class="photo-row">' + (s.overlays || []).map(function (o) {
        return '<div class="photo-thumb"><img src="' + o.dataUrl + '" alt=""></div>';
      }).join('') + '<label class="upload">+ 사진 얹기<input type="file" id="overlayInput" accept="image/*"></label></div>' +
      (ovRows ? '<div class="ovlist">' + ovRows + '</div>' : '') +
      '<p class="hint">표지·본문·도넛·표 등 어느 레이아웃에도 사진을 얹을 수 있습니다. X·Y·폭은 인치 단위입니다.</p></div>';

    var freeRows = (s.free || []).map(function (f, i) {
      var label = f.name || ({ card: '연한 박스', video: '영상', image: '사진', gif: 'GIF', text: '글자', shape: '도형' }[f.t] || '요소');
      return '<div class="freerow"><b>' + esc(label) + '</b>' +
        '<label>X<input type="number" step="0.1" data-free="' + f.id + '" data-k="x" value="' + (+f.x).toFixed(1) + '"></label>' +
        '<label>Y<input type="number" step="0.1" data-free="' + f.id + '" data-k="y" value="' + (+f.y).toFixed(1) + '"></label>' +
        '<label>W<input type="number" step="0.1" data-free="' + f.id + '" data-k="w" value="' + (+f.w).toFixed(1) + '"></label>' +
        '<label>H<input type="number" step="0.1" data-free="' + f.id + '" data-k="h" value="' + (+f.h).toFixed(1) + '"></label>' +
        (/image|gif|video/.test(f.t) ? '<button type="button" class="mini" data-act="freeReplace" data-id="' + f.id + '">바꾸기</button>' : '') +
        '<button type="button" class="mini" data-act="freeDel" data-id="' + f.id + '">✕</button></div>' +
        (f.t === 'card'
          ? '<div class="freerow sub"><label style="flex:1 1 100%">제목<input data-free="' + f.id + '" data-k="title" value="' + esc(f.title) + '" style="flex:1 1 auto;width:auto"></label>' +
            '<label style="flex:1 1 100%">설명<input data-free="' + f.id + '" data-k="body" value="' + esc(f.body) + '" style="flex:1 1 auto;width:auto"></label></div>'
          : '') +
        ((f.t === 'text' || (f.t === 'shape' && f.shape === 'badge'))
          ? '<div class="freerow sub"><label style="flex:1 1 100%">글자<input data-free="' + f.id + '" data-k="text" value="' + esc(f.text || '') + '" style="flex:1 1 auto;width:auto"></label></div>'
          : '');
    }).join('');
    html += '<div class="block"><h4>자유 요소 · 연한 박스 · 도형 · 사진 · GIF · 영상</h4>' +
      '<div class="freeadd">' +
      '<button type="button" class="mini" data-act="freeAdd" data-kind="card">＋ 연한 박스 카드</button>' +
      '<button type="button" class="mini" data-act="freeAdd" data-kind="shape" data-shape="ring">원 테두리</button>' +
      '<button type="button" class="mini" data-act="freeAdd" data-kind="shape" data-shape="circle">원</button>' +
      '<button type="button" class="mini" data-act="freeAdd" data-kind="shape" data-shape="round">둥근 사각</button>' +
      '<button type="button" class="mini" data-act="freeAdd" data-kind="shape" data-shape="square">직각 사각</button>' +
      '<button type="button" class="mini" data-act="freeAdd" data-kind="line" data-shape="line-h">가로선</button>' +
      '<button type="button" class="mini" data-act="freeAdd" data-kind="line" data-shape="line-v">세로선</button>' +
      '<button type="button" class="mini" data-act="freeAdd" data-kind="line" data-shape="line-d">직선</button>' +
      '<button type="button" class="mini" data-act="freeAdd" data-kind="shape" data-shape="arrow">화살표</button>' +
      '<button type="button" class="mini" data-act="freeAdd" data-kind="shape" data-shape="badge">배지</button>' +
      '<button type="button" class="mini" data-act="freeAdd" data-kind="text">＋ 글자</button>' +
      '<button type="button" class="mini" data-act="freeDraw">✏ 자유형 그리기</button>' +
      '<label class="upload">+ 사진/GIF<input type="file" id="freeMedia" accept="image/*"></label>' +
      '<label class="upload">+ 영상<input type="file" id="freeVideo" accept="video/*"></label>' +
      '</div>' +
      (freeRows ? '<div class="freelist">' + freeRows + '</div>' : '') +
      (Object.keys(s.hide || {}).length ? '<button type="button" class="mini wide" data-act="restoreHidden" style="margin-top:6px">숨긴 꾸밈 요소 ' + Object.keys(s.hide || {}).length + '개 되살리기</button>' : '') +
      '<p class="hint">GIF는 원본 애니메이션 그대로, 영상은 웹·발표 모드에서 자동재생되고 PPTX에는 포스터와 함께 영상으로 들어갑니다.</p></div>';

    html += '<div class="block"><h4>어울리는 움직임 추천</h4>' +
      '<div class="recs">' + recHtml + '</div>' +
      '<p class="hint">한 번 누르면 그 구역에 바로 들어갑니다. 아래에서 스타일을 바꾸거나 지울 수 있어요.</p></div>';

    html += '<div class="block"><h4>포인트 움직임 (GIF)</h4>' +
      '<label class="toggle"><input type="checkbox" data-field="motionOn"' + (s.motion.on ? ' checked' : '') + '> 이 슬라이드 기본 GIF 켜기 (배너·도넛·타임라인 자동)</label>' +
      '<div class="frow c2"><label>기본 스타일<select data-field="motionStyle">' + motionOpts + '</select></label>' +
      '<label>&nbsp;<button class="mini" data-act="gifpick" style="width:100%;margin-top:3px">' + (state.pickGif ? '● 위치 찍는 중 (끄기)' : '＋ GIF 위치 찍기') + '</button></label></div>' +
      '<div class="frow c2"><label>놓을 스타일<select id="gifStyle">' + gifStyleList('pulse') + '</select></label>' +
      '<label>크기<select id="gifSize"><option value="0.40">작게</option><option value="0.52" selected>보통</option><option value="0.72">크게</option><option value="1.00">크게+</option></select></label></div>' +
      '<div class="anchors">' + anchorBtns + '</div>' +
      (gifRows ? '<div class="giflist">' + gifRows + '</div>' : '') +
      '<p class="hint">구역 버튼을 누르면 카드·배너·도넛·타임라인에 맞는 GIF가 들어갑니다. <b>GIF 위치 찍기</b>를 켜고 미리보기를 클릭하면 그 자리에 놓입니다. PowerPoint에서도 그림 개체로 따로 이동·삭제됩니다.</p></div>';

    html += '<div class="block"><h4>내 맘대로 GIF — 영역 + 효과 문장</h4>' +
      '<input id="fxText" placeholder="예: 부드럽게 깜빡 / 오른쪽 이동 / 테두리 반짝 파랑 / 천천히 커졌다 작아졌다">' +
      '<div class="chips sm" id="fxChips">' +
      ['부드럽게 깜빡', '통통 튀기', '좌우로 흔들', '오른쪽 이동', '테두리 반짝', '색 변하며 펄스', '커졌다 작아졌다', '반짝반짝', '천천히 파랑'].map(function (c) {
        return '<button type="button" class="chipmini" data-fxchip="' + c + '">' + c + '</button>';
      }).join('') + '</div>' +
      '<div class="frow c2">' +
      '<button type="button" class="mini" data-act="fxPick" style="margin-top:8px">' + (state.pickFx ? '● 영역 찍는 중 (끄기)' : '▦ 영역 찍기') + '</button>' +
      '<button type="button" class="mini" data-act="fxMake" style="margin-top:8px">✦ GIF 만들기</button>' +
      '</div>' +
      '<p class="hint">요소를 선택한 채 만들면 그 덩어리(카드·사진·글자)가 움직이는 GIF로 바뀝니다. 아무것도 선택하지 않으면 <b>영역 찍기</b>로 드래그한 곳에 얹힙니다. 속도는 빠르게/천천히, 색은 빨강·노랑·파랑·초록·보라·흰색까지 읽습니다.</p>' +
      ((s.fxGifs || []).length ? '<div class="giflist">' + s.fxGifs.map(function (g, i) {
        return '<div class="gifrow"><b>맞춤 ' + (i + 1) + '</b><span style="flex:1 1 auto;font-size:10.5px;color:#8A94A6">' + esc(g.label || '') + '</span><button type="button" class="mini" data-act="delFx" data-idx="' + i + '">✕</button></div>';
      }).join('') + '</div>' : '') +
      '</div>';
    html += '</details>';

    host.innerHTML = html;
  }

  /* DRPI 원본 배치 슬라이드용 간단한 편집 패널 */
  function drpiEditorHtml(s) {
    var html = '<div class="sec-title"><span>슬라이드 ' + (state.index + 1) + ' 편집 · ' + esc(s.title || 'DRPI') + '</span>' +
      '<span style="display:flex;gap:5px">' +
      '<button class="mini" data-act="up">▲ 위로</button>' +
      '<button class="mini" data-act="down">▼ 아래로</button>' +
      '<button class="mini" data-act="dup">복제</button>' +
      '<button class="mini" data-act="del">삭제</button>' +
      '</span></div>';
    html += '<p class="hint">원문 배치 그대로입니다. 미리보기에서 <b>글자를 더블클릭</b>하면 그 자리에서 고치고, <b>사진을 클릭</b>한 뒤 위 툴바의 [사진 바꾸기]·[⤓ 원본 저장]을 쓰면 됩니다. 사진 위에서 <b>오른쪽 버튼</b>을 누르면 [이미지를 다른 이름으로 저장]이 그대로 뜹니다.</p>';
    html += '<div class="frow"><label>목록 이름<input data-field="title" value="' + esc(s.title || '') + '"></label></div>';
    var photos = (s.photos || []).map(function (p, i) {
      var psrc = p.dataUrl || p.src || '';
      return '<div class="photo-thumb"><img src="' + psrc + '" alt="">' +
        '<button type="button" data-act="delPhoto" data-idx="' + i + '" aria-label="사진 삭제">✕</button>' +
        (psrc ? '<button type="button" class="saveone" data-act="savePhoto" data-idx="' + i + '" title="원본 그대로 저장">⤓</button>' : '') +
        '</div>';
    }).join('');
    html += '<div class="block"><h4>사진 ' + (s.photos || []).length + '장 · 원본 그대로</h4>' +
      '<div class="photo-row">' + photos +
      '<label class="upload">+ 사진 추가<input type="file" accept="image/*" id="photoInput" multiple></label></div>' +
      '<div class="frow c2"><label>사진 맞춤<select data-field="photoFit">' +
      '<option value="cover"' + (s.photoFit === 'cover' ? ' selected' : '') + '>채우기 (잘라서 꽉)</option>' +
      '<option value="contain"' + (s.photoFit === 'contain' ? ' selected' : '') + '>맞추기 (전체 보이게)</option>' +
      '</select></label><span></span></div>' +
      '<p class="hint">사진을 클릭해 선택한 뒤 [사진 바꾸기]로 내 사진을 넣거나, 썸네일의 ⤓로 원본 파일을 저장합니다.</p></div>';
    return html;
  }

  function esc(v) {
    return String(v === undefined || v === null ? '' : v)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }

  var saveTimer = null;
  function scheduleSave() {
    if (saveTimer) clearTimeout(saveTimer);
    saveTimer = setTimeout(saveLocal, 200);
  }

  function renderAll() {
    state.theme = PPTM.makeTheme(state.deck);
    $('deckTitle').value = state.deck.title || '';
    $('deckOrg').value = state.deck.org || '';
    syncSettings();
    renderThemes();
    renderList();
    renderPreview();
    renderEditor();
    scheduleSave();
  }

  /* 글자 크기·전환 세팅 UI 동기화 */
  function syncSettings() {
    var fs = state.deck.fontScale || 1;
    var tr = state.deck.transition || { type: 'fade', speed: 'med' };
    if ($('fontScale')) {
      $('fontScale').value = fs;
      $('fsLabel').textContent = Math.round(fs * 100) + '%';
    }
    if ($('transType')) $('transType').value = tr.type || 'none';
    if ($('transSpeed')) $('transSpeed').value = tr.speed || 'med';
    if ($('fontSelect')) $('fontSelect').value = state.deck.font || 'Pretendard';
    renderColorBox();
  }

  function setFontScale(v) {
    v = Math.max(0.85, Math.min(1.25, Number(v) || 1));
    state.deck.fontScale = Math.round(v * 100) / 100;
    syncSettings();
    renderList();
    renderPreview();
  }

  function setTransition(play) {
    state.deck.transition = { type: $('transType').value,
      speed: $('transSpeed').value };
    renderPreview(!!play);
  }

  /* ── 입력 반영 ────────────────────────────── */
  function applyField(el) {
    var f = el.dataset.field;
    if (!f) return;
    markHistorySoon();
    var s = currentSlide();
    var v = el.type === 'checkbox' ? el.checked : el.value;

    if (f === 'kind') {
      if (v === 'auto') { s.autoKind = true; s.kind = PPTM.inferKind(s); }
      else { s.autoKind = false; s.kind = v; PPTM.ensureKindData(s, v); }
      s.elx = {}; s.styleFx = {}; s.hide = {}; s.textFx = {};
      state.sel = [];
      PPTM.finalize(s);
      renderList(); renderPreview(); renderEditor();
      return;
    }
    if (f === 'body') {
      var lines = String(v).split('\n').filter(function (x) { return x.trim(); });
      s.items = lines.map(PPTM.splitItem);
      s.bullets = lines;
      if (s.autoKind) s.kind = PPTM.inferKind(s);
      PPTM.finalize(s);
      renderList(); renderPreview();
      return;
    }
    if (f === 'table') {
      var rows = String(v).split('\n').filter(function (x) { return x.trim() && x.trim().indexOf('|') === 0; })
        .map(function (line) { return line.replace(/^\|/, '').replace(/\|$/, '').split('|').map(function (c) { return c.trim(); }); });
      if (!rows.length) { s.table = null; }
      else { s.table = { headers: rows[0], rows: rows.slice(1) }; }
      if (s.autoKind) s.kind = PPTM.inferKind(s);
      PPTM.finalize(s);
      renderList(); renderPreview();
      return;
    }
    if (f === 'stats') {
      s.stats = String(v).split('\n').filter(function (x) { return x.trim(); }).map(function (line) {
        var m = line.split('|');
        return { value: parseInt(String(m[0]).replace(/[^0-9]/g, ''), 10) || 0, label: (m[1] || '').trim() };
      });
      renderList(); renderPreview();
      return;
    }
    if (f === 'summary.title' || f === 'summary.body' || f === 'summary.note') {
      s.summary = s.summary || { title: '', body: '', note: '' };
      s.summary[f.split('.')[1]] = v;
      renderPreview(); return;
    }
    if (f === 'status.label' || f === 'status.text') {
      s.status = s.status || { label: '환자 상태', text: '' };
      s.status[f.split('.')[1]] = v;
      renderPreview(); return;
    }
    if (f === 'caption') {
      if (!s.photos[0]) { s.photos.push({ dataUrl: '', w: 0, h: 0, name: 'caption' }); }
      s.photos[0].caption = v;
      renderPreview(); return;
    }
    if (f === 'caption2') {
      if (s.photos[1]) s.photos[1].caption = v;
      renderPreview(); return;
    }
    if (/^pcaption\d+$/.test(f)) {
      var ci = parseInt(f.slice(8), 10);
      if (s.photos[ci]) s.photos[ci].caption = v;
      renderPreview(); return;
    }
    if (f.indexOf('tableStyle.') === 0) {
      s.tableStyle = s.tableStyle || {};
      var tk = f.split('.')[1];
      s.tableStyle[tk] = (el.type === 'checkbox') ? !!v : ((tk === 'bw' || tk === 'bodySize') ? Number(v) : v);
      renderPreview(); return;
    }
    if (f === 'presenter' || f === 'date') { s[f] = v; renderPreview(); renderList(); return; }
    if (f === 'blink1' || f === 'blink2') {
      var pi = f === 'blink1' ? 0 : 1;
      if (s.photos[pi]) s.photos[pi].blink = !!v;
      renderPreview(); renderList(); return;
    }
    if (f === 'badge') { s.badge = parseInt(v, 10) || 1; renderList(); renderPreview(); return; }
    if (f === 'caption') { s.caption = v; renderPreview(); return; }
    if (f === 'statsCaption') { s.caption = v; renderPreview(); return; }
    if (f === 'photoFit') { s.photoFit = v; renderPreview(); return; }
    if (f === 'photoPos') { s.photoPos = v; renderPreview(); return; }
    if (f === 'motionOn') {
      s.motion.on = !!v;
      if (s.motion.on) PPTM_GIF.make(s.motion.style, { bg: state.theme.bg, accent: state.theme.accent, point: state.theme.point, point2: state.theme.point2, track: state.theme.surfaceAlt });
      renderPreview(); renderList(); return;
    }
    if (f === 'motionStyle') { s.motion.style = v; renderPreview(); return; }

    s[f] = v;
    if (f === 'title' && state.index === 0) state.deck.title = v;
    renderList(); renderPreview();
  }

  function moveSlide(from, to) {
    if (to < 0 || to >= state.deck.slides.length) return;
    var arr = state.deck.slides;
    var item = arr.splice(from, 1)[0];
    arr.splice(to, 0, item);
    state.index = to;
    renderList(); renderPreview(); renderEditor();
  }

  function addSlide() {
    var s = PPTM.newSlide('bullets');
    s.title = '새 슬라이드';
    s.bullets = [];
    s.section = (currentSlide() && currentSlide().section) || '';
    PPTM.finalize(s);
    state.deck.slides.splice(state.index + 1, 0, s);
    state.index += 1;
    renderList(); renderPreview(); renderEditor();
  }

  /* ── 이벤트 ───────────────────────────────── */
  function loadSampleKey(key) {
    var smp = PPTM.SAMPLES[key];
    if (!smp) return;
    $('rawInput').value = smp.text;
    $('deckOrg').value = smp.org;
    state.deck = PPTM.parse(smp.text, {
      org: smp.org,
      themeId: state.deck ? state.deck.themeId : 'medical',
      accent: state.deck ? state.deck.accent : null,
      fontScale: state.deck ? state.deck.fontScale : 1,
      transition: state.deck ? state.deck.transition : null
    });
    state.index = 0;
    state.sel = [];
    renderAll();
    setStatus(smp.label + ' 예시를 불러왔습니다');
    if (window.innerWidth < 1080) scrollToPreview();
  }

  var PRESETS = {
    clinical: { label: '파란톤 기본 (8장)', sample: 'clinical' },
    drpi15: { label: '핑크톤 요약 (15장)', deckKey: 'DRPI15_DECK' },
    drpi18: { label: '핑크톤 원본유지 (18장)', deckKey: 'DRPI_DECK' }
  };

  function loadPreset(key) {
    var p = PRESETS[key];
    if (!p) return;
    if (p.sample) { loadSampleKey(p.sample); return; }
    var src = PPTM[p.deckKey];
    if (!src || !src.slides || !src.slides.length) {
      setStatus(p.label + ' 자료를 찾지 못했습니다', true);
      return;
    }
    markHistory();
    var d = JSON.parse(JSON.stringify(src));
    state.deck = d;
    state.theme = PPTM.makeTheme(d);
    state.index = 0;
    state.sel = [];
    state.built = null;
    if ($('rawInput')) $('rawInput').value = '';
    if ($('deckOrg')) $('deckOrg').value = d.org || '';
    renderAll();
    var photoN = d.slides.reduce(function (n, sl) { return n + (sl.photos || []).length; }, 0);
    setStatus(p.label + ' 을 불러왔습니다 · ' + d.slides.length + '장 · 사진 ' + photoN + '컷');
    if (window.innerWidth < 1080) scrollToPreview();
  }

  function loadDrpi() { loadPreset('drpi18'); }

  function bind() {
    $('btnParse').addEventListener('click', function () {
      var text = $('rawInput').value;
      if (!text.trim()) { setStatus('내용을 먼저 붙여넣어 주세요', true); return; }
      state.deck = PPTM.parse(text, {
        org: $('deckOrg').value.trim(),
        themeId: state.deck ? state.deck.themeId : 'medical',
        accent: state.deck ? state.deck.accent : null,
        fontScale: state.deck ? state.deck.fontScale : 1,
        transition: state.deck ? state.deck.transition : null
      });
      state.index = 0;
      renderAll();
      $('deckTitle').value = state.deck.title || '';
      setStatus(state.deck.slides.length + '장을 만들었습니다');
      if (window.innerWidth < 1080) {
        scrollToPreview();
      }
    });

    $('sampleChips').addEventListener('click', function (e) {
      var btn = e.target.closest('button[data-sample]');
      if (!btn) return;
      loadSampleKey(btn.dataset.sample);
    });

    if ($('btnLoadDrpi')) $('btnLoadDrpi').addEventListener('click', function () { loadPreset('drpi18'); });
    if ($('btnLoadDrpi15')) $('btnLoadDrpi15').addEventListener('click', function () { loadPreset('drpi15'); });
    if ($('btnLoadSample')) $('btnLoadSample').addEventListener('click', function () { loadPreset('clinical'); });

    $('themeList').addEventListener('click', function (e) {
      var btn = e.target.closest('button[data-theme]');
      if (!btn) return;
      state.deck.themeId = btn.dataset.theme;
      state.deck.accent = null;
      state.deck.colors = null;
      state.theme = PPTM.makeTheme(state.deck);
      renderAll();
    });

    $('colorBox').addEventListener('input', function (e) {
      if (e.target && e.target.dataset && e.target.dataset.color) setColor(e.target.dataset.color, e.target.value);
    });
    $('colorBox').addEventListener('click', function (e) {
      var chip = e.target.closest('[data-chip-color]');
      if (chip) setColor(chip.dataset.chipColor, chip.dataset.val);
    });
    $('fontSelect').addEventListener('change', function () {
      state.deck.font = this.value;
      state.theme = PPTM.makeTheme(state.deck);
      renderList(); renderPreview();
    });
    if ($('btnResetForm')) $('btnResetForm').addEventListener('click', function () {
      resetLocal();
      localStorage.removeItem('odotok_ppt_form_v1');
      location.reload();
    });
    $('btnColorReset').addEventListener('click', function () {
      state.deck.colors = null;
      state.deck.accent = null;
      state.theme = PPTM.makeTheme(state.deck);
      renderAll();
    });

    $('deckTitle').addEventListener('input', function () {
      state.deck.title = this.value;
      renderPreview();
    });
    $('deckOrg').addEventListener('input', function () {
      state.deck.org = this.value;
      renderPreview();
    });

    $('slideList').addEventListener('click', function (e) {
      var mv = e.target.closest('button[data-move]');
      if (mv) {
        e.stopPropagation();
        var item = e.target.closest('.slide-item');
        var idx = parseInt(item.dataset.idx, 10);
        moveSlide(idx, idx + parseInt(mv.dataset.move, 10));
        return;
      }
      var btn = e.target.closest('.slide-item');
      if (!btn) return;
      state.index = parseInt(btn.dataset.idx, 10);
      renderList(); renderPreview(true); renderEditor();
    });

    $('btnAddSlide').addEventListener('click', function () { openTpl('add'); });
    if ($('btnAddSlideTop')) $('btnAddSlideTop').addEventListener('click', function () { openTpl('add'); });
    if ($('tplGrid')) {
      $('tplGrid').addEventListener('click', function (e) {
        var b = e.target.closest('[data-tpl]');
        if (b) chooseTpl(b.dataset.tpl);
      });
    }
    if ($('btnTplClose')) $('btnTplClose').addEventListener('click', closeTpl);
    if ($('btnTplClose2')) $('btnTplClose2').addEventListener('click', closeTpl);
    if ($('tplModal')) $('tplModal').addEventListener('click', function (e) { if (e.target === this) closeTpl(); });
    if ($('tplList')) {
      $('tplList').innerHTML = TEMPLATES.map(function (tp) {
        return '<button type="button" class="tplbtn" data-tpl="' + tp.id + '">' + tp.name + '</button>';
      }).join('');
      $('tplList').addEventListener('click', function (e) {
        var b = e.target.closest('[data-tpl]');
        if (b) addTemplate(b.dataset.tpl);
      });
    }
    $('btnReorder').addEventListener('click', function () {
      state.reorder = !state.reorder;
      var full = this.querySelector('.btxt'), mini = this.querySelector('.btxt-mini');
      if (full) full.textContent = state.reorder ? '순서 편집 끝내기' : '순서 편집';
      if (mini) mini.textContent = state.reorder ? '끝내기' : '순서';
      renderList();
    });

    $('prevBtn').addEventListener('click', function () {
      if (state.index > 0) { state.index -= 1; renderList(); renderPreview(true); renderEditor(); }
    });
    $('nextBtn').addEventListener('click', function () {
      if (state.index < state.deck.slides.length - 1) { state.index += 1; renderList(); renderPreview(true); renderEditor(); }
    });

    /* ── 글자 크기 · 전환 세팅 ── */
    if ($('fontScale')) {
      $('fontScale').addEventListener('input', function () { setFontScale(this.value); });
    }
    document.querySelectorAll('[data-fs]').forEach(function (b) {
      b.addEventListener('click', function () { setFontScale(b.dataset.fs); });
    });
    if ($('transType')) $('transType').addEventListener('change', function () { setTransition(false); });
    if ($('transSpeed')) $('transSpeed').addEventListener('change', function () { setTransition(false); });
    if ($('btnPlay')) $('btnPlay').addEventListener('click', function () { renderPreview(true); setStatus('전환 미리보기'); });

    var editor = $('editor');
    editor.addEventListener('input', function (e) {
      var t = e.target;
      if (t && t.dataset && t.dataset.ov !== undefined) {
        var ov = currentSlide().overlays[parseInt(t.dataset.ov, 10)];
        if (ov) {
          var k = t.dataset.k;
          var val = parseFloat(t.value);
          if (!isNaN(val)) {
            ov[k] = val;
            if (k === 'w') ov.h = val / (ov.ratio || 1.4);
            renderPreview();
          }
        }
        return;
      }
      if (t && t.dataset && t.dataset.free) {
        var fr = freeById(t.dataset.free);
        if (fr) {
          var k2 = t.dataset.k;
          if (k2 === 'title' || k2 === 'body' || k2 === 'text') fr[k2] = t.value;
          else {
            var nv = parseFloat(t.value);
            if (!isNaN(nv)) {
              fr[k2] = nv;
              if (k2 === 'w' && fr.ratio) fr.h = Math.max(0.2, nv / fr.ratio);
            }
          }
          renderPreview();
          if (k2 === 'x' || k2 === 'y' || k2 === 'w' || k2 === 'h') renderSelection();
          scheduleSave();
        }
        return;
      }
      if (t && t.dataset && t.dataset.field) applyField(t);
    });
    editor.addEventListener('change', function (e) {
      if (e.target && e.target.dataset && e.target.dataset.field) applyField(e.target);
      if (e.target && e.target.dataset && e.target.dataset.gifstyle !== undefined) {
        var gi = parseInt(e.target.dataset.gifstyle, 10);
        if (currentSlide().gifs && currentSlide().gifs[gi]) {
          currentSlide().gifs[gi].style = e.target.value;
          renderPreview();
        }
      }
      if (e.target && e.target.id === 'overlayInput' && e.target.files && e.target.files[0]) {
        readImage(e.target.files[0]).then(function (im) {
          addOverlay(im);
        }).catch(function (err) { setStatus('사진을 읽지 못했습니다: ' + err.message, true); });
        e.target.value = '';
      }
      if (e.target && e.target.id === 'freeMedia' && e.target.files && e.target.files[0]) {
        var fm = e.target.files[0];
        readImage(fm).then(function (im) {
          var ratio = (im.w || 4) / (im.h || 3);
          var w = 4.0, h = w / ratio;
          var spot = freeSpot(w, h);
          addFreeElement({
            t: /gif/i.test(fm.type) ? 'gif' : 'image', name: /gif/i.test(fm.type) ? 'GIF' : '사진',
            src: im.dataUrl, x: spot.x, y: spot.y, w: w, h: h, rot: 0, ratio: ratio
          });
        }).catch(function (err) { setStatus('파일을 읽지 못했습니다: ' + err.message, true); });
        e.target.value = '';
      }
      if (e.target && e.target.id === 'freeVideo' && e.target.files && e.target.files[0]) {
        var fv = e.target.files[0];
        setStatus('영상을 불러오는 중…');
        readVideo(fv).then(function (v) {
          var ratio = (v.w || 16) / (v.h || 9);
          var w = 4.4, h = w / ratio;
          var spot = freeSpot(w, h);
          addFreeElement({ t: 'video', name: '영상', src: v.dataUrl, poster: v.poster, x: spot.x, y: spot.y, w: w, h: h, rot: 0, ratio: ratio });
          setStatus('영상을 넣었습니다 · 발표 모드에서 재생됩니다');
        }).catch(function (err) { setStatus('영상을 읽지 못했습니다: ' + err.message, true); });
        e.target.value = '';
      }
      if (e.target && e.target.id === 'photoInput' && e.target.files) {
        var files = Array.prototype.slice.call(e.target.files);
        Promise.all(files.map(readImage)).then(function (imgs) {
          var s = currentSlide();
          imgs.forEach(function (im) { s.photos.push(im); });
          if (s.autoKind) { s.kind = PPTM.inferKind(s); PPTM.finalize(s); }
          if (imgs.length) setStatus(imgs.length + '장 사진을 넣었습니다' + (s.kind === 'compare' ? ' · 비교 카드로 배치했습니다' : ''));
          renderEditor(); renderPreview(); renderList();
        }).catch(function (err) {
          setStatus('사진을 읽지 못했습니다: ' + err.message, true);
        });
        e.target.value = '';
      }
    });
    editor.addEventListener('click', function (e) {
      var btn = e.target.closest('button[data-act]');
      if (!btn) return;
      var act = btn.dataset.act;
      var s = currentSlide();
      if (act === 'up') moveSlide(state.index, state.index - 1);
      else if (act === 'down') moveSlide(state.index, state.index + 1);
      else if (act === 'dup') {
        var copy = JSON.parse(JSON.stringify(s));
        copy.id = 's' + Date.now();
        state.deck.slides.splice(state.index + 1, 0, copy);
        state.index += 1;
        renderList(); renderPreview(); renderEditor();
      } else if (act === 'del') {
        markHistory();
        if (state.deck.slides.length <= 1) { setStatus('슬라이드는 최소 한 장 필요합니다', true); return; }
        state.deck.slides.splice(state.index, 1);
        state.index = Math.max(0, state.index - 1);
        renderList(); renderPreview(); renderEditor();
      } else if (act === 'delPhoto') {
        s.photos.splice(parseInt(btn.dataset.idx, 10), 1);
        renderEditor(); renderPreview(); renderList();
      } else if (act === 'savePhoto') {
        var pi = parseInt(btn.dataset.idx, 10);
        var pp0 = (s.photos || [])[pi];
        if (pp0) {
          var src0 = pp0.dataUrl || pp0.src;
          var nm0 = pp0.name || origNameOf({ photoIdx: pi, src: src0 });
          saveSrc(src0, nm0);
          setStatus('원본 사진을 저장합니다 · ' + nm0);
        }
      } else if (act === 'rowAdd') {
        if (!s.table) s.table = { headers: ['구분', '내용'], rows: [] };
        var cols = s.table.headers.length;
        var last = s.table.rows[s.table.rows.length - 1] || [];
        s.table.rows.push(new Array(cols).fill(''));
        renderEditor(); renderPreview(); renderList();
      } else if (act === 'rowDel') {
        if (s.table && s.table.rows.length > 1) { s.table.rows.pop(); renderEditor(); renderPreview(); renderList(); }
      } else if (act === 'colAdd') {
        if (!s.table) s.table = { headers: ['구분', '내용'], rows: [] };
        s.table.headers.push('칸 ' + (s.table.headers.length + 1));
        s.table.rows.forEach(function (r) { r.push(''); });
        renderEditor(); renderPreview(); renderList();
      } else if (act === 'colDel') {
        if (s.table && s.table.headers.length > 1) {
          s.table.headers.pop();
          s.table.rows.forEach(function (r) { r.pop(); });
          renderEditor(); renderPreview(); renderList();
        }
      } else if (act === 'delOv') {
        s.overlays.splice(parseInt(btn.dataset.idx, 10), 1);
        renderEditor(); renderPreview(); renderList();
      } else if (act === 'tplApply') {
        openTpl('apply');
      } else if (act === 'freeAdd') {
        var kind = btn.dataset.kind, shape = btn.dataset.shape;
        var spot = freeSpot(4.2, 2.6);
        if (kind === 'card') {
          addFreeElement({ t: 'card', name: '연한 박스 카드', title: '핵심 포인트', body: '설명을 두 줄로 적습니다.\n사진 뒤 연한 박스에 굵은 제목과 연한 설명.', x: spot.x, y: spot.y, w: 4.2, h: 2.6, rot: 0 });
        } else if (kind === 'text') {
          var ts = freeSpot(4.6, 0.9);
          addFreeElement({ t: 'text', name: '글자', text: '글자를 입력하세요', x: ts.x, y: ts.y, w: 4.6, h: 0.9, rot: 0, size: 18 });
        } else if (kind === 'shape') {
          var ss = freeSpot(1.4, 1.4);
          if (shape === 'ring') addFreeElement({ t: 'shape', shape: 'ring', name: '원 테두리', x: ss.x, y: ss.y, w: 1.4, h: 1.4, rot: 0, lw: 4 });
          else if (shape === 'circle') addFreeElement({ t: 'shape', shape: 'rect', name: '원', x: ss.x, y: ss.y, w: 1.4, h: 1.4, rot: 0, round: 0.9, transparency: 20 });
          else if (shape === 'round') addFreeElement({ t: 'shape', shape: 'round', name: '둥근 사각', x: ss.x, y: ss.y, w: 2.6, h: 1.5, rot: 0 });
          else if (shape === 'square') addFreeElement({ t: 'shape', shape: 'square', name: '직각 사각', x: ss.x, y: ss.y, w: 2.2, h: 1.4, rot: 0 });
          else if (shape === 'arrow') addFreeElement({ t: 'shape', shape: 'arrow', name: '화살표', x: ss.x, y: ss.y, w: 1.8, h: 0.8, rot: 0 });
          else addFreeElement({ t: 'shape', shape: 'badge', name: '배지', text: 'NEW', x: ss.x, y: ss.y, w: 1.3, h: 0.46, rot: 0 });
        } else if (kind === 'line') {
          var ls = freeSpot(3.0, 0.2);
          var lineCol = state.theme.point || state.theme.accent;
          if (shape === 'line-h') addFreeElement({ t: 'line', name: '가로선', x: ls.x, y: 2.4, w: 3.0, h: 0, rot: 0, color: lineCol, lw: 1.5, dash: 'solid' });
          else if (shape === 'line-v') addFreeElement({ t: 'line', name: '세로선', x: 1.2, y: 1.6, w: 0, h: 2.6, rot: 0, color: lineCol, lw: 1.5, dash: 'solid' });
          else addFreeElement({ t: 'line', name: '직선', x: ls.x, y: 2.2, w: 2.8, h: 0, rot: 30, color: lineCol, lw: 1.5, dash: 'solid' });
        }
      } else if (act === 'freeDraw') {
        doSelAct('freeDraw', btn);
      } else if (act === 'delFx') {
        markHistory();
        doSelAct('delFx', btn);
      } else if (act === 'restoreHidden') {
        s.hide = {};
        clearSel();
        renderPreview(); renderEditor(); renderList(); scheduleSave();
      } else if (act === 'freeDel') {
        s.free = (s.free || []).filter(function (f) { return f.id !== btn.dataset.id; });
        state.sel = [];
        renderPreview(); renderEditor(); renderList(); scheduleSave();
      } else if (act === 'freeReplace') {
        state.pendingPhoto = { freeId: btn.dataset.id };
        $('photoReplace').click();
      } else if (act === 'rec') {
        applyRecommendation(btn);
      } else if (act === 'gifpick') {
        state.pickGif = !state.pickGif;
        renderEditor(); renderPreview();
        if (state.pickGif) {
          setStatus('미리보기에서 GIF를 놓을 곳을 클릭하세요');
          try { $('previewFrame').scrollIntoView({ block: 'center', behavior: 'smooth' }); } catch (e) {}
        }
      } else if (act === 'gifAnchor') {
        addGifFromAnchor(btn.dataset.anchor);
      } else if (act === 'delGif') {
        s.gifs.splice(parseInt(btn.dataset.idx, 10), 1);
        renderPreview(); renderEditor();
      } else if (act === 'regen') {
        setStatus('GIF를 다시 만드는 중…');
        renderPreview();
        setTimeout(function () { setStatus('포인트 GIF 준비 완료'); }, 30);
      }
    });

    $('previewFrame').addEventListener('click', function (e) {
      var r = this.getBoundingClientRect();
      var k = 13.333 / r.width;
      var x = (e.clientX - r.left) * k, y = (e.clientY - r.top) * k;
      if (state.pickGif) { addGifAt(x, y); return; }
      if (state.eyedropper) { sampleAt(e.clientX, e.clientY); return; }
      var step = badgeAt(x, y);
      if (step) {
        currentSlide().badge = step;
        renderPreview(); renderEditor(); scheduleSave();
        setStatus(step + '단계 배지로 바꿨습니다');
        return;
      }
      var node = e.target.closest ? e.target.closest('[data-el]') : null;
      if (!node) { clearSel(); return; }
      var el = builtEl(parseInt(node.dataset.el, 10));
      if (!el || el.lock) { clearSel(); return; }
      var pick = pickOf(el);
      selectEl((pick || el).id, e.shiftKey);
    });

    $('previewFrame').addEventListener('dblclick', function (e) {
      if (state.pickGif) return;
      var cell = e.target.closest ? e.target.closest('td[data-field], th[data-field]') : null;
      if (cell) { startInlineCell(cell); return; }
      var node = e.target.closest ? e.target.closest('[data-el]') : null;
      if (!node) return;
      var el = builtEl(parseInt(node.dataset.el, 10));
      if (el) { selectEl(el.id, false); startInline(el); }
    });

    $('previewFrame').addEventListener('pointerdown', function (e) {
      if (state.drawFree && e.button === 0) {
        var fr0 = this.getBoundingClientRect();
        var kk = 13.333 / fr0.width;
        var pts = [];
        var layer0 = $('selLayer');
        var svgNS0 = 'http://www.w3.org/2000/svg';
        var svg = document.createElementNS(svgNS0, 'svg');
        svg.setAttribute('width', '100%'); svg.setAttribute('height', '100%');
        svg.style.cssText = 'position:absolute;inset:0;pointer-events:none;z-index:8;overflow:visible;';
        var pl = document.createElementNS(svgNS0, 'polyline');
        pl.setAttribute('fill', 'none');
        pl.setAttribute('stroke', state.theme.point || '#C83737');
        pl.setAttribute('stroke-width', '2');
        svg.appendChild(pl); layer0.appendChild(svg);
        e.preventDefault();
        var addPt = function (ev) {
          var px = (ev.clientX - fr0.left) * kk, py = (ev.clientY - fr0.top) * kk;
          pts.push([px, py]);
          pl.setAttribute('points', pts.map(function (p) { return (p[0] * 96) + ',' + (p[1] * 96); }).join(' '));
        };
        addPt(e);
        var mv = function (ev) { addPt(ev); };
        var upFn = function () {
          window.removeEventListener('pointermove', mv);
          window.removeEventListener('pointerup', upFn);
          layer0.innerHTML = '';
          state.drawFree = false;
          if (pts.length < 4) { setStatus('선이 너무 짧습니다 · 다시 그려 주세요', true); renderPreview(); return; }
          var xs = pts.map(function (p) { return p[0]; }), ys = pts.map(function (p) { return p[1]; });
          var x0 = Math.min.apply(null, xs) - 0.06, y0 = Math.min.apply(null, ys) - 0.06;
          var x1 = Math.max.apply(null, xs) + 0.06, y1 = Math.max.apply(null, ys) + 0.06;
          var w = Math.max(0.15, x1 - x0), h = Math.max(0.15, y1 - y0);
          var norm = pts.map(function (p) {
            return [Math.max(0, Math.min(1, (p[0] - x0) / w)), Math.max(0, Math.min(1, (p[1] - y0) / h))];
          });
          addFreeElement({
            t: 'freeform', name: '자유형', path: norm, x: x0, y: y0, w: w, h: h, rot: 0,
            color: state.theme.point || '#C83737', lw: 3, dash: 'solid'
          });
          setStatus('자유형을 그렸습니다 · 위 툴바에서 색·굵기·점선을 바꾸세요');
        };
        window.addEventListener('pointermove', mv);
        window.addEventListener('pointerup', upFn);
        return;
      }
      if (state.pickFx && e.button === 0) {
        var fr = this.getBoundingClientRect();
        var k2 = 13.333 / fr.width;
        var sx0 = (e.clientX - fr.left) * k2, sy0 = (e.clientY - fr.top) * k2;
        var layer = $('selLayer');
        var rect = document.createElement('div');
        rect.className = 'fxrect';
        layer.appendChild(rect);
        e.preventDefault();
        var move = function (ev) {
          var cx = (ev.clientX - fr.left) * k2, cy = (ev.clientY - fr.top) * k2;
          var K = pxPerIn();
          var x = Math.min(sx0, cx), y = Math.min(sy0, cy);
          var w = Math.abs(cx - sx0), h = Math.abs(cy - sy0);
          rect.style.cssText = 'position:absolute;left:' + (x * K) + 'px;top:' + (y * K) + 'px;width:' + (w * K) + 'px;height:' + (h * K) + 'px;border:1.5px dashed #FF4D8D;background:rgba(255,77,141,.10);pointer-events:none;z-index:8;';
          rect.dataset.rect = JSON.stringify({ x: x, y: y, w: w, h: h });
        };
        var up = function () {
          window.removeEventListener('pointermove', move);
          window.removeEventListener('pointerup', up);
          var rr2 = rect.dataset.rect ? JSON.parse(rect.dataset.rect) : null;
          layer.innerHTML = '';
          state.pickFx = false;
          if (rr2 && rr2.w > 0.2 && rr2.h > 0.2) {
            state.fxRegion = rr2;
            setStatus('영역을 잡았습니다 · 효과 문장을 적고 [GIF 만들기]를 누르세요');
          } else {
            setStatus('영역이 너무 작습니다 · 다시 드래그해 주세요', true);
          }
          renderPreview(); renderEditor();
        };
        window.addEventListener('pointermove', move);
        window.addEventListener('pointerup', up);
        return;
      }
      if (state.pickGif || e.button !== 0) return;
      var t = e.target;
      if (t && /INPUT|TEXTAREA|SELECT/.test(t.tagName)) return;
      var node = t.closest ? t.closest('[data-el]') : null;
      if (!node) return;
      var el = builtEl(parseInt(node.dataset.el, 10));
      if (!el || el.lock) return;
      var pick = pickOf(el);
      if (!pick) return;
      if (e.shiftKey) return;
      if (state.sel.indexOf(pick.id) < 0) selectEl(pick.id, false);
      startGesture(e, pick, 'move');
    });

    $('selLayer').addEventListener('pointerdown', function (e) {
      var h = e.target.closest ? e.target.closest('.hs') : null;
      if (!h) return;
      var el = builtEl(parseInt(h.dataset.el, 10));
      if (!el) return;
      e.preventDefault(); e.stopPropagation();
      if (h.dataset.rot) startGesture(e, el, 'rotate');
      else startGesture(e, el, 'resize', h.dataset.dir);
    });

    document.addEventListener('pointerdown', function (e) {
      if (!state.sel.length) return;
      var inFrame = e.target.closest && (e.target.closest('#previewFrame') || e.target.closest('#selLayer') || e.target.closest('#inlineEdit') || e.target.closest('#editBar'));
      if (!inFrame) clearSel();
    });

    if ($('editBar')) {
      $('editBar').addEventListener('click', function (e) {
        var b = e.target.closest('button');
        if (!b || b.disabled) return;
        if (b.dataset.fmt) applyFmt(b.dataset.fmt);
        else if (b.dataset.align) applyAlign(b.dataset.align);
        else if (b.dataset.selact) doSelAct(b.dataset.selact, b);
      });
    }

    var ctx = $('ctxMenu');
    if (ctx) {
      $('previewFrame').addEventListener('contextmenu', function (e) {
        var imNode = e.target && e.target.tagName === 'IMG' ? e.target : (e.target.closest ? e.target.closest('img') : null);
        if (imNode) { ctx.hidden = true; return; }   /* 사진 위에서는 브라우저 기본 메뉴(이미지를 다른 이름으로 저장) */
        e.preventDefault();
        var node = e.target.closest ? e.target.closest('[data-el]') : null;
        if (node) {
          var el = builtEl(parseInt(node.dataset.el, 10));
          if (el && !el.lock) {
            var p2 = pickOf(el);
            if (state.sel.indexOf(p2.id) < 0) selectEl(p2.id, false);
          }
        }
        updateCtx();
        ctx.hidden = false;
        var vw = window.innerWidth, vh = window.innerHeight;
        ctx.style.left = Math.min(e.clientX, vw - 210) + 'px';
        ctx.style.top = Math.min(e.clientY, vh - 260) + 'px';
      });
      ctx.addEventListener('click', function (e) {
        var b = e.target.closest('button');
        if (!b || b.disabled) return;
        ctx.hidden = true;
        doSelAct(b.dataset.ctx, b);
      });
      document.addEventListener('click', function (e) {
        if (!e.target.closest || !e.target.closest('#ctxMenu')) ctx.hidden = true;
      });
      document.addEventListener('pointerdown', function (e) {
        if (e.button === 2) return;
        if (!e.target.closest || !e.target.closest('#ctxMenu')) ctx.hidden = true;
      }, true);
    }

    if ($('shapeLine')) $('shapeLine').addEventListener('input', function () { applyShapeStyle('linecolor', this.value); });
    if ($('shapeFillColor')) $('shapeFillColor').addEventListener('input', function () { applyShapeStyle('fillcolor', this.value); });
    if ($('shapeFillMode')) $('shapeFillMode').addEventListener('change', function () { applyShapeStyle('fillmode', this.value); });
    if ($('shapeLw')) $('shapeLw').addEventListener('change', function () { applyShapeStyle('lw', this.value); });
    if ($('shapeDash')) $('shapeDash').addEventListener('change', function () { applyShapeStyle('dash', this.value); });
    if ($('shapeText')) $('shapeText').addEventListener('input', function () { applyShapeStyle('textcolor', this.value); });
    if ($('eyeLine')) $('eyeLine').addEventListener('click', function () { pickColor('line'); });
    if ($('eyeFill')) $('eyeFill').addEventListener('click', function () { pickColor('fill'); });
    if ($('eyeText')) $('eyeText').addEventListener('click', function () { pickColor('text'); });
    if ($('shapeRound')) $('shapeRound').addEventListener('input', function () { applyShapeStyle('round', this.value); });
    if ($('btnBlinkGif')) $('btnBlinkGif').addEventListener('click', makeBlinkGif);
    if ($('editor')) $('editor').addEventListener('click', function (e) {
      var chip = e.target.closest('[data-fxchip]');
      if (chip) {
        var inp = $('fxText');
        if (inp) { inp.value = chip.dataset.fxchip; inp.focus(); }
        return;
      }
      var pick = e.target.closest('[data-act="fxPick"], [data-act="fxMake"]');
      if (pick) {
        e.stopPropagation();
        doSelAct(pick.dataset.act, pick);
      }
    }, true);
    if ($('ieOk')) $('ieOk').addEventListener('click', commitInline);
    if ($('ieCancel')) $('ieCancel').addEventListener('click', cancelInline);
    if ($('inlineEdit')) $('inlineEdit').addEventListener('pointerdown', function (e) { e.stopPropagation(); });
    if ($('inlineInput')) $('inlineInput').addEventListener('keydown', function (e) {
      if (e.key === 'Escape') { e.preventDefault(); cancelInline(); }
      else if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); commitInline(); }
    });
    if ($('photoReplace')) $('photoReplace').addEventListener('change', function () {
      var f = this.files && this.files[0];
      if (!f) return;
      var pend = state.pendingPhoto || {};
      readImage(f).then(function (im) {
        var s = currentSlide();
        if (pend.freeId) {
          var fr = freeById(pend.freeId);
          if (fr) {
            fr.src = im.dataUrl;
            fr.t = /gif/i.test(f.type) ? 'gif' : 'image';
            if (fr.ratio) fr.h = fr.w / fr.ratio;
          }
        } else if (pend.photoIdx !== undefined) {
          s.photos[pend.photoIdx] = im;
          if (s.autoKind) s.kind = PPTM.inferKind(s);
          PPTM.finalize(s);
        }
        state.pendingPhoto = null;
        renderPreview(); renderEditor(); renderList(); scheduleSave();
        setStatus('사진을 바꿨습니다');
      }).catch(function (err) { setStatus('사진을 읽지 못했습니다: ' + err.message, true); });
      this.value = '';
    });

    $('btnShow').addEventListener('click', openShow);
    $('btnShowClose').addEventListener('click', closeShow);
    $('showPrev').addEventListener('click', function (e) { e.stopPropagation(); showStep(-1); });
    $('showNext').addEventListener('click', function (e) { e.stopPropagation(); showStep(1); });

    /* 마우스 휠 (280ms 디바운스) */
    var wheelLock = 0;
    $('showMode').addEventListener('wheel', function (e) {
      e.preventDefault();
      var now = Date.now();
      if (now < wheelLock) return;
      if (Math.abs(e.deltaY) < 8) return;
      wheelLock = now + 300;
      showStep(e.deltaY > 0 ? 1 : -1);
    }, { passive: false });

    /* 터치 스와이프 */
    var tx0 = null, ty0 = null;
    $('showStage').addEventListener('touchstart', function (e) {
      var t = e.changedTouches[0]; tx0 = t.clientX; ty0 = t.clientY;
    }, { passive: true });
    $('showStage').addEventListener('touchend', function (e) {
      if (tx0 === null) return;
      var t = e.changedTouches[0];
      var dx = t.clientX - tx0, dy = t.clientY - ty0;
      tx0 = null;
      if (Math.abs(dx) > 45 && Math.abs(dx) > Math.abs(dy)) showStep(dx < 0 ? 1 : -1);
    }, { passive: true });

    $('showStage').addEventListener('click', function (e) {
      var r = this.getBoundingClientRect();
      if ((e.clientX - r.left) < r.width * 0.35) showStep(-1); else showStep(1);
    });

    document.addEventListener('keydown', function (e) {
      var tag = (e.target && e.target.tagName) || '';
      var typing = /INPUT|TEXTAREA|SELECT/.test(tag) || (e.target && e.target.isContentEditable);
      var inShow = !$('showMode').hidden;
      if (inShow) {
        if (e.key === 'Escape') { e.preventDefault(); closeShow(); }
        else if (e.key === 'ArrowRight' || e.key === 'PageDown' || e.key === ' ' || e.key === 'Enter') { e.preventDefault(); showStep(1); }
        else if (e.key === 'ArrowLeft' || e.key === 'PageUp') { e.preventDefault(); showStep(-1); }
        return;
      }
      if (typing) return;
      if ((e.ctrlKey || e.metaKey) && (e.key === 'z' || e.key === 'Z')) { e.preventDefault(); if (e.shiftKey) redo(); else undo(); return; }
      if ((e.ctrlKey || e.metaKey) && (e.key === 'y' || e.key === 'Y')) { e.preventDefault(); redo(); return; }
      if ((e.ctrlKey || e.metaKey) && (e.key === 'c' || e.key === 'C')) { e.preventDefault(); copySelection(); return; }
      if ((e.ctrlKey || e.metaKey) && (e.key === 'v' || e.key === 'V')) { e.preventDefault(); pasteClipboard(); return; }
      if ((e.key === 'Delete' || e.key === 'Backspace') && state.sel.length) { e.preventDefault(); deleteSelection(); return; }
      if (e.key === 'F5' && e.shiftKey) { e.preventDefault(); openShow(); }
      else if (e.key === 'p' || e.key === 'P') { e.preventDefault(); openShow(); }
    });

    window.addEventListener('resize', function () {
      if (!$('showMode').hidden) showRender(state.index, false);
    });

    $('btnDownload').addEventListener('click', download);
    $('btnDownload2').addEventListener('click', download);
    if ($('btnUndo')) $('btnUndo').addEventListener('click', undo);
    if ($('btnRedo')) $('btnRedo').addEventListener('click', redo);
    if ($('btnPdf')) $('btnPdf').addEventListener('click', exportPdf);
    if ($('btnPdf2')) $('btnPdf2').addEventListener('click', exportPdf);

    bindPhotoEditor();
    $('btnGuide').addEventListener('click', function () { $('guideModal').hidden = false; });
    $('btnGuideClose').addEventListener('click', function () { $('guideModal').hidden = true; });

    var lastW = 0;
    var frameEl = $('previewFrame');
    function onResize() {
      if (!state.deck) return;
      var w = frameEl.clientWidth;
      if (Math.abs(w - lastW) < 2) return;
      lastW = w;
      renderPreview();
    }
    window.addEventListener('resize', onResize);
    window.addEventListener('orientationchange', function () { setTimeout(onResize, 120); });
    if (window.ResizeObserver) {
      new ResizeObserver(onResize).observe(frameEl);
    }
    setTimeout(onResize, 60);
  }

  /* ── PDF 저장 (모든 슬라이드 16:9) ─────────── */
  function buildSlideNode(s, i, host) {
    var deck = state.deck, theme = state.theme;
    var built = PPTM.buildSlide(deck, s, i, deck.slides.length, theme);
    var frame = document.createElement('div');
    frame.className = 'pdf-slide';
    frame.style.cssText = 'position:relative;width:1280px;height:720px;overflow:hidden;background:' + built.bg + ';';
    /* 문서에 붙인 뒤에 그려야 clientWidth=1280 로 잡혀 100% 크기로 캡처된다 */
    if (host) { host.innerHTML = ''; host.appendChild(frame); }
    PPTM.mountSlide(frame, built, theme, { anim: 'none' });
    frame.style.height = '720px';
    return { frame: frame, built: built };
  }

  function exportPdfFallback() {
    var deck = state.deck;
    var old = document.getElementById('printDeck');
    if (old) old.remove();
    var host = document.createElement('div');
    host.id = 'printDeck';
    deck.slides.forEach(function (s, i) {
      var pg = document.createElement('div');
      pg.className = 'print-page';
      host.appendChild(pg);
      buildSlideNode(s, i, pg);
    });
    document.body.appendChild(host);
    setStatus('인쇄 창에서 “PDF로 저장”을 고르세요');
    setTimeout(function () {
      window.print();
      setTimeout(function () { host.remove(); }, 1200);
    }, 250);
  }

  function exportPdf() {
    var deck = state.deck;
    if (!deck) return;
    if (!window.html2canvas || !window.jspdf) { exportPdfFallback(); return; }
    var jsPDF = window.jspdf.jsPDF;
    var pdf = new jsPDF({ orientation: 'landscape', unit: 'pt', format: [960, 540], compress: true });
    var host = document.createElement('div');
    host.style.cssText = 'position:fixed;left:-20000px;top:0;width:1280px;height:720px;overflow:hidden;background:#fff;';
    document.body.appendChild(host);
    var btns = [$('btnPdf'), $('btnPdf2')];
    btns.forEach(function (b) { if (b) b.disabled = true; });
    setStatus('PDF를 만드는 중… (1/' + deck.slides.length + ')');
    var i = 0;
    function step() {
      if (i >= deck.slides.length) {
        pdf.save(safeName(deck.title) + '.pdf');
        host.remove();
        btns.forEach(function (b) { if (b) b.disabled = false; });
        setStatus('PDF를 저장했습니다 · ' + deck.slides.length + '장');
        return;
      }
      var made = buildSlideNode(deck.slides[i], i, host);
      setStatus('PDF를 만드는 중… (' + (i + 1) + '/' + deck.slides.length + ')');
      var go = function () {
        window.html2canvas(made.frame, {
          scale: 2, backgroundColor: made.built.bg, width: 1280, height: 720,
          logging: false, useCORS: true, allowTaint: true
        }).then(function (cv) {
          var img = cv.toDataURL('image/jpeg', 0.93);
          if (i > 0) pdf.addPage([960, 540], 'landscape');
          pdf.addImage(img, 'JPEG', 0, 0, 960, 540);
          i += 1;
          setTimeout(step, 30);
        }).catch(function (err) {
          console.error(err);
          setStatus('PDF를 만들지 못했습니다: ' + err.message, true);
          host.remove();
          btns.forEach(function (b) { if (b) b.disabled = false; });
        });
      };
      if (document.fonts && document.fonts.ready) document.fonts.ready.then(function () { setTimeout(go, 80); });
      else setTimeout(go, 120);
    }
    step();
  }

  function download() {
    var name = safeName(state.deck.title) + '.pptx';
    setStatus('PPTX를 만드는 중…');
    var btns = [$('btnDownload'), $('btnDownload2')];
    btns.forEach(function (b) { b.disabled = true; });
    setTimeout(function () {
      try {
        var p = PPTM.exportPptx(state.deck, state.theme, name);
        Promise.resolve(p).then(function () {
          setStatus('저장했습니다 · ' + name);
        }).catch(function (err) {
          console.error(err);
          setStatus('내보내기 실패: ' + err.message, true);
        }).then(function () {
          btns.forEach(function (b) { b.disabled = false; });
        });
      } catch (err) {
        console.error(err);
        setStatus('내보내기 실패: ' + err.message, true);
        btns.forEach(function (b) { b.disabled = false; });
      }
    }, 30);
  }

  function init() {
    var chips = $('sampleChips');
    Object.keys(PPTM.SAMPLES).forEach(function (k) {
      var b = document.createElement('button');
      b.type = 'button';
      b.dataset.sample = k;
      b.textContent = '예시: ' + PPTM.SAMPLES[k].label;
      chips.appendChild(b);
    });

    var sample = PPTM.SAMPLES.clinical;
    var saved = loadLocal();
    if (saved) {
      state.deck = saved.deck;
      state.index = Math.min(saved.index || 0, saved.deck.slides.length - 1);
      $('rawInput').value = saved.raw || '';
      $('deckOrg').value = saved.deck.org || '';
    } else {
      $('rawInput').value = sample.text;
      $('deckOrg').value = sample.org;
      state.deck = PPTM.parse(sample.text, { org: sample.org, themeId: 'medical' });
      state.index = 0;
    }
    bind();
    renderAll();
    setStatus(saved ? '저장해 둔 폼을 불러왔습니다 · 내용만 바꿔 이어서 쓰세요' : '예시로 시작합니다 · 내용을 바꾸고 슬라이드 만들기를 누르세요');

    window.__pptm = {
      state: state,
      parse: PPTM.parse,
      build: function () { renderAll(); },
      exportPptx: function () { return PPTM.exportPptx(state.deck, state.theme, safeName(state.deck.title) + '.pptx'); },
      exportPdf: exportPdf,
      addTemplate: addTemplate,
      loadDrpi: loadDrpi,
      loadPreset: loadPreset,
      loadSample: loadSampleKey,
      setDeck: function (d) { state.deck = d; state.index = 0; state.sel = []; state.hist = []; state.future = []; renderAll(); },
      templateSlide: templateSlide,
      select: function (id) { selectEl(id, false); },
      sel: function () { return state.sel.slice(); },
      render: function () { renderAll(); },
      openTpl: openTpl,
      inlineEdit: function () { var el = selEls()[0]; return el ? startInline(el) : false; }
    };
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
})();
