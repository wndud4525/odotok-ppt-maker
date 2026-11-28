/* 오도독 PPT — 웹(HTML) 렌더러 */
window.PPTM = window.PPTM || {};

(function () {
  var PX = 96; /* 1인치 = 96px, 슬라이드는 1280x720 */

  function lum(hex) {
    var h = String(hex || '#FFFFFF').replace('#', '');
    if (h.length === 3) h = h[0] + h[0] + h[1] + h[1] + h[2] + h[2];
    var r = parseInt(h.slice(0, 2), 16) / 255, g = parseInt(h.slice(2, 4), 16) / 255, b = parseInt(h.slice(4, 6), 16) / 255;
    return 0.2126 * r + 0.7152 * g + 0.0722 * b;
  }

  PPTM.motionColors = function (bg, theme) {
    if (lum(bg) < 0.55) {
      return { accent: '#FFFFFF', point: theme.point2 || '#FFD27A', point2: '#FFE28A', track: 'rgba(255,255,255,0.28)' };
    }
    return { accent: theme.accent, point: theme.point, point2: theme.point2, track: theme.surfaceAlt };
  };

  function fillOf(f) {
    if (!f) return 'transparent';
    if (typeof f === 'string') return f;
    var c = f.color || '#000000';
    var a = f.transparency === undefined ? 1 : 1 - f.transparency / 100;
    if (a >= 1) return c;
    var h = c.replace('#', '');
    if (h.length === 3) h = h[0] + h[0] + h[1] + h[1] + h[2] + h[2];
    return 'rgba(' + parseInt(h.slice(0, 2), 16) + ',' + parseInt(h.slice(2, 4), 16) + ',' + parseInt(h.slice(4, 6), 16) + ',' + a + ')';
  }

  function abs(el, node) {
    node.dataset.el = el.id;
    if (el.name) node.dataset.name = el.name;
    if (el.free) node.dataset.free = el.freeId || '1';
    if (el.lock) node.dataset.lock = '1';
    if (el.field) node.dataset.field = el.field;
    if (el.badgeStep) node.dataset.badgeStep = el.badgeStep;
    if (el.editable) node.dataset.editable = '1';
    var tf = '';
    if (el.rot) tf += 'rotate(' + el.rot + 'deg) ';
    if (el.flipX || el.flipY) tf += 'scale(' + (el.flipX ? -1 : 1) + ',' + (el.flipY ? -1 : 1) + ')';
    if (tf) { node.style.transform = tf.trim(); node.style.transformOrigin = 'center center'; }
    node.style.position = 'absolute';
    node.style.left = (el.x * PX) + 'px';
    node.style.top = (el.y * PX) + 'px';
    node.style.width = (el.w * PX) + 'px';
    node.style.height = (el.h * PX) + 'px';
  }

  function textNode(paras, theme, opt) {
    var box = document.createElement('div');
    box.style.display = 'flex';
    box.style.flexDirection = 'column';
    box.style.justifyContent = opt.valign === 'middle' ? 'center' : 'flex-start';
    box.style.alignItems = 'stretch';
    box.style.overflow = 'hidden';
    if (opt.nowrap) { box.style.whiteSpace = 'nowrap'; box.style.overflow = 'visible'; }
    paras.forEach(function (p) {
      var row = document.createElement('div');
      row.style.display = 'flex';
      row.style.alignItems = 'flex-start';
      if (opt.nowrap) row.style.whiteSpace = 'nowrap';
      row.style.textAlign = p.align || opt.align || 'left';
      row.style.justifyContent = (p.align || opt.align) === 'center' ? 'center' : (p.align || opt.align) === 'right' ? 'flex-end' : 'flex-start';
      if (p.spaceBefore) row.style.marginTop = (p.spaceBefore / 72 * PX) + 'px';
      if (p.spaceAfter) row.style.marginBottom = (p.spaceAfter / 72 * PX) + 'px';
      row.style.lineHeight = String(p.lineSpacing || 1.34);
      if (p.spacing) row.style.letterSpacing = (p.spacing * 0.01) + 'em';
      if (p.bullet) {
        var mk = document.createElement('span');
        mk.textContent = '▪';
        mk.style.color = p.bulletColor || theme.accent;
        mk.style.flex = '0 0 auto';
        mk.style.width = (0.26 * PX) + 'px';
        mk.style.fontSize = ((p.runs[0] && p.runs[0].size) || 12) * PX / 72 * 0.9 + 'px';
        mk.style.lineHeight = String(p.lineSpacing || 1.34);
        row.appendChild(mk);
      }
      var spanWrap = document.createElement('span');
      spanWrap.style.flex = '1 1 auto';
      spanWrap.style.wordBreak = 'keep-all';
      spanWrap.style.overflowWrap = 'break-word';
      p.runs.forEach(function (r) {
        var sp = document.createElement('span');
        sp.textContent = r.text;
        if (r.size) sp.style.fontSize = (r.size * PX / 72) + 'px';
        if (r.w) sp.style.fontWeight = String(r.w);
        else if (r.bold) sp.style.fontWeight = '700';
        if (r.italic) sp.style.fontStyle = 'italic';
        if (r.color) sp.style.color = r.color;
        /* **강조** — 은은한 하이라이트 바 */
        if (r.hl) {
          sp.style.background = r.hl;
          sp.style.padding = '0.02em 0.12em';
          sp.style.margin = '0 -0.02em';
          sp.style.boxDecorationBreak = 'clone';
          sp.style.webkitBoxDecorationBreak = 'clone';
        }
        spanWrap.appendChild(sp);
      });
      row.appendChild(spanWrap);
      box.appendChild(row);
    });
    return box;
  }

  PPTM.renderSlide = function (built, theme, opt) {
    opt = opt || {};
    var root = document.createElement('div');
    root.className = 'sl-canvas';
    root.style.width = (13.333 * PX) + 'px';
    root.style.height = (7.5 * PX) + 'px';
    root.style.position = 'absolute';
    root.style.top = '0';
    root.style.left = '0';
    root.style.overflow = 'hidden';
    root.style.background = built.bg;
    root.style.fontFamily = '"' + theme.font + '", "Pretendard Variable", "Pretendard", "Noto Sans KR", "Nanum Gothic", "Malgun Gothic", "Apple SD Gothic Neo", sans-serif';

    built.elements.forEach(function (el) {
      if (el.hidden) return;
      var node;
      if (el.t === 'rect') {
        node = document.createElement('div');
        abs(el, node);
        node.style.background = fillOf(el.fill);
        if (el.round) node.style.borderRadius = (el.round * PX) + 'px';
        if (el.line) node.style.border = (el.lw || 0.75) / 72 * PX + 'px solid ' + el.line;
      } else if (el.t === 'ellipse') {
        node = document.createElement('div');
        abs(el, node);
        node.style.background = fillOf(el.fill);
        node.style.borderRadius = '50%';
        if (el.line) node.style.border = ((el.lw || 1) / 72 * PX) + 'px solid ' + el.line;
      } else if (el.t === 'line') {
        node = document.createElement('div');
        abs(el, node);
        var lwpx = Math.max(1, ((el.lw || 1) / 72) * PX);
        var dstyle = el.dash === 'dash' ? 'dashed' : (el.dash === 'sysDot' || el.dash === 'dot') ? 'dotted' : 'solid';
        node.style.background = 'transparent';
        if (Math.abs(el.w) < 0.002 || Math.abs(el.h) > Math.abs(el.w)) {
          node.style.width = '0px';
          node.style.height = (Math.abs(el.h) * PX) + 'px';
          node.style.left = (el.x * PX - lwpx / 2) + 'px';
          node.style.borderLeft = lwpx + 'px ' + dstyle + ' ' + el.color;
        } else {
          node.style.height = '0px';
          node.style.width = (el.w * PX) + 'px';
          node.style.top = (el.y * PX - lwpx / 2) + 'px';
          node.style.borderTop = lwpx + 'px ' + dstyle + ' ' + el.color;
        }
      } else if (el.t === 'text') {
        node = textNode(el.paras, theme, el);
        abs(el, node);
        if (el.editable) { node.dataset.editable = '1'; node.style.cursor = 'text'; }
      } else if (el.t === 'image') {
        if (opt.thumb && el.gif) return;
        node = document.createElement('div');
        abs(el, node);
        node.style.overflow = 'hidden';
        if (el.round) node.style.borderRadius = (el.round * PX) + 'px';
        var img = document.createElement('img');
        var srcUse = el.src;
        if (el.blink && window.PPTM_PHOTO_GIF) {
          var pg = PPTM_PHOTO_GIF.make(el.src, { w: el.w, h: el.h });
          if (pg) srcUse = pg.dataUrl;
        }
        img.src = srcUse;
        img.style.width = '100%';
        img.style.height = '100%';
        img.style.objectFit = el.fit === 'contain' ? 'contain' : 'cover';
        img.style.objectPosition = 'center';
        img.draggable = false;
        node.appendChild(img);
      } else if (el.t === 'video') {
        node = document.createElement('div');
        abs(el, node);
        node.style.overflow = 'hidden';
        node.style.background = '#0B1220';
        if (el.round) node.style.borderRadius = (el.round * PX) + 'px';
        if (opt.thumb || opt.noGif) {
          var pv = document.createElement('img');
          pv.src = el.poster || '';
          pv.style.width = '100%'; pv.style.height = '100%'; pv.style.objectFit = 'cover';
          node.appendChild(pv);
        } else {
          var vd = document.createElement('video');
          vd.src = el.src;
          if (el.poster) vd.poster = el.poster;
          vd.autoplay = true; vd.loop = true; vd.muted = true; vd.playsInline = true;
          vd.setAttribute('muted', ''); vd.setAttribute('playsinline', ''); vd.setAttribute('webkit-playsinline', '');
          vd.preload = 'auto';
          vd.style.width = '100%'; vd.style.height = '100%'; vd.style.objectFit = el.fit === 'contain' ? 'contain' : 'cover';
          node.appendChild(vd);
        }
      } else if (el.t === 'card') {
        node = document.createElement('div');
        abs(el, node);
        node.style.background = fillOf(el.fill);
        if (el.round) node.style.borderRadius = (el.round * PX) + 'px';
        node.style.padding = ((el.pad || 0.26) * PX) + 'px';
        node.style.display = 'flex';
        node.style.flexDirection = 'column';
        node.style.justifyContent = 'flex-start';
        node.style.overflow = 'hidden';
        node.style.boxSizing = 'border-box';
        var ct = document.createElement('div');
        ct.textContent = el.title || '';
        ct.style.fontSize = (15.5 * PX / 72) + 'px';
        ct.style.fontWeight = '800';
        ct.style.color = el.titleColor || theme.text;
        ct.style.lineHeight = '1.25';
        ct.style.marginBottom = '0.06in';
        node.appendChild(ct);
        var cb = document.createElement('div');
        cb.textContent = el.body || '';
        cb.style.fontSize = (11.5 * PX / 72) + 'px';
        cb.style.color = el.bodyColor || theme.muted;
        cb.style.lineHeight = '1.5';
        cb.style.whiteSpace = 'pre-wrap';
        node.appendChild(cb);
      } else if (el.t === 'badge') {
        node = document.createElement('div');
        abs(el, node);
        node.style.background = fillOf(el.fill);
        node.style.borderRadius = (Math.min(el.w, el.h) * 0.28 * PX) + 'px';
        node.style.display = 'flex';
        node.style.alignItems = 'center';
        node.style.justifyContent = 'center';
        node.style.color = el.color || '#FFFFFF';
        node.style.fontWeight = '800';
        node.style.fontSize = (Math.min(14, el.h * 26)) * PX / 72 + 'px';
        node.style.overflow = 'hidden';
        node.textContent = el.text || '';
      } else if (el.t === 'freeform') {
        node = document.createElement('div');
        abs(el, node);
        var fns = 'http://www.w3.org/2000/svg';
        var fsvg = document.createElementNS(fns, 'svg');
        fsvg.setAttribute('viewBox', '0 0 1000 1000');
        fsvg.setAttribute('preserveAspectRatio', 'none');
        fsvg.style.width = '100%'; fsvg.style.height = '100%'; fsvg.style.overflow = 'visible';
        var pts = (el.path || []).map(function (p) { return (p[0] * 1000).toFixed(1) + ',' + (p[1] * 1000).toFixed(1); }).join(' ');
        if (el.fill) {
          var fp = document.createElementNS(fns, 'polygon');
          fp.setAttribute('points', pts);
          fp.setAttribute('fill', el.fill);
          fsvg.appendChild(fp);
        }
        var pl = document.createElementNS(fns, 'polyline');
        pl.setAttribute('points', pts);
        pl.setAttribute('fill', 'none');
        pl.setAttribute('stroke', el.color || theme.point);
        pl.setAttribute('stroke-width', String((el.lw || 3) / 72 * PX));
        pl.setAttribute('stroke-linejoin', 'round');
        pl.setAttribute('stroke-linecap', 'round');
        if (el.dash === 'dash') pl.setAttribute('stroke-dasharray', '18 12');
        else if (el.dash === 'sysDot' || el.dash === 'dot') pl.setAttribute('stroke-dasharray', '3 7');
        fsvg.appendChild(pl);
        node.appendChild(fsvg);
      } else if (el.t === 'arrow') {
        node = document.createElement('div');
        abs(el, node);
        node.style.background = el.color || theme.accent;
        node.style.clipPath = 'polygon(0% 32%, 62% 32%, 62% 6%, 100% 50%, 62% 94%, 62% 68%, 0% 68%)';
        node.style.webkitClipPath = 'polygon(0% 32%, 62% 32%, 62% 6%, 100% 50%, 62% 94%, 62% 68%, 0% 68%)';
      } else if (el.t === 'placeholder') {
        node = document.createElement('div');
        abs(el, node);
        node.style.border = '2px dashed ' + theme.line;
        if (el.round) node.style.borderRadius = (el.round * PX) + 'px';
        node.style.background = theme.surface;
        node.style.display = 'flex';
        node.style.alignItems = 'center';
        node.style.justifyContent = 'center';
        node.style.color = theme.muted;
        node.style.fontSize = '13px';
        node.textContent = '+ ' + (el.label || '사진 추가');
      } else if (el.t === 'donut') {
        node = document.createElement('div');
        abs(el, node);
        var pct = Math.max(0, Math.min(100, el.value));
        node.style.borderRadius = '50%';
        var svgNS = 'http://www.w3.org/2000/svg';
        var svg = document.createElementNS(svgNS, 'svg');
        svg.setAttribute('viewBox', '0 0 100 100');
        svg.style.width = '100%';
        svg.style.height = '100%';
        svg.style.display = 'block';
        var R = 42, C = 2 * Math.PI * R;
        var tr = document.createElementNS(svgNS, 'circle');
        tr.setAttribute('cx', '50'); tr.setAttribute('cy', '50'); tr.setAttribute('r', String(R));
        tr.setAttribute('fill', 'none');
        tr.setAttribute('stroke', el.track);
        tr.setAttribute('stroke-width', '15.5');
        svg.appendChild(tr);
        if (pct > 0) {
          var arc = document.createElementNS(svgNS, 'circle');
          arc.setAttribute('cx', '50'); arc.setAttribute('cy', '50'); arc.setAttribute('r', String(R));
          arc.setAttribute('fill', 'none');
          arc.setAttribute('stroke', el.color);
          arc.setAttribute('stroke-width', '15.5');
          arc.setAttribute('stroke-dasharray', (C * pct / 100).toFixed(2) + ' ' + C.toFixed(2));
          arc.setAttribute('stroke-linecap', 'butt');
          arc.setAttribute('transform', 'rotate(-90 50 50)');
          svg.appendChild(arc);
        }
        node.appendChild(svg);
      } else if (el.t === 'table') {
        node = document.createElement('div');
        abs(el, node);
        var headSize = el.headSize || 12;
        var bodySize = el.bodySize || 12;
        var st = el.style || {};
        var preset = st.preset || 'zebra';
        var bw = st.bw === undefined ? 1 : Number(st.bw);
        var bc = st.bc || theme.line;
        var headFill = st.headFill || theme.accent;
        var headBold = st.headBold !== false;
        var firstColBold = st.firstColBold !== false;
        var bpx = bw * PX / 72;
        var bodyBg = function (ri) {
          if (preset === 'zebra') return ri % 2 ? (st.stripeFill || theme.surface) : (st.bodyFill || theme.bg);
          return st.bodyFill || theme.bg;
        };
        var table = document.createElement('table');
        table.style.width = '100%';
        table.style.borderCollapse = 'collapse';
        table.style.tableLayout = 'fixed';
        var cg = document.createElement('colgroup');
        el.colW.forEach(function (w) {
          var col = document.createElement('col');
          col.style.width = (w / el.w * 100) + '%';
          cg.appendChild(col);
        });
        table.appendChild(cg);
        var thead = document.createElement('thead');
        var htr = document.createElement('tr');
        el.headers.forEach(function (h, i) {
          var th = document.createElement('th');
          th.textContent = h;
          th.dataset.field = 'table.h' + i;
          th.dataset.editable = '1';
          th.style.height = (el.rowH * PX) + 'px';
          th.style.background = preset === 'minimal' ? theme.bg : headFill;
          th.style.color = st.headText || (preset === 'minimal' ? (st.headFill || theme.accent) : '#FFFFFF');
          th.style.fontSize = (headSize * PX / 72) + 'px';
          th.style.fontWeight = headBold ? '800' : '500';
          th.style.padding = (0.08 * PX) + 'px ' + (0.1 * PX) + 'px';
          th.style.textAlign = st.headAlign || (i === 0 ? 'center' : 'left');
          if (preset === 'minimal') th.style.border = '0';
          else if (bw > 0) th.style.border = bpx + 'px solid ' + bc;
          if (preset === 'minimal') th.style.borderBottom = (bw || 1) * 1.6 + 'px solid ' + (st.headFill || theme.accent);
          htr.appendChild(th);
        });
        thead.appendChild(htr);
        table.appendChild(thead);
        var tbody = document.createElement('tbody');
        el.rows.forEach(function (r, ri) {
          var tr = document.createElement('tr');
          r.forEach(function (cell, ci) {
            var td = document.createElement('td');
            td.textContent = cell;
            td.dataset.field = 'table.r' + ri + 'c' + ci;
            td.dataset.editable = '1';
            td.style.height = (el.rowH * PX) + 'px';
            td.style.fontSize = (bodySize * PX / 72) + 'px';
            td.style.lineHeight = '1.4';
            td.style.background = bodyBg(ri);
            td.style.fontWeight = (ci === 0 && firstColBold) ? '700' : '400';
            td.style.color = ci === 0 ? theme.text : theme.textSoft;
            td.style.padding = (0.06 * PX) + 'px ' + (0.1 * PX) + 'px';
            td.style.textAlign = st.bodyAlign || (ci === 0 ? 'center' : 'left');
            if (preset === 'minimal') td.style.border = '0';
            else if (bw > 0) td.style.border = bpx + 'px solid ' + (preset === 'grid' ? bc : theme.line);
            if (preset === 'minimal') td.style.borderBottom = '1px solid ' + theme.line;
            tr.appendChild(td);
          });
          tbody.appendChild(tr);
        });
        table.appendChild(tbody);
        node.appendChild(table);
      } else if (el.t === 'motion') {
        node = document.createElement('div');
        abs(el, node);
        node.style.pointerEvents = 'none';
        if (opt.thumb || opt.noGif) {
          var dot = document.createElement('div');
          dot.style.position = 'absolute';
          dot.style.left = '30%';
          dot.style.top = '30%';
          dot.style.width = '40%';
          dot.style.height = '40%';
          dot.style.borderRadius = '50%';
          dot.style.background = theme.accent;
          node.appendChild(dot);
        } else {
          var mc = PPTM.motionColors(el.bg, theme);
          var g = PPTM_GIF.make(el.style, {
            bg: el.bg, accent: mc.accent, point: mc.point, point2: mc.point2,
            value: el.value, track: el.track || mc.track, w: el.w, h: el.h, count: el.count
          });
          if (g) {
            var gimg = document.createElement('img');
            gimg.src = g.dataUrl;
            gimg.style.width = '100%';
            gimg.style.height = '100%';
            gimg.alt = '포인트 애니메이션';
            node.appendChild(gimg);
            node.setAttribute('data-gif', el.style);
          } else {
            node.style.background = theme.accent;
          }
        }
      }
      if (node) root.appendChild(node);
    });
    return root;
  };

  /* 슬라이드를 프레임 안에 맞춰 그린다 (전환 애니메이션 포함) */
  PPTM.mountSlide = function (frame, built, theme, opt) {
    opt = opt || {};
    frame.innerHTML = '';
    var k = (frame.clientWidth || 800) / (13.333 * PX);
    frame.style.height = (7.5 * PX * k) + 'px';

    var canvas = PPTM.renderSlide(built, theme, opt);
    canvas.style.transform = 'scale(' + k + ')';
    canvas.style.transformOrigin = 'top left';

    var wrapEl = document.createElement('div');
    wrapEl.className = 'sl-anim';
    wrapEl.style.position = 'absolute';
    wrapEl.style.top = '0';
    wrapEl.style.left = '0';
    wrapEl.style.width = '100%';
    wrapEl.style.height = '100%';
    wrapEl.style.overflow = 'hidden';
    wrapEl.appendChild(canvas);

    if (opt.anim && opt.anim !== 'none') {
      wrapEl.style.setProperty('--sl-dur', ((opt.dur || 460) / 1000) + 's');
      wrapEl.classList.add('anim-' + opt.anim);
      wrapEl.addEventListener('animationend', function () {
        wrapEl.classList.remove('anim-' + opt.anim);
      });
    }

    frame.appendChild(wrapEl);
    return canvas;
  };
})();
