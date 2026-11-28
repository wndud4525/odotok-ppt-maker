/* 오도독 PPT — PPTX 내보내기 (모든 요소를 편집 가능한 네이티브 객체로) */
window.PPTM = window.PPTM || {};

(function () {
  function hex(c) {
    return String(c || '#000000').replace('#', '').toUpperCase();
  }

  function addTextEl(pptx, slide, el, theme) {
    var runs = [];
    el.paras.forEach(function (p) {
      var n = p.runs.length;
      var al = p.align || el.align || 'left';
      p.runs.forEach(function (r, i) {
        var o = {
          fontFace: theme.font,
          fontSize: r.size || 12,
          color: hex(r.color || theme.text),
          bold: !!(r.bold || (r.w && r.w >= 600)),
          italic: !!r.italic,
          underline: r.underline ? { style: 'sng' } : false,
          breakLine: i === n - 1,
          lineSpacingMultiple: Math.round((p.lineSpacing || 1.34) * 100) / 100
        };
        /* **강조** — 굵기 + 포인트 컬러 + 은은한 하이라이트 */
        if (r.hl) o.highlight = hex(r.hl);
        if (p.spacing) o.charSpacing = p.spacing;
        /* 정렬은 문단의 모든 런에 같은 값으로 준다 (일부 런에만 주면 문단이 쪼개진다) */
        if (al !== 'left') o.align = al;
        /* 문단 여백은 한 런짜리 문단에만 */
        if (n === 1) {
          if (p.spaceAfter) o.paraSpaceAfter = p.spaceAfter;
          if (p.spaceBefore) o.paraSpaceBefore = p.spaceBefore;
        }
        /* 글머리표는 문단 첫 런에만 */
        if (i === 0 && p.bullet) o.bullet = { code: '25AA' };
        runs.push({ text: String(r.text), options: o });
      });
    });
    slide.addText(runs, {
      x: el.x, y: el.y, w: el.w, h: el.h, rotate: el.rot || 0,
      margin: 0.02, valign: el.valign === 'middle' ? 'middle' : 'top',
      fontFace: theme.font, lineSpacingMultiple: 1.34,
      fit: 'none', wrap: true, isTextBox: true
    });
  }

  function addTableEl(pptx, slide, el, theme) {
    var rows = [];
    var headSize = el.headSize || 12;
    var bodySize = el.bodySize || 12;
    var st = el.style || {};
    var preset = st.preset || 'zebra';
    var bw = st.bw === undefined ? 1 : Number(st.bw);
    var bc = hex(st.bc || theme.line);
    var headFill = hex(st.headFill || theme.accent);
    var headBold = st.headBold !== false;
    var firstColBold = st.firstColBold !== false;

    function bd(pt, color) { return { type: pt > 0 ? 'solid' : 'none', pt: pt, color: color }; }
    function borderFor(kind) {
      if (preset === 'minimal') {
        return [bd(0, bc), bd(0, bc), bd(kind === 'head' ? Math.max(1.5, bw) : 0.75, kind === 'head' ? headFill : bc), bd(0, bc)];
      }
      var pt = bw > 0 ? bw : 0;
      return [bd(pt, bc), bd(pt, bc), bd(pt, bc), bd(pt, bc)];
    }

    var head = el.headers.map(function (h, i) {
      return {
        text: String(h),
        options: {
          fill: { color: preset === 'minimal' ? hex(theme.bg) : headFill },
          color: st.headText ? hex(st.headText) : (preset === 'minimal' ? headFill : 'FFFFFF'),
          bold: headBold,
          fontSize: headSize,
          align: st.headAlign || (i === 0 ? 'center' : 'left'),
          valign: 'middle',
          border: borderFor('head')
        }
      };
    });
    rows.push(head);
    el.rows.forEach(function (r, ri) {
      rows.push(el.headers.map(function (_, ci) {
        return {
          text: String(r[ci] === undefined ? '' : r[ci]),
          options: {
            fill: { color: hex(preset === 'zebra' ? (ri % 2 ? (st.stripeFill || theme.surface) : (st.bodyFill || theme.bg)) : (st.bodyFill || theme.bg)) },
            color: hex(ci === 0 ? theme.text : theme.textSoft),
            bold: ci === 0 && firstColBold,
            fontSize: bodySize,
            align: st.bodyAlign || (ci === 0 ? 'center' : 'left'),
            valign: 'middle',
            border: borderFor('body')
          }
        };
      }));
    });
    slide.addTable(rows, {
      x: el.x, y: el.y, w: el.w, colW: el.colW, rowH: el.rowH, rotate: el.rot || 0,
      fontFace: theme.font, margin: 0.06, autoPage: false, valign: 'middle'
    });
  }

  function addDonutEl(pptx, slide, el, theme) {
    var rest = Math.max(0, 100 - el.value);
    slide.addChart(pptx.ChartType.doughnut, [
      { name: 'value', labels: ['value', 'rest'], values: [el.value, rest] }
    ], {
      x: el.x, y: el.y, w: el.w, h: el.h,
      holeSize: 67,
      chartColors: [hex(el.color), hex(el.track)],
      showLegend: false, showTitle: false, showValue: false, showPercent: false,
      showCategoryName: false, showLabel: false,
      dataBorder: { pt: 0, color: hex(el.color) },
      catAxisHidden: true, valAxisHidden: true, valGridLine: { style: 'none' },
      firstSliceAng: 0
    });
  }

  function addCardEl(pptx, slide, el, theme) {
    var fill = hex((el.fill && el.fill.color) || el.fill || theme.surface);
    var opt = {
      x: el.x, y: el.y, w: el.w, h: el.h,
      fill: { color: fill }, line: { color: fill, width: 0 }
    };
    opt.rectRadius = el.round || 0.09;
    slide.addShape(pptx.ShapeType.roundRect, opt);
    var pad = el.pad || 0.26;
    slide.addText(String(el.title || ''), {
      x: el.x + pad, y: el.y + pad, w: el.w - pad * 2, h: 0.42,
      fontFace: theme.font, fontSize: 15.5, bold: true, color: hex(el.titleColor || theme.text),
      align: 'left', valign: 'top', margin: 0, fit: 'shrink'
    });
    slide.addText(String(el.body || ''), {
      x: el.x + pad, y: el.y + pad + 0.46, w: el.w - pad * 2, h: Math.max(0.3, el.h - pad * 2 - 0.5),
      fontFace: theme.font, fontSize: 11.5, color: hex(el.bodyColor || theme.muted),
      align: 'left', valign: 'top', margin: 0, fit: 'shrink', lineSpacingMultiple: 1.5
    });
  }

  function defaultPoster() {
    return 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
  }

  function addVideoEl(slide, el) {
    var poster = el.poster || defaultPoster();
    var isData = /^data:video\//.test(el.src) || /^data:/.test(el.src);
    if (slide.addMedia && el.src && isData) {
      try {
        slide.addMedia({
          type: 'video', data: el.src, cover: poster,
          x: el.x, y: el.y, w: el.w, h: el.h, objectName: '영상'
        });
        return;
      } catch (e) { /* 실패하면 포스터로 안전하게 */ }
    }
    slide.addImage({ data: poster, x: el.x, y: el.y, w: el.w, h: el.h });
  }

  function addFreeformEl(slide, el, theme) {
    var S = 3;
    var W = Math.max(24, Math.round(el.w * 96 * S)), H = Math.max(24, Math.round(el.h * 96 * S));
    var cv = document.createElement('canvas');
    cv.width = W; cv.height = H;
    var ctx = cv.getContext('2d');
    ctx.lineJoin = 'round'; ctx.lineCap = 'round';
    ctx.beginPath();
    (el.path || []).forEach(function (p, i) {
      var x = p[0] * W, y = p[1] * H;
      if (i === 0) ctx.moveTo(x, y); else ctx.lineTo(x, y);
    });
    if (el.fill) { ctx.fillStyle = el.fill; ctx.fill(); }
    ctx.strokeStyle = el.color || theme.point;
    ctx.lineWidth = Math.max(1, (el.lw || 3) / 72 * 96 * S);
    if (el.dash === 'dash') ctx.setLineDash([18 * S / 2, 12 * S / 2]);
    else if (el.dash === 'sysDot' || el.dash === 'dot') ctx.setLineDash([3 * S / 2, 7 * S / 2]);
    ctx.stroke();
    var opt = { data: cv.toDataURL('image/png'), x: el.x, y: el.y, w: el.w, h: el.h };
    if (el.rot) opt.rotate = el.rot;
    slide.addImage(opt);
  }

  function addImageEl(slide, el) {
    var src = el.src;
    if (!src) return;
    if (el.blink && window.PPTM_PHOTO_GIF) {
      var pg = PPTM_PHOTO_GIF.make(el.src, { w: el.w, h: el.h });
      if (pg) src = pg.dataUrl;
    }
    var opts = { x: el.x, y: el.y, w: el.w, h: el.h };
    if (el.rot) opts.rotate = el.rot;
    if (el.fit === 'contain') {
      opts.sizing = { type: 'contain', w: el.w, h: el.h };
    } else {
      opts.sizing = { type: 'cover', w: el.w, h: el.h };
    }
    if (/^data:/.test(src)) opts.data = src;
    else opts.path = src;
    slide.addImage(opts);
  }

  /* PptxGenJS가 여러 런 문단에 <a:pPr>을 중복 생성하는 것을 정리한다
     (PowerPoint 스키마상 문단당 pPr은 하나) */
  function tidySlideXml(xml) {
    return xml.replace(/<a:p>[\s\S]*?<\/a:p>/g, function (par) {
      var seen = false;
      return par.replace(/<a:pPr\b[^>]*>[\s\S]*?<\/a:pPr>|<a:pPr\b[^>]*\/>/g, function (m) {
        if (seen) return '';
        seen = true;
        return m;
      });
    });
  }

  /* 표준 OOXML 슬라이드 전환 (<p:transition>) */
  function transitionXml(tr) {
    tr = tr || {};
    var type = tr.type || 'none';
    var inner = '';
    if (type === 'fade') inner = '<p:fade/>';
    else if (type === 'push') inner = '<p:push dir="l"/>';
    else if (type === 'zoom') inner = '<p:zoom/>';
    else if (type === 'wipe') inner = '<p:wipe dir="l"/>';
    else if (type === 'dissolve') inner = '<p:dissolve/>';
    else return '';
    var spd = tr.speed === 'slow' ? 'slow' : (tr.speed === 'fast' ? 'fast' : 'med');
    return '<p:transition spd="' + spd + '">' + inner + '</p:transition>';
  }

  function withTransition(xml, snippet) {
    if (!snippet) return xml;
    xml = xml.replace(/<p:transition\b[\s\S]*?<\/p:transition>|<p:transition\b[^>]*\/>/g, '');
    var at = xml.indexOf('<p:timing');
    if (at < 0) at = xml.lastIndexOf('</p:sld>');
    if (at < 0) return xml;
    return xml.slice(0, at) + snippet + xml.slice(at);
  }

  function postProcess(blob, deck) {
    if (!window.JSZip) return Promise.resolve(blob);
    var snippet = transitionXml(deck && deck.transition);
    return window.JSZip.loadAsync(blob).then(function (zip) {
      var names = Object.keys(zip.files).filter(function (n) { return /^ppt\/slides\/slide\d+\.xml$/.test(n); });
      return names.reduce(function (chain, n) {
        return chain.then(function () {
          return zip.file(n).async('string').then(function (str) {
            zip.file(n, withTransition(tidySlideXml(str), snippet));
          });
        });
      }, Promise.resolve()).then(function () {
        return zip.generateAsync({ type: 'blob', compression: 'DEFLATE', compressionOptions: { level: 6 } });
      });
    });
  }

  function saveBlob(blob, fileName) {
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url;
    a.download = fileName;
    document.body.appendChild(a);
    a.click();
    setTimeout(function () {
      URL.revokeObjectURL(url);
      if (a.parentNode) a.parentNode.removeChild(a);
    }, 5000);
  }

  PPTM.exportPptx = function (deck, theme, fileName, noSave) {
    var pptx = new PptxGenJS();
    pptx.layout = 'LAYOUT_WIDE';
    pptx.title = deck.title || '발표 자료';
    pptx.subject = deck.org || '';
    pptx.author = deck.org || '오도독 PPT';
    pptx.company = deck.org || '';
    pptx.theme = { headFontFace: theme.font, bodyFontFace: theme.font, lang: 'ko-KR' };

    var total = deck.slides.length;
    deck.slides.forEach(function (s, i) {
      var built = PPTM.buildSlide(deck, s, i, total, theme);
      var slide = pptx.addSlide();
      slide.background = { color: hex(built.bg) };

      built.elements.forEach(function (el) {
        if (el.hidden) return;
        if (el.t === 'rect') {
          if (!el.fill) return;
          var fo = { color: hex(el.fill.color || el.fill) };
          if (el.fill.transparency) fo.transparency = el.fill.transparency;
          var lineOpt = el.line ? { color: hex(el.line), width: el.lw || 0.75 } : { color: hex(el.fill.color || el.fill), width: 0 };
          var shapeType = el.round ? pptx.ShapeType.roundRect : pptx.ShapeType.rect;
          var shapeOpt = {
            x: el.x, y: el.y, w: el.w, h: el.h,
            fill: fo, line: el.line ? lineOpt : { color: fo.color, width: 0 }
          };
          if (el.flipX) shapeOpt.flipH = true;
          if (el.flipY) shapeOpt.flipV = true;
          if (el.round) shapeOpt.rectRadius = el.round;
          if (el.rot) shapeOpt.rotate = el.rot;
          slide.addShape(shapeType, shapeOpt);
        } else if (el.t === 'ellipse') {
          var fe = { color: hex(el.fill.color || el.fill) };
          if (el.line) {
            slide.addShape(pptx.ShapeType.ellipse, {
              x: el.x, y: el.y, w: el.w, h: el.h, fill: fe,
              line: { color: hex(el.line), width: el.lw || 1 }
            });
          } else {
            slide.addShape(pptx.ShapeType.ellipse, {
              x: el.x, y: el.y, w: el.w, h: el.h, fill: fe, line: { color: hex(el.fill.color || el.fill), width: 0 }
            });
          }
        } else if (el.t === 'line') {
          var lo = { color: hex(el.color), width: el.lw || 1, dashType: el.dash === 'dash' ? 'dash' : (el.dash === 'sysDot' || el.dash === 'dot') ? 'sysDot' : 'solid' };
          var lopt = { x: el.x, y: el.y, w: el.w, h: el.h, line: lo };
          if (el.rot) lopt.rotate = el.rot;
          slide.addShape(pptx.ShapeType.line, lopt);
        } else if (el.t === 'text') {
          addTextEl(pptx, slide, el, theme);
        } else if (el.t === 'image') {
          addImageEl(slide, el);
        } else if (el.t === 'freeform') {
          addFreeformEl(slide, el, theme);
        } else if (el.t === 'video') {
          addVideoEl(slide, el);
        } else if (el.t === 'card') {
          addCardEl(pptx, slide, el, theme);
        } else if (el.t === 'badge') {
          var bf = hex((el.fill && el.fill.color) || el.fill || theme.accent);
          slide.addShape(pptx.ShapeType.roundRect, {
            x: el.x, y: el.y, w: el.w, h: el.h,
            fill: { color: bf }, line: { color: bf, width: 0 }, rectRadius: Math.min(el.w, el.h) * 0.28
          });
          slide.addText(String(el.text || ''), {
            x: el.x, y: el.y, w: el.w, h: el.h, align: 'center', valign: 'middle',
            fontFace: theme.font, fontSize: Math.min(14, el.h * 26), bold: true, color: hex(el.color || '#FFFFFF'), margin: 0
          });
        } else if (el.t === 'arrow') {
          slide.addShape(pptx.ShapeType.rightArrow, {
            x: el.x, y: el.y, w: el.w, h: el.h,
            fill: { color: hex(el.color || theme.accent) }, line: { color: hex(el.color || theme.accent), width: 0 }
          });
        } else if (el.t === 'table') {
          addTableEl(pptx, slide, el, theme);
        } else if (el.t === 'donut') {
          addDonutEl(pptx, slide, el, theme);
        } else if (el.t === 'placeholder') {
          var phOpt = {
            x: el.x, y: el.y, w: el.w, h: el.h,
            fill: { color: hex(theme.surface) },
            line: { color: hex(theme.line), width: 1, dashType: 'dash' }
          };
          if (el.round) phOpt.rectRadius = el.round;
          slide.addShape(el.round ? pptx.ShapeType.roundRect : pptx.ShapeType.rect, phOpt);
          slide.addText('+ ' + (el.label || '사진 추가'), {
            x: el.x, y: el.y + el.h / 2 - 0.15, w: el.w, h: 0.3,
            align: 'center', valign: 'middle', fontFace: theme.font,
            fontSize: 11, color: hex(theme.muted), margin: 0
          });
        } else if (el.t === 'motion') {
          var mc = PPTM.motionColors(el.bg, theme);
          var g = PPTM_GIF.make(el.style, {
            bg: el.bg, accent: mc.accent, point: mc.point, point2: mc.point2,
            value: el.value, track: el.track || mc.track, w: el.w, h: el.h, count: el.count
          });
          if (g) slide.addImage({ data: g.dataUrl, x: el.x, y: el.y, w: el.w, h: el.h });
        }
      });
    });

    var name = fileName || '오도독_발표자료.pptx';
    return pptx.write({ outputType: 'blob' }).then(function (blob) {
      return postProcess(blob, deck);
    }).then(function (blob) {
      if (noSave) return blob;
      saveBlob(blob, name);
      return name;
    });
  };

  /* 다운로드 없이 데이터만 뽑기 (검증용) */
  PPTM.buildBlob = function (deck, theme) {
    var pptx = new PptxGenJS();
    pptx.layout = 'LAYOUT_WIDE';
    pptx.title = deck.title || '발표 자료';
    pptx.theme = { headFontFace: theme.font, bodyFontFace: theme.font, lang: 'ko-KR' };
    return pptx;
  };
})();
