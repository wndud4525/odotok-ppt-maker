/* 오도독 PPT — 텍스트 → 슬라이드 파서 */
window.PPTM = window.PPTM || {};

(function () {
  var uid = 0;
  function nid() {
    uid += 1;
    return 's' + uid + '_' + Math.random().toString(36).slice(2, 6);
  }

  function newSlide(kind) {
    return {
      id: nid(),
      kind: kind || 'bullets',
      autoKind: true,
      section: '',
      topic: '',
      badge: 2,
      caption: '',
      presenter: '',
      date: '',
      overlays: [],
      title: '',
      subtitle: '',
      subhead: '',
      bullets: [],
      items: [],
      table: null,
      stats: [],
      summary: null,
      banner: '',
      status: null,
      source: '',
      photos: [],
      photoPos: 'right',
      photoFit: 'cover',
      toc: [],
      refs: [],
      tocIndex: 0,
      free: [],
      elx: {},
      textFx: {},
      styleFx: {},
      hide: {},
      motion: { on: false, style: 'auto' }
    };
  }
  PPTM.newSlide = newSlide;

  var STATIC = { cover: 1, thanks: 1, agenda: 1, bullets: 1, cards: 1, steps: 1, table: 1, quote: 1, compare: 1, stats: 1, timeline: 1, photocards: 1, flowdiag: 1, paper: 1, photogrid: 1, drpi: 1 };

  function splitItem(line) {
    /* "제목 | 내용 [태그, 태그]" 형태를 나눈다 */
    var tags = [];
    var mTags = line.match(/\[([^\]]+)\]\s*$/);
    if (mTags) {
      tags = mTags[1].split(/[,·]/).map(function (t) { return t.trim(); }).filter(Boolean);
      line = line.slice(0, mTags.index).trim();
    }
    var head = '', body = '';
    var idx = line.indexOf('|');
    if (idx < 0) idx = line.indexOf(':');
    if (idx > 0) {
      head = line.slice(0, idx).trim();
      body = line.slice(idx + 1).trim();
    } else {
      head = line.trim();
    }
    return { head: head, body: body, tags: tags, icon: '' };
  }

  function parseStatsLine(line) {
    var m = line.match(/^([0-9]{1,3})\s*%\s*[|:]?\s*(.*)$/);
    if (m) return { value: parseInt(m[1], 10), label: m[2].trim() };
    m = line.match(/^([0-9]{1,3})\s*[|:]\s*(.*)$/);
    if (m) return { value: parseInt(m[1], 10), label: m[2].trim() };
    return null;
  }

  function inferKind(s) {
    if (/^(감사합니다|thank\s*you|thanks)/i.test(String(s.title || '').trim())) return 'thanks';
    if (s.table) return 'table';
    if (s.stats.length) return 'stats';
    if (s.status && s.items.length) return 'timeline';
    if (s.items.length && s.items.every(function (i) { return /^(POD|D\+|D-|Day|#?\s*\d+\s*일)/i.test(i.head || ''); })) return 'timeline';
    if (s.numbered && s.items.length >= 2 && s.items.length <= 5) return 'steps';
    if (s.items.length === 1 && s.items[0].head && !s.items[0].body && s.items[0].head.length <= 60) return 'quote';
    if (s.items.length >= 2 && s.items.length <= 3) return s.photos.length ? 'compare' : 'cards';
    if (s.items.length >= 4) return 'bullets';
    if (s.bullets.length) return 'bullets';
    return 'bullets';
  }

  PPTM.inferKind = inferKind;
  PPTM.splitItem = splitItem;

  function finalize(s) {
    /* bullets → items 로 통일 */
    if (!s.items.length && s.bullets.length) {
      s.items = s.bullets.map(function (b) { return splitItem(b); });
    }
    if (!s.bullets.length && s.items.length) {
      s.bullets = s.items.map(function (i) { return i.head + (i.body ? ': ' + i.body : ''); });
    }
    if (s.autoKind !== false) s.kind = inferKind(s);
    if (!s.kind) s.kind = 'bullets';
    if (!STATIC[s.kind]) s.kind = 'bullets';
    if (s.kind === 'compare' && !s.items.length) s.kind = 'cards';
    if (s.kind === 'stats' && !s.stats.length) s.kind = 'bullets';
    if (s.kind === 'timeline' && !s.items.length) s.kind = 'bullets';
    return s;
  }
  PPTM.finalize = finalize;

  /* 레이아웃을 직접 고를 때 빈 슬라이드에 최소한의 예시 데이터를 채운다 */
  PPTM.ensureKindData = function (s, kind) {
    if (kind === 'stats' && !s.stats.length) {
      s.stats = [
        { value: 82, label: '설명을 입력하세요' },
        { value: 64, label: '설명을 입력하세요' },
        { value: 92, label: '설명을 입력하세요' }
      ];
      if (!s.summary) s.summary = { title: '요약', body: '핵심 내용을 적어 주세요', note: '' };
    }
    if (kind === 'table' && !s.table) {
      s.table = { headers: ['구분', '내용'], rows: [['항목', '설명'], ['항목', '설명']] };
    }
    if ((kind === 'timeline' || kind === 'compare') && !s.items.length) {
      s.items = kind === 'timeline'
        ? [{ head: 'POD 0', body: '입실' }, { head: 'POD 8', body: '1단계 발견' }, { head: 'POD 11!', body: 'DTPI' }]
        : [{ head: '왼쪽 카드', body: '내용', tags: ['태그'] }, { head: '오른쪽 카드', body: '내용', tags: ['태그'] }];
    }
    if (kind === 'quote' && !s.items.length) s.items = [{ head: s.title || '핵심 메시지를 적어 주세요', body: '', tags: [] }];
    if (kind === 'agenda' && !s.items.length) s.items = [{ head: '첫 번째', body: '' }, { head: '두 번째', body: '' }, { head: '세 번째', body: '' }];
    return s;
  };

  PPTM.parse = function (text, opts) {
    opts = opts || {};
    text = String(text || '');

    /* 마크다운 기호가 전혀 없으면: 빈 줄로 문단을 나눠 슬라이드로 만든다 */
    var hasMd = /^[ \t]*(#{1,3}[ \t]|[-*•▪][ \t]|[0-9]{1,2}[.)][ \t]|\||>)/m.test(text);
    if (!hasMd) {
      var blocks = text.split(/\n\s*\n/).map(function (x) { return x.trim(); }).filter(Boolean);
      if (blocks.length) {
        var built = [];
        var startIdx = 0;
        var firstLines = blocks[0].split('\n').map(function (l) { return l.trim(); }).filter(Boolean);
        if (blocks.length >= 2 && firstLines.length <= 2) {
          built.push('# ' + firstLines[0] + (firstLines[1] ? ' | ' + firstLines[1] : ''));
          startIdx = 1;
        }
        for (var bi = startIdx; bi < blocks.length; bi++) {
          var ls = blocks[bi].split('\n').map(function (l) { return l.trim(); }).filter(Boolean);
          if (!ls.length) continue;
          built.push('## ' + ls[0]);
          for (var li = 1; li < ls.length; li++) built.push('- ' + ls[li]);
        }
        text = built.join('\n');
      }
    }

    var lines = text.replace(/\r/g, '').split('\n');
    var deck = {
      title: opts.title || '',
      org: opts.org || '',
      themeId: opts.themeId || 'medical',
      accent: opts.accent || null,
      fontScale: opts.fontScale || 1,
      font: opts.font || 'Pretendard',
      colors: opts.colors || null,
      transition: opts.transition || { type: 'fade', speed: 'med' },
      slides: []
    };
    var cur = null;
    var coverSlide = null;
    var coverLines = 0;
    var pendingSec = null;

    function ensure() {
      if (!cur) {
        cur = newSlide('bullets');
        deck.slides.push(cur);
      }
      return cur;
    }

    for (var i = 0; i < lines.length; i++) {
      var raw = lines[i];
      var line = raw.replace(/\s+$/, '');
      var trimmed = line.trim();
      if (!trimmed) continue;

      /* 전역 지시자 */
      var gm = trimmed.match(/^\[(기관|발표명|제목|발표자|날짜)\s*:\s*(.+)\]$/);
      if (gm) {
        var lastS = deck.slides[deck.slides.length - 1];
        var onCover = lastS && lastS.kind === 'cover';
        if (gm[1] === '기관') deck.org = gm[2];
        else if (gm[1] === '발표자') { (onCover ? lastS : ensure()).presenter = gm[2]; }
        else if (gm[1] === '날짜') { (onCover ? lastS : ensure()).date = gm[2]; }
        else deck.title = gm[2];
        continue;
      }

      if (/^#\s+/.test(trimmed)) {
        var t = trimmed.replace(/^#\s+/, '');
        var parts = t.split('|');
        coverSlide = newSlide('cover');
        coverSlide.title = parts[0].trim();
        coverSlide.subtitle = (parts[1] || '').trim();
        coverSlide.kind = 'cover';
        coverSlide.autoKind = false;
        deck.slides.push(coverSlide);
        cur = null;
        coverLines = 0;
        if (!deck.title) deck.title = coverSlide.title;
        continue;
      }

      if (/^##\s+/.test(trimmed)) {
        var ct = trimmed.replace(/^##\s+/, '');
        var cp = ct.split('|');
        cur = newSlide('bullets');
        cur.title = cp[0].trim();
        cur.subtitle = (cp.slice(1).join('|') || '').trim();
        if (pendingSec) { cur.section = pendingSec.section; cur.topic = pendingSec.topic; pendingSec = null; }
        deck.slides.push(cur);
        continue;
      }

      if (/^###\s+/.test(trimmed)) {
        var st = trimmed.replace(/^###\s+/, '');
        var sp = st.split('|');
        cur = newSlide('bullets');
        cur.title = sp[0].trim();
        cur.subtitle = (sp.slice(1).join('|') || '').trim();
        if (pendingSec) { cur.section = pendingSec.section; cur.topic = pendingSec.topic; pendingSec = null; }
        deck.slides.push(cur);
        continue;
      }

      if (/^>\s?/.test(trimmed)) {
        ensure().banner = trimmed.replace(/^>\s?/, '').trim();
        continue;
      }

      if (/^(※|출처|source:)/i.test(trimmed)) {
        ensure().source = trimmed.replace(/^(※|출처\s*:|source\s*:)\s*/i, '').trim();
        continue;
      }

      var dm = trimmed.match(/^\[(섹션|대분류|주제|요약|캡션)\s*:\s*(.+)\]$/);
      if (dm) {
        var prevS = deck.slides[deck.slides.length - 1];
        if (dm[1] === '요약') {
          var sc = dm[2].split('|');
          ensure().summary = { title: (sc[0] || '').trim(), body: (sc[1] || '').trim(), note: (sc[2] || '').trim() };
        } else if (dm[1] === '캡션') {
          ensure().caption = dm[2].trim();
        } else if (prevS && prevS.kind === 'cover' && !prevS.section) {
          /* 표지 바로 뒤의 섹션은 표지 배지로 */
          prevS.section = dm[2].split('|')[0].trim();
          prevS.topic = (dm[2].split('|')[1] || '').trim();
        } else {
          var secs = dm[2].split('|');
          pendingSec = { section: (secs[0] || '').trim(), topic: (secs[1] || '').trim() };
        }
        continue;
      }

      if (/^@(timeline|타임라인)$/i.test(trimmed)) {
        var tl = ensure();
        tl.wantTimeline = true;
        continue;
      }

      var st2 = trimmed.match(/^@stats?\s*[:\s]\s*(.+)$/i);
      if (st2) {
        var parsed = parseStatsLine(st2[1]);
        if (parsed) ensure().stats.push(parsed);
        continue;
      }

      var statLine = trimmed.match(/^[-*]\s*([0-9]{1,3})\s*%\s*[|:]\s*(.+)$/);
      if (statLine) {
        ensure().stats.push({ value: parseInt(statLine[1], 10), label: statLine[2].trim() });
        continue;
      }

      var sm = trimmed.match(/^@summary\s*[:\s]\s*(.+)$/i);
      if (sm) {
        var sc2 = sm[1].split('|');
        ensure().summary = { title: (sc2[0] || '').trim(), body: (sc2[1] || '').trim(), note: (sc2[2] || '').trim() };
        continue;
      }

      var stm = trimmed.match(/^@(status|상태)\s*[:\s]\s*(.+)$/i);
      if (stm) {
        var sb = stm[2].split('|');
        ensure().status = { label: (sb[0] || '환자 상태').trim(), text: (sb[1] || sb[0] || '').trim() };
        continue;
      }

      /* 표 */
      if (/^\|/.test(trimmed)) {
        var s = ensure();
        var cells = trimmed.replace(/^\|/, '').replace(/\|$/, '').split('|').map(function (c) { return c.trim(); });
        var isSep = cells.every(function (c) { return /^:?-{2,}:?$/.test(c); });
        if (isSep) continue;
        if (!s.table) s.table = { headers: cells, rows: [] };
        else s.table.rows.push(cells);
        continue;
      }

      /* 목록 */
      if (/^[-*•▪]\s+/.test(trimmed)) {
        var li = trimmed.replace(/^[-*•▪]\s+/, '');
        if (parseStatsLine(li) && cur && cur.stats.length) {
          ensure().stats.push(parseStatsLine(li));
        } else {
          ensure().bullets.push(li);
        }
        continue;
      }

      var nm = trimmed.match(/^([0-9]{1,2})[.)]\s+(.+)$/);
      if (nm) {
        var s3 = ensure();
        var item = splitItem(nm[2]);
        item.num = parseInt(nm[1], 10);
        s3.items.push(item);
        s3.numbered = true;
        continue;
      }

      /* 표지 아래 부제/설명 줄 */
      if (coverSlide && !cur && coverLines < 2) {
        coverLines += 1;
        coverSlide.subtitle = coverSlide.subtitle
          ? coverSlide.subtitle + '\n' + trimmed
          : trimmed;
        continue;
      }

      /* 일반 문단: 슬라이드가 비어 있으면 제목으로, 아니면 본문 */
      var s4 = ensure();
      if (!s4.title && !s4.bullets.length && !s4.items.length && !s4.table) {
        s4.title = trimmed;
      } else {
        s4.bullets.push(trimmed);
      }
    }

    deck.slides = deck.slides.filter(function (s) {
      return s.title || s.subtitle || s.bullets.length || s.items.length || s.table;
    });
    deck.slides.forEach(function (s) {
      if (s.kind === 'cover') return finalize(s);
      /* 섹션이 없으면 표지 부제 등을 물려준다 */
      finalize(s);
    });
    if (!deck.slides.length) {
      var s5 = newSlide('bullets');
      s5.title = '내용을 입력해 주세요';
      s5.subtitle = '위 입력창에 발표 내용을 붙여넣으면 슬라이드가 만들어집니다';
      deck.slides.push(finalize(s5));
    }
    /* 마지막에 '감사합니다' 엔딩이 없으면 붙인다 */
    if (!deck.slides.some(function (s) { return s.kind === 'thanks'; })) {
      var cv0 = deck.slides.filter(function (sl) { return sl.kind === 'cover'; })[0];
      var th = newSlide('thanks');
      th.kind = 'thanks'; th.autoKind = false;
      th.title = '감사합니다';
      th.subtitle = '질문은 편하게 받겠습니다';
      th.section = '';
      th.presenter = (cv0 && cv0.presenter) || '';
      th.date = (cv0 && cv0.date) || '';
      deck.slides.push(finalize(th));
    }
    if (!deck.slides.some(function (s) { return s.kind === 'cover'; }) && deck.slides.length) {
      var cover = newSlide('cover');
      cover.kind = 'cover';
      cover.autoKind = false;
      cover.title = deck.title || deck.slides[0].title || '발표 자료';
      cover.subtitle = '';
      deck.slides.unshift(cover);
    }
    if (!deck.title) deck.title = deck.slides[0].title || '발표 자료';
    /* 기본 GIF 포커스 — 만든 직후부터 슬라이드마다 움직임이 보이게 */
    deck.slides.forEach(function (s) {
      s.motion = s.motion || { on: true, style: 'auto' };
      s.motion.on = true;
      if (!s.motion.style) s.motion.style = 'auto';
    });
    return deck;
  };

  /* ── 샘플 ─────────────────────────────────────────── */
  PPTM.SAMPLES = {
    clinical: {
      label: '임상 케이스 (DTPI)',
      org: 'SEOUL NATIONAL UNIVERSITY HOSPITAL',
      text: [
        '# 피할 수 없는 욕창도 있습니다 | DTPI 조기 발견과 예방 전략',
        '[기관: SEOUL NATIONAL UNIVERSITY HOSPITAL]',
        '[섹션: 11TH SPID SYMPOSIUM]',
        '[발표자: 유효정 · 서울대병원]',
        '[날짜: 2026. 11. 29]',
        '',
        '[섹션: 개요 | 우리의 목표]',
        '## 오늘의 흐름 | DTPI를 단계가 아니라 과정으로 봅니다',
        '- 배경: 심부 조직 손상은 피부 변화보다 먼저 시작됩니다',
        '- 관찰: 색 변화와 **압력 병력**이 단서입니다',
        '- 판단: 감염과 감별해 조기에 발견합니다',
        '- 목표: 1단계에서 발견하는 팀이 됩니다',
        '> 오늘의 목표는 진단이 아니라, 발견 시점을 앞당기는 것입니다',
        '',
        '[섹션: 관찰 | 피부 및 조직/개창]',
        '## 이 피부 변화는 DTPI일까요? | 색이 변하면, 먼저 압력이 있었는지 확인합니다',
        '- 압력 손상이 의심되면 | 눌린 부위의 **지속적인 압력색** · 자주색 변화 [감압, 사진 기록, 성형 전담 의뢰]',
        '- 전염 괴사가 의심되면 | mottling · 창백 · 괴사출 지연, 눌리지 않은 부위도 변화 [관류 확인, 의료진 보고, 주적 관찰]',
        '> 둘 다 의심되면, **관찰을 미루지 않고** 관류도 함께 봅니다',
        '※ NPIAP 정의: DTPI는 열상성 · 위상성 · 진행성 병변을 의미하는 데 쓰이지 않습니다',
        '',
        '[섹션: 관찰 | 우리의 목표]',
        '## 피할 수 없는 욕창도 있습니다 | 모든 욕창을 막을 수는 없기에, 일찍 발견하기로 했습니다',
        '[요약: 피할 수 없는 욕창이란 | 평가·중재·모니터링·계획 수준을 모두 했는데도 생긴 욕창 | 미리 가 아니라, 결과를 본 뒤 판단합니다]',
        '@stats 100 | 움직이면 영역이 약해지는 불안정한 환자',
        '@stats 82 | 관류가 심하게 떨어져 어떤 압력에도 생길 수 있음',
        '@stats 92 | 의료기기 관련 욕창은 항상 피할 수는 없음',
        '[캡션: 전문가 합의회의 동의율]',
        '> 목표를 발생 0이 아니라, **1단계에서 발견**하기로 정했습니다',
        '※ 출처: Black JM. Pressure Ulcers: Avoidable or Unavoidable? NPIAP 학회지(2010)',
        '',
        '[섹션: 관찰 | 피부 및 조직/개창]',
        '## 순환부전(재관류) 환자의 DTPI | 1단계에서 깊고, 이를 만에 DTPI가 되었습니다',
        '@timeline',
        '- POD 0: Off-pump CABG 후 입실',
        '- POD 1: 갑작',
        '- POD 6: 장간막 허혈 → 장 절제',
        '- POD 8: 1단계 발견',
        '- POD 11!: DTPI',
        '@status 환자 상태 | 당뇨 · 말기신부전(투석) · 관상동맥(TACE) 병력',
        '※ 원내 의료정보는 재가명화됨 · 10/13 과열연구·의학 원내 안전사업 기반',
        '',
        '[섹션: 정리 | 감별과 판단]',
        '## DTPI와 감염, 이렇게 구분합니다 | 같은 붉음도 경과가 다릅니다',
        '| 구분 | DTPI | 접촉 감염 |',
        '| 시작 | 압력 직후 수시간 | 수일~수주 |',
        '| 경계 | 흐릿하고 번짐 | 뚜렷한 발적 |',
        '| 통증 | 압통이 먼저 | 열감·화끈거림 |',
        '| 대응 | 감압 + 사진 기록 | 배양 + 항생제 |',
        '> 구분이 어려우면, 먼저 사진을 남기고 관류를 확인합니다',
        '',
        '[섹션: 정리 | 약속]',
        '## 오늘 가져갈 세 가지 | 내일 병동에서 바로 씁니다',
        '1. 색 변화 + 압력 병력 = DTPI 먼저 의심',
        '2. 감염과 감별해 1단계에서 사진 기록',
        '3. 발견 시점을 팀의 지표로 관리',
        '> 발견이 빠를수록, **예방도 빨라집니다**',
        '',
        '[섹션: 마무리]',
        '## 감사합니다 | 질문은 편하게 받겠습니다'
      ].join('\n')
    },
    lecture: {
      label: '강의 정리',
      org: 'ODOTOK STUDY',
      text: [
        '# 3주 만에 끝내는 임상약리 정리 | 항생제 편',
        '',
        '## 왜 지금 항생제인가 | 감수성은 매년 달라집니다',
        '- 내성률은 병원·연도별로 계속 변합니다',
        '- 경험적 선택과 표적 치료를 구분해야 합니다',
        '- 배양 결과 전에는 최소 필수 범위로 시작합니다',
        '> 먼저 **배양**, 그다음 약물입니다',
        '',
        '## 핵심 비교 | 베타락탐 계열 한눈에 보기',
        '| 계열 | 대표 약물 | 주요 적응 |',
        '| 페니실린 | Ampicillin | 연쇄구균·장구균 |',
        '| 세팔로스포린 | Ceftriaxone | 폐렴·수막염 |',
        '| 카바페넴 | Meropenem | 다제내성 그람음성 |',
        '| 모노박탐 | Aztreonam | 베타락탐 알레르기 |',
        '',
        '## 수치로 보는 이번 주 복습 | 스스로 점검해 보세요',
        '[요약: 복습 목표 | 하루 20문항, 3일 동안 | 틀린 문항은 다음 날 다시]',
        '@stats 78 | 항생제 기전 문항 정답률',
        '@stats 64 | 용량·신기능 조절 정답률',
        '@stats 91 | 배양 결과 해석 정답률',
        '> 약한 부분은 용량 조절, 여기에 시간을 더 씁니다',
        '',
        '## 공부 순서 | 이렇게 돌리면 3주에 끝납니다',
        '1. 기전 1회독 (1주)',
        '2. 표로 정리 (3일)',
        '3. 문항 풀이 (1주)',
        '4. 오답만 재시험 (3일)',
        '> 정리는 예쁘게, 복습은 짧게'
      ].join('\n')
    },
    gathering: {
      label: '모임 안내',
      org: 'STARGIRL JOURNAL CLUB',
      text: [
        '# 12월 스타걸 다이어리 모임 | 가죽 커버 같이 만들기',
        '',
        '## 오늘의 순서 | 2시간이면 충분합니다',
        '- 준비: 재단된 가죽과 실, 바늘 세트 배포',
        '- 제작: 코바늘 홈질로 커버 마감',
        '- 마감: 스터드·태그 달고 사진 촬영',
        '> 늦게 오셔도 제작대는 남겨 둡니다',
        '',
        '## 준비물 | 챙겨 오시면 좋아요',
        '- 가위, 자, 연필 (재단용)',
        '- 손에 맞는 골무',
        '- 마음에 드는 스티커 2장',
        '',
        '## 이번 모임 수치 | 참가 신청 현황',
        '@stats 12 | 참가 확정 인원',
        '@stats 3 | 재료 여유분',
        '@stats 2 | 진행 도우미',
        '> 재료는 **3세트 여유**가 있어요, 당일 신청도 받습니다',
        '',
        '## 장소와 시간 | 온천장 허심청 앞 카페',
        '| 구분 | 내용 |',
        '| 날짜 | 12월 6일 (토) |',
        '| 시간 | 오후 2시 ~ 4시 |',
        '| 장소 | 온천장역 3번 출구 도보 3분 |',
        '| 회비 | 15,000원 (재료 포함) |',
        '> 처음 오시는 분은 10분 일찍 와 주세요'
      ].join('\n')
    }
  };
})();
