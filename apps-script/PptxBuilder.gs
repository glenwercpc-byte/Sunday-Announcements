// 자동 생성 파일 — js/pptx-builder.js 를 고친 뒤 tools/build-gs.sh 로 다시 만드세요.
// Apps Script 편집기에서 + → 스크립트 → 이름 'PptxBuilder' 로 만들고 이 내용을 붙여넣습니다.
/*
 * CCPC 주일 광고 PPTX 빌더
 * - 교회 원본 PPT의 마스터/레이아웃/배경(assets/template.pptx)을 그대로 사용
 * - 슬라이드마다 내레이션 음성을 넣고, 슬라이드쇼에서 자동 재생 + 음성이 끝나면 자동으로 다음 슬라이드
 * 브라우저(전역 JSZip)와 Node(require('jszip')) 양쪽에서 동작합니다.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('jszip'));
  else root.PptxBuilder = factory(root.JSZip);
})(typeof globalThis !== 'undefined' ? globalThis : typeof self !== 'undefined' ? self : this, function (JSZip) {
  'use strict';

  var SW = 12192000, SH = 6858000;           // 16:9 슬라이드 크기 (EMU)
  var EMU_PER_PT = 12700;
  var NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
           'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
           'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
  var REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
  var XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

  // 원본 PPT의 글꼴
  /**
   * 글꼴 모음. ppt = PowerPoint에 들어가는 글꼴 이름 (그 컴퓨터에 설치돼 있어야 그대로 보임)
   * web = 미리보기·재생 링크용 CSS 글꼴, gf = Google Fonts에서 불러올 이름, bold = 제목을 굵게
   */
  var FONTS = [
    { key: 'paperlogy', name: '1. 페이퍼로지 (원래 글꼴)', ppt: { coverTitle: 'Paperlogy 7 Bold', coverSub: 'Paperlogy 3 Light', banner: 'Paperlogy 8 ExtraBold', heading: 'Paperlogy 7 Bold', body: 'Paperlogy 4 Regular' }, bold: false },
    { key: 'malgun', name: '2. 맑은 고딕', ppt: '맑은 고딕', web: "'Malgun Gothic', 'Apple SD Gothic Neo', 'Noto Sans KR', sans-serif", gf: 'Noto+Sans+KR:wght@300;400;700;800', bold: true },
    { key: 'nanumgothic', name: '3. 나눔고딕', ppt: '나눔고딕', web: "'Nanum Gothic', sans-serif", gf: 'Nanum+Gothic:wght@400;700;800', bold: true, install: true },
    { key: 'nanummyeongjo', name: '4. 나눔명조', ppt: '나눔명조', web: "'Nanum Myeongjo', serif", gf: 'Nanum+Myeongjo:wght@400;700;800', bold: true, install: true },
    { key: 'notosans', name: '5. 본고딕 (Noto Sans KR)', ppt: 'Noto Sans KR', web: "'Noto Sans KR', sans-serif", gf: 'Noto+Sans+KR:wght@300;400;700;800', bold: true, install: true },
    { key: 'gowunbatang', name: '6. 고운바탕', ppt: 'Gowun Batang', web: "'Gowun Batang', serif", gf: 'Gowun+Batang:wght@400;700', bold: true, install: true },
    // 손글씨체(굵기 하나뿐) — 억지로 굵게 하지 않음. 글꼴 파일은 웹사이트 assets/fonts에 있음
    { key: 'geurimilgi', name: '7. 학교안심 그림일기', ppt: '학교안심 그림일기 TTF R', web: "'Hakgyoansim Geurimilgi', 'Nanum Pen Script', cursive",
      files: [{ family: 'Hakgyoansim Geurimilgi', local: '학교안심 그림일기 TTF R', file: 'assets/fonts/HakgyoansimGeurimilgi-R.woff2' }], bold: false, bodyBold: false, install: true },
    // 케듀체: 굵은(B)·보통(R)이 서로 다른 글꼴 이름 → 제목·본문은 B, 표지 부제목은 R
    { key: 'kedu', name: '8. 케리스 케듀체', ppt: { coverTitle: '케리스 케듀체 B', coverSub: '케리스 케듀체 R', banner: '케리스 케듀체 B', heading: '케리스 케듀체 B', body: '케리스 케듀체 B' },
      web: "'KERIS KEDU B', 'Noto Sans KR', sans-serif", webSub: "'KERIS KEDU R', 'Noto Sans KR', sans-serif",
      files: [{ family: 'KERIS KEDU B', local: '케리스 케듀체 B', file: 'assets/fonts/KERISKEDU-B.woff2' }, { family: 'KERIS KEDU R', local: '케리스 케듀체 R', file: 'assets/fonts/KERISKEDU-R.woff2' }],
      bold: false, bodyBold: false, install: true }
  ];
  function fontOf(key) { return FONTS.filter(function (f) { return f.key === key; })[0] || FONTS[0]; }
  function fontSet(key) {
    var f = fontOf(key), p = f.ppt;
    if (typeof p === 'string') p = { coverTitle: p, coverSub: p, banner: p, heading: p, body: p };
    return { coverTitle: p.coverTitle, coverSub: p.coverSub, banner: p.banner, heading: p.heading, body: p.body, bold: !!f.bold, bodyBold: f.bodyBold !== false };
  }
  var F = fontSet('paperlogy');   // assemble()에서 opts.font에 따라 바뀜
  // 텍스트 상자 위치 (원본 PPT에서 측정)
  var BOX = {
    bannerTitle: { x: 1392382, y: 249429, w: 9393382, h: 646331 },
    bannerBody:  { x: 305495, y: 1174536, w: 11581009, h: 4480000 },
    plainBody:   { x: 1150000, y: 336954, w: 10800000, h: 6150000 },
    logo:        { x: 4846737, y: 5723792, w: 2276680, h: 622293 }
  };

  function esc(s) {
    return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
  }

  // ---------- 글자 폭 추정 (줄바꿈/글자 크기 자동 맞춤용) ----------
  function charEm(ch) {
    var c = ch.charCodeAt(0);
    if (c >= 0x1100 && c <= 0x11FF || c >= 0x3000 && c <= 0x9FFF || c >= 0xAC00 && c <= 0xD7AF || c >= 0xFF00 && c <= 0xFFEF) return 1.0;
    if (ch === ' ') return 0.3;
    if (/[0-9]/.test(ch)) return 0.58;
    if (/[A-Z]/.test(ch)) return 0.68;
    if (/[a-z]/.test(ch)) return 0.55;
    return 0.4;
  }
  function wrapCount(line, sizePt, widthPt) {
    if (!line) return 1;
    var w = 0, n = 1;
    for (var i = 0; i < line.length; i++) {
      var cw = charEm(line[i]) * sizePt;
      if (w + cw > widthPt) { n++; w = cw; } else w += cw;
    }
    return n;
  }
  function lineWidthPt(line, sizePt) { var w = 0; for (var i = 0; i < (line || '').length; i++) w += charEm(line[i]) * sizePt; return w; }
  /**
   * 문단들이 실제로 차지할 글상자 크기(EMU). 확대 효과가 글자 가운데를 기준으로 커지도록
   * 글상자를 글 크기에 맞춤 (줄이 넘치면 원래 폭 그대로). 폭은 15% 여유를 둬서 줄바꿈이 달라지지 않게 함.
   */
  function fitBox(texts, sizePt, maxW, spcBefPt) {
    var widthPt = (maxW - 182880) / EMU_PER_PT, lines = 0, w = 0;
    texts.forEach(function (t) {
      var n = wrapCount(t, sizePt, widthPt); lines += n;
      w = Math.max(w, n > 1 ? widthPt : lineWidthPt(t, sizePt));
    });
    var bw = Math.min(maxW, Math.round(w * 1.15 * EMU_PER_PT + 182880 + sizePt * EMU_PER_PT));
    var bh = Math.round((lines * sizePt * 1.22 + texts.length * (spcBefPt || 0)) * EMU_PER_PT + 91440 + sizePt * 0.3 * EMU_PER_PT);
    return { w: bw, h: bh, lines: lines };
  }

  /** paragraphs: [{text, gapBefore}] → 들어가는 가장 큰 글자 크기(pt) */
  function fitSize(paragraphs, box, maxPt, minPt, spcBefPt) {
    var widthPt = (box.w - 182880) / EMU_PER_PT, heightPt = (box.h - 91440) / EMU_PER_PT;
    for (var sz = maxPt; sz >= minPt; sz -= 1) {
      var h = 0;
      paragraphs.forEach(function (p) { h += wrapCount(p.text, sz, widthPt) * sz * 1.22 + (spcBefPt || 0); });
      if (h <= heightPt) return sz;
    }
    return minPt;
  }

  // ---------- 문단/텍스트 XML ----------
  function rPr(sz, font, color, bold) {
    var fill = color === 'white' || color === 'black'
      ? '<a:solidFill><a:prstClr val="' + color + '"/></a:solidFill>'
      : '<a:solidFill><a:srgbClr val="' + color + '"/></a:solidFill>';
    return '<a:rPr lang="ko-KR" altLang="en-US" sz="' + Math.round(sz * 100) + '" b="' + (bold ? 1 : 0) +
      '" dirty="0">' + fill + '<a:latin typeface="' + font + '" pitchFamily="2" charset="-127"/>' +
      '<a:ea typeface="' + font + '" pitchFamily="2" charset="-127"/></a:rPr>';
  }
  function para(text, o) {
    var p = '<a:p><a:pPr algn="' + (o.align || 'l') + '" latinLnBrk="1"><a:lnSpc><a:spcPct val="100000"/></a:lnSpc>' +
      '<a:spcBef><a:spcPts val="' + Math.round((o.spcBef || 0) * 100) + '"/></a:spcBef><a:buNone/></a:pPr>';
    if (text) p += '<a:r>' + rPr(o.sz, o.font, o.color, o.bold) + '<a:t>' + esc(text) + '</a:t></a:r>';
    p += '<a:endParaRPr lang="ko-KR" altLang="en-US" sz="' + Math.round(o.sz * 100) + '" dirty="0"/></a:p>';
    return p;
  }
  function textBox(id, name, box, parasXml, anchor) {
    return '<p:sp><p:nvSpPr><p:cNvPr id="' + id + '" name="' + esc(name) + '"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
      '<p:spPr><a:xfrm><a:off x="' + box.x + '" y="' + box.y + '"/><a:ext cx="' + box.w + '" cy="' + box.h + '"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>' +
      '<p:txBody><a:bodyPr wrap="square" rtlCol="0" anchor="' + (anchor || 't') + '"><a:normAutofit/></a:bodyPr><a:lstStyle/>' +
      parasXml + '</p:txBody></p:sp>';
  }
  /** 사진 원본 크기(iw, ih)를 알면 칸 비율에 맞게 가운데를 잘라 보여 줌 (찌그러짐 방지) */
  function cropRect(iw, ih, box) {
    if (!iw || !ih) return '';
    var a = iw / ih, A = box.w / box.h;
    if (Math.abs(a - A) < 0.01) return '';
    if (a > A) { var lr = Math.round((1 - A / a) / 2 * 100000); return '<a:srcRect l="' + lr + '" r="' + lr + '"/>'; }
    var tb = Math.round((1 - a / A) / 2 * 100000); return '<a:srcRect t="' + tb + '" b="' + tb + '"/>';
  }
  function picture(id, name, rid, box, crop) {
    return '<p:pic><p:nvPicPr><p:cNvPr id="' + id + '" name="' + esc(name) + '"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>' +
      '<p:blipFill><a:blip r:embed="' + rid + '"/>' + (crop || '') + '<a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
      '<p:spPr><a:xfrm><a:off x="' + Math.round(box.x) + '" y="' + Math.round(box.y) + '"/><a:ext cx="' + Math.round(box.w) + '" cy="' + Math.round(box.h) + '"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>';
  }
  function audioPic(id, linkRid, mediaRid, iconRid) {
    var s = 457200; // 0.5in 아이콘 (슬라이드쇼에서는 숨김)
    return '<p:pic><p:nvPicPr><p:cNvPr id="' + id + '" name="광고 내레이션"><a:hlinkClick r:id="" action="ppaction://media"/></p:cNvPr>' +
      '<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr><a:audioFile r:link="' + linkRid + '"/>' +
      '<p:extLst><p:ext uri="{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}"><p14:media xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" r:embed="' + mediaRid + '"/></p:ext></p:extLst>' +
      '</p:nvPr></p:nvPicPr><p:blipFill><a:blip r:embed="' + iconRid + '"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
      '<p:spPr><a:xfrm><a:off x="' + (SW - s - 120000) + '" y="' + (SH - s - 120000) + '"/><a:ext cx="' + s + '" cy="' + s + '"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>';
  }
  /**
   * 슬라이드가 시작되면 음성을 자동 재생 (PowerPoint "자동 실행" + "쇼 동안 숨기기").
   * emph: [{spid, t0, t1}] — 그 광고를 읽는 동안(t0~t1 ms) 글상자를 살짝 키웠다가 되돌림 (강조: 크게/작게)
   */
  var ZOOM = 109000, UNZOOM = Math.round(100000 * 100000 / 109000), ZOOM_MS = 400, READ_TAIL_MS = 800;
  var READ_COLOR = '0B57D0', BASE_COLOR = '000000';   // 읽는 동안 파란색 → 다 읽으면 검은색
  function timingXml(spid, durMs, emph) {
    var id = 4, kids = '';
    function nid() { return ++id; }
    var mc = nid(), mcb = nid();
    kids += '<p:par><p:cTn id="' + mc + '" presetID="1" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="afterEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>' +
      '<p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr><p:cTn id="' + mcb + '" dur="' + durMs + '" fill="hold"/><p:tgtEl><p:spTgt spid="' + spid + '"/></p:tgtEl></p:cBhvr></p:cmd>' +
      '</p:childTnLst></p:cTn></p:par>';
    var bld = {};
    (emph || []).forEach(function (e) {
      [[e.t0, ZOOM, READ_COLOR], [Math.max(e.t0 + ZOOM_MS, e.t1 - ZOOM_MS), UNZOOM, BASE_COLOR]].forEach(function (step) {
        var delay = Math.round(step[0]);
        // 강조: 크게/작게
        var a = nid(), b = nid();
        kids += '<p:par><p:cTn id="' + a + '" presetID="6" presetClass="emph" presetSubtype="0" fill="hold" grpId="0" nodeType="withEffect"><p:stCondLst><p:cond delay="' + delay + '"/></p:stCondLst><p:childTnLst>' +
          '<p:animScale><p:cBhvr><p:cTn id="' + b + '" dur="' + ZOOM_MS + '" fill="hold"/><p:tgtEl><p:spTgt spid="' + e.spid + '"/></p:tgtEl></p:cBhvr>' +
          '<p:by x="' + step[1] + '" y="' + step[1] + '"/></p:animScale></p:childTnLst></p:cTn></p:par>';
        // 강조: 글꼴 색 (파란색 ↔ 검은색), 확대와 동시에
        var c = nid(), d = nid();
        kids += '<p:par><p:cTn id="' + c + '" presetID="3" presetClass="emph" presetSubtype="2" fill="hold" grpId="0" nodeType="withEffect"><p:stCondLst><p:cond delay="' + delay + '"/></p:stCondLst><p:childTnLst>' +
          '<p:animClr clrSpc="rgb" dir="cw"><p:cBhvr override="childStyle"><p:cTn id="' + d + '" dur="' + ZOOM_MS + '" fill="hold"/><p:tgtEl><p:spTgt spid="' + e.spid + '"/></p:tgtEl>' +
          '<p:attrNameLst><p:attrName>style.color</p:attrName></p:attrNameLst></p:cBhvr><p:to><a:srgbClr val="' + step[2] + '"/></p:to></p:animClr></p:childTnLst></p:cTn></p:par>';
      });
      bld[e.spid] = 1;
    });
    var au = nid();
    var bldLst = Object.keys(bld).length ? '<p:bldLst>' + Object.keys(bld).map(function (k) { return '<p:bldP spid="' + k + '" grpId="0" animBg="1"/>'; }).join('') + '</p:bldLst>' : '';
    return '<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>' +
      '<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>' +
      '<p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst><p:childTnLst>' +
      '<p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>' + kids +
      '</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>' +
      '</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>' +
      '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>' +
      '<p:audio><p:cMediaNode vol="100000" showWhenStopped="0"><p:cTn id="' + au + '" fill="hold" display="0"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>' +
      '<p:endCondLst><p:cond evt="onStopAudio" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:endCondLst></p:cTn>' +
      '<p:tgtEl><p:spTgt spid="' + spid + '"/></p:tgtEl></p:cMediaNode></p:audio>' +
      '</p:childTnLst></p:cTn></p:par></p:tnLst>' + bldLst + '</p:timing>';
  }

  function bodyLines(text) {
    return String(text || '').replace(/\r/g, '').split('\n').map(function (l) { return l.replace(/\s+$/, ''); });
  }

  // ---------- 슬라이드별 내용 ----------
  function coverShapes(slide, ctx) {
    var t = slide.title || '교회의 사역과 나눔', sub = slide.subtitle || 'Sharing of Ministry';
    return textBox(2, '제목', { x: 873514, y: 2451639, w: 10236450, h: 1323439 },
        para(t, { align: 'ctr', sz: 80, font: F.coverTitle, color: ctx.titleColor, bold: F.bold }), 'ctr') +
      textBox(3, '부제목', { x: 873514, y: 3522835, w: 10236450, h: 769441 },
        para(sub, { align: 'ctr', sz: 44, font: F.coverSub, color: ctx.titleColor }), 'ctr') +
      picture(4, '교회 로고', ctx.logoRid, BOX.logo);
  }

  function bannerShapes(slide, ctx) {
    var item = (slide.items && slide.items[0]) || {};
    var title = item.title || slide.title || '';
    var lines = bodyLines(item.body);
    var paras = [{ text: '' }].concat(lines.map(function (l) { return { text: l }; }));
    var sz = fitSize(paras, BOX.bannerBody, 30, 18, 6);
    var tsz = fitSize([{ text: title }], BOX.bannerTitle, 36, 24, 0);
    var bodyXml = paras.map(function (p) { return para(p.text, { sz: sz, font: F.body, color: 'black', bold: F.bodyBold, spcBef: 6 }); }).join('');
    var fb = fitBox(paras.map(function (p) { return p.text; }), sz, BOX.bannerBody.w, 6);
    var body = { x: BOX.bannerBody.x, y: BOX.bannerBody.y, w: fb.w, h: Math.min(BOX.bannerBody.h, fb.h) };
    ctx.itemIds = [3];
    return textBox(2, '제목', BOX.bannerTitle, para(title, { align: 'ctr', sz: tsz, font: F.banner, color: 'white', bold: F.bold }), 'ctr') +
      textBox(3, '내용', body, bodyXml) +
      picture(4, '교회 로고', ctx.logoRid, BOX.logo);
  }

  function plainParas(slide) {
    var out = [];
    var items = slide.items || [];
    var centered = items.length === 1 && !items[0].title;
    items.forEach(function (it, i) {
      if (i > 0) out.push({ text: '', kind: 'gap' });
      if (it.title) out.push({ text: it.title, kind: 'heading', item: i });
      bodyLines(it.body).forEach(function (l) { out.push({ text: l, kind: 'body', item: i }); });
    });
    if (centered) out.unshift({ text: '', kind: 'gap' });
    return { paras: out, align: centered ? 'ctr' : 'l', centered: centered };
  }
  /** 일반 슬라이드: 광고마다 글상자 하나 (읽는 광고만 확대하기 위해). 위치·글자 크기는 한 상자일 때와 같게 쌓음 */
  function plainShapes(slide, ctx) {
    var pp = plainParas(slide);
    var sz = fitSize(pp.paras, BOX.plainBody, 30, 18, 0);
    var area = pp.centered ? { x: 436132, y: BOX.plainBody.y, w: 11319735, h: BOX.plainBody.h } : BOX.plainBody;
    var lineH = Math.round(sz * 1.22 * EMU_PER_PT), y = area.y + (pp.centered ? lineH : 0), xml = '';
    ctx = ctx || {}; ctx.itemIds = [];
    (slide.items || []).forEach(function (it, k) {
      var ps = pp.paras.filter(function (p) { return p.item === k; });
      if (!ps.length) return;
      var fb = fitBox(ps.map(function (p) { return p.text; }), sz, area.w, 0);
      var bx = { x: pp.centered ? Math.round(area.x + (area.w - fb.w) / 2) : area.x, y: y, w: fb.w, h: fb.h };
      var px = ps.map(function (p) {
        return para(p.text, { align: pp.align, sz: sz, font: (p.kind === 'heading' || pp.centered) ? F.heading : F.body, color: 'black', bold: F.bodyBold });
      }).join('');
      var sid = 2 + k;
      xml += textBox(sid, '광고 ' + (k + 1), bx, px);
      ctx.itemIds[k] = sid;
      y += fb.lines * lineH + lineH;   // 다음 광고는 빈 줄 하나 띄우고
    });
    return xml;
  }

  /** 사진 칸 배치: 1장=전체, 2장=좌우, 3장=좌1+우2, 4장=2x2 */
  function photoCells(n) {
    var hw = SW / 2, hh = SH / 2;
    if (n <= 1) return [{ x: 0, y: 0, w: SW, h: SH }];
    if (n === 2) return [{ x: 0, y: 0, w: hw, h: SH }, { x: hw, y: 0, w: hw, h: SH }];
    if (n === 3) return [{ x: 0, y: 0, w: hw, h: SH }, { x: hw, y: 0, w: hw, h: hh }, { x: hw, y: hh, w: hw, h: hh }];
    return [{ x: 0, y: 0, w: hw, h: hh }, { x: hw, y: 0, w: hw, h: hh }, { x: 0, y: hh, w: hw, h: hh }, { x: hw, y: hh, w: hw, h: hh }];
  }

  // ---------- 메인 ----------
  /**
   * @param {ArrayBuffer|Uint8Array} templateData  assets/template.pptx
   * @param {Array} slides  [{type:'cover'|'banner'|'plain'|'photo', title, items:[{title, body}],
   *                         photos:[{data:Uint8Array, ext:'jpg'}], audio:{data:Uint8Array, ext:'mp3'|'wav', durationMs},
   *                         holdMs (음성 없을 때 표시 시간)}]
   * @param {Object} opts { autoAdvance:true, padMs:1200, defaultHoldMs:10000, title }
   * @returns Promise<Uint8Array|Blob>
   */
  /**
   * 동기 조립: put(파일이름, 내용)으로 슬라이드/관계/콘텐츠 형식 파일을 써 넣습니다.
   * 브라우저(JSZip)와 Apps Script(Utilities.zip) 양쪽에서 같은 코드를 씁니다.
   * @param {Function} put  (name, data:string|Uint8Array)
   * @param {string} presXml  템플릿의 ppt/presentation.xml
   */
  function assemble(put, presXml, slides, opts) {
    opts = Object.assign({ autoAdvance: true, padMs: 1200, defaultHoldMs: 10000, title: '교회의 사역과 나눔' }, opts || {});
    F = fontSet(opts.font);
    var zip = { file: put };
    var mediaN = 0, sldIds = '', presRels = [], bgSeen = [];
    var exts = {};

    for (var i = 0; i < slides.length; i++) {
      var s = slides[i], n = i + 1, rels = [], rid = 0;
      function addRel(type, target, ext) { rid++; rels.push('<Relationship Id="rId' + rid + '" Type="' + type + '" Target="' + target + '"' + (ext ? ' TargetMode="External"' : '') + '/>'); return 'rId' + rid; }
      var isTitleLayout = s.type === 'cover' || s.type === 'banner';
      addRel(REL + 'slideLayout', '../slideLayouts/slideLayout' + (isTitleLayout ? 1 : 2) + '.xml');

      var bgXml;
      if (s.type === 'photo') {
        bgXml = '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>';
      } else {
        var bgFile = s.type === 'banner' ? 'bg-banner.jpg' : 'bg-cover.jpg'; // 원본: 표지·일반 = 하늘+첨탑, 제목형 = 배너
        if (s.bg && s.bg.data) {           // 테마 배경 (같은 이미지는 한 번만 넣음)
          var hit = bgSeen.filter(function (x) { return x.data === s.bg.data; })[0];
          if (hit) bgFile = hit.file;
          else {
            mediaN++; bgFile = 'bg' + mediaN + '.' + (s.bg.ext || 'jpg'); exts[s.bg.ext || 'jpg'] = 1;
            zip.file('ppt/media/' + bgFile, s.bg.data);
            bgSeen.push({ data: s.bg.data, file: bgFile });
          }
        }
        var bgRid = addRel(REL + 'image', '../media/' + bgFile);
        bgXml = '<p:bg><p:bgPr><a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="' + bgRid + '"/><a:srcRect/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>';
      }

      var ctx = { titleColor: s.titleColor || opts.titleColor || '185883' };
      if (isTitleLayout) ctx.logoRid = addRel(REL + 'image', '../media/image3.png');
      var shapes;
      if (s.type === 'cover') shapes = coverShapes(s, ctx);
      else if (s.type === 'banner') shapes = bannerShapes(s, ctx);
      else if (s.type === 'photo') {
        var photos = (s.photos || []).slice(0, 4), cells = photoCells(photos.length);
        shapes = photos.map(function (ph, k) {
          mediaN++; var ext = ph.ext || 'jpg'; exts[ext] = 1;
          var name = 'photo' + mediaN + '.' + ext;
          zip.file('ppt/media/' + name, ph.data);
          return picture(10 + k, '사진 ' + (k + 1), addRel(REL + 'image', '../media/' + name), cells[k], cropRect(ph.w, ph.h, cells[k]));
        }).join('');
        if (!photos.length) shapes = plainShapes(s, ctx);
      } else shapes = plainShapes(s, ctx);

      var timing = '', durMs = 0;
      if (!opts.noAudio && s.audio && s.audio.data && s.audio.data.length) {
        mediaN++;
        var aext = s.audio.ext || 'mp3'; exts[aext] = 1;
        var aname = 'media' + mediaN + '.' + aext;
        zip.file('ppt/media/' + aname, s.audio.data);
        var linkRid = addRel(REL + 'audio', '../media/' + aname);
        var mediaRid = addRel('http://schemas.microsoft.com/office/2007/relationships/media', '../media/' + aname);
        var iconRid = addRel(REL + 'image', '../media/speaker.png');
        durMs = Math.max(500, Math.round(s.audio.durationMs || 0));
        shapes += audioPic(50, linkRid, mediaRid, iconRid);
        // 읽는 광고 확대: marks[k] = {start, end} (음성 길이 대비 비율)
        var emph = [];
        if (opts.highlight !== false && s.marks && ctx.itemIds) {
          s.marks.forEach(function (m, k) {
            var sp = ctx.itemIds[k];
            if (!m || !sp) return;
            // 다 읽기 조금 전(READ_TAIL_MS)에 원래 크기로 돌아오기 시작 → 다음 장으로 넘어가기 전에 꼭 제자리로
            var t0 = m.start * durMs, t1 = Math.min(m.end * durMs, durMs) - READ_TAIL_MS;
            if (t1 - t0 >= 1200) emph.push({ spid: sp, t0: t0, t1: t1 });
          });
        }
        timing = timingXml(50, durMs, emph);
      }
      var transition = '';
      if (opts.autoAdvance) {
        var adv = durMs ? durMs + opts.padMs : (s.holdMs || opts.defaultHoldMs);
        transition = '<p:transition spd="med" advTm="' + Math.round(adv) + '"><p:fade/></p:transition>';
      }

      var sldXml = XML_HEAD + '<p:sld ' + NS + '><p:cSld>' + bgXml + '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' +
        shapes + '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>' + transition + timing + '</p:sld>';
      zip.file('ppt/slides/slide' + n + '.xml', sldXml);
      zip.file('ppt/slides/_rels/slide' + n + '.xml.rels', XML_HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + rels.join('') + '</Relationships>');
      sldIds += '<p:sldId id="' + (256 + i) + '" r:id="rId' + (100 + n) + '"/>';
      presRels.push('<Relationship Id="rId' + (100 + n) + '" Type="' + REL + 'slide" Target="slides/slide' + n + '.xml"/>');
    }

    presXml = presXml.replace(/<p:sldIdLst\s*\/>|<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/, '<p:sldIdLst>' + sldIds + '</p:sldIdLst>');
    zip.file('ppt/presentation.xml', presXml);
    zip.file('ppt/_rels/presentation.xml.rels', XML_HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="' + REL + 'slideMaster" Target="slideMasters/slideMaster1.xml"/>' +
      '<Relationship Id="rId2" Type="' + REL + 'presProps" Target="presProps.xml"/>' +
      '<Relationship Id="rId3" Type="' + REL + 'viewProps" Target="viewProps.xml"/>' +
      '<Relationship Id="rId4" Type="' + REL + 'theme" Target="theme/theme1.xml"/>' +
      '<Relationship Id="rId5" Type="' + REL + 'tableStyles" Target="tableStyles.xml"/>' + presRels.join('') + '</Relationships>');

    zip.file('docProps/app.xml', XML_HEAD + '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>Microsoft Office PowerPoint</Application><PresentationFormat>와이드스크린</PresentationFormat><Slides>' + slides.length + '</Slides></Properties>');
    var now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
    zip.file('docProps/core.xml', XML_HEAD + '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
      '<dc:title>' + esc(opts.title) + '</dc:title><dc:creator>CCPC 광고 도우미</dc:creator><cp:lastModifiedBy>CCPC 광고 도우미</cp:lastModifiedBy>' +
      '<dcterms:created xsi:type="dcterms:W3CDTF">' + now + '</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">' + now + '</dcterms:modified></cp:coreProperties>');

    // [Content_Types].xml
    var ct = '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
      '<Default Extension="jpg" ContentType="image/jpeg"/><Default Extension="jpeg" ContentType="image/jpeg"/><Default Extension="png" ContentType="image/png"/>';
    if (exts.mp3) ct += '<Default Extension="mp3" ContentType="audio/mpeg"/>';
    if (exts.wav) ct += '<Default Extension="wav" ContentType="audio/wav"/>';
    if (exts.m4a) ct += '<Default Extension="m4a" ContentType="audio/mp4"/>';
    var O = 'application/vnd.openxmlformats-officedocument.';
    ct += '<Override PartName="/ppt/presentation.xml" ContentType="' + O + (opts.show ? 'presentationml.slideshow.main+xml' : 'presentationml.presentation.main+xml') + '"/>' +
      '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="' + O + 'presentationml.slideMaster+xml"/>' +
      '<Override PartName="/ppt/presProps.xml" ContentType="' + O + 'presentationml.presProps+xml"/>' +
      '<Override PartName="/ppt/viewProps.xml" ContentType="' + O + 'presentationml.viewProps+xml"/>' +
      '<Override PartName="/ppt/theme/theme1.xml" ContentType="' + O + 'theme+xml"/>' +
      '<Override PartName="/ppt/tableStyles.xml" ContentType="' + O + 'presentationml.tableStyles+xml"/>' +
      '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
      '<Override PartName="/docProps/app.xml" ContentType="' + O + 'extended-properties+xml"/>';
    for (var L = 1; L <= 11; L++) ct += '<Override PartName="/ppt/slideLayouts/slideLayout' + L + '.xml" ContentType="' + O + 'presentationml.slideLayout+xml"/>';
    for (var k = 1; k <= slides.length; k++) ct += '<Override PartName="/ppt/slides/slide' + k + '.xml" ContentType="' + O + 'presentationml.slide+xml"/>';
    zip.file('[Content_Types].xml', XML_HEAD + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' + ct + '</Types>');
  }

  /** 브라우저/Node: JSZip으로 템플릿을 열고 assemble 후 .pptx 생성 */
  async function build(templateData, slides, opts) {
    opts = Object.assign({ outputType: 'uint8array' }, opts || {});
    var zip = await JSZip.loadAsync(templateData);
    var presXml = await zip.file('ppt/presentation.xml').async('string');
    assemble(function (name, data) { zip.file(name, data); }, presXml, slides, opts);
    // 폴더 항목 없이 파일만 담은 새 패키지로 저장 (PowerPoint 호환)
    var pkg = new JSZip(), names = Object.keys(zip.files).filter(function (k) { return !zip.files[k].dir; });
    for (var f = 0; f < names.length; f++) pkg.file(names[f], await zip.files[names[f]].async('uint8array'), { createFolders: false });
    return pkg.generateAsync({ type: opts.outputType, compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' });
  }

  return { build: build, assemble: assemble, fitSize: fitSize, plainParas: plainParas, photoCells: photoCells, cropRect: cropRect, BOX: BOX, FONTS: FONTS, fontOf: fontOf, READ_TAIL_MS: READ_TAIL_MS };
});
