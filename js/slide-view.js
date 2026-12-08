/* 슬라이드 한 장을 원본 PPT와 같은 비율·위치로 화면에 그리기 (편집 화면과 재생 화면이 함께 사용) */
(function (root) {
  'use strict';
  var SW = 12192000, SH = 6858000;
  var B = root.PptxBuilder.BOX;
  function pos(box) { return 'left:' + (box.x / SW * 100) + '%;top:' + (box.y / SH * 100) + '%;width:' + (box.w / SW * 100) + '%;height:' + (box.h / SH * 100) + '%;'; }
  function cq(pt) { return (pt / 9.6).toFixed(3) + 'cqw'; } // 슬라이드 폭 960pt 기준
  function lines(t) { return String(t || '').replace(/\r/g, '').split('\n'); }
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }

  /**
   * @param s     슬라이드 {type, items, ...}
   * @param o     { bgUrl: url|'' , titleColor: '#185883', photoSources: [{key,...}], loadImage: src => Promise<{url}>, emptyPhotoText, onError }
   */
  function render(s, o) {
    o = o || {};
    var d = document.createElement('div');
    d.className = 'sl ' + s.type;
    var fo = root.PptxBuilder.fontOf(o.font);
    if (fo.web) { useFont(fo.key); d.classList.add('font-custom'); if (fo.bodyBold === false) d.classList.add('font-thin'); d.style.setProperty('--slide-font', fo.web); d.style.setProperty('--slide-font-sub', fo.webSub || fo.web); }
    if (s.type !== 'photo' && o.bgUrl) d.style.backgroundImage = 'url(' + o.bgUrl + ')';
    var tc = o.titleColor || '#185883';
    var h = '';
    var logo = '<img class="logo" src="assets/logo.png" alt="" style="' + pos(B.logo) + '">';
    if (s.type === 'cover') {
      h = '<div class="box t-cover" style="' + pos({ x: 873514, y: 2451639, w: 10236450, h: 1323439 }) + ';color:' + tc + '">교회의 사역과 나눔</div>' +
        '<div class="box t-sub" style="' + pos({ x: 873514, y: 3522835, w: 10236450, h: 769441 }) + ';color:' + tc + '">Sharing of Ministry</div>' + logo;
    } else if (s.type === 'banner') {
      var it = s.items[0] || {};
      var paras = [{ text: '' }].concat(lines(it.body).map(function (l) { return { text: l }; }));
      var sz = root.PptxBuilder.fitSize(paras, B.bannerBody, 30, 18, 6);
      var tsz = root.PptxBuilder.fitSize([{ text: it.title }], B.bannerTitle, 36, 24, 0);
      h = '<div class="box t-banner" style="' + pos(B.bannerTitle) + 'font-size:' + cq(tsz) + '">' + esc(it.title) + '</div>' +
        '<div class="box t-body banner" style="' + pos(B.bannerBody) + 'font-size:' + cq(sz) + '"><div class="grp" data-item="0">' +
        paras.map(function (p) { return '<p>' + (esc(p.text) || '&nbsp;') + '</p>'; }).join('') + '</div></div>' + logo;
    } else if (s.type === 'photo') {
      var srcs = o.photoSources || [];
      var cells = root.PptxBuilder.photoCells(srcs.length);
      if (!srcs.length) h = '<div class="ph-empty">' + esc(o.emptyPhotoText || '사진 없음') + '</div>';
      srcs.forEach(function (src, k) { h += '<div class="ph" data-src="' + esc(src.key) + '" style="' + pos(cells[k]) + '"></div>'; });
    } else {
      var pp = root.PptxBuilder.plainParas(s);
      var psz = root.PptxBuilder.fitSize(pp.paras, B.plainBody, 30, 18, 0);
      var box = pp.centered ? { x: 436132, y: B.plainBody.y, w: 11319735, h: B.plainBody.h } : B.plainBody;
      // 광고마다 묶음(.grp)으로 감싸서, 읽는 광고만 살짝 키울 수 있게
      var html = '', open = -1;
      pp.paras.forEach(function (p) {
        var k = p.item == null ? -1 : p.item;
        if (k !== open) { if (open >= 0) html += '</div>'; if (k >= 0) html += '<div class="grp" data-item="' + k + '">'; open = k; }
        html += '<p class="' + (p.kind === 'heading' || pp.centered ? 'h' : '') + '">' + (esc(p.text) || '&nbsp;') + '</p>';
      });
      if (open >= 0) html += '</div>';
      h = '<div class="box t-body' + (pp.centered ? ' ctr' : '') + '" style="' + pos(box) + 'font-size:' + cq(psz) + ';text-align:' + (pp.centered ? 'center' : 'left') + '">' + html + '</div>';
    }
    d.innerHTML = h;
    if (s.type === 'photo' && o.loadImage) {
      (o.photoSources || []).forEach(function (src) {
        o.loadImage(src).then(function (r) {
          d.querySelectorAll('[data-src="' + CSS.escape(src.key) + '"]').forEach(function (n) { n.style.backgroundImage = 'url(' + r.url + ')'; });
        }).catch(function (e) { if (o.onError) o.onError(e); });
      });
    }
    return d;
  }

  /**
   * 음성 재생에 맞춰 지금 읽는 광고(.grp)에 .reading을 붙였다 뗌.
   * marks: [{start, end}] (음성 길이 대비 비율). 같은 audio 요소에 다시 부르면 대상만 바뀜.
   */
  /** 고른 글꼴을 Google Fonts에서 한 번만 불러옴 */
  var fontLinks = {};
  function useFont(key) {
    var fo = root.PptxBuilder.fontOf(key);
    if (fo.files) {   // 웹사이트(assets/fonts)에 올려 둔 글꼴 파일
      if (fontLinks[fo.key]) return;
      var st = document.createElement('style');
      st.textContent = fo.files.map(function (f) {
        return "@font-face { font-family: '" + f.family + "'; src: local('" + f.local + "'), url(" + f.file + ") format('woff2'); font-display: swap; }";
      }).join('\n');
      document.head.appendChild(st); fontLinks[fo.key] = 1; return;
    }
    if (!fo.gf || fontLinks[fo.gf]) return;
    var l = document.createElement('link');
    l.rel = 'stylesheet'; l.href = 'https://fonts.googleapis.com/css2?family=' + fo.gf + '&display=swap';
    document.head.appendChild(l); fontLinks[fo.gf] = 1;
  }

  function followReading(audio, el, marks) {
    audio._reading = { el: el, marks: marks || [] };
    if (audio._readingHooked) { update(audio); return; }
    audio._readingHooked = true;
    ['timeupdate', 'seeked', 'play'].forEach(function (ev) { audio.addEventListener(ev, function () { update(audio); }); });
    ['ended', 'emptied'].forEach(function (ev) { audio.addEventListener(ev, function () { clear(audio); }); });
    update(audio);
  }
  function clear(audio) {
    var r = audio._reading; if (!r || !r.el) return;
    r.el.querySelectorAll('.grp.reading').forEach(function (g) { g.classList.remove('reading'); });
  }
  function update(audio) {
    var r = audio._reading; if (!r || !r.el) return;
    var d = audio.duration, t = audio.currentTime, ok = d > 0 && isFinite(d);
    var tail = root.PptxBuilder.READ_TAIL_MS / 1000;   // 다 읽기 조금 전에 원래 크기로 (PPT와 같음)
    r.el.querySelectorAll('.grp').forEach(function (g) {
      var m = r.marks[+g.dataset.item];
      var on = false;
      if (m && ok && !audio.ended) {
        var t0 = m.start * d, t1 = Math.min(m.end * d, d) - tail;
        on = t1 - t0 >= 1.2 && t >= t0 && t < t1;   // 아주 짧은 광고는 확대하지 않음 (PPT와 같음)
      }
      g.classList.toggle('reading', on);
    });
  }

  /** 테마 배경 이미지 주소 (sky는 CSS 기본 배경) */
  function themeBgUrl(themeKey, type) {
    if (!themeKey || themeKey === 'sky') return '';
    return 'assets/themes/' + themeKey + '-' + (type === 'cover' ? 'cover' : type === 'banner' ? 'banner' : 'plain') + '.jpg';
  }

  /** 문단별 WAV들을 이어 붙여 하나의 WAV (Uint8Array)와 길이 */
  function mergeWavs(wavs, gapMs) {
    var parts = wavs.map(function (u8) { return root.AudioUtils.parseWav(u8); });
    var rate = parts[0].sampleRate, gap = Math.round(rate * (gapMs || 700) / 1000);
    var mono = parts.map(function (p) {
      if (p.channels === 1) return p.samples;
      var m = new Int16Array(p.samples.length / 2); for (var k = 0; k < m.length; k++) m[k] = (p.samples[2 * k] + p.samples[2 * k + 1]) >> 1; return m;
    });
    var total = mono.reduce(function (a, m) { return a + m.length; }, 0) + gap * (mono.length - 1);
    var out = new Int16Array(total), o = 0;
    mono.forEach(function (m, i) { if (i) o += gap; out.set(m, o); o += m.length; });
    return { samples: out, rate: rate, durationMs: Math.round(total / rate * 1000), wav: pcmToWav(out, rate) };
  }
  function pcmToWav(samples, rate) {
    var buf = new ArrayBuffer(44 + samples.length * 2), v = new DataView(buf);
    function s(o, t) { for (var i = 0; i < t.length; i++) v.setUint8(o + i, t.charCodeAt(i)); }
    s(0, 'RIFF'); v.setUint32(4, 36 + samples.length * 2, true); s(8, 'WAVE'); s(12, 'fmt ');
    v.setUint32(16, 16, true); v.setUint16(20, 1, true); v.setUint16(22, 1, true); v.setUint32(24, rate, true);
    v.setUint32(28, rate * 2, true); v.setUint16(32, 2, true); v.setUint16(34, 16, true); s(36, 'data'); v.setUint32(40, samples.length * 2, true);
    new Int16Array(buf, 44).set(samples);
    return new Uint8Array(buf);
  }

  root.SlideView = { render: render, followReading: followReading, useFont: useFont, themeBgUrl: themeBgUrl, mergeWavs: mergeWavs, pcmToWav: pcmToWav, esc: esc };
})(typeof globalThis !== 'undefined' ? globalThis : this);
