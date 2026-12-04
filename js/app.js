/* 주일 광고 도우미 — 화면 로직 */
(function () {
  'use strict';
  var CFG = window.CCPC_AD_CONFIG || {};
  var SW = 12192000, SH = 6858000;
  var $ = function (s) { return document.querySelector(s); };
  var state = { week: null, dates: [], audio: {}, images: {}, merged: {}, localPhotos: {}, busy: false };

  /* ---------------- 설정 ---------------- */
  function apiUrl() { return localStorage.getItem('ccpcAd.url') || CFG.API_URL || ''; }
  function apiKey() { return localStorage.getItem('ccpcAd.key') || ''; }
  function autoAdvance() { return localStorage.getItem('ccpcAd.auto') !== '0'; }
  function theme() {
    var list = CFG.THEMES || [{ key: 'sky', name: '하늘·첨탑', color: '185883' }];
    var k = localStorage.getItem('ccpcAd.theme') || (state.week && state.week.settings.theme);
    return list.filter(function (t) { return t.key === k; })[0] || list[0];
  }
  function themeBgUrl(type) { var t = theme(); return t.key === 'sky' ? '' : 'assets/themes/' + t.key + '-' + (type === 'cover' ? 'cover' : type === 'banner' ? 'banner' : 'plain') + '.jpg'; }

  function openSettings() {
    $('#cfgUrl').value = apiUrl(); $('#cfgKey').value = apiKey(); $('#cfgAuto').checked = autoAdvance();
    $('#dlgSettings').showModal();
  }
  $('#btnSettings').onclick = openSettings;
  $('#cfgSave').onclick = function () {
    localStorage.setItem('ccpcAd.url', $('#cfgUrl').value.trim());
    localStorage.setItem('ccpcAd.key', $('#cfgKey').value.trim());
    localStorage.setItem('ccpcAd.auto', $('#cfgAuto').checked ? '1' : '0');
    setTimeout(init, 50);
  };

  /* ---------------- API ---------------- */
  var LONG = { tts: 1, scripts: 1, voice: 1 };
  var LIMIT_MS = { audio: 3 * 60 * 1000, image: 3 * 60 * 1000 };
  async function api(action, params) {
    if (!apiUrl()) throw new Error('먼저 ⚙ 설정에서 Apps Script 웹 앱 주소를 입력하세요.');
    var q = new URLSearchParams(Object.assign({ action: action, key: apiKey() }, params || {}));
    var limit = LONG[action] ? 6 * 60 * 1000 : (LIMIT_MS[action] || 90 * 1000);
    var ctl = new AbortController(), timer = setTimeout(function () { ctl.abort(); }, limit);
    var res, text;
    try {
      res = await fetch(apiUrl() + '?' + q.toString(), { redirect: 'follow', signal: ctl.signal });
      text = await res.text();
    } catch (e) {
      if (e.name === 'AbortError') {
        var err = new Error(LONG[action]
          ? '서버가 ' + Math.round(limit / 60000) + '분 넘게 응답하지 않아 중단했습니다. Gemini 음성/AI 서버가 바쁜 것 같습니다. 잠시 뒤 다시 시도해 주세요.'
          : 'Apps Script 서버가 ' + Math.round(limit / 60000) + '분 넘게 응답하지 않습니다. 앞서 보낸 음성 만들기 작업이 아직 서버에서 돌고 있으면 그럴 수 있습니다. 몇 분 뒤 다시 눌러 주세요.');
        err.timeout = true; throw err;
      }
      throw new Error('서버에 연결하지 못했습니다: ' + (e.message || e));
    } finally { clearTimeout(timer); }
    var j;
    try { j = JSON.parse(text); } catch (e) { throw new Error('서버 응답을 읽지 못했습니다 (Apps Script 실행 시간 초과일 수 있습니다). 잠시 뒤 다시 시도해 주세요.'); }
    if (!j.ok) throw new Error(j.error || '알 수 없는 오류');
    return j;
  }
  async function post(body) {
    var res = await fetch(apiUrl(), { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify(Object.assign({ key: apiKey() }, body)) });
    var j = await res.json();
    if (!j.ok) throw new Error(j.error || '저장 실패');
    return j;
  }

  /* ---------------- 상태 표시 ---------------- */
  function status(msg, kind, pct) {
    var el = $('#status');
    if (!msg) { el.hidden = true; return; }
    el.hidden = false; el.className = 'status' + (kind ? ' ' + kind : '');
    el.innerHTML = esc(msg) + (pct != null ? '<div class="bar-wrap"><div class="bar-fill" style="width:' + Math.round(pct * 100) + '%"></div></div>' : '');
  }
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
  function setBusy(b) { state.busy = b; document.querySelectorAll('.step, #btnAll, #dateSel, #btnVoice, #btnMail, #themeSel').forEach(function (x) { x.disabled = b; }); }
  async function run(fn) {
    if (state.busy) return;
    setBusy(true);
    try { await fn(); } catch (e) { console.error(e); status('⚠ ' + (e.message || e), 'err'); }
    finally { setBusy(false); }
  }

  /* ---------------- 슬라이드 미리보기 ---------------- */
  var B = PptxBuilder.BOX;
  function pos(box) { return 'left:' + (box.x / SW * 100) + '%;top:' + (box.y / SH * 100) + '%;width:' + (box.w / SW * 100) + '%;height:' + (box.h / SH * 100) + '%;'; }
  function cq(pt) { return (pt / 9.6).toFixed(3) + 'cqw'; } // 슬라이드 폭 960pt 기준
  function lines(t) { return String(t || '').replace(/\r/g, '').split('\n'); }

  function renderSlide(s) {
    var d = document.createElement('div');
    d.className = 'sl ' + s.type;
    if (s.type !== 'photo' && themeBgUrl(s.type)) d.style.backgroundImage = 'url(' + themeBgUrl(s.type) + ')';
    var tc = '#' + theme().color;
    var h = '';
    var logo = '<img class="logo" src="assets/logo.png" alt="" style="' + pos(B.logo) + '">';
    if (s.type === 'cover') {
      h = '<div class="box t-cover" style="' + pos({ x: 873514, y: 2451639, w: 10236450, h: 1323439 }) + ';color:' + tc + '">교회의 사역과 나눔</div>' +
        '<div class="box t-sub" style="' + pos({ x: 873514, y: 3522835, w: 10236450, h: 769441 }) + ';color:' + tc + '">Sharing of Ministry</div>' + logo;
    } else if (s.type === 'banner') {
      var it = s.items[0] || {};
      var paras = [{ text: '' }].concat(lines(it.body).map(function (l) { return { text: l }; }));
      var sz = PptxBuilder.fitSize(paras, B.bannerBody, 30, 18, 6);
      var tsz = PptxBuilder.fitSize([{ text: it.title }], B.bannerTitle, 36, 24, 0);
      h = '<div class="box t-banner" style="' + pos(B.bannerTitle) + 'font-size:' + cq(tsz) + '">' + esc(it.title) + '</div>' +
        '<div class="box t-body banner" style="' + pos(B.bannerBody) + 'font-size:' + cq(sz) + '">' +
        paras.map(function (p) { return '<p>' + (esc(p.text) || '&nbsp;') + '</p>'; }).join('') + '</div>' + logo;
    } else if (s.type === 'photo') {
      var srcs = photoSources(s);
      var cells = PptxBuilder.photoCells(srcs.length);
      if (!srcs.length) h = '<div class="ph-empty">사진 없음 — 시트 "사진 링크"에 Drive 링크를 넣거나 아래에서 사진을 고르세요</div>';
      srcs.forEach(function (src, k) {
        h += '<div class="ph" data-src="' + esc(src.key) + '" style="' + pos(cells[k]) + '"></div>';
      });
    } else {
      var pp = PptxBuilder.plainParas(s);
      var psz = PptxBuilder.fitSize(pp.paras, B.plainBody, 30, 18, 0);
      var box = pp.centered ? { x: 436132, y: B.plainBody.y, w: 11319735, h: B.plainBody.h } : B.plainBody;
      h = '<div class="box t-body" style="' + pos(box) + 'font-size:' + cq(psz) + ';text-align:' + (pp.centered ? 'center' : 'left') + '">' +
        pp.paras.map(function (p) { return '<p class="' + (p.kind === 'heading' || pp.centered ? 'h' : '') + '">' + (esc(p.text) || '&nbsp;') + '</p>'; }).join('') + '</div>';
    }
    d.innerHTML = h;
    if (s.type === 'photo') fillPhotos(d, s);
    return d;
  }

  function photoSources(s) {
    var local = state.localPhotos[s.index];
    if (local && local.length) return local.map(function (f, i) { return { key: 'local:' + s.index + ':' + i, local: f }; });
    var ids = (s.items[0] && s.items[0].photos) || [];
    return ids.map(function (id) { return { key: id, id: id }; });
  }
  async function loadImage(src) {
    if (state.images[src.key]) return state.images[src.key];
    var p = (async function () {
      var blob;
      if (src.local) blob = src.local;
      else { var j = await api('image', { id: src.id }); blob = new Blob([AudioUtils.base64ToBytes(j.data)], { type: j.mime }); }
      var url = URL.createObjectURL(blob);
      var img = new Image(); img.src = url; await img.decode();
      return { url: url, img: img };
    })();
    state.images[src.key] = p;
    try { return await p; } catch (e) { delete state.images[src.key]; throw e; }
  }
  function fillPhotos(el, s) {
    photoSources(s).forEach(function (src) {
      loadImage(src).then(function (r) {
        el.querySelectorAll('[data-src="' + CSS.escape(src.key) + '"]').forEach(function (n) { n.style.backgroundImage = 'url(' + r.url + ')'; });
      }).catch(function (e) { status('사진을 불러오지 못했습니다: ' + e.message, 'err'); });
    });
  }

  /* ---------------- 카드 ---------------- */
  var TYPE_LABEL = { cover: '표지', banner: '제목형', plain: '일반', photo: '사진' };
  function renderAll() {
    var wrap = $('#slides'); wrap.innerHTML = '';
    var w = state.week;
    if (!w || !w.slides.length) {
      $('#empty').hidden = false;
      $('#empty').innerHTML = '이 주일에 입력된 광고가 없습니다.<br>구글 시트 "광고" 탭에 주일날짜와 광고 문구를 입력한 뒤 ↻ 새로고침을 눌러 주세요.';
      return;
    }
    $('#empty').hidden = true;
    w.slides.forEach(function (s) { wrap.appendChild(renderCard(s)); });
  }
  function renderCard(s) {
    var c = document.createElement('article'); c.className = 'card' + (gen[s.index] ? ' working' : ''); c.id = 'card' + s.index;
    var left = document.createElement('div'); left.appendChild(renderSlide(s));
    if (s.type === 'photo') {
      var pick = document.createElement('div'); pick.className = 'photo-pick';
      pick.innerHTML = '<label>이 컴퓨터의 사진으로 바꾸기 (최대 4장): <input type="file" accept="image/*" multiple></label>';
      pick.querySelector('input').onchange = function (e) {
        state.localPhotos[s.index] = Array.from(e.target.files).slice(0, 4);
        var n = renderCard(s); c.replaceWith(n);
      };
      left.appendChild(pick);
    }
    var right = document.createElement('div');
    var chips = '<span class="chip">' + (s.index + 1) + '. ' + TYPE_LABEL[s.type] + '</span>';
    if (s.missingScript) chips += '<span class="chip warn">원고 없음</span>';
    else if (s.narration && s.audio) chips += '<span class="chip ok">음성 준비됨 · ' + Math.round(s.audio.durationMs / 1000) + '초</span>';
    else if (s.narration) chips += '<span class="chip warn">음성 필요</span>';
    else chips += '<span class="chip">음성 없음 · ' + state.week.settings.holdSec + '초 표시</span>';
    right.innerHTML = '<h3>' + chips + '</h3>';

    if (s.type === 'cover') {
      right.innerHTML += '<div class="item"><label>표지 인사말 (시트 "설정" 탭에서 수정)</label><div class="fixed-narr">' + esc(s.narration) + '</div></div>';
    }
    s.items.forEach(function (it) {
      var box = document.createElement('div'); box.className = 'item';
      if (it.fixed) {
        box.innerHTML = '<label>' + esc(it.title) + ' — 고정 원고 <span class="chip">시트 "설정" 탭에서 변경</span></label><div class="fixed-narr">' + esc(it.script) + '</div>';
        right.appendChild(box); return;
      }
      box.innerHTML = '<label>' + esc(it.title || lines(it.body)[0] || '광고') + ' — 낭독 원고</label>' +
        '<textarea placeholder="비어 있으면 ① 낭독 원고 만들기를 누르면 AI가 써 줍니다."></textarea>' +
        '<div class="row"><button class="primary save">원고 저장</button><span class="hint"></span></div>';
      var ta = box.querySelector('textarea'); ta.value = it.script || '';
      ta.oninput = function () { box.classList.toggle('dirty', ta.value.trim() !== (it.script || '')); };
      var sv = box.querySelector('.save');
      sv.onclick = function () {
        sv.disabled = true; sv.textContent = '원고 저장 중…'; ta.readOnly = true;
        run(async function () {
          status('원고 저장 중…');
          try {
            await post({ action: 'saveScript', row: it.row, script: ta.value });
            await loadWeek(true);
            status('저장했습니다. 이 슬라이드는 "② 음성 만들기"를 다시 눌러 주세요.', 'ok');
          } finally { sv.disabled = false; sv.textContent = '원고 저장'; ta.readOnly = false; }
        });
      };
      right.appendChild(box);
    });
    if (s.narration) {
      var ar = document.createElement('div'); ar.className = 'audio-row';
      if (s.audio) {
        ar.innerHTML = '<button class="ghost listen">▶ 듣기 (' + Math.round(s.audio.durationMs / 1000) + '초)</button><button class="ghost redo">다시 만들기</button>';
        var lb = ar.querySelector('.listen');
        lb.onclick = function () {
          lb.disabled = true;
          var lt0 = Date.now(), ltick = setInterval(function () { lb.textContent = '불러오는 중… ' + Math.round((Date.now() - lt0) / 1000) + '초'; }, 1000);
          lb.textContent = '불러오는 중…';
          slideAudio(s).finally(function () { clearInterval(ltick); }).then(function (m) {
            var au = document.createElement('audio');
            au.controls = true; au.src = m.url;
            lb.replaceWith(au);
            au.play().catch(function () { });
          }).catch(function (e) {
            lb.disabled = false; lb.textContent = '▶ 듣기';
            status('음성을 불러오지 못했습니다: ' + (e.message || e), 'err');
          });
        };
        ar.querySelector('.redo').onclick = function () { genOne(s.index, true); };
      } else if (!s.missingScript) {
        ar.innerHTML = '<button class="ghost mk">이 슬라이드 음성 만들기</button>';
        ar.querySelector('.mk').onclick = function () { genOne(s.index, false); };
      }
      right.appendChild(ar);
    }
    c.appendChild(left); c.appendChild(right);
    return c;
  }

  /* ---------------- 음성 합치기 ---------------- */
  async function fetchWav(id) {
    if (!state.audio[id]) state.audio[id] = api('audio', { id: id })
      .catch(function () { return api('audio', { id: id }); })   // 한 번 자동 재시도
      .then(function (j) { return AudioUtils.base64ToBytes(j.data); });
    try { return await state.audio[id]; } catch (e) { delete state.audio[id]; throw e; }
  }
  /** 슬라이드의 문단별 WAV를 이어 붙여 {samples, rate, durationMs, url} */
  async function slideAudio(s) {
    var key = s.audio.fileIds.join(',');
    if (state.merged[key]) return state.merged[key];
    var parts = [];
    for (var i = 0; i < s.audio.fileIds.length; i++) parts.push(AudioUtils.parseWav(await fetchWav(s.audio.fileIds[i])));
    var rate = parts[0].sampleRate, gap = Math.round(rate * (state.week.settings.gapMs || 700) / 1000);
    var mono = parts.map(function (p) {
      if (p.channels === 1) return p.samples;
      var m = new Int16Array(p.samples.length / 2); for (var k = 0; k < m.length; k++) m[k] = (p.samples[2 * k] + p.samples[2 * k + 1]) >> 1; return m;
    });
    var total = mono.reduce(function (a, m) { return a + m.length; }, 0) + gap * (mono.length - 1);
    var out = new Int16Array(total), o = 0;
    mono.forEach(function (m, i) { if (i) o += gap; out.set(m, o); o += m.length; });
    var wav = pcmToWav(out, rate);
    var r = { samples: out, rate: rate, durationMs: Math.round(total / rate * 1000), wav: wav, url: URL.createObjectURL(new Blob([wav], { type: 'audio/wav' })) };
    state.merged[key] = r;
    return r;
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

  /* ---------------- 단계별 동작 ---------------- */
  async function makeScripts() {
    status('AI가 낭독 원고를 쓰고 있습니다… (보통 10~30초)');
    var j = await api('scripts', { date: state.week.date });
    state.week = j.week; renderAll();
    status(j.generated ? '원고 ' + j.generated + '개를 새로 만들었습니다. 읽어 보시고 고칠 곳은 고쳐서 저장하세요.' : '비어 있는 원고가 없습니다.', 'ok');
  }

  /* 슬라이드 하나의 음성 만들기 — 여러 장을 동시에 진행할 수 있음 */
  var gen = {};   // index → 시작 시각
  var genTick = null;
  function updateGenButtons() {
    Object.keys(gen).forEach(function (i) {
      var card = document.getElementById('card' + i);
      if (!card) return;
      card.classList.add('working');
      var btn = card.querySelector('.audio-row .mk, .audio-row .redo');
      if (btn) btn.textContent = '⏳ 음성 만드는 중… ' + Math.round((Date.now() - gen[i]) / 1000) + '초';
    });
    if (!Object.keys(gen).length && genTick) { clearInterval(genTick); genTick = null; }
  }
  async function genSlide(i, force) {
    if (gen[i]) return;
    var w = state.week;
    gen[i] = Date.now();
    if (!genTick) genTick = setInterval(updateGenButtons, 1000);
    updateGenButtons();
    try {
      var j = await api('tts', { date: w.date, slide: i, force: force ? '1' : '' });
      if (state.week === w) w.slides[i].audio = j.audio;
    } finally {
      delete gen[i];
      var card = document.getElementById('card' + i);
      if (card && state.week === w) card.replaceWith(renderCard(w.slides[i]));
      updateGenButtons();
    }
  }
  function genOne(i, force) {
    genSlide(i, force).catch(function (e) { status('⚠ 슬라이드 ' + (i + 1) + ' 음성: ' + (e.message || e), 'err'); });
  }

  var PARALLEL = 2;   // 동시에 만드는 슬라이드 수 (무료 등급은 분당 3회 제한이라 2장)
  async function makeAudio(indices, force) {
    var w = state.week;
    var todo = (indices || w.slides.map(function (s) { return s.index; })).filter(function (i) {
      var s = w.slides[i]; return s.narration && !s.missingScript && (force || !s.audio) && !gen[i];
    });
    if (!todo.length) { status(w.slides.some(function (s) { return s.missingScript; }) ? '원고가 없는 슬라이드가 있습니다. 먼저 ① 낭독 원고 만들기를 눌러 주세요.' : '모든 슬라이드 음성이 준비되어 있습니다.', 'ok'); return; }
    var done = 0, failed = [], next = 0, t0 = Date.now(), quotaMsg = '', lastErr = '';
    var show = function () { status('음성 만드는 중… ' + done + '/' + todo.length + '장 완료 (동시에 ' + Math.min(PARALLEL, todo.length) + '장씩) · ' + Math.round((Date.now() - t0) / 1000) + '초', null, done / todo.length); };
    var tick = setInterval(show, 1000); show();
    async function worker() {
      while (next < todo.length) {
        var i = todo[next++];
        try { await genSlide(i, force); } catch (e) {
          failed.push((i + 1) + '번');
          if (/하루 요청 수|무료 사용 한도/.test(e.message || '')) { quotaMsg = e.message; next = todo.length; }
          else lastErr = e.message || String(e);
        }
        done++; show();
      }
    }
    var workers = [];
    for (var k = 0; k < Math.min(PARALLEL, todo.length); k++) workers.push(worker());
    await Promise.all(workers);
    clearInterval(tick);
    if (quotaMsg) status('⚠ ' + quotaMsg + ' (이번에 만든 음성: ' + (done - failed.length) + '장)', 'err', 1);
    else if (failed.length) status('⚠ ' + failed.join(', ') + ' 슬라이드 실패 — ' + lastErr + ' (해당 슬라이드의 버튼으로 다시 시도하세요)', 'err', 1);
    else status('음성을 ' + todo.length + '개 만들었습니다. ▶ 미리보기로 들어 보세요.', 'ok', 1);
  }

  async function cropJpeg(src, cell) {
    var r = await loadImage(src), img = r.img;
    var aspect = cell.w / cell.h, W = Math.max(960, Math.round(1920 * cell.w / SW)), H = Math.round(W / aspect);
    var iw = img.naturalWidth, ih = img.naturalHeight, sx = 0, sy = 0, sw = iw, sh = ih;
    if (iw / ih > aspect) { sw = ih * aspect; sx = (iw - sw) / 2; } else { sh = iw / aspect; sy = (ih - sh) / 2; }
    var cv = document.createElement('canvas'); cv.width = W; cv.height = H;
    cv.getContext('2d').drawImage(img, sx, sy, sw, sh, 0, 0, W, H);
    var blob = await new Promise(function (res) { cv.toBlob(res, 'image/jpeg', 0.88); });
    return new Uint8Array(await blob.arrayBuffer());
  }

  var bgCache = {};
  async function themeBg(type) {
    var url = themeBgUrl(type);
    if (!url) return null;
    if (!bgCache[url]) bgCache[url] = fetch(url).then(function (r) { if (!r.ok) throw new Error('배경 이미지를 찾지 못했습니다: ' + url); return r.arrayBuffer(); }).then(function (b) { return new Uint8Array(b); });
    return { data: await bgCache[url], ext: 'jpg' };
  }

  async function downloadPptx() {
    var w = state.week, out = [];
    var missing = w.slides.filter(function (s) { return s.narration && !s.audio; }).length;
    if (missing && !confirm('음성이 없는 슬라이드가 ' + missing + '개 있습니다. 그 슬라이드는 소리 없이 ' + w.settings.holdSec + '초 동안 보입니다. 그래도 PPT를 만들까요?')) return;
    for (var i = 0; i < w.slides.length; i++) {
      var s = w.slides[i];
      status('PPT 만드는 중… 슬라이드 ' + (i + 1) + '/' + w.slides.length, null, i / w.slides.length);
      var o = { type: s.type, items: s.items, holdMs: w.settings.holdSec * 1000, titleColor: theme().color };
      if (s.type !== 'photo') { var bg = await themeBg(s.type); if (bg) o.bg = bg; }
      if (s.audio && s.audio.fileIds.length) {
        var m = await slideAudio(s);
        try { var mp3 = AudioUtils.wavToMp3(m.wav, 64); o.audio = { data: mp3.data, ext: 'mp3', durationMs: m.durationMs }; }
        catch (e) { console.warn('MP3 변환 실패, WAV로 넣습니다', e); o.audio = { data: m.wav, ext: 'wav', durationMs: m.durationMs }; }
      }
      if (s.type === 'photo') {
        var srcs = photoSources(s), cells = PptxBuilder.photoCells(srcs.length);
        o.photos = [];
        for (var k = 0; k < srcs.length; k++) o.photos.push({ data: await cropJpeg(srcs[k], cells[k]), ext: 'jpg' });
      }
      out.push(o);
    }
    status('파일 묶는 중…', null, 0.97);
    var tpl = await (await fetch('assets/template.pptx')).arrayBuffer();
    var blob = await PptxBuilder.build(tpl, out, { outputType: 'blob', autoAdvance: autoAdvance(), title: '교회의 사역과 나눔 ' + w.date });
    var a = document.createElement('a');
    a.href = URL.createObjectURL(blob); a.download = '교회의 사역과 나눔_' + w.date + (theme().key === 'sky' ? '' : '_' + theme().name.replace(/^\d+\.\s*/, '').replace(/[^\w가-힣]+/g, '')) + '.pptx';
    document.body.appendChild(a); a.click(); a.remove();
    status('PPT를 내려받았습니다 (' + (blob.size / 1048576).toFixed(1) + 'MB). PowerPoint에서 슬라이드쇼(F5)를 시작하면 음성이 자동으로 나오고 끝나면 다음 장으로 넘어갑니다.', 'ok', 1);
  }

  /* ---------------- 미리보기 슬라이드쇼 ---------------- */
  var show = { i: 0, audio: new Audio(), timer: null };
  function showGo(i) {
    var w = state.week; clearTimeout(show.timer); show.audio.pause();
    if (i < 0) i = 0;
    if (i >= w.slides.length) { closeShow(); return; }
    show.i = i;
    var s = w.slides[i];
    var host = $('#showSlide'); host.innerHTML = ''; host.appendChild(renderSlide(s));
    $('#showInfo').textContent = (i + 1) + ' / ' + w.slides.length;
    var next = function () { show.timer = setTimeout(function () { showGo(show.i + 1); }, 1200); };
    if (s.audio && s.audio.fileIds.length) {
      slideAudio(s).then(function (m) { if (show.i !== i) return; show.audio.src = m.url; show.audio.onended = next; show.audio.play(); });
    } else show.timer = setTimeout(function () { showGo(show.i + 1); }, w.settings.holdSec * 1000);
  }
  function openShow() { $('#show').hidden = false; (document.documentElement.requestFullscreen ? document.documentElement.requestFullscreen().catch(function () { }) : 0); showGo(0); }
  function closeShow() { clearTimeout(show.timer); show.audio.pause(); $('#show').hidden = true; if (document.fullscreenElement) document.exitFullscreen(); }
  $('#showPrev').onclick = function () { showGo(show.i - 1); };
  $('#showNext').onclick = function () { showGo(show.i + 1); };
  $('#showClose').onclick = closeShow;
  document.addEventListener('keydown', function (e) {
    if ($('#show').hidden) return;
    if (e.key === 'Escape') closeShow();
    if (e.key === 'ArrowRight' || e.key === ' ') showGo(show.i + 1);
    if (e.key === 'ArrowLeft') showGo(show.i - 1);
  });

  /* ---------------- 버튼 ---------------- */
  $('#btnScripts').onclick = function () { run(makeScripts); };
  $('#btnAudio').onclick = function () { run(function () { return makeAudio(null, false); }); };
  $('#btnPptx').onclick = function () { run(downloadPptx); };
  $('#btnPlay').onclick = function () { if (state.week && state.week.slides.length) openShow(); };
  $('#btnReload').onclick = function () { run(function () { return loadWeek(true); }); };
  $('#btnAll').onclick = function () {
    run(async function () {
      if (state.week.slides.some(function (s) { return s.missingScript; })) await makeScripts();
      await makeAudio(null, false);
      await downloadPptx();
    });
  };
  $('#dateSel').onchange = function () {
    history.replaceState(null, '', '?date=' + $('#dateSel').value);
    run(function () { return loadWeek(true); });
  };
  function fillThemes() {
    var cur = theme().key;
    $('#themeSel').innerHTML = (CFG.THEMES || []).map(function (t) { return '<option value="' + t.key + '"' + (t.key === cur ? ' selected' : '') + '>' + esc(t.name) + '</option>'; }).join('');
  }
  $('#themeSel').onchange = function () {
    var v = $('#themeSel').value;
    localStorage.setItem('ccpcAd.theme', v);
    if (state.week) state.week.settings.theme = v;
    renderAll();
    status('배경을 "' + theme().name + '"(으)로 바꿨습니다. PPT 내려받기와 매주 자동으로 만드는 PPT에 적용됩니다.', 'ok');
    post({ action: 'saveSetting', name: '배경', value: v }).catch(function (e) { status('배경을 시트에 저장하지 못했습니다: ' + e.message, 'err'); });
  };
  fillThemes();

  // 목소리 들어보기 · 변경 (모달)
  var voiceSamples = {}, sampleAudio = new Audio();
  function customVoices() { return (state.week && state.week.settings.customVoices) || []; }
  function voiceLabel(v) {
    var c = customVoices().filter(function (x) { return x.id === v; })[0];
    if (c) return '★ ' + c.name + ' (내 목소리)';
    var f = (CFG.VOICES || []).filter(function (x) { return x[0] === v; })[0]; return v + (f ? ' · ' + f[1] : '');
  }
  function closeVoice() { sampleAudio.pause(); if (recorder) recorder.stop(); $('#dlgVoice').close(); }
  $('#btnVoice').onclick = function () {
    if (!state.week) return;
    var cur = state.week.settings.voice;
    $('#vCurrent').textContent = voiceLabel(cur);
    $('#voiceSel').value = cur;
    $('#vMsg').textContent = '고른 목소리로 "안녕하세요, 교회의 사역과 나눔입니다."를 들려 드립니다.';
    $('#vNew').hidden = true; $('#consentText').textContent = state.week.settings.consent || '';
    updateVoiceTools();
    $('#dlgVoice').showModal();
  };
  $('#vCancel').onclick = closeVoice;
  $('#dlgVoice').addEventListener('cancel', function () { sampleAudio.pause(); });
  $('#vPlay').onclick = async function () {
    var v = $('#voiceSel').value, btn = $('#vPlay');
    btn.disabled = true;
    try {
      if (!voiceSamples[v]) {
        var b64 = null, lsKey = 'ccpcAd.sample.' + v;
        try { b64 = localStorage.getItem(lsKey); } catch (e) { }
        if (!b64) {
          $('#vMsg').textContent = v + ' 목소리 샘플을 만드는 중… (몇 초 걸립니다)';
          var j = await api('voice', { voice: v, text: '안녕하세요, 교회의 사역과 나눔입니다.' });
          b64 = j.data;
          try { localStorage.setItem(lsKey, b64); } catch (e) { } // 이 컴퓨터에 저장 → 다음부터 바로 재생
        }
        voiceSamples[v] = URL.createObjectURL(new Blob([AudioUtils.base64ToBytes(b64)], { type: 'audio/wav' }));
      }
      $('#vMsg').textContent = '▶ ' + voiceLabel(v) + ' 재생 중';
      sampleAudio.pause(); sampleAudio.src = voiceSamples[v]; await sampleAudio.play();
    } catch (e) { $('#vMsg').textContent = '⚠ ' + (e.message || e); }
    finally { btn.disabled = false; }
  };
  $('#vSave').onclick = function () {
    var v = $('#voiceSel').value, cur = state.week.settings.voice;
    closeVoice();
    if (v === cur) return;
    run(async function () {
      status('목소리를 바꾸는 중…');
      await post({ action: 'saveSetting', name: '목소리', value: v });
      await loadWeek(true);
      status('기본 목소리를 "' + voiceLabel(v) + '"(으)로 바꿨습니다. ② 음성 만들기를 눌러 새 목소리로 음성을 다시 만들어 주세요.', 'ok');
    });
  };



  /* ---------------- 내 목소리 등록 (녹음/파일 → 24kHz 모노 WAV) ---------------- */
  var recSlots = { 1: null, 2: null }, recorder = null, delArm = false;
  function updateVoiceTools() {
    var isMine = customVoices().some(function (v) { return v.id === $('#voiceSel').value; });
    $('#vDelete').hidden = !isMine; delArm = false; $('#vDelete').textContent = '이 목소리 삭제';
  }
  $('#voiceSel').addEventListener('change', updateVoiceTools);
  $('#vNewToggle').onclick = function () { $('#vNew').hidden = !$('#vNew').hidden; };
  function bytesToB64(u8) { var s = '', CH = 0x8000; for (var i = 0; i < u8.length; i += CH) s += String.fromCharCode.apply(null, u8.subarray(i, i + CH)); return btoa(s); }
  async function toWav24k(blob) {
    var buf = await blob.arrayBuffer();
    var Ctx = window.AudioContext || window.webkitAudioContext, ctx = new Ctx();
    var decoded = await ctx.decodeAudioData(buf.slice(0));
    ctx.close && ctx.close();
    var len = Math.ceil(decoded.duration * 24000), off = new OfflineAudioContext(1, len, 24000);
    var src = off.createBufferSource(); src.buffer = decoded; src.connect(off.destination); src.start();
    var out = (await off.startRendering()).getChannelData(0);
    var pcm = new Int16Array(out.length);
    for (var i = 0; i < out.length; i++) { var v = Math.max(-1, Math.min(1, out[i])); pcm[i] = v < 0 ? v * 32768 : v * 32767; }
    return { pcm: pcm, sec: out.length / 24000 };
  }
  async function useAudio(slot, blob) {
    var info = $('#info' + slot);
    info.textContent = '변환 중…';
    try {
      var r = await toWav24k(blob), pcm = r.pcm, note = '';
      if (slot === 1) {
        if (r.sec < 10) { recSlots[1] = null; info.textContent = '⚠ ' + r.sec.toFixed(1) + '초 — 10초 이상 필요합니다'; $('#play1').hidden = true; return; }
        if (r.sec > 30) { pcm = pcm.subarray(0, 30 * 24000); note = ' (앞 30초만 사용)'; }
      }
      var wav = pcmToWav(pcm, 24000);
      recSlots[slot] = wav;
      info.textContent = '✓ ' + (pcm.length / 24000).toFixed(1) + '초' + note;
      var pl = $('#play' + slot); pl.src = URL.createObjectURL(new Blob([wav], { type: 'audio/wav' })); pl.hidden = false;
    } catch (e) { recSlots[slot] = null; info.textContent = '⚠ 이 파일을 읽지 못했습니다 (' + (e.message || e) + ')'; }
  }
  [1, 2].forEach(function (slot) {
    $('#file' + slot).onchange = function (e) { if (e.target.files[0]) useAudio(slot, e.target.files[0]); e.target.value = ''; };
    $('#rec' + slot).onclick = async function () {
      var btn = $('#rec' + slot);
      if (recorder && recorder.slot === slot) { recorder.stop(); return; }
      if (recorder) return;
      try {
        var stream = await navigator.mediaDevices.getUserMedia({ audio: { echoCancellation: false, noiseSuppression: true, channelCount: 1 } });
        var mr = new MediaRecorder(stream), chunks = [], t0 = Date.now();
        recorder = mr; mr.slot = slot;
        mr.ondataavailable = function (ev) { if (ev.data.size) chunks.push(ev.data); };
        var tick = setInterval(function () { btn.textContent = '■ 멈추기 ' + Math.round((Date.now() - t0) / 1000) + '초'; }, 500);
        mr.onstop = function () {
          clearInterval(tick); stream.getTracks().forEach(function (t) { t.stop(); });
          recorder = null; btn.textContent = '● 다시 녹음'; btn.classList.remove('recording');
          useAudio(slot, new Blob(chunks, { type: mr.mimeType || 'audio/webm' }));
        };
        mr.start(); btn.classList.add('recording'); btn.textContent = '■ 멈추기 0초';
        if (slot === 1) setTimeout(function () { if (recorder === mr) mr.stop(); }, 31000);
      } catch (e) { $('#info' + slot).textContent = '⚠ 마이크를 쓸 수 없습니다: ' + (e.message || e); }
    };
  });
  $('#vCreate').onclick = async function () {
    var name = $('#vnName').value.trim();
    if (!name) { $('#vMsg').textContent = '⚠ 목소리 이름을 적어 주세요.'; $('#vnName').focus(); return; }
    if (!recSlots[1] || !recSlots[2]) { $('#vMsg').textContent = '⚠ ① 샘플과 ② 동의 문장 녹음이 모두 필요합니다.'; return; }
    var btn = $('#vCreate'); btn.disabled = true;
    var t0 = Date.now(), tick = setInterval(function () { $('#vMsg').textContent = '내 목소리를 만드는 중… ' + Math.round((Date.now() - t0) / 1000) + '초'; }, 1000);
    try {
      var j = await post({ action: 'createVoice', name: name, source: bytesToB64(recSlots[1]), consent: bytesToB64(recSlots[2]) });
      state.week.settings.customVoices = j.list;
      fillVoices(state.week.settings.voice);
      $('#voiceSel').value = j.voice.id; updateVoiceTools();
      $('#vNew').hidden = true; recSlots = { 1: null, 2: null }; $('#vnName').value = '';
      ['info1', 'info2'].forEach(function (id) { $('#' + id).textContent = ''; }); $('#play1').hidden = $('#play2').hidden = true;
      $('#vMsg').textContent = '"' + j.voice.name + '" 목소리를 등록했습니다. ▶ 샘플 들어보기로 확인한 뒤 "이 목소리로 변경"을 누르세요.';
    } catch (e) { $('#vMsg').textContent = '⚠ 등록하지 못했습니다: ' + (e.message || e); }
    finally { clearInterval(tick); btn.disabled = false; }
  };
  $('#vDelete').onclick = async function () {
    var id = $('#voiceSel').value, v = customVoices().filter(function (x) { return x.id === id; })[0];
    if (!v) return;
    if (!delArm) { delArm = true; $('#vDelete').textContent = '"' + v.name + '" 삭제 — 한 번 더 누르세요'; return; }
    $('#vDelete').disabled = true;
    try {
      var j = await post({ action: 'deleteVoice', id: id });
      state.week.settings.customVoices = j.list;
      if (state.week.settings.voice === id) state.week.settings.voice = 'Sulafat';
      fillVoices(state.week.settings.voice); updateVoiceTools();
      try { localStorage.removeItem('ccpcAd.sample.' + id); } catch (e) { }
      $('#vMsg').textContent = '"' + v.name + '" 목소리를 삭제했습니다.';
    } catch (e) { $('#vMsg').textContent = '⚠ ' + (e.message || e); }
    finally { $('#vDelete').disabled = false; }
  };

  /* ---------------- 발송 이메일 (수신자 관리) ---------------- */
  var mailState = { list: [], confirmSend: false };
  var SAVING_HTML = '<span class="spin"></span>저장 중<span class="dots"></span>';
  function renderMail() {
    var ul = $('#mailList'), pend = mailState.pending || [];
    if (!mailState.list.length && !pend.length) { ul.innerHTML = '<li class="empty-row">아직 받는 분이 없습니다. 아래에서 추가해 주세요.</li>'; return; }
    ul.innerHTML = mailState.list.map(function (r, i) {
      var removing = mailState.removing === r.id;
      return '<li class="' + (removing ? 'removing pending' : '') + '"><span class="nm">' + esc(r.name || '(이름 없음)') + '</span><span class="em">' + (removing ? SAVING_HTML : '') + '</span>' +
        (removing ? '' : '<button type="button" data-i="' + i + '">삭제</button>') + '</li>';
    }).join('') + pend.map(function (n) { return '<li class="pending"><span class="nm">' + esc(n) + '</span><span class="em">' + SAVING_HTML + '</span></li>'; }).join('');
    ul.querySelectorAll('button[data-i]').forEach(function (b) {
      b.onclick = function () {
        var r = mailState.list[+b.dataset.i];
        mailState.removing = r.id; renderMail();
        mailCall({ action: 'removeRecipient', id: r.id }, '"' + r.name + '"님을 삭제했습니다.').then(function () { mailState.removing = null; renderMail(); });
      };
    });
  }
  function mailMsg(t, err, html) { var m = $('#mailMsg'); if (html) m.innerHTML = t; else m.textContent = t || ''; m.style.color = err ? 'var(--err)' : ''; }
  function mailBusy(b) { ['#mailAdd', '#mailSendNow'].forEach(function (id) { $(id).disabled = b; }); }
  async function mailCall(body, okText) {
    mailBusy(true); mailMsg(SAVING_HTML, false, true);
    try { var j = await post(body); mailState.list = j.list; renderMail(); mailMsg(okText); return true; }
    catch (e) { mailMsg('⚠ ' + (e.message || e), true); return false; }
    finally { mailBusy(false); }
  }
  $('#btnMail').onclick = async function () {
    mailState.confirmSend = false; $('#mailSendNow').textContent = '이번 주 PPT 지금 보내기';
    $('#mailList').innerHTML = '<li class="empty-row">불러오는 중…</li>'; mailMsg('');
    $('#mailQuery').value = ''; $('#mailFound').hidden = true; $('#mailManual').hidden = true;
    setTimeout(function () { $('#mailQuery').focus(); }, 50);
    $('#dlgMail').showModal();
    try { mailState.list = (await api('recipients')).list; renderMail(); }
    catch (e) { mailMsg('⚠ ' + (e.message || e), true); }
  };
  $('#mailClose').onclick = function () { $('#dlgMail').close(); };
  // 이름으로 교인명부에서 찾기
  var findTimer = null, findSeq = 0;
  function addRecipient(body, label) {
    mailState.pending = (mailState.pending || []).concat([label]); renderMail();   // 바로 목록에 보여 주고 저장은 뒤에서
    return mailCall(Object.assign({ action: 'addRecipient' }, body), '"' + label + '"님을 추가했습니다.').then(function (ok) {
      mailState.pending = (mailState.pending || []).filter(function (n, i, a) { return i !== a.indexOf(label); });
      renderMail(); return ok;
    });
  }
  $('#mailQuery').addEventListener('input', function () {
    clearTimeout(findTimer);
    var q = $('#mailQuery').value.trim(), ul = $('#mailFound');
    if (!q) { ul.hidden = true; return; }
    findTimer = setTimeout(async function () {
      var seq = ++findSeq;
      ul.hidden = false; ul.innerHTML = '<li class="none">교인명부에서 찾는 중…</li>';
      try {
        var res = (await api('members', { q: q })).list;
        if (seq !== findSeq) return;
        if (!res.length) { ul.innerHTML = '<li class="none">"' + esc(q) + '" — 교인명부에 없습니다. 아래 "직접 입력"을 이용해 주세요.</li>'; return; }
        var count = {}, nth = {};
        res.forEach(function (m) { count[m.name] = (count[m.name] || 0) + 1; });
        ul.innerHTML = res.map(function (m, i) {
          var label = m.name;
          if (count[m.name] > 1) { nth[m.name] = (nth[m.name] || 0) + 1; label += ' (동명이인 ' + nth[m.name] + ')'; }
          m.label = label;
          var already = m.ref && mailState.list.some(function (r) { return r.id === m.ref; });
          return '<li><span class="nm">' + esc(label) + '</span><span class="em">' + (m.ref ? '' : '이메일 없음') + '</span>' +
            (m.ref ? '<button type="button" class="' + (already ? 'ghost' : 'primary') + '" data-i="' + i + '"' + (already ? ' disabled' : '') + '>' + (already ? '추가됨' : '추가') + '</button>' : '') + '</li>';
        }).join('');
        ul.querySelectorAll('button[data-i]').forEach(function (b) {
          b.onclick = function () {
            var m = res[+b.dataset.i];
            addRecipient({ name: m.name, ref: m.ref }, m.name);
            $('#mailQuery').value = ''; ul.hidden = true; $('#mailQuery').focus();
          };
        });
      } catch (e) { if (seq === findSeq) ul.innerHTML = '<li class="none">⚠ ' + esc(e.message || e) + '</li>'; }
    }, 350);
  });
  $('#mailManualToggle').onclick = function () { $('#mailManual').hidden = !$('#mailManual').hidden; if (!$('#mailManual').hidden) $('#mailName').focus(); };
  $('#mailAdd').onclick = function () {
    var name = $('#mailName').value.trim(), email = $('#mailEmail').value.trim();
    if (!name) { mailMsg('⚠ 이름을 적어 주세요.', true); $('#mailName').focus(); return; }
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) { mailMsg('⚠ 이메일 주소를 확인해 주세요.', true); $('#mailEmail').focus(); return; }
    addRecipient({ name: name, email: email }, name || '받는 분').then(function (ok) { if (ok) { $('#mailName').value = ''; $('#mailEmail').value = ''; } });
  };
  $('#mailEmail').addEventListener('keydown', function (e) { if (e.key === 'Enter') { e.preventDefault(); $('#mailAdd').click(); } });
  $('#mailSendNow').onclick = async function () {
    if (!state.week) return;
    if (!mailState.list.length) { mailMsg('먼저 받는 분을 추가해 주세요.', true); return; }
    if (!mailState.confirmSend) {   // 두 번 눌러야 발송 (실수 방지)
      mailState.confirmSend = true;
      $('#mailSendNow').textContent = mailState.list.length + '명에게 보내기 — 한 번 더 누르세요';
      mailMsg(koDay(state.week.date) + ' 광고 PPT를 Drive에 새로 만들어 ' + mailState.list.length + '명에게 보냅니다. (음성이 없는 슬라이드는 소리 없이 들어갑니다)');
      return;
    }
    mailState.confirmSend = false; $('#mailSendNow').textContent = '이번 주 PPT 지금 보내기';
    mailBusy(true);
    var t0 = Date.now(), tick = setInterval(function () { mailMsg('<span class="spin"></span>PPT를 만들어 보내는 중<span class="dots"></span> ' + Math.round((Date.now() - t0) / 1000) + '초', false, true); }, 1000);
    try {
      var j = await post({ action: 'sendNow', date: state.week.date });
      mailMsg(j.sent + '명에게 보냈습니다.' + (j.ppt.missingAudio ? ' (음성 없는 슬라이드 ' + j.ppt.missingAudio + '장)' : ''));
      loadWeek(true);
    } catch (e) { mailMsg('⚠ ' + (e.message || e), true); }
    finally { clearInterval(tick); mailBusy(false); }
  };
  function koDay(d) { var p = d.split('-'); return Number(p[1]) + '월 ' + Number(p[2]) + '일'; }

  /* ---------------- 불러오기 ---------------- */
  function fillVoices(cur) {
    var sel = $('#voiceSel'), list = (CFG.VOICES || []).slice(), mine = customVoices();
    var known = mine.some(function (v) { return v.id === cur; }) || list.some(function (v) { return v[0] === cur; });
    if (cur && !known) list.unshift([cur, '설정값']);
    sel.innerHTML = (mine.length ? '<optgroup label="내 목소리">' + mine.map(function (v) { return '<option value="' + esc(v.id) + '"' + (v.id === cur ? ' selected' : '') + '>★ ' + esc(v.name) + '</option>'; }).join('') + '</optgroup><optgroup label="기본 목소리">' : '') +
      list.map(function (v) { return '<option value="' + v[0] + '"' + (v[0] === cur ? ' selected' : '') + '>' + v[0] + ' · ' + v[1] + '</option>'; }).join('') + (mine.length ? '</optgroup>' : '');
    $('#voiceNow').textContent = voiceLabel(cur);
  }
  async function loadWeek(keepScroll) {
    var y = window.scrollY;
    status('불러오는 중…');
    var j = await api('week', { date: $('#dateSel').value });
    state.week = j.week;
    if (!localStorage.getItem('ccpcAd.theme') && j.week.settings.theme) fillThemes();
    fillVoices(j.week.settings.voice);
    var ap = $('#autoPpt');
    if (j.week.ppt) { ap.hidden = false; ap.innerHTML = '📎 Drive에 저장된 음성 PPT (' + esc(j.week.ppt.updated) + '): <a href="' + esc(j.week.ppt.url) + '" target="_blank" rel="noopener">편집용 .pptx</a>' + (j.week.ppt.showUrl ? ' · <a href="' + esc(j.week.ppt.showUrl) + '" target="_blank" rel="noopener">슬라이드쇼 .ppsx</a>' : ''); }
    else ap.hidden = true;
    renderAll();
    status(j.week.hasApiKey ? '' : '⚠ Gemini API 키가 아직 없습니다. 구글 시트 메뉴 "📢 광고 도우미 > ② Gemini API 키 등록"을 해 주세요.', j.week.hasApiKey ? null : 'err');
    if (keepScroll) window.scrollTo(0, y);
  }
  async function init() {
    if (!apiUrl()) {
      $('#empty').hidden = false;
      $('#empty').innerHTML = '처음 사용하시나요?<br>⚙ 설정에서 Apps Script 웹 앱 주소를 입력해 주세요.';
      openSettings(); return;
    }
    await run(async function () {
      var d = await api('dates');
      var want = new URLSearchParams(location.search).get('date');
      var dates = d.dates.slice();
      if (dates.indexOf(d.nextSunday) < 0) dates.unshift(d.nextSunday);
      dates.sort().reverse();
      $('#dateSel').innerHTML = dates.map(function (x) {
        return '<option value="' + x + '">' + x.replace(/^(\d+)-(\d+)-(\d+)$/, function (_, a, b, c) { return a + '년 ' + Number(b) + '월 ' + Number(c) + '일'; }) + (x === d.nextSunday ? ' (이번 주일)' : '') + '</option>';
      }).join('');
      $('#dateSel').value = want && dates.indexOf(want) >= 0 ? want : d.nextSunday;
      await loadWeek(false);
    });
  }
  init();
})();
