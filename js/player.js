/* 광고 슬라이드쇼 재생 — 이메일의 링크(play.html?date=…&s=…)로 열어 휴대폰·컴퓨터 어디서나 소리와 함께 자동 재생 */
(function () {
  'use strict';
  var CFG = window.CCPC_AD_CONFIG || {};
  var $ = function (s) { return document.querySelector(s); };
  var q = new URLSearchParams(location.search);
  var DATE = q.get('date') || '', SHARE = q.get('s') || '';
  var API = localStorage.getItem('ccpcAd.url') || CFG.API_URL;
  var week = null, i = 0, playing = false, timer = null, hideTimer = null;
  var audio = new Audio(); audio.preload = 'auto';
  var wavCache = {}, slideAudioCache = {};

  function info(t) { $('#pInfo').textContent = t || ''; }
  async function api(action, params) {
    var p = new URLSearchParams(Object.assign({ action: action, date: DATE, share: SHARE }, params || {}));
    var res = await fetch(API + '?' + p.toString(), { redirect: 'follow' });
    var j = JSON.parse(await res.text());
    if (!j.ok) throw new Error(j.error || '불러오지 못했습니다');
    return j;
  }
  function themeOf(key) { return (CFG.THEMES || []).filter(function (t) { return t.key === key; })[0] || { key: 'sky', color: '185883' }; }

  /* ---------- 음성 불러오기 (다음 슬라이드 미리) ---------- */
  function fetchWav(id) {
    if (!wavCache[id]) wavCache[id] = api('audio', { id: id }).catch(function () { return api('audio', { id: id }); })
      .then(function (j) { return AudioUtils.base64ToBytes(j.data); });
    return wavCache[id];
  }
  function slideAudio(k) {
    var s = week.slides[k];
    if (!s || !s.audio || !s.audio.fileIds || !s.audio.fileIds.length) return Promise.resolve(null);
    if (!slideAudioCache[k]) slideAudioCache[k] = Promise.all(s.audio.fileIds.map(fetchWav)).then(function (wavs) {
      var m = SlideView.mergeWavs(wavs, week.settings.gapMs || 700);
      return URL.createObjectURL(new Blob([m.wav], { type: 'audio/wav' }));
    });
    return slideAudioCache[k];
  }
  var images = {};
  function loadImage(src) {
    if (!images[src.key]) images[src.key] = api('image', { id: src.id }).then(function (j) {
      return { url: URL.createObjectURL(new Blob([AudioUtils.base64ToBytes(j.data)], { type: j.mime })) };
    });
    return images[src.key];
  }

  /* ---------- 화면 ---------- */
  function show(k) {
    var s = week.slides[k], th = themeOf(week.settings.theme);
    var el = SlideView.render(s, {
      bgUrl: SlideView.themeBgUrl(th.key, s.type), titleColor: '#' + th.color, font: week.settings.font,
      photoSources: s.type === 'photo' ? ((s.items[0] && s.items[0].photos) || []).map(function (id) { return { key: id, id: id }; }) : [],
      loadImage: loadImage
    });
    el.classList.add('fade-in');
    var host = $('#slideHost'); host.innerHTML = ''; host.appendChild(el);
    show.el = el;
    requestAnimationFrame(function () { requestAnimationFrame(function () { el.classList.remove('fade-in'); }); });
    $('#pCount').textContent = (k + 1) + ' / ' + week.slides.length;
    $('#pBar').style.width = ((k + 1) / week.slides.length * 100) + '%';
  }
  function go(k) {
    clearTimeout(timer); audio.pause();
    if (k < 0) k = 0;
    if (k >= week.slides.length) { finish(); return; }
    i = k; show(k);
    slideAudio(k + 1); slideAudio(k + 2);           // 다음 슬라이드 음성 미리 받기
    var next = function () { timer = setTimeout(function () { if (playing) go(i + 1); }, 1200); };
    slideAudio(k).then(function (url) {
      if (i !== k) return;
      if (!url) { timer = setTimeout(function () { if (playing) go(i + 1); }, (week.settings.holdSec || 8) * 1000); return; }
      audio.src = url; audio.onended = next;
      SlideView.followReading(audio, show.el, week.slides[k].marks);   // 읽는 광고 확대
      if (playing) audio.play().catch(function () { setPaused(true); info(''); });
    }).catch(function () { next(); });
  }
  function setPaused(p) {
    playing = !p;
    $('#pPause').textContent = p ? '▶' : '❚❚';
    if (p) { audio.pause(); clearTimeout(timer); }
    else if (audio.src && audio.currentTime > 0 && !audio.ended) audio.play();
    else go(i);
  }
  function finish() {
    playing = false; audio.pause(); clearTimeout(timer);
    $('#ctrl').hidden = true; $('#end').hidden = false;
    if (document.fullscreenElement) document.exitFullscreen().catch(function () { });
  }
  function showCtrl() {
    var c = $('#ctrl'); c.classList.remove('hide'); clearTimeout(hideTimer);
    hideTimer = setTimeout(function () { if (playing) c.classList.add('hide'); }, 3000);
  }
  function fullscreen() {
    var el = document.documentElement;
    if (document.fullscreenElement) return;
    (el.requestFullscreen || el.webkitRequestFullscreen || function () { }).call(el);
    try { screen.orientation && screen.orientation.lock && screen.orientation.lock('landscape').catch(function () { }); } catch (e) { }
  }

  /* ---------- 시작 ---------- */
  // 휴대폰은 화면을 한 번 눌러야 소리가 나므로, 누르는 순간 무음으로 재생해 소리 권한을 열어 둠
  var SILENT = 'data:audio/wav;base64,UklGRiQAAABXQVZFZm10IBAAAAABAAEAQB8AAIA+AAACABAAZGF0YQAAAAA=';
  function start() {
    $('#start').hidden = true; $('#end').hidden = true; $('#ctrl').hidden = false;
    audio.src = SILENT; audio.play().catch(function () { });
    fullscreen();
    playing = true; $('#pPause').textContent = '❚❚';
    go(0); showCtrl();
  }
  $('#btnStart').onclick = start;
  $('#btnAgain').onclick = function () { start(); };
  $('#pPrev').onclick = function (e) { e.stopPropagation(); playing = true; $('#pPause').textContent = '❚❚'; go(i - 1); showCtrl(); };
  $('#pNext').onclick = function (e) { e.stopPropagation(); playing = true; $('#pPause').textContent = '❚❚'; go(i + 1); showCtrl(); };
  $('#pPause').onclick = function (e) { e.stopPropagation(); setPaused(playing); showCtrl(); };
  $('#pFull').onclick = function (e) { e.stopPropagation(); if (document.fullscreenElement) document.exitFullscreen(); else fullscreen(); };
  // 화면 누르기: 왼쪽 1/3 이전, 오른쪽 1/3 다음, 가운데 조작 막대
  $('#stage').addEventListener('click', function (e) {
    if (!week || !$('#start').hidden || !$('#end').hidden) return;
    var x = e.clientX / window.innerWidth;
    if (x < 0.3) { playing = true; go(i - 1); } else if (x > 0.7) { playing = true; go(i + 1); }
    showCtrl();
  });
  document.addEventListener('keydown', function (e) {
    if (!week || !$('#start').hidden) return;
    if (e.key === 'ArrowRight') go(i + 1);
    else if (e.key === 'ArrowLeft') go(i - 1);
    else if (e.key === ' ') { e.preventDefault(); setPaused(playing); }
    showCtrl();
  });

  async function init() {
    if (!API || !DATE) { $('#btnStart').textContent = '주소가 올바르지 않습니다'; info('이메일의 링크를 다시 눌러 주세요.'); return; }
    var p = DATE.split('-');
    $('#pDate').textContent = p.length === 3 ? Number(p[1]) + '월 ' + Number(p[2]) + '일 주일 · 시카고언약장로교회' : '';
    try {
      week = (await api('week')).week;
      if (!week.slides.length) throw new Error('이 주일의 광고가 없습니다.');
      var withAudio = week.slides.filter(function (s) { return s.audio; }).length;
      info('슬라이드 ' + week.slides.length + '장 · 음성 준비 중…');
      await slideAudio(0);                       // 첫 장 음성이 준비되면 시작 가능
      $('#btnStart').disabled = false; $('#btnStart').textContent = '▶ 광고 보기';
      info('소리가 나옵니다 · 음량을 확인해 주세요' + (withAudio < week.slides.length ? '' : ''));
      slideAudio(1); slideAudio(2);
    } catch (e) {
      $('#btnStart').textContent = '불러오지 못했습니다';
      info((e.message || e) + ' — 잠시 뒤 다시 열어 주세요.');
    }
  }
  init();
})();
