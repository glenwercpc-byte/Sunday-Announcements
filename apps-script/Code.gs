/**
 * CCPC 주일 광고 도우미 — Google Apps Script 백엔드
 *
 * 구글 시트에 광고 문구를 입력하면
 *   ① Gemini가 사람이 설명하듯 자연스러운 "낭독 원고"를 만들고
 *   ② Gemini 음성(TTS)으로 슬라이드별 내레이션을 만들어 Drive에 저장하고
 *   ③ GitHub Pages 화면이 이 API로 데이터를 받아 음성이 들어간 .pptx를 만듭니다.
 *
 * 시트 탭: 광고 / 설정 / 음성(자동 관리)
 * Gemini API 키는 시트가 아니라 "스크립트 속성"(GEMINI_API_KEY)에 저장됩니다.
 */

var SHEET_ADS = '광고';
var SHEET_SETTINGS = '설정';
var SHEET_AUDIO = '음성';
var SHEET_RECIP = '수신자';
var SHEET_VOICES = '내 목소리';
var PPSX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.slideshow';
var ADS_HEADERS = ['주일날짜', '순서', '형식', '제목', '내용', '사진 링크', '슬라이드 묶음', '참고 메모', '낭독 원고'];
var COL = { date: 1, order: 2, type: 3, title: 4, body: 5, photos: 6, group: 7, memo: 8, script: 9 };
var AUDIO_HEADERS = ['키', '주일날짜', '슬라이드', '파일ID', '길이(ms)', '목소리', '생성시각'];
var TYPES = ['제목형', '일반', '사진'];

var DEFAULT_SETTINGS = [
  ['목소리', 'Sulafat', 'Gemini 음성 이름. 예) Sulafat(따뜻한 여성), Kore(또렷한 여성), Aoede(산뜻한 여성), Leda(젊은 여성), Vindemiatrix(부드러운 여성). 웹 화면에서 미리 들어볼 수 있습니다.'],
  ['말투', '따뜻하고 밝은 교회 광고 담당자가 성도들에게 친근하게 안내하듯이, 또렷하고 차분한 속도로', 'AI 목소리의 말투/속도 지시'],
  ['표지 인사말', '안녕하세요. {날짜} 주일, 교회의 사역과 나눔을 전해 드리겠습니다.', '첫 슬라이드에서 읽는 말. {날짜}는 "11월 22일"처럼 바뀝니다.'],
  ['마무리 인사', '이상으로 이번 주 교회 소식을 마칩니다. 감사합니다.', '마지막 슬라이드 끝에 덧붙이는 말 (비우면 생략)'],
  ['표지 사용', 'Y', 'Y면 맨 앞에 "교회의 사역과 나눔" 표지를 넣습니다'],
  ['일반 슬라이드 최대 항목수', '3', '형식이 "일반"인 광고를 한 슬라이드에 몇 개까지 묶을지'],
  ['음성 없는 슬라이드 표시 시간(초)', '8', '원고가 없는 사진 슬라이드 등이 화면에 머무는 시간'],
  ['원고 모델', 'gemini-flash-latest', 'Gemini 텍스트 모델 ID'],
  ['음성 모델', 'gemini-3.8-flash-tts', 'Gemini TTS 모델 ID (안 되면 자동으로 예비 모델 사용)'],
  ['예비 음성 모델', 'gemini-2.5-flash-preview-tts', ''],
  ['접근 키', '', '비워두면 누구나 웹 화면에서 사용 가능. 값을 넣으면 웹 화면 설정에 같은 키를 입력해야 함'],
  ['알림 이메일', '', '토요일 자동 준비가 끝나면 알림 받을 이메일 (비우면 안 보냄)'],
  ['웹 페이지 주소', 'https://glenwercpc-byte.github.io/Sunday-Announcements/', '알림 메일과 메뉴에서 여는 주소'],
  ['교인명부 주소', '', '발송 이메일에서 이름으로 이메일을 찾을 교인 명부 관리 앱(Apps Script) 주소'],
  ['고정 원고 제목', '점심봉사', '제목에 이 말이 들어간 광고는 AI 원고 대신 아래 고정 원고를 읽습니다 (띄어쓰기 무시)'],
  ['고정 원고', '점심봉사 안내는 주보를 참고해 주시기 바랍니다.', '위 광고에서 항상 읽는 문장'],
  ['배경', 'sky', 'PPT 배경: sky(하늘·첨탑) / grace(은혜의 빛) / navy(모던 네이비) / sunset(저녁 노을) / watercolor(수채화 하늘). 웹 화면에서 바꾸면 여기도 바뀝니다.'],
  ['글꼴', 'paperlogy', 'PPT 글꼴: paperlogy(원래) / malgun(맑은 고딕) / nanumgothic(나눔고딕) / nanummyeongjo(나눔명조) / notosans(본고딕) / gowunbatang(고운바탕) / geurimilgi(학교안심 그림일기). 웹 화면에서 바꾸면 여기도 바뀝니다.'],
  ['자동 준비 요일', '토', '자동으로 음성 PPT를 만드는 요일 (일 월 화 수 목 금 토)'],
  ['자동 준비 시각', '15', '자동으로 만드는 시각 (0~23시, 15 = 오후 3시). 바꾼 뒤 메뉴에서 "자동 준비 켜기"를 다시 누르세요.'],
  ['음성 폴더 ID', '', '자동 생성됨'],
  ['PPT 폴더 ID', '', '자동 생성됨 (완성된 음성 PPT가 저장되는 Drive 폴더)'],
];
var THEME_COLORS = { sky: '185883', grace: '1f3352', navy: '14365d', sunset: '4a2f5e', watercolor: '2b3f7a' };
var PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';

/* ============================ 메뉴 / 설정 ============================ */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('📢 광고 도우미')
    .addItem('① 처음 설정 (탭 만들기 + 예시 데이터)', 'setup')
    .addItem('② Gemini API 키 등록', 'promptApiKey')
    .addSeparator()
    .addItem('이번 주 낭독 원고 만들기 (빈 칸만)', 'menuMakeScripts')
    .addItem('이번 주 음성 만들기', 'menuMakeAudio')
    .addItem('이번 주 음성 PPT 지금 만들기 (Drive 저장)', 'menuBuildPpt')
    .addItem('광고 PPT 페이지 열기', 'menuOpenPage')
    .addSeparator()
    .addItem('매주 자동 준비 켜기 (설정 탭의 요일·시각)', 'enableWeeklyTrigger')
    .addItem('자동 준비 끄기', 'disableWeeklyTrigger')
    .addItem('5주 지난 자료 지금 정리', 'menuCleanup')
    .addToUi();
}

function setup() {
  var ss = SpreadsheetApp.getActive();
  var ads = ss.getSheetByName(SHEET_ADS);
  if (!ads) {
    ads = ss.insertSheet(SHEET_ADS, 0);
    ads.getRange(1, 1, 1, ADS_HEADERS.length).setValues([ADS_HEADERS]).setFontWeight('bold').setBackground('#185883').setFontColor('white');
    ads.setFrozenRows(1);
    [110, 50, 70, 200, 420, 200, 90, 220, 480].forEach(function (w, i) { ads.setColumnWidth(i + 1, w); });
    ads.getRange('A:A').setNumberFormat('yyyy-mm-dd');
    ads.getRange('D:I').setWrap(true).setVerticalAlignment('top');
    ads.getRange('C2:C1000').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(TYPES, true).setAllowInvalid(false).build());
    ads.getRange('I1').setNote('비어 있으면 AI가 만들어 줍니다. 고쳐 쓰면 고친 그대로 읽습니다. 다시 만들고 싶으면 칸을 지우세요.');
    ads.getRange('G1').setNote('비워두면 "일반" 광고는 자동으로 묶입니다. 같은 숫자를 넣은 "일반" 광고끼리 한 슬라이드에 들어갑니다.');
    ads.getRange('F1').setNote('Google Drive 사진 링크 (여러 장이면 줄바꿈이나 쉼표로 구분, 최대 4장)');
    var sample = sampleRows_();
    ads.getRange(2, 1, sample.length, ADS_HEADERS.length).setValues(sample);
  }
  var st = ss.getSheetByName(SHEET_SETTINGS);
  if (!st) {
    st = ss.insertSheet(SHEET_SETTINGS);
    st.getRange(1, 1, 1, 3).setValues([['항목', '값', '설명']]).setFontWeight('bold');
    st.getRange(2, 1, DEFAULT_SETTINGS.length, 3).setValues(DEFAULT_SETTINGS);
    st.setColumnWidth(1, 220); st.setColumnWidth(2, 380); st.setColumnWidth(3, 520);
    st.getRange('B:C').setWrap(true);
  }
  var au = ss.getSheetByName(SHEET_AUDIO);
  if (!au) {
    au = ss.insertSheet(SHEET_AUDIO);
    au.getRange(1, 1, 1, AUDIO_HEADERS.length).setValues([AUDIO_HEADERS]).setFontWeight('bold');
    au.setFrozenRows(1);
  }
  getAudioFolder_();
  SpreadsheetApp.getActive().toast('설정이 끝났습니다. 다음으로 "② Gemini API 키 등록"을 해주세요.', '광고 도우미', 8);
}

function promptApiKey() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('Gemini API 키 등록', 'Google AI Studio(aistudio.google.com/apikey)에서 만든 키를 붙여넣으세요.\n키는 시트가 아니라 스크립트 속성에 안전하게 저장됩니다.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var key = r.getResponseText().trim();
  if (!key) return;
  PropertiesService.getScriptProperties().setProperty('GEMINI_API_KEY', key);
  ui.alert('저장했습니다.');
}

function sampleRows_() {
  var d = new Date(2026, 10, 22);
  return [
    [d, 1, '일반', '', '오늘 2부 예배는 교회 창립 16주년\n감사 예배 및 추수감사절 임직식이 있습니다.', '', '', '', ''],
    [d, 2, '제목형', '신임 제직 임직식', '장로 임직 및 안수 : 강상수, 송정은\n권사 취임 : 김미영, 박그레이스\n집사 안수 및 임직 : 고유심, 김영숙, 이의정\n집사 임직 : 하재원', '', '', '', ''],
    [d, 3, '일반', '', '오늘 임직하시는 모든 제직들께 축하드리며\n하나님의 신실한 일꾼이 되시길 바랍니다.\n\n오늘 임직하신 신임 제직분들은 예배 후에 사진 촬영이 있으니\n본당에 남아 주시기 바랍니다.', '', '', '', ''],
    [d, 4, '제목형', '세례, 입교, 유아세례 신청', '세례식은 12/25(성탄절) 예배 때 있습니다.\n1) 세례 : 만 16세 이상으로 교회 등록 후 6개월이 지나고\n     구원의 확신이 있으신 성도\n2) 입교 : 유아세례(어린이 세례) 받은 성도\n3) 신청 : 11/29(주일) 교회사무실에 신청', '', '', '', ''],
    [d, 5, '일반', '예배 일정', '오는 11/26(목), Thanksgiving Day, 11/27(금) 새벽기도회와 11/27일 금요기도회는 없습니다.', '', '', '', ''],
    [d, 6, '일반', '청지기 모임', '오늘 오후 12:30 교육관 203~204호에서 있습니다.\n2027년 신임 청지기들도 참석해 주시기 바랍니다.', '', '', '', ''],
    [d, 7, '제목형', 'FMSC(Feed My Starving Children) 선교사역', '지난 11/20(금) FMSC 봉사활동을 은혜가운데 다녀왔습니다.\n12월달은 12/18(금) 오후 4시에 교회에서 모여 출발하오니,\n봉사를 원하시는 분들은 선교팀 송정은 장로에게 연락주시기 바랍니다.', '', '', '', ''],
    [d, 8, '사진', 'FMSC 봉사 사진', '', '(여기에 Drive 사진 링크를 넣으세요)', '', '지난 11/20 FMSC 봉사활동 사진', ''],
    [d, 9, '일반', '성경 필사', '10/19~11/29 동안 시편 54~83편 성경필사가 진행 중입니다.', '', '', '', ''],
    [d, 10, '일반', '오늘의 양식 (QT 교재)', '12월, 2027년 1월, 2월호가 입구에 준비되어 있습니다.', '', '', '', ''],
    [d, 11, '일반', '오늘 점심 만찬', '신임 제직이신 강상수 장로(박그레이스 권사), 송정은 장로\n김미영 권사 가정에서 준비해 주셨습니다.', '', '', '', ''],
    [d, 12, '일반', '창립 16주년 기념품', 'Towel 이 준비되어 있습니다. 가정당 1개씩 받아가시기 바랍니다.', '', '', '', ''],
    [d, 13, '일반', '11월 & 12월 점심봉사 안내', '11/22-권사회 & 청년부, 11/29-31샘터, 12/6-32샘터', '', '', '', ''],
  ];
}

var SETTINGS_MEMO_ = null;   // 한 번 실행하는 동안 설정 탭을 한 번만 읽음 (속도)
function getSettings_() {
  if (!SETTINGS_MEMO_) {
    var st = SpreadsheetApp.getActive().getSheetByName(SHEET_SETTINGS);
    var s = {};
    DEFAULT_SETTINGS.forEach(function (r) { s[r[0]] = r[1]; });
    if (st && st.getLastRow() > 1) {
      st.getRange(2, 1, st.getLastRow() - 1, 2).getValues().forEach(function (r) { if (r[0]) s[String(r[0]).trim()] = String(r[1]).trim(); });
    }
    SETTINGS_MEMO_ = s;
  }
  return Object.assign({}, SETTINGS_MEMO_);
}
function setSetting_(name, value) {
  SETTINGS_MEMO_ = null;
  var st = SpreadsheetApp.getActive().getSheetByName(SHEET_SETTINGS);
  var vals = st.getRange(2, 1, Math.max(1, st.getLastRow() - 1), 1).getValues();
  for (var i = 0; i < vals.length; i++) if (String(vals[i][0]).trim() === name) { st.getRange(i + 2, 2).setValue(value); return; }
  st.appendRow([name, value, '']);
}
/** 새로 추가된 설정 항목이 시트에 없으면 아래에 덧붙임 (기존 값은 그대로) */
function ensureSettingsRows_() {
  var st = SpreadsheetApp.getActive().getSheetByName(SHEET_SETTINGS);
  if (!st) return;
  var have = {};
  if (st.getLastRow() > 1) st.getRange(2, 1, st.getLastRow() - 1, 1).getValues().forEach(function (r) { have[String(r[0]).trim()] = 1; });
  DEFAULT_SETTINGS.forEach(function (r) { if (!have[r[0]]) { st.appendRow(r); SETTINGS_MEMO_ = null; } });
}
function getPptFolder_() {
  var s = getSettings_(), id = s['PPT 폴더 ID'];
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { } }
  var f = DriveApp.createFolder('CCPC 광고 PPT');
  setSetting_('PPT 폴더 ID', f.getId());
  return f;
}
function pptName_(date) { return '교회의 사역과 나눔_' + date + '.pptx'; }
function pageUrl_(s) { var u = String(s['웹 페이지 주소'] || '').trim(); return u.replace(/\/?$/, '/'); }

function getAudioFolder_() {
  var s = getSettings_(), id = s['음성 폴더 ID'];
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { } }
  var f = DriveApp.createFolder('CCPC 광고 음성');
  setSetting_('음성 폴더 ID', f.getId());
  return f;
}

/* ============================ 날짜 / 데이터 ============================ */

function tz_() { return SpreadsheetApp.getActive().getSpreadsheetTimeZone() || Session.getScriptTimeZone(); }
function ymd_(d) { return Utilities.formatDate(d, tz_(), 'yyyy-MM-dd'); }
function toYmd_(v) {
  if (v instanceof Date) return ymd_(v);
  var m = String(v || '').match(/(\d{4})[-./](\d{1,2})[-./](\d{1,2})/);
  return m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : '';
}
function nextSunday_() {
  var d = new Date();
  var dow = Number(Utilities.formatDate(d, tz_(), 'u')); // 1=월 ... 7=일
  d.setDate(d.getDate() + (dow === 7 ? 0 : 7 - dow));
  return ymd_(d);
}
function koDate_(ymd) { var p = ymd.split('-'); return Number(p[1]) + '월 ' + Number(p[2]) + '일'; }

function readRows_(date) {
  var sh = SpreadsheetApp.getActive().getSheetByName(SHEET_ADS);
  if (!sh || sh.getLastRow() < 2) return [];
  var vals = sh.getRange(2, 1, sh.getLastRow() - 1, ADS_HEADERS.length).getValues();
  var rows = [], st = getSettings_();
  var fixKw = String(st['고정 원고 제목'] || '').replace(/\s+/g, ''), fixText = String(st['고정 원고'] || '').trim();
  vals.forEach(function (v, i) {
    if (toYmd_(v[0]) !== date) return;
    if (!String(v[3]).trim() && !String(v[4]).trim() && !String(v[5]).trim()) return;
    rows.push({
      row: i + 2, order: Number(v[1]) || (i + 1), type: TYPES.indexOf(String(v[2]).trim()) >= 0 ? String(v[2]).trim() : '일반',
      title: String(v[3]).trim(), body: String(v[4]).replace(/\r/g, '').replace(/\s+$/, ''),
      photos: extractDriveIds_(String(v[5])), group: String(v[6]).trim(), memo: String(v[7]).trim(),
      script: String(v[8]).trim()
    });
    var r = rows[rows.length - 1];
    if (fixKw && fixText && r.title.replace(/\s+/g, '').indexOf(fixKw) >= 0) { r.script = fixText; r.fixed = true; }
  });
  rows.sort(function (a, b) { return a.order - b.order || a.row - b.row; });
  return rows;
}
function extractDriveIds_(text) {
  var ids = [];
  String(text || '').split(/[\s,]+/).forEach(function (t) {
    var m = t.match(/\/d\/([-\w]{20,})/) || t.match(/[?&]id=([-\w]{20,})/) || t.match(/^([-\w]{25,})$/);
    if (m && ids.indexOf(m[1]) < 0) ids.push(m[1]);
  });
  return ids.slice(0, 4);
}

/* 글자 폭 추정 (pptx-builder.js와 같은 규칙) — 일반 슬라이드 자동 묶음용 */
function charEm_(ch) {
  var c = ch.charCodeAt(0);
  if (c >= 0x1100 && c <= 0x11FF || c >= 0x3000 && c <= 0x9FFF || c >= 0xAC00 && c <= 0xD7AF || c >= 0xFF00 && c <= 0xFFEF) return 1.0;
  if (ch === ' ') return 0.3;
  if (/[0-9]/.test(ch)) return 0.58;
  if (/[A-Z]/.test(ch)) return 0.68;
  if (/[a-z]/.test(ch)) return 0.55;
  return 0.4;
}
function estLines_(item) {
  var widthEm = 27.5, n = item.title ? 1 : 0;
  item.body.split('\n').forEach(function (line) {
    var w = 0, k = 1;
    for (var i = 0; i < line.length; i++) { var cw = charEm_(line[i]); if (w + cw > widthEm) { k++; w = cw; } else w += cw; }
    n += k;
  });
  return n;
}

/** 광고 행들을 슬라이드로 묶기 */
function buildSlides_(date, settings) {
  var rows = readRows_(date);
  var maxItems = Math.max(1, Number(settings['일반 슬라이드 최대 항목수']) || 3);
  var slides = [];
  if (String(settings['표지 사용']).toUpperCase() !== 'N') {
    slides.push({ type: 'cover', items: [], narration: String(settings['표지 인사말'] || '').replace(/\{날짜\}/g, koDate_(date)) });
  }
  var groups = {}, cur = null;
  rows.forEach(function (r) {
    if (r.type === '제목형') { slides.push({ type: 'banner', items: [r] }); cur = null; return; }
    if (r.type === '사진') { slides.push({ type: 'photo', items: [r], photos: r.photos }); cur = null; return; }
    if (r.group) {
      if (groups[r.group]) { groups[r.group].items.push(r); return; }
      groups[r.group] = { type: 'plain', items: [r] }; slides.push(groups[r.group]); cur = null; return;
    }
    var lines = estLines_(r);
    if (cur && cur.items.length < maxItems && cur.lines + 1 + lines <= 9) { cur.items.push(r); cur.lines += 1 + lines; return; }
    cur = { type: 'plain', items: [r], lines: lines }; slides.push(cur);
  });
  var closing = String(settings['마무리 인사'] || '').trim();
  slides.forEach(function (s, i) {
    if (s.type !== 'cover') {
      var parts = s.items.map(function (it) { return it.script; });
      s.missingScript = parts.some(function (p) { return !p; });
      s.narration = parts.filter(String).join('\n\n');
    }
    if (i === slides.length - 1 && closing && s.narration) s.narration += '\n\n' + closing;
    s.marks = readingMarks_(s, i === slides.length - 1 ? closing : '');
    s.index = i;
    delete s.lines;
  });
  return slides;
}

/**
 * 음성에서 각 광고를 읽는 구간(전체 길이 대비 0~1)을 원고 글자 수로 추정
 * → 재생할 때 읽고 있는 광고 글씨를 잠깐 키움. 표지·사진은 없음.
 */
function readingMarks_(s, closing) {
  if (s.type === 'cover' || s.type === 'photo' || !s.narration) return [];
  var GAP = 5;   // 문단 사이 쉼 ≈ 글자 5개
  var len = function (t) { return String(t || '').replace(/\s+/g, '').length; };
  var segs = s.items.map(function (it) { return len(it.script); });
  var total = 0;
  segs.forEach(function (n, k) { total += n + (k ? GAP : 0); });
  if (closing) total += GAP + len(closing);
  if (!total) return [];
  var pos = 0, marks = [];
  segs.forEach(function (n, k) {
    if (k) pos += GAP;
    marks.push(n ? { start: +(pos / total).toFixed(4), end: +((pos + n) / total).toFixed(4) } : null);
    pos += n;
  });
  return marks;
}

/* ============================ Gemini: 낭독 원고 ============================ */

function apiKey_() {
  var k = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!k) throw new Error('Gemini API 키가 없습니다. 시트 메뉴 "📢 광고 도우미 > ② Gemini API 키 등록"을 먼저 해주세요.');
  return k;
}

function geminiFetch_(url, body, maxAttempts) {
  maxAttempts = maxAttempts || 3;
  var minuteRetried = false;
  for (var attempt = 0; ; attempt++) {
    var res = UrlFetchApp.fetch(url, {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { 'x-goog-api-key': apiKey_() }, payload: JSON.stringify(body)
    });
    var code = res.getResponseCode(), body = res.getContentText();
    if (code === 200) return JSON.parse(body);
    if (code === 429) {
      var daily = /PerDay|per_day|_requests, limit|RPD/i.test(body) && !/PerMinute/i.test(body);
      var m = body.match(/"retryDelay"\s*:\s*"(\d+)/);
      var wait = m ? Number(m[1]) : 0;
      // 분당 한도: 안내된 시간만큼 기다렸다가 한 번 더
      if (!daily && wait && wait <= 40 && !minuteRetried) { minuteRetried = true; Utilities.sleep((wait + 1) * 1000); continue; }
      var qe = new Error(daily || !wait
        ? 'Gemini 무료 사용 한도(하루 요청 수)를 다 썼습니다. 미국 태평양 시간 자정(시카고 새벽 2시)에 다시 채워집니다. 매주 넉넉히 쓰려면 Google AI Studio에서 결제(유료 등급)를 연결해 주세요.'
        : 'Gemini 분당 사용 한도에 걸렸습니다. 1분쯤 뒤 다시 눌러 주세요.');
      qe.code = 429; qe.quota = true;
      throw qe;
    }
    if ((code === 503 || code === 500) && attempt < maxAttempts - 1) { Utilities.sleep(4000 * (attempt + 1)); continue; }
    var err = new Error('Gemini 오류 ' + code + ': ' + body.slice(0, 400));
    err.code = code;
    throw err;
  }
}

function generateScripts(date, force) {
  var settings = getSettings_();
  var rows = readRows_(date);
  // 고정 원고 광고는 시트에도 그 문장을 적어 두고 AI 대상에서 뺌
  var shA = SpreadsheetApp.getActive().getSheetByName(SHEET_ADS);
  rows.forEach(function (r) { if (r.fixed && String(shA.getRange(r.row, COL.script).getValues()[0][0]).trim() !== r.script) shA.getRange(r.row, COL.script).setValue(r.script); });
  var targets = rows.filter(function (r) { return !r.fixed && (force || !r.script); });
  if (!targets.length) return 0;

  var lines = rows.map(function (r, i) {
    return '- id: ' + r.row + ' | 형식: ' + r.type + (i === 0 ? ' (첫 광고)' : '') + (i === rows.length - 1 ? ' (마지막 광고)' : '') +
      '\n  제목: ' + (r.title || '(없음)') +
      '\n  내용: ' + (r.body || '(없음)').replace(/\n/g, ' / ') +
      (r.memo ? '\n  참고 메모: ' + r.memo : '') +
      (r.fixed ? '\n  (고정 원고 — 쓰지 말 것: ' + r.script + ')' : r.script && !force ? '\n  (이미 원고 있음 — 다시 쓰지 말 것. 앞뒤 연결 참고용: ' + r.script + ')' : '');
  }).join('\n');

  var d = date.split('-');
  var prompt =
    '당신은 시카고언약장로교회(한인 장로교회)의 주일 광고 담당자입니다. 예배 중 "교회의 사역과 나눔" 시간에 화면의 광고를 보며 성도들에게 말로 안내할 낭독 원고를 씁니다.\n' +
    '이번 주일: ' + d[0] + '년 ' + Number(d[1]) + '월 ' + Number(d[2]) + '일 주일\n\n' +
    '[작성 원칙]\n' +
    '1. 화면에 적힌 문장을 그대로 읽지 말고, 사람이 앞에 서서 자연스럽게 풀어 설명하듯 구어체 존댓말로 쓰세요. (예: "~있습니다." 나열 대신 "~이 있는데요, ~해 주시면 좋겠습니다.")\n' +
    '2. 날짜·시간·장소·이름·숫자는 내용 그대로 정확히. 내용에 없는 사실(전화번호, 시간, 장소 등)은 절대 지어내지 마세요. 참고 메모는 활용해도 됩니다.\n' +
    '3. 귀로 듣기 쉽게 바꾸세요: "11/29(주일)" → "다음 주일인 11월 29일", "12:30" → "낮 12시 30분", "203~204호" → "203호와 204호", "~" 기간 → "부터 ~까지". 이번 주일 기준으로 "오늘", "이번 주 목요일", "다음 주일" 같은 표현을 알맞게 쓰세요.\n' +
    '4. 영어 약어는 소리 나는 대로 (FMSC → 에프엠에스씨), 영어 단어는 한국어로 자연스럽게 (Towel → 수건, Thanksgiving Day → 추수감사절).\n' +
    '5. 직분 뒤에는 "님"을 붙여 높이세요 (송정은 장로 → 송정은 장로님). "연락주시기 바랍니다" → "연락해 주시면 됩니다" 처럼 부드럽게.\n' +
    '6. 광고 하나당 2~4문장, 읽는 데 15~30초 정도. 축하·감사할 일은 따뜻하게 마음을 담아 주세요.\n' +
    '7. 첫 광고는 인사 없이 바로 본론으로 (인사말은 따로 있음). 이어지는 광고는 "다음으로", "그리고", "또" 같은 연결어를 가끔 섞되 매번 같은 말로 시작하지 마세요. 마무리 인사도 따로 있으니 넣지 마세요.\n' +
    '8. 형식이 "사진"인 광고는 화면의 사진을 함께 보며 소개하듯 짧게 (1~2문장). 내용이 없으면 제목과 참고 메모로 쓰세요.\n' +
    '9. 마크다운, 이모지, 괄호 지시문, 따옴표 없이 소리 내어 읽을 문장만 쓰세요.\n\n' +
    '[광고 목록]\n' + lines + '\n\n' +
    '다음 JSON 형식으로만 답하세요. 원고가 필요한 id: ' + targets.map(function (t) { return t.row; }).join(', ') + '\n' +
    '{"scripts":[{"id":숫자,"script":"원고"}]}';

  // 한 모델이 바쁘거나(503/429) 없으면(404) 다음 모델로 자동 전환
  var models = [settings['원고 모델'] || 'gemini-flash-latest', 'gemini-flash-lite-latest', 'gemini-2.5-flash']
    .filter(function (m, i, a) { return a.indexOf(m) === i; });
  var json, lastErr;
  for (var m = 0; m < models.length && !json; m++) {
    try {
      json = geminiFetch_('https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(models[m]) + ':generateContent', {
        contents: [{ role: 'user', parts: [{ text: prompt }] }],
        generationConfig: { temperature: 0.7, responseMimeType: 'application/json' }
      });
    } catch (e) {
      lastErr = e;
      if ([400, 404, 429, 500, 503].indexOf(e.code) < 0) throw e;
      Logger.log(models[m] + ' 사용 불가(' + e.code + ') → 다음 모델로 시도');
    }
  }
  if (!json) throw new Error('지금 Gemini 서버가 몹시 바쁩니다. 몇 분 뒤 다시 시도해 주세요. (' + (lastErr && lastErr.message || '') .slice(0, 120) + ')');
  var text = ((json.candidates || [])[0] || {}).content;
  text = text && text.parts ? text.parts.map(function (p) { return p.text || ''; }).join('') : '';
  var list = parseScriptList_(text);
  var sh = SpreadsheetApp.getActive().getSheetByName(SHEET_ADS);
  var allowed = {}; targets.forEach(function (t) { allowed[t.row] = true; });
  var n = 0, used = {};
  list.forEach(function (s) {
    var row = Number(String(s.id).replace(/[^\d]/g, ''));
    if (allowed[row] && s.script && !used[row]) { sh.getRange(row, COL.script).setValue(s.script); used[row] = 1; n++; }
  });
  // id가 안 맞으면 순서대로 매칭 (개수가 같을 때만)
  if (!n && list.length === targets.length) {
    list.forEach(function (s, i) { if (s.script) { sh.getRange(targets[i].row, COL.script).setValue(s.script); n++; } });
  }
  if (!n) {
    Logger.log('AI 응답(원본): ' + text.slice(0, 3000));
    throw new Error('AI 응답에서 원고를 찾지 못했습니다. 실행 로그의 "AI 응답(원본)"을 보내 주세요.');
  }
  SpreadsheetApp.flush();
  return n;
}

/** AI 응답(JSON)에서 [{id, script}] 목록 추출 — 모양이 조금 달라도 처리 */
function parseScriptList_(text) {
  var t = String(text || '').replace(/^\s*```(?:json)?\s*/i, '').replace(/\s*```\s*$/, '').trim();
  var data;
  try { data = JSON.parse(t); } catch (e) {
    var m = t.match(/[\[{][\s\S]*[\]}]/);
    if (!m) return [];
    try { data = JSON.parse(m[0]); } catch (e2) { return []; }
  }
  var arr = Array.isArray(data) ? data : null;
  if (!arr && data && typeof data === 'object') {
    for (var k in data) if (Array.isArray(data[k])) { arr = data[k]; break; }
    if (!arr) arr = Object.keys(data).map(function (k) { return typeof data[k] === 'string' ? { id: k, script: data[k] } : null; }).filter(Boolean);
  }
  return (arr || []).map(function (o) {
    if (!o || typeof o !== 'object') return null;
    var id = o.id != null ? o.id : (o.row != null ? o.row : (o.ID != null ? o.ID : o['행']));
    var sc = o.script || o.text || o['원고'] || o['낭독 원고'] || o.narration || '';
    return { id: id, script: String(sc).trim() };
  }).filter(function (o) { return o && o.script; });
}

/* ============================ Gemini: 음성(TTS) ============================ */

function hash_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, s, Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

/** 텍스트 → WAV 바이트 배열 (Gemini 음성) */
function ttsWav_(text, settings) {
  var voice = settings['목소리'] || 'Sulafat', style = settings['말투'] || '';
  var model = settings['음성 모델'] || 'gemini-3.8-flash-tts';
  var bytes;
  try {
    var j = geminiFetch_('https://generativelanguage.googleapis.com/v1beta/interactions', {
      model: model,
      input: [{ type: 'user_input', content: [{ type: 'text', text: text, annotations: style ? [{ type: 'speech_metadata', style: style }] : [] }] }],
      response_format: { type: 'audio' },
      generation_config: { speech_config: [{ voice: voice }] }
    }, 1);   // 바쁘면 기다리지 않고 바로 예비 모델로
    var b64 = findAudioB64_(j);
    if (!b64) throw new Error('음성 응답에서 오디오를 찾지 못했습니다');
    bytes = Utilities.base64Decode(b64);
  } catch (e) {
    if (e.code === 401 || e.code === 403) throw e;
    var primaryErr = e;
    // 예비: generateContent 방식 TTS (24kHz PCM 반환)
    // 내 목소리(voice_…)는 같은 모델의 generateContent 방식으로, 기본 목소리는 예비 모델로 한 번 더
    var custom = /^voice/.test(voice);
    var fb = custom ? model : (settings['예비 음성 모델'] || 'gemini-2.5-flash-preview-tts');
    Logger.log(model + ' 음성 실패(' + (e.code || e.message) + ') → ' + fb + '로 시도');
    var j2;
    try {
      j2 = geminiFetch_('https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(fb) + ':generateContent', {
        contents: [{ parts: [{ text: (style ? style + ' 읽어 주세요:\n' : '') + text }] }],
        generationConfig: { responseModalities: ['AUDIO'], speechConfig: { voiceConfig: custom ? { voice: voice } : { prebuiltVoiceConfig: { voiceName: voice } } } }
      }, 2);
    } catch (e2) {
      throw (primaryErr.quota ? primaryErr : e2);   // 한도 문제면 그 안내를 그대로 보여 줌
    }
    var part = (j2.candidates[0].content.parts || []).filter(function (p) { return p.inlineData; })[0];
    if (!part) throw new Error('예비 음성 모델도 오디오를 돌려주지 않았습니다');
    bytes = Utilities.base64Decode(part.inlineData.data);
  }
  return isWav_(bytes) ? bytes : wavFromPcm_(bytes, 24000);
}
function findAudioB64_(o) {
  if (!o || typeof o !== 'object') return null;
  if (o.output_audio && o.output_audio.data) return o.output_audio.data;
  if ((o.type === 'audio' || /audio/.test(o.mime_type || o.mimeType || '')) && typeof o.data === 'string' && o.data.length > 100) return o.data;
  for (var k in o) { var r = findAudioB64_(o[k]); if (r) return r; }
  return null;
}
function isWav_(b) { return b.length > 44 && String.fromCharCode(b[0] & 255, b[1] & 255, b[2] & 255, b[3] & 255) === 'RIFF'; }
/** WAV 길이(ms) */
function wavDurationMs_(b) {
  var u = function (o) { return (b[o] & 255) | ((b[o + 1] & 255) << 8) | ((b[o + 2] & 255) << 16) | ((b[o + 3] & 255) << 24) >>> 0; };
  var off = 12, rate = 24000, ch = 1, bits = 16;
  while (off + 8 <= b.length) {
    var id = String.fromCharCode(b[off] & 255, b[off + 1] & 255, b[off + 2] & 255, b[off + 3] & 255), size = u(off + 4);
    if (id === 'fmt ') { ch = (b[off + 10] & 255) | ((b[off + 11] & 255) << 8); rate = u(off + 12); bits = (b[off + 22] & 255) | ((b[off + 23] & 255) << 8); }
    if (id === 'data') return Math.round((b.length - off - 8) / (ch * bits / 8) / rate * 1000);
    off += 8 + size + (size % 2);
  }
  return 0;
}
function wavFromPcm_(pcm, rate) {
  var len = pcm.length, h = [];
  function s(str) { for (var i = 0; i < str.length; i++) h.push(str.charCodeAt(i)); }
  function u32(v) { h.push(v & 255, (v >> 8) & 255, (v >> 16) & 255, (v >>> 24) & 255); }
  function u16(v) { h.push(v & 255, (v >> 8) & 255); }
  s('RIFF'); u32(36 + len); s('WAVE'); s('fmt '); u32(16); u16(1); u16(1); u32(rate); u32(rate * 2); u16(2); u16(16); s('data'); u32(len);
  return h.map(function (x) { return x > 127 ? x - 256 : x; }).concat(Array.prototype.slice.call(pcm));
}

var PARAGRAPH_GAP_MS = 700; // 광고와 광고 사이 쉼 (웹 화면이 음성을 이어 붙일 때 사용)

/**
 * 슬라이드 하나의 음성을 만들어(또는 캐시 재사용) {fileIds:[...], durationMs} 반환.
 * 문단(광고)마다 WAV 파일 하나 — 브라우저가 이어 붙여 MP3로 만듭니다.
 */
function makeSlideAudio(date, index, force) {
  var settings = getSettings_();
  var slides = buildSlides_(date, settings);
  var s = slides[index];
  if (!s) throw new Error('슬라이드 ' + (index + 1) + '이(가) 없습니다');
  if (!s.narration) return { fileIds: [], durationMs: 0, skipped: true };
  var key = audioKey_(settings, s.narration);
  var cached = findAudio_(key);
  if (cached && !force) {
    try { cached.fileIds.forEach(function (id) { DriveApp.getFileById(id); }); return cached; } catch (e) { }
  }
  // 무료 한도를 아끼려고 슬라이드 하나 = 음성 요청 한 번 (광고 사이는 줄바꿈으로 자연스럽게 쉼)
  var parts = [s.narration.split(/\n\s*\n/).map(function (t) { return t.trim(); }).filter(String).join('\n\n')];
  var folder = getAudioFolder_(), ids = [], total = 0, started = Date.now();
  parts.forEach(function (t, i) {
    if (Date.now() - started > 4.5 * 60 * 1000) throw new Error('Gemini 음성 서버가 너무 느립니다. 몇 분 뒤 이 슬라이드만 다시 만들어 주세요.');
    var wav = ttsWav_(t, settings);
    var name = date + '_슬라이드' + ('0' + (index + 1)).slice(-2) + '_' + (i + 1) + '.wav';
    ids.push(folder.createFile(Utilities.newBlob(wav, 'audio/wav', name)).getId());
    total += wavDurationMs_(wav) + (i > 0 ? PARAGRAPH_GAP_MS : 0);
  });
  SpreadsheetApp.getActive().getSheetByName(SHEET_AUDIO).appendRow([key, date, index + 1, ids.join(','), total, settings['목소리'], new Date()]);
  return { fileIds: ids, durationMs: total };
}
function audioKey_(settings, narration) { return hash_([settings['목소리'], settings['말투'], narration].join('|')); }
function findAudio_(key) {
  var au = SpreadsheetApp.getActive().getSheetByName(SHEET_AUDIO);
  if (!au || au.getLastRow() < 2) return null;
  var vals = au.getRange(2, 1, au.getLastRow() - 1, 5).getValues();
  for (var i = vals.length - 1; i >= 0; i--) {
    if (vals[i][0] === key) return { fileIds: String(vals[i][3]).split(',').filter(String), durationMs: Number(vals[i][4]) };
  }
  return null;
}


/* ============================ 내 목소리 (Gemini 음성 복제) ============================ */
var CONSENT_KO = '나는 이 음성의 소유자이며 구글이 이 음성을 사용하여 음성 합성 모델을 생성할 것을 허용합니다.';

function voiceSheet_() {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(SHEET_VOICES);
  if (!sh) { sh = ss.insertSheet(SHEET_VOICES); sh.getRange(1, 1, 1, 3).setValues([['이름', '목소리 ID', '만든 날']]).setFontWeight('bold'); sh.setFrozenRows(1); sh.setColumnWidth(2, 300); }
  return sh;
}
function customVoices_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SHEET_VOICES);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues()
    .filter(function (r) { return String(r[1]).trim(); })
    .map(function (r) { return { name: String(r[0]).trim(), id: String(r[1]).trim(), created: r[2] instanceof Date ? Utilities.formatDate(r[2], tz_(), 'yyyy-MM-dd') : String(r[2]) }; });
}
function findVoiceId_(o) {
  if (!o || typeof o !== 'object') return null;
  for (var k in o) {
    if (typeof o[k] === 'string' && /^voice_[\w-]+$/.test(o[k])) return o[k];
    if (typeof o[k] === 'object') { var r = findVoiceId_(o[k]); if (r) return r; }
  }
  return null;
}
/** 녹음 두 개(샘플 10~30초 + 동의 문장)로 내 목소리 만들기 → 목소리 ID */
function createVoice_(name, sourceB64, consentB64) {
  name = String(name || '').trim() || '내 목소리';
  if (!sourceB64 || !consentB64) throw new Error('샘플 녹음과 동의 문장 녹음이 모두 필요합니다.');
  var settings = getSettings_();
  var j = geminiFetch_('https://generativelanguage.googleapis.com/v1beta/voices', {
    store: true,
    voice: {
      model: settings['음성 모델'] || 'gemini-3.8-flash-tts',
      type: 'replicated',
      display_name: name,
      replicated: {
        source_audio: { mime_type: 'audio/wav', data: sourceB64 },
        consent_audio: { mime_type: 'audio/wav', data: consentB64 }
      }
    }
  }, 1);
  var id = findVoiceId_(j);
  if (!id) throw new Error('목소리 ID를 받지 못했습니다: ' + JSON.stringify(j).slice(0, 300));
  voiceSheet_().appendRow([name, id, new Date()]);
  return { name: name, id: id };
}
function deleteVoice_(id) {
  if (!/^voice_[\w-]+$/.test(id || '')) throw new Error('잘못된 목소리 ID');
  try {
    UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/voices/' + id, { method: 'delete', muteHttpExceptions: true, headers: { 'x-goog-api-key': apiKey_() } });
  } catch (e) { }
  var sh = voiceSheet_();
  for (var r = sh.getLastRow(); r >= 2; r--) if (String(sh.getRange(r, 2).getValues()[0][0]).trim() === id) sh.deleteRow(r);
  if (getSettings_()['목소리'] === id) setSetting_('목소리', 'Sulafat');
  return customVoices_();
}

/* ============================ 주간 데이터 (웹 화면용) ============================ */

function weekData(date) {
  var settings = getSettings_();
  var slides = buildSlides_(date, settings);
  slides.forEach(function (s) {
    if (s.narration) {
      var a = findAudio_(audioKey_(settings, s.narration));
      s.audio = a || null;
    }
    s.items = s.items.map(function (r) { return { row: r.row, type: r.type, title: r.title, body: r.body, memo: r.memo, script: r.script, photos: r.photos, fixed: !!r.fixed }; });
  });
  return {
    date: date, slides: slides,
    settings: { voice: settings['목소리'], style: settings['말투'], holdSec: Number(settings['음성 없는 슬라이드 표시 시간(초)']) || 8, gapMs: PARAGRAPH_GAP_MS, theme: settings['배경'] || 'sky', font: settings['글꼴'] || 'paperlogy',
      autoDay: settings['자동 준비 요일'], autoHour: settings['자동 준비 시각'], customVoices: customVoices_(), consent: CONSENT_KO },
    ppt: findPpt_(date),
    playUrl: playUrl_(date),
    hasApiKey: !!PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY')
  };
}

function listDates_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SHEET_ADS);
  if (!sh || sh.getLastRow() < 2) return [];
  var seen = {};
  sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().forEach(function (r) { var d = toYmd_(r[0]); if (d) seen[d] = 1; });
  return Object.keys(seen).sort().reverse();
}

/** Drive 사진을 화면/PPT용 크기(긴 변 1600px)로 */
function imageB64_(id) {
  var token = ScriptApp.getOAuthToken();
  try {
    var meta = JSON.parse(UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + id + '?fields=thumbnailLink,mimeType&supportsAllDrives=true',
      { headers: { Authorization: 'Bearer ' + token } }).getContentText());
    if (meta.thumbnailLink) {
      var r = UrlFetchApp.fetch(meta.thumbnailLink.replace(/=s\d+$/, '=s1600'), { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
      if (r.getResponseCode() === 200) return { mime: r.getHeaders()['Content-Type'] || 'image/jpeg', data: Utilities.base64Encode(r.getContent()) };
    }
  } catch (e) { }
  var blob = DriveApp.getFileById(id).getBlob();
  if (blob.getBytes().length > 15 * 1024 * 1024) throw new Error('사진이 너무 큽니다(15MB 초과). 조금 작게 해서 올려 주세요.');
  return { mime: blob.getContentType(), data: Utilities.base64Encode(blob.getBytes()) };
}

/* ============================ 음성 PPT 만들기 (Apps Script) ============================ */

function toSigned_(arr) { var out = new Array(arr.length); for (var i = 0; i < arr.length; i++) { var b = arr[i] & 255; out[i] = b > 127 ? b - 256 : b; } return out; }

/** WAV 바이트 → {rate, pcm(바이트 배열)} */
function wavPcm_(b) {
  var u = function (o) { return ((b[o] & 255) | ((b[o + 1] & 255) << 8) | ((b[o + 2] & 255) << 16) | ((b[o + 3] & 255) << 24)) >>> 0; };
  var off = 12, rate = 24000;
  while (off + 8 <= b.length) {
    var id = String.fromCharCode(b[off] & 255, b[off + 1] & 255, b[off + 2] & 255, b[off + 3] & 255), size = u(off + 4);
    if (id === 'fmt ') rate = u(off + 12);
    if (id === 'data') return { rate: rate, pcm: b.slice(off + 8) };
    off += 8 + size + (size % 2);
  }
  return { rate: rate, pcm: b.slice(44) };
}

/** 슬라이드의 음성 파일들을 하나의 WAV로 (광고 사이 짧은 쉼) */
function slideWav_(fileIds) {
  var files = fileIds.map(function (id) { return DriveApp.getFileById(id).getBlob().getBytes(); });
  if (files.length === 1) return files[0];
  var parts = files.map(wavPcm_), rate = parts[0].rate, pcm = [];
  var gap = Math.round(rate * PARAGRAPH_GAP_MS / 1000) * 2;
  parts.forEach(function (p, i) {
    if (i) for (var z = 0; z < gap; z++) pcm.push(0);
    for (var k = 0; k < p.pcm.length; k++) pcm.push(p.pcm[k]);
  });
  return wavFromPcm_(pcm, rate);
}

/** JPEG/PNG 크기 읽기 → {w, h} */
function imageSize_(b) {
  var u8 = function (i) { return b[i] & 255; };
  if (u8(0) === 0x89 && u8(1) === 0x50) return { w: (u8(16) << 24 | u8(17) << 16 | u8(18) << 8 | u8(19)) >>> 0, h: (u8(20) << 24 | u8(21) << 16 | u8(22) << 8 | u8(23)) >>> 0 };
  var i = 2;
  while (i + 9 < b.length) {
    if (u8(i) !== 0xFF) { i++; continue; }
    var m = u8(i + 1), len = u8(i + 2) << 8 | u8(i + 3);
    if (m >= 0xC0 && m <= 0xCF && m !== 0xC4 && m !== 0xC8 && m !== 0xCC) return { h: u8(i + 5) << 8 | u8(i + 6), w: u8(i + 7) << 8 | u8(i + 8) };
    i += 2 + len;
  }
  return { w: 0, h: 0 };
}

/**
 * 해당 주일의 음성 PPT를 만들어 Drive "CCPC 광고 PPT" 폴더에 저장.
 * 음성이 없는 슬라이드는 소리 없이 정해진 시간 동안 보입니다.
 * @returns {{url, id, name, slides, missingAudio}}
 */
function buildPptForWeek_(date) {
  ensureSettingsRows_();
  var settings = getSettings_();
  var slides = buildSlides_(date, settings);
  if (!slides.length) throw new Error(date + ' 광고가 시트에 없습니다.');
  var base = pageUrl_(settings);
  var theme = String(settings['배경'] || 'sky').trim();
  if (!THEME_COLORS[theme]) theme = 'sky';

  // 템플릿(원본 PPT 마스터·배경·로고)을 GitHub Pages에서 받아 풀기
  var tpl = UrlFetchApp.fetch(base + 'assets/template.pptx').getBlob().setContentType('application/zip');
  var files = {};
  Utilities.unzip(tpl).forEach(function (bl) { files[bl.getName()] = bl; });
  var presXml = files['ppt/presentation.xml'].getDataAsString('UTF-8');

  var bgCache = {};
  function themeBg(type) {
    if (theme === 'sky') return null;
    var kind = type === 'cover' ? 'cover' : type === 'banner' ? 'banner' : 'plain';
    if (!bgCache[kind]) bgCache[kind] = { data: UrlFetchApp.fetch(base + 'assets/themes/' + theme + '-' + kind + '.jpg').getContent(), ext: 'jpg' };
    return bgCache[kind];
  }

  var hold = (Number(settings['음성 없는 슬라이드 표시 시간(초)']) || 8) * 1000, missing = 0;
  var out = slides.map(function (s) {
    var o = { type: s.type, items: s.items, holdMs: hold, titleColor: THEME_COLORS[theme], marks: s.marks };
    if (s.type !== 'photo') { var bg = themeBg(s.type); if (bg) o.bg = bg; }
    if (s.narration) {
      var a = findAudio_(audioKey_(settings, s.narration));
      if (a && a.fileIds.length) {
        var wav = slideWav_(a.fileIds);
        o.audio = { data: wav, ext: 'wav', durationMs: wavDurationMs_(wav) };
      } else missing++;
    }
    if (s.type === 'photo') {
      o.photos = (s.photos || []).slice(0, 4).map(function (id) {
        var img = imageB64_(id), bytes = Utilities.base64Decode(img.data), sz = imageSize_(bytes);
        return { data: bytes, ext: /png/.test(img.mime) ? 'png' : 'jpg', w: sz.w, h: sz.h };
      });
    }
    return o;
  });

  if (typeof PptxBuilder === 'undefined') throw new Error('Apps Script에 "PptxBuilder" 파일이 없습니다. PptxBuilder.gs 내용을 새 스크립트 파일로 추가해 주세요.');
  PptxBuilder.assemble(function (name, data) {
    files[name] = typeof data === 'string'
      ? Utilities.newBlob('').setDataFromString(data, 'UTF-8').setName(name)
      : Utilities.newBlob(data, 'application/octet-stream', name);
  }, presXml, out, { autoAdvance: true, font: String(settings['글꼴'] || 'paperlogy').trim(), title: '교회의 사역과 나눔 ' + date });

  var folder = getPptFolder_();
  function save(fname, mime) {
    var blobs = Object.keys(files).map(function (k) { return files[k].setName(k); });
    var zip = Utilities.zip(blobs, fname).setContentType(mime).setName(fname);
    var old = folder.getFilesByName(fname);
    while (old.hasNext()) old.next().setTrashed(true);
    return folder.createFile(zip);
  }
  var name = pptName_(date);
  var file = save(name, PPTX_MIME);                       // 편집용 .pptx
  // 슬라이드쇼 파일 .ppsx: 열면 바로 슬라이드쇼로 시작 (콘텐츠 형식만 다름)
  var ct = files['[Content_Types].xml'].getDataAsString('UTF-8').replace('presentationml.presentation.main+xml', 'presentationml.slideshow.main+xml');
  files['[Content_Types].xml'] = Utilities.newBlob('').setDataFromString(ct, 'UTF-8').setName('[Content_Types].xml');
  var showName = name.replace(/\.pptx$/, '.ppsx');
  var show = save(showName, PPSX_MIME);
  var props = PropertiesService.getScriptProperties();
  props.setProperty('PPT_' + date, file.getId());
  props.setProperty('PPSX_' + date, show.getId());
  return { url: file.getUrl(), id: file.getId(), name: name, showId: show.getId(), showUrl: show.getUrl(), showName: showName,
    slides: slides.length, missingAudio: missing };
}

function findPpt_(date) {
  var id = PropertiesService.getScriptProperties().getProperty('PPT_' + date);
  if (!id) return null;
  try {
    var f = DriveApp.getFileById(id); if (f.isTrashed()) return null;
    var r = { url: f.getUrl(), id: id, updated: Utilities.formatDate(f.getLastUpdated(), tz_(), 'M/d HH:mm') };
    var sid = PropertiesService.getScriptProperties().getProperty('PPSX_' + date);
    if (sid) { try { var sf = DriveApp.getFileById(sid); if (!sf.isTrashed()) r.showUrl = sf.getUrl(); } catch (e2) { } }
    return r;
  } catch (e) { return null; }
}


/* ============================ 교인명부에서 이메일 찾기 ============================ */

/** 교인 명부 관리 앱에서 명단을 받아 {name, email, position, cellGroup}만 남김 (10분 캐시) */
function memberList_() {
  var cache = CacheService.getScriptCache(), hit = cache.get('members_v1');
  if (hit) return JSON.parse(hit);
  ensureSettingsRows_();
  var url = String(getSettings_()['교인명부 주소'] || '').trim();
  if (!url) throw new Error('시트 "설정" 탭의 "교인명부 주소"에 교인 명부 관리 앱(Apps Script) 주소를 넣어 주세요.');
  var res = UrlFetchApp.fetch(url + (url.indexOf('?') < 0 ? '?' : '&') + 't=' + Date.now(), { muteHttpExceptions: true, followRedirects: true });
  if (res.getResponseCode() !== 200) throw new Error('교인명부를 불러오지 못했습니다 (' + res.getResponseCode() + ')');
  var data = JSON.parse(res.getContentText());
  var arr = Array.isArray(data) ? data : null;
  if (!arr && data && typeof data === 'object') for (var k in data) if (Array.isArray(data[k])) { arr = data[k]; break; }
  var pick = function (o, keys) { for (var i = 0; i < keys.length; i++) if (o[keys[i]] != null && String(o[keys[i]]).trim()) return String(o[keys[i]]).trim(); return ''; };
  var list = (arr || []).filter(function (o) { return o && typeof o === 'object'; }).map(function (o) {
    return {
      name: pick(o, ['name', '이름', '성명']), email: pick(o, ['email', '이메일', 'Email']),
      position: pick(o, ['position', '직분']), cellGroup: pick(o, ['cellGroup', '샘터']),
      left: !!pick(o, ['terminationDate', '종료일', '교적종료일'])
    };
  }).filter(function (m) { return m.name && !m.left; });
  try { cache.put('members_v1', JSON.stringify(list), 600); } catch (e) { }   // 너무 크면 캐시 없이
  return list;
}
/** 이름(일부)으로 교인 찾기 — 띄어쓰기 무시, 정확히 같은 이름이 먼저 */
function lookupMembers_(q) {
  var norm = function (x) { return String(x || '').replace(/\s+/g, ''); };
  q = norm(q);
  if (q.length < 1) return [];
  return memberList_().filter(function (m) { return norm(m.name).indexOf(q) >= 0; })
    .sort(function (a, b) { return (norm(a.name) === q ? 0 : 1) - (norm(b.name) === q ? 0 : 1) || a.name.localeCompare(b.name); })
    .slice(0, 8)
    .map(function (m) { return { name: m.name, ref: m.email ? emailRef_(m.email) : '' }; });
}

/* ============================ 발송 이메일 (수신자) ============================ */

function recipSheet_() {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(SHEET_RECIP);
  if (!sh) { sh = ss.insertSheet(SHEET_RECIP); sh.getRange(1, 1, 1, 2).setValues([['이름', '이메일']]).setFontWeight('bold'); sh.setFrozenRows(1); sh.setColumnWidth(1, 160); sh.setColumnWidth(2, 280); }
  return sh;
}
function getRecipients_() {
  var sh = recipSheet_();
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues()
    .map(function (r) { return { name: String(r[0]).trim(), email: String(r[1]).trim() }; })
    .filter(function (r) { return r.email; });
}
/** 이메일을 화면에 보내지 않기 위한 참조값 (접근 키를 섞은 해시) */
var REF_SALT_ = null;
function emailRef_(email) {
  if (REF_SALT_ === null) REF_SALT_ = getSettings_()['접근 키'] || '';
  return hash_(String(email).toLowerCase().trim() + '|' + REF_SALT_).slice(0, 16);
}
/** 화면용 목록: 이름과 참조값만 */
function publicRecipients_() { return getRecipients_().map(function (r) { return { name: r.name, id: emailRef_(r.email) }; }); }
/** 교인명부 검색 결과(이름) 또는 직접 입력(이름+이메일)으로 추가 */
function addRecipient_(b) {
  var list = getRecipients_(), email = '', name = String(b.name || '').trim();
  if (b.ref) {
    var m = memberList_().filter(function (x) { return x.email && emailRef_(x.email) === b.ref; })[0];
    if (!m) throw new Error('교인명부에서 이메일을 찾지 못했습니다. 다시 검색해 주세요.');
    email = m.email; name = name || m.name;
  } else {
    email = String(b.email || '').trim();
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('이메일 주소가 올바르지 않습니다.');
  }
  if (list.some(function (r) { return r.email.toLowerCase() === email.toLowerCase(); })) throw new Error('"' + name + '"님은 이미 목록에 있습니다.');
  recipSheet_().appendRow([name, email]);          // 한 줄만 추가 (빠름)
  return list.concat([{ name: name, email: email }]).map(function (r) { return { name: r.name, id: emailRef_(r.email) }; });
}
function removeRecipient_(id) {
  var sh = recipSheet_(), rest = [];
  if (sh.getLastRow() > 1) {
    var v = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
    for (var i = v.length - 1; i >= 0; i--) {
      var email = String(v[i][1]).trim();
      if (email && emailRef_(email) === id) sh.deleteRow(i + 2);
      else if (email) rest.unshift({ name: String(v[i][0]).trim(), id: emailRef_(email) });
    }
  }
  return rest;
}
function saveRecipients_(list) {
  var clean = [], seen = {};
  (list || []).forEach(function (r) {
    var email = String(r.email || '').trim(), name = String(r.name || '').trim();
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('이메일 주소가 올바르지 않습니다: ' + email);
    if (seen[email.toLowerCase()]) return;
    seen[email.toLowerCase()] = 1; clean.push([name, email]);
  });
  var sh = recipSheet_();
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).clearContent();
  if (clean.length) sh.getRange(2, 1, clean.length, 2).setValues(clean);
  return getRecipients_();
}

/** 수신자 모두에게 슬라이드쇼(.ppsx) 파일을 보냄. 20MB가 넘으면 링크만 */
function sendPptEmails_(date, ppt) {
  var list = getRecipients_();
  if (!list.length) return 0;
  var link = playUrl_(date);
  var file = DriveApp.getFileById(ppt.showId || ppt.id);
  var blob = file.getBlob(), big = blob.getBytes().length > 20 * 1024 * 1024;
  var subject = '[시카고언약장로교회] ' + koDate_(date) + ' 주일 광고 - 교회의 사역과 나눔';
  list.forEach(function (r) {
    var body = koDate_(date) + ' 주일 "교회의 사역과 나눔" 광고입니다.\n\n' +
      '▶ 아래 링크를 누르면 휴대폰이나 컴퓨터에서 바로 슬라이드쇼가 음성과 함께 재생됩니다:\n' + link + '\n\n' +
      (big ? '' : '(PowerPoint가 있는 컴퓨터에서는 첨부 파일로도 보실 수 있습니다.)\n\n') + '시카고언약장로교회';
    var html =
      '<div style="font-family:-apple-system,Segoe UI,Malgun Gothic,sans-serif;max-width:520px;margin:0 auto;padding:8px 4px;color:#1d2733">' +
      '<p style="font-size:16px;margin:0 0 22px">' + koDate_(date) + ' 주일 <b>교회의 사역과 나눔</b> 광고입니다.</p>' +
      '<div style="text-align:center;margin:0 0 22px">' +
      '<a href="' + link + '" style="display:inline-block;background:#185883;color:#ffffff;text-decoration:none;font-size:19px;font-weight:bold;padding:16px 34px;border-radius:999px">▶ 광고 슬라이드쇼 보기</a>' +
      '<p style="font-size:13px;color:#66707c;margin:12px 0 0">휴대폰·컴퓨터 어디서나 누르면 음성과 함께 재생됩니다</p></div>' +
      (big ? '' : '<p style="font-size:13px;color:#66707c;margin:0 0 6px">PowerPoint가 있는 컴퓨터에서는 첨부 파일(' + (ppt.showName || blob.getName()) + ')로도 보실 수 있습니다.</p>') +
      '<p style="font-size:14px;margin:18px 0 0">시카고언약장로교회</p></div>';
    var opt = { name: '시카고언약장로교회 광고', htmlBody: html };
    if (!big) opt.attachments = [blob.setName(ppt.showName || blob.getName())];
    MailApp.sendEmail(r.email, subject, body, opt);
  });
  return list.length;
}



/* ============================ 공유 재생 링크 (이메일 받는 분용, 그 주일만 보기) ============================ */
function shareToken_(date) { return hash_(String(date) + '|' + (getSettings_()['접근 키'] || '') + '|share-v1').slice(0, 20); }
function playUrl_(date) { return pageUrl_(getSettings_()) + 'play.html?date=' + date + '&s=' + shareToken_(date); }
/** 재생에 필요한 것만 (원고·메모·설정 등은 빼고) */
function shareWeek_(date) {
  var w = weekData(date);
  return {
    date: date,
    slides: w.slides.map(function (s) {
      return { index: s.index, type: s.type, marks: s.marks || [], audio: s.audio ? { fileIds: s.audio.fileIds, durationMs: s.audio.durationMs } : null,
        items: s.items.map(function (it) { return { title: it.title, body: it.body, photos: it.photos }; }) };
    }),
    settings: { theme: w.settings.theme, font: w.settings.font, holdSec: w.settings.holdSec, gapMs: w.settings.gapMs }
  };
}
/** 공유 링크로는 그 주일의 음성·사진만 받을 수 있게 확인 */
function shareAllows_(date, kind, id) {
  var w = shareWeek_(date), ok = false;
  w.slides.forEach(function (s) {
    if (kind === 'audio' && s.audio && s.audio.fileIds.indexOf(id) >= 0) ok = true;
    if (kind === 'image') s.items.forEach(function (it) { if ((it.photos || []).indexOf(id) >= 0) ok = true; });
  });
  if (!ok) throw new Error('이 링크로는 볼 수 없는 자료입니다.');
}

/* ============================ 웹 API ============================ */

function out_(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }
/** 개인정보(이메일)를 다루는 기능은 접근 키가 설정되어 있어야만 사용 가능 */
function requirePrivateKey_() {
  if (!String(getSettings_()['접근 키'] || '').trim())
    throw new Error('개인정보 보호를 위해 이 기능은 접근 키가 있어야 쓸 수 있습니다. 시트 "설정" 탭의 "접근 키"에 아무 문구나 넣고, 웹 화면 ⚙ 설정에도 같은 키를 입력해 주세요.');
}
function checkKey_(k) {
  var need = getSettings_()['접근 키'];
  if (need && String(k || '') !== need) throw new Error('접근 키가 맞지 않습니다. 웹 화면의 ⚙ 설정에서 접근 키를 입력하세요.');
}

function doGet(e) {
  var p = (e && e.parameter) || {};
  try {
    var date = p.date || nextSunday_();
    // 이메일의 재생 링크: 그 주일 자료를 보기만 (week / audio / image)
    if (p.share) {
      if (!p.date || p.share !== shareToken_(p.date)) throw new Error('링크가 올바르지 않거나 만료되었습니다.');
      if (p.action === 'week') return out_({ ok: true, week: shareWeek_(date) });
      if (p.action === 'audio') { shareAllows_(date, 'audio', p.id); return out_({ ok: true, mime: 'audio/wav', data: Utilities.base64Encode(DriveApp.getFileById(p.id).getBlob().getBytes()) }); }
      if (p.action === 'image') { shareAllows_(date, 'image', p.id); var im = imageB64_(p.id); return out_({ ok: true, mime: im.mime, data: im.data }); }
      throw new Error('이 링크로는 할 수 없는 요청입니다.');
    }
    checkKey_(p.key);
    switch (p.action) {
      case 'dates': return out_({ ok: true, dates: listDates_(), nextSunday: nextSunday_() });
      case 'week': return out_({ ok: true, week: weekData(date) });
      case 'scripts': var n = generateScripts(date, p.force === '1'); return out_({ ok: true, generated: n, week: weekData(date) });
      case 'tts': return out_({ ok: true, audio: makeSlideAudio(date, Number(p.slide), p.force === '1') });
      case 'buildppt': return out_({ ok: true, ppt: buildPptForWeek_(date) });
      case 'recipients': requirePrivateKey_(); return out_({ ok: true, list: publicRecipients_() });
      case 'members': requirePrivateKey_(); return out_({ ok: true, list: lookupMembers_(p.q) });
      case 'audio': return out_({ ok: true, mime: 'audio/wav', data: Utilities.base64Encode(DriveApp.getFileById(p.id).getBlob().getBytes()) });
      case 'image': var img = imageB64_(p.id); return out_({ ok: true, mime: img.mime, data: img.data });
      case 'voice':
        var vs = getSettings_(); if (p.voice) vs['목소리'] = p.voice;
        return out_({ ok: true, mime: 'audio/wav', data: Utilities.base64Encode(ttsWav_(p.text || '안녕하세요. 이번 주 교회 소식을 전해 드리겠습니다.', vs)) });
      default: return out_({ ok: true, app: 'CCPC 광고 도우미', nextSunday: nextSunday_() });
    }
  } catch (err) { return out_({ ok: false, error: String(err.message || err) }); }
}

/** 웹 화면에서 원고 수정 저장: {action:'saveScript', key, row, script} */
function doPost(e) {
  try {
    var b = JSON.parse(e.postData.contents || '{}');
    checkKey_(b.key);
    if (b.action === 'addRecipient') { requirePrivateKey_(); return out_({ ok: true, list: addRecipient_(b) }); }
    if (b.action === 'removeRecipient') { requirePrivateKey_(); return out_({ ok: true, list: removeRecipient_(b.id) }); }
    if (b.action === 'createVoice') return out_({ ok: true, voice: createVoice_(b.name, b.source, b.consent), list: customVoices_() });
    if (b.action === 'deleteVoice') return out_({ ok: true, list: deleteVoice_(b.id) });
    if (b.action === 'sendNow') {
      requirePrivateKey_();
      var d = b.date || nextSunday_();
      var ppt = buildPptForWeek_(d);
      return out_({ ok: true, sent: sendPptEmails_(d, ppt), ppt: ppt });
    }
    if (b.action === 'saveScript') {
      var row = Number(b.row);
      if (row < 2) throw new Error('잘못된 행');
      SpreadsheetApp.getActive().getSheetByName(SHEET_ADS).getRange(row, COL.script).setValue(String(b.script || '').trim());
      return out_({ ok: true });
    }
    if (b.action === 'saveSetting' && (b.name === '목소리' || b.name === '말투' || b.name === '배경' || b.name === '글꼴')) {
      ensureSettingsRows_();
      setSetting_(b.name, String(b.value || '')); return out_({ ok: true });
    }
    throw new Error('알 수 없는 요청');
  } catch (err) { return out_({ ok: false, error: String(err.message || err) }); }
}

/* ============================ 시트 메뉴 동작 ============================ */

function menuMakeScripts() {
  var d = nextSunday_();
  var n = generateScripts(d, false);
  SpreadsheetApp.getActive().toast(d + ' 원고 ' + n + '개를 만들었습니다.', '광고 도우미', 6);
}
function menuMakeAudio() {
  var r = prepareWeek_(nextSunday_(), 5 * 60 * 1000);
  SpreadsheetApp.getActive().toast(r.done ? '음성을 모두 만들었습니다.' : '시간이 부족해 일부만 만들었습니다. 한 번 더 실행해 주세요.', '광고 도우미', 8);
}
function menuOpenPage() {
  var url = getSettings_()['웹 페이지 주소'] + '?date=' + nextSunday_();
  var html = HtmlService.createHtmlOutput('<script>window.open(' + JSON.stringify(url) + ');google.script.host.close();</script>');
  SpreadsheetApp.getUi().showModalDialog(html, '페이지 여는 중…');
}

/** 원고(빈 칸) + 모든 슬라이드 음성 준비. 시간이 모자라면 done:false */
function prepareWeek_(date, budgetMs) {
  var start = Date.now();
  generateScripts(date, false);
  var slides = buildSlides_(date, getSettings_());
  for (var i = 0; i < slides.length; i++) {
    if (Date.now() - start > budgetMs) return { done: false };
    if (slides[i].narration) {
      try { makeSlideAudio(date, i, false); }
      catch (e) { if (e.quota) return { done: false, quota: true, message: e.message }; throw e; }
    }
  }
  return { done: true, count: slides.length, elapsed: Date.now() - start };
}

function menuBuildPpt() {
  var d = nextSunday_(), ui = SpreadsheetApp.getUi();
  var r = prepareWeek_(d, 4 * 60 * 1000);
  if (!r.done) { ui.alert(r.quota ? r.message + '\n\n지금까지 만든 음성은 저장되었습니다.' : '시간이 부족해 음성을 다 만들지 못했습니다. 한 번 더 실행해 주세요.'); return; }
  var ppt = buildPptForWeek_(d);
  var html = HtmlService.createHtmlOutput('<p style="font-family:sans-serif">' + koDate_(d) + ' 음성 PPT를 Drive에 저장했습니다.' +
    (ppt.missingAudio ? '<br>(음성 없는 슬라이드 ' + ppt.missingAudio + '장)' : '') +
    '<br><br><a href="' + ppt.url + '" target="_blank">' + ppt.name + ' 열기</a></p>').setWidth(420).setHeight(160);
  ui.showModalDialog(html, '음성 PPT 완성');
}

/* ============================ 토요일 자동 준비 ============================ */

var WEEKDAYS = { '일': 'SUNDAY', '월': 'MONDAY', '화': 'TUESDAY', '수': 'WEDNESDAY', '목': 'THURSDAY', '금': 'FRIDAY', '토': 'SATURDAY' };
function enableWeeklyTrigger() {
  ensureSettingsRows_();
  disableWeeklyTrigger();
  var s = getSettings_();
  var day = String(s['자동 준비 요일'] || '토').trim().charAt(0), hour = Math.min(23, Math.max(0, Number(s['자동 준비 시각']) || 15));
  if (!WEEKDAYS[day]) day = '토';
  var t = ScriptApp.newTrigger('autoPrepare').timeBased().onWeekDay(ScriptApp.WeekDay[WEEKDAYS[day]]).atHour(hour).nearMinute(0).create();
  PropertiesService.getScriptProperties().setProperty('WEEKLY_TRIGGER_ID', t.getUniqueId());
  var msg = '매주 ' + day + '요일 ' + (hour < 12 ? '오전 ' + (hour || 12) : '오후 ' + (hour === 12 ? 12 : hour - 12)) + '시쯤 다가오는 주일의 원고·음성·PPT를 자동으로 만듭니다.';
  try { SpreadsheetApp.getActive().toast(msg, '광고 도우미', 8); } catch (e) { }
  return msg;
}
function disableWeeklyTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'autoPrepare') ScriptApp.deleteTrigger(t);
  });
  PropertiesService.getScriptProperties().deleteProperty('WEEKLY_TRIGGER_ID');
}
/** 이어서 하기용 1회성 트리거 */
function scheduleContinue_(when) {
  ScriptApp.newTrigger('autoPrepare').timeBased().at(when).create();
}
function nextQuotaReset_() {
  // Gemini 하루 한도는 미국 태평양 시간 자정에 초기화 → 시카고 새벽 2시 10분쯤 이어서
  var d = new Date(), local = Utilities.formatDate(d, 'America/Los_Angeles', 'yyyy-MM-dd');
  var p = local.split('-').map(Number);
  var resetUtc = Date.UTC(p[0], p[1] - 1, p[2] + 1, 8, 15);   // PST 자정 = UTC 08:00 (+15분 여유)
  return new Date(resetUtc);
}
function notify_(subject, body) {
  var s = getSettings_();
  if (s['알림 이메일']) MailApp.sendEmail(s['알림 이메일'], '[광고 도우미] ' + subject, body);
}
function autoPrepare() {
  var props = PropertiesService.getScriptProperties();
  var weeklyId = props.getProperty('WEEKLY_TRIGGER_ID');
  if (weeklyId) {
    ScriptApp.getProjectTriggers().forEach(function (t) {
      if (t.getHandlerFunction() === 'autoPrepare' && t.getUniqueId() !== weeklyId) ScriptApp.deleteTrigger(t);
    });
  }
  var date = nextSunday_();
  if (!readRows_(date).length) {
    notify_(koDate_(date) + ' 광고가 비어 있습니다', '시트 "광고" 탭에 ' + date + ' 날짜의 광고가 없어 자동 준비를 건너뛰었습니다.');
    return;
  }
  var start = Date.now(), s = getSettings_(), page = pageUrl_(s) + '?date=' + date;
  try {
    var r = prepareWeek_(date, 3.5 * 60 * 1000);
    if (!r.done) {
      if (r.quota) {
        var when = nextQuotaReset_();
        scheduleContinue_(when);
        if (props.getProperty('QUOTA_MAIL_' + date) !== '1') {
          props.setProperty('QUOTA_MAIL_' + date, '1');
          notify_(koDate_(date) + ' 광고 음성 — 무료 한도로 잠시 멈춤',
            r.message + '\n\n만들 수 있는 만큼 만들었고, ' + Utilities.formatDate(when, tz_(), 'M월 d일 a h:mm') + '에 자동으로 이어서 만든 뒤 PPT를 저장합니다.');
        }
      } else scheduleContinue_(new Date(Date.now() + 60 * 1000));
      return;
    }
    if (Date.now() - start > 4 * 60 * 1000) { scheduleContinue_(new Date(Date.now() + 60 * 1000)); return; }  // PPT는 다음 실행에서
    var ppt = buildPptForWeek_(date);
    var sent = sendPptEmails_(date, ppt);
    notify_(koDate_(date) + ' 주일 광고 음성 PPT 완성',
      koDate_(date) + ' 주일 광고 PPT를 만들어 Drive에 저장했습니다.' + (sent ? ' 수신자 ' + sent + '명에게 슬라이드쇼 파일을 보냈습니다.' : '') + '\n\n' +
      '▶ 재생 링크(휴대폰·컴퓨터): ' + playUrl_(date) + '\n▶ 슬라이드쇼(.ppsx): ' + ppt.showUrl + '\n▶ 편집용(.pptx): ' + ppt.url + '\n' +
      (ppt.missingAudio ? '(음성 없는 슬라이드 ' + ppt.missingAudio + '장 — 웹 화면에서 확인해 주세요)\n' : '') +
      '\n원고 확인·수정: ' + page + '\n원고를 고쳤다면 웹 화면에서 음성을 다시 만들고 "PPT 내려받기"를 누르거나, 시트 메뉴 "이번 주 음성 PPT 지금 만들기"를 실행하세요.');
    props.deleteProperty('QUOTA_MAIL_' + date);
  } catch (e) {
    notify_(koDate_(date) + ' 광고 자동 준비 오류', '자동 준비 중 오류가 났습니다:\n' + (e.message || e) + '\n\n웹 화면: ' + page);
    throw e;
  }
  cleanupOldData_(5);
}

/**
 * 오늘 기준 weeks주(기본 5주) 이전 주일의 자료 자동 삭제:
 * 광고 행, 음성 기록·파일, Drive의 PPT(.pptx/.ppsx). 파일은 Drive 휴지통으로 (30일 내 복구 가능)
 */
function cleanupOldData_(weeks) {
  weeks = weeks || 5;
  var cutoff = ymd_(new Date(Date.now() - weeks * 7 * 86400000));
  var ss = SpreadsheetApp.getActive(), removed = { ads: 0, audio: 0, ppt: 0 };
  var ads = ss.getSheetByName(SHEET_ADS);
  if (ads && ads.getLastRow() > 1) {
    var v = ads.getRange(2, 1, ads.getLastRow() - 1, 1).getValues();
    for (var i = v.length - 1; i >= 0; i--) { var d = toYmd_(v[i][0]); if (d && d < cutoff) { ads.deleteRow(i + 2); removed.ads++; } }
  }
  var au = ss.getSheetByName(SHEET_AUDIO);
  if (au && au.getLastRow() > 1) {
    var a = au.getRange(2, 1, au.getLastRow() - 1, 4).getValues();
    for (var k = a.length - 1; k >= 0; k--) {
      var ad = toYmd_(a[k][1]);
      if (ad && ad < cutoff) {
        String(a[k][3]).split(',').forEach(function (id) { if (id) try { DriveApp.getFileById(id).setTrashed(true); } catch (e) { } });
        au.deleteRow(k + 2); removed.audio++;
      }
    }
  }
  var props = PropertiesService.getScriptProperties(), all = props.getProperties();
  Object.keys(all).forEach(function (key) {
    var m = key.match(/^(PPT|PPSX|QUOTA_MAIL)_(\d{4}-\d{2}-\d{2})$/);
    if (m && m[2] < cutoff) {
      if (m[1] !== 'QUOTA_MAIL') { try { DriveApp.getFileById(all[key]).setTrashed(true); removed.ppt++; } catch (e) { } }
      props.deleteProperty(key);
    }
  });
  Logger.log('오래된 자료 정리 (' + cutoff + ' 이전): 광고 ' + removed.ads + '줄, 음성 ' + removed.audio + '건, PPT ' + removed.ppt + '개');
  return removed;
}
function menuCleanup() {
  var r = cleanupOldData_(5);
  SpreadsheetApp.getActive().toast('5주 지난 자료 정리: 광고 ' + r.ads + '줄, 음성 ' + r.audio + '건, PPT ' + r.ppt + '개', '광고 도우미', 8);
}

/* ============================ 테스트 ============================ */

/** Apps Script 편집기에서 실행: 11/22 예시로 원고 + 두 번째 슬라이드 음성 1개를 만들어 봅니다 */
function testRun() {
  var date = '2026-11-22';
  var n = generateScripts(date, false);
  Logger.log('① 원고 ' + n + '개 생성 → 시트 "광고" 탭의 "낭독 원고" 칸을 확인하세요.');
  var a = makeSlideAudio(date, 1, false);
  if (!a.fileIds.length) { Logger.log('② 음성: 두 번째 슬라이드에 원고가 없어 건너뜀'); return; }
  Logger.log('② 음성 생성: ' + a.fileIds.length + '개 파일, ' + Math.round(a.durationMs / 1000) + '초');
  Logger.log('   들어보기: https://drive.google.com/file/d/' + a.fileIds[0] + '/view');
}

/** Apps Script 편집기에서 실행: 11/15 광고로 음성 PPT를 만들어 Drive에 저장 (Gemini 요청 없음 — 이미 만든 음성만 사용) */
function testBuildPpt() {
  var r = buildPptForWeek_('2026-11-15');
  Logger.log('PPT 저장: ' + r.name + ' (' + r.slides + '장, 음성 없는 슬라이드 ' + r.missingAudio + '장)');
  Logger.log('열기: ' + r.url);
}
