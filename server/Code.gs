/**
 * 헬로 모모 아일랜드 (예전 이름: 모모의 영어 마을) — 영어 4 (천재교육) Lesson 9 Is This Your Bag? · Lesson 10 What Time Is It? · Lesson 11 I’m Drawing a Picture · Lesson 12 What Do You Do? · Special 6 · 동물 친구 키우기 · 기초 섬 — 랭킹·진도표용 Apps Script
 * 1) 게임 파일(모모의영어마을_Lesson11-12.html)을 구글 드라이브에 올려 두세요.
 * 2) 이 코드를 붙여 넣고 [배포 → 새 배포 → 웹 앱]으로 배포하세요.
 */
const GAME_FILE = '모모의영어마을_Lesson11-12.html';

/* ===== 여러 반 =====
 * 「반 목록」 탭 첫 줄의 반은 원래 쓰던 탭을 그대로 쓰고,
 * 둘째 줄부터의 반은 「진도표 [4학년 1반]」처럼 반 이름이 붙은 탭을 따로 써요. */
var CLS = '';
function C(cls, fn, args) {
  const M = { adminJoin: adminJoin, vacMine: vacMine, vacSum: vacSum, adminVac: adminVac, wvSum: wvSum, saveProgress: saveProgress, loadState: loadState, getRoster: getRoster, getConfig: getConfig, getBoard: getBoard, adminData: adminData, adminSet: adminSet,
    adminDelete: adminDelete, adminResetAll: adminResetAll, adminPin: adminPin, adminTeachers: adminTeachers, adminGuard: adminGuard, adminRestore: adminRestore, adminReport: adminReport, adminExam: adminExam, adminExport: adminExport, adminImport: adminImport, getAssetPart: getAssetPart, getClasses: getClasses, teacherCheck: teacherCheck, adminClasses: adminClasses, getTexts: getTexts, adminTextSet: adminTextSet, getPosts: getPosts, postBoard: postBoard, likePost: likePost, adminPostDel: adminPostDel, adminBoardOpen: adminBoardOpen, adminStudent: adminStudent, adminWeek: adminWeek, hasPw: hasPw, pwCheck: pwCheck, getGifts: getGifts, adminGiftSend: adminGiftSend, adminGiftList: adminGiftList, setMyPw: setMyPw, adminPwList: adminPwList, adminPwSet: adminPwSet };
  if (!M[fn]) throw new Error('없는 기능이에요');
  CLS = clsKey_(cls);
  return M[fn].apply(null, args || []);
}
var CLASSES_ = null;
function classes_() {
  if (CLASSES_) return CLASSES_;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('반 목록');
  if (!sh) {
    sh = ss.insertSheet('반 목록');
    sh.getRange(1, 1, 1, 2).setValues([['반 이름', '설명']]).setFontWeight('bold').setBackground('#fff2cc');
    sh.getRange(2, 1, 3, 2).setValues([['4학년 2반', '첫 줄의 반이 기본 반이에요(원래 탭: 진도표, 설정…). 첫 줄 반의 선생님 비밀번호로는 모든 반을 볼 수 있어요.'], ['4학년 1반', '다른 반은 반 이름만 쓰면 돼요. 그 반 탭(진도표 [4학년 1반] …)은 학생이 처음 들어올 때 저절로 생겨요.'], ['4학년 3반', '반을 빼려면 이 줄을 지우면 돼요.']]);
    try { PropertiesService.getScriptProperties().setProperty('cls3', '1'); } catch (e) {}
    sh.setColumnWidth(1, 160); sh.setColumnWidth(2, 560); sh.setFrozenRows(1);
  }
  const n = sh.getLastRow();
  const L = n < 2 ? [] : sh.getRange(2, 1, n - 1, 1).getValues().map(r => String(r[0] || '').trim().replace(/[\[\]]/g, '').slice(0, 20)).filter(String);
  // 예전에 4학년 2반만 있던 시트라면 한 번만 1반·3반을 더해 줌 (선생님이 지운 뒤에는 다시 넣지 않음)
  try {
    const P = PropertiesService.getScriptProperties();
    if (!P.getProperty('cls3')) {
      P.setProperty('cls3', '1');
      if (L.length === 1 && L[0] === '4학년 2반') { sh.getRange(3, 1, 2, 1).setValues([['4학년 1반'], ['4학년 3반']]); L.push('4학년 1반', '4학년 3반'); }
    }
  } catch (e) {}
  CLASSES_ = L.length ? L : ['4학년 2반'];
  return CLASSES_;
}
function clsKey_(c) { const L = classes_(); c = String(c || '').trim(); if (!c || c === L[0] || L.indexOf(c) < 0) return ''; return c; }
function nm_(t) { return CLS ? t + ' [' + CLS + ']' : t; }
function getClasses() { return classes_(); }
function teacherCheck(t) {
  const main = mainPinOk_(t), ok = main || (CLS !== '' && clsPinOk_(t));
  let why = '';
  if (!ok) { const k = tok_(t); why = k.pin && k.pin === cfgPin_() ? 'name' : 'pin'; }
  return { ok: ok, main: main, cls: CLS || classes_()[0], teacher: cfgName_(), why: why };
}
/* 비밀번호·담임 이름 바꾸기: 담임은 자기 반 비밀번호만, 첫 줄 반 담임은 모든 반의 비밀번호와 담임 이름을 바꿀 수 있어요 */
function adminPin(t, cls, pin, name) {
  const main = mainPinOk_(t);
  if (!main && !(CLS !== '' && clsPinOk_(t))) return { ok: false, why: 'auth' };
  const target = main ? clsKey_(cls == null ? CLS : cls) : CLS;
  pin = String(pin == null ? '' : pin).trim();
  if (pin && !/^\d{4,8}$/.test(pin)) return { ok: false, why: 'form' };
  const keep = CLS; CLS = target;
  try {
    const sh = cfgSheet_();
    if (pin) sh.getRange(5, 2).setNumberFormat('@').setValue(pin);
    if (main && name != null) sh.getRange(19, 2).setValue(String(name).replace(/\s+/g, '').slice(0, 10));
  } finally { CLS = keep; }
  if (!main) return { ok: true };
  if (pin && target === '') t = tok_(t).name + '|' + pin;
  return adminTeachers(t);
}
function adminTeachers(t) {
  if (!mainPinOk_(t)) return { ok: false };
  const keep = CLS, L = classes_();
  try { return { ok: true, list: L.map((c, i) => { CLS = i === 0 ? '' : c; return { cls: c, teacher: cfgName_(), pin: cfgPin_(), main: i === 0 }; }) }; } finally { CLS = keep; }
}
function adminClasses(pin, list) {
  const keep = CLS; CLS = '';
  try {
    if (!mainPinOk_(pin)) return { ok: false, why: 'main' };
    const main = classes_()[0];
    let L = (list || []).map(x => String(x || '').trim().replace(/[\[\]]/g, '').slice(0, 20)).filter(String);
    L = [main].concat(L.filter((x, i) => x !== main && L.indexOf(x) === i)).slice(0, 30);
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('반 목록');
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 1).clearContent();
    sh.getRange(2, 1, L.length, 1).setValues(L.map(x => [x]));
    CLASSES_ = null;
    const pins = L.map((name, i) => { CLS = i === 0 ? '' : name; return { name: name, pin: String(cfgSheet_().getRange(5, 2).getValue()) }; });
    return { ok: true, list: L, pins: pins };
  } finally { CLS = keep; }
}
function showPins() {
  const L = classes_(), lines = L.map((name, i) => { CLS = i === 0 ? '' : name; return name + ' : 0번 ' + (cfgName_() || '(이름 없음)') + ' · 비밀번호 ' + cfgPin_() + (i === 0 ? '  (모든 반을 볼 수 있어요)' : ''); });
  CLS = '';
  SpreadsheetApp.getUi().alert('반별 선생님 비밀번호\n\n' + lines.join('\n') + '\n\n다른 반 선생님께는 그 반 비밀번호만 알려 주세요. 반은 「반 목록」 탭이나 게임 선생님 화면에서 더해요.');
}

function doGet(e) {
  CLS = clsKey_(e && e.parameter && e.parameter.c);
  if (e && e.parameter && e.parameter.api === 'board') {
    return ContentService.createTextOutput(JSON.stringify(getBoard())).setMimeType(ContentService.MimeType.JSON);
  }
  if (e && e.parameter && e.parameter.api === 'roster') {
    return ContentService.createTextOutput(JSON.stringify(getRoster())).setMimeType(ContentService.MimeType.JSON);
  }
  if (e && e.parameter && e.parameter.api === 'cfg') {
    return ContentService.createTextOutput(JSON.stringify(getConfig())).setMimeType(ContentService.MimeType.JSON);
  }
  if (e && e.parameter && e.parameter.api === 'ver') {
    ghSync_();
    const f = findGame_(), P = PropertiesService.getScriptProperties();
    return ContentService.createTextOutput(JSON.stringify(f ? { file: f.getName(), id: f.getId(), updated: String(f.getLastUpdated()), size: f.getSize(), app: APPV, ghTag: P.getProperty('driveTag'), syncErr: P.getProperty('syncErr'), fromGh: f.getId() === P.getProperty('driveId') } : { file: null })).setMimeType(ContentService.MimeType.JSON);
  }
  if (e && e.parameter && e.parameter.api === 'load') {
    return ContentService.createTextOutput(loadState(e.parameter.u, e.parameter.p) || '').setMimeType(ContentService.MimeType.TEXT);
  }
  // GitHub에 새 게임 파일이 있으면 드라이브로 먼저 복사 (5분마다 한 번만 확인)
  ghSync_();
  let html = null;
  {
  const file = findGame_();
  if (!file) {
    return HtmlService.createHtmlOutput('<div style="font-family:sans-serif;padding:20px"><h2>구글 드라이브에서 게임 파일을 찾지 못했어요.</h2><p>게임 파일(이름에 <b>영어마을</b>이 들어간 .html 파일)을 <b>이 스크립트를 만든 계정</b>의 내 드라이브에 올려 주세요.</p><p>드라이브에 있는 html 파일: ' + listHtml_() + '</p></div>');
  }
  try { CacheService.getScriptCache().put('gameId', file.getId(), 600); } catch (err) {}
  // 게임 파일이 바뀌지 않았으면 가벼운 화면을 캐시에서 바로 꺼냄 (큰 파일을 매번 읽지 않음)
  const ver = file.getId() + '_' + file.getLastUpdated().getTime();
  html = liteGet_(ver);
  if (!html) {
    html = file.getBlob().getDataAsString('UTF-8');
    // 큰 그림·소리 덩어리는 빼고 가벼운 화면만 먼저 보냄 → 그림·소리는 getAssetPart로 나눠 받음 (학생 기기에 한 번 저장되면 다음부터는 안 받음)
    const a = html.indexOf(A_OPEN), b = a >= 0 ? html.indexOf('</script>', a) : -1;
    if (a >= 0 && b > a) {
      const len = b - (a + A_OPEN.length) - 1;
      html = html.slice(0, a) + '<script>var ASSETS=null;var ASSET_PARTS=' + Math.ceil(len / PART) + ';var ASSET_VER="' + ver + '";</script>' + html.slice(b + 9);
    }
    litePut_(ver, html);
  }
  }
  // 구글 주소 화면도 GitHub 앱과 똑같이 doPost로 직접 부름 (서버 코드를 GitHub에서 불러와도 모든 기능이 그대로 됨)
  html = html.replace('<head>', '<head>' + gsrShim_());
  // 학생별 자동 로그인 주소(…/exec?u=22번 김혜화)로 들어오면 이름을 게임에 넘겨 줌
  const u = (e && e.parameter && e.parameter.u) ? String(e.parameter.u).slice(0, 20) : '';
  const cl = (e && e.parameter && e.parameter.c) ? String(e.parameter.c).slice(0, 20) : '';
  if (u || cl) html = html.replace('<head>', '<head><script>var AUTO_U="' + esc_(u) + '",AUTO_C="' + esc_(cl) + '";</script>');
  return HtmlService.createHtmlOutput(html)
    .setTitle('헬로 모모 아일랜드')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  let p = null;
  try { p = JSON.parse(e.postData.contents); } catch (err) {}
  // GitHub 앱(헬로 모모 앱)에서 오는 요청: 게임 안의 모든 기능을 C()로 그대로 실행하고 결과를 JSON으로 돌려줌
  if (p && p.rpc) {
    // 앱 주소를 기억해 두었다가 「학생별 자동 로그인 주소」를 앱 주소로 만듦
    try { if (p.app && /^https:\/\/[\w.-]+\.github\.io\//.test(p.app)) { const P = PropertiesService.getScriptProperties(); if (P.getProperty('appUrl') !== p.app) P.setProperty('appUrl', p.app); } } catch (err) {}
    let out;
    try { out = { ok: true, r: C(p.c || '', String(p.f || ''), p.a || []) }; }
    catch (err) { out = { ok: false, err: String(err && err.message || err) }; }
    return ContentService.createTextOutput(JSON.stringify(out, (k, v) => v instanceof Date ? v.toISOString() : v)).setMimeType(ContentService.MimeType.JSON);
  }
  try { CLS = clsKey_(p && p.cls); saveProgress(p); } catch (err) {}
  return ContentService.createTextOutput('ok');
}

const HEAD = ['번호·이름', '마지막 접속', '총 별', '완료한 활동', '① 우리 교실', '② Kate네 집', '③ 놀이의 집', '④ 읽기·소리 도서관', '⑤ 신데렐라의 집', '⑥ 마무리 탑', '들은 문장 수', '녹음 횟수', '학습 시간(분)', '접속 횟수', '코인', '모은 카드', '출석 일수', '오늘 들은 문장', '타임어택 최고', '레벨', '12과 ① 장기자랑 무대', '12과 ② 나눔 장터', '12과 ③ 직업 말판', '12과 ④ 읽기·소리 도서관', '12과 ⑤ 걸리버의 마을', '12과 ⑥ 마무리 탑', '동물 친구', '기초 섬', '9과 ① 분실물 공원', '9과 ② 깨끗한 공원', '9과 ③ 보관함 놀이', '9과 ④ 도서관', '9과 ⑤ 이상한 나라', '9과 ⑥ 마무리 탑', '10과 ① 4D 영상관', '10과 ② 병원', '10과 ③ 시계탑 릴레이', '10과 ④ 도서관', '10과 ⑤ 피노키오', '10과 ⑥ 마무리 탑', 'S6 ① 위인 직업', 'S6 ② 조각상 놀이', 'S6 ③ Let’s Check', '듣기 탑 최고층', '보스 주', '보스 공격', '7과 ① 하이킹 길', '7과 ② 생일 파티', '7과 ③ 요일 놀이터', '7과 ④ 도서관', '7과 ⑤ 왕자와 거지', '7과 ⑥ 마무리 탑', '8과 ① 문구점', '8과 ② 선물 가게', '8과 ③ 알뜰 시장', '8과 ④ 도서관', '8과 ⑤ 빨간 모자', '8과 ⑥ 마무리 탑', 'S4 ① 세계 화폐', 'S4 ② 나의 일정표', 'S4 ③ Let’s Check', 'S5 ① 세계 시각', 'S5 ② 가방 주인', 'S5 ③ Let’s Check'];
const LOGHEAD = ['시각', '번호·이름', '장소', '활동', '별', '걸린 시간(초)'];

function sheet_(name, head) {
  name = nm_(name);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(head);
    sh.getRange(1, 1, 1, head.length).setFontWeight('bold').setBackground('#fff2cc');
    sh.setFrozenRows(1);
  } else if (sh.getLastColumn() < head.length) {
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#fff2cc');
  }
  return sh;
}

/* 이름이 조금 달라도(예: 「… (1).html」) 찾고, 여러 개면 가장 최근 파일을 씀 */
function findGame_() {
  if (ghOn_()) { const id = PropertiesService.getScriptProperties().getProperty('driveId'); if (id) { try { const f = DriveApp.getFileById(id); if (!f.isTrashed()) return f; } catch (e) {} } }
  // 이름이 정확히 같지 않아도(예: 「…Lesson11-12 (1).html」) 영어마을 게임 파일 중 가장 최근에 올린 것을 씀
  const want = GAME_FILE.normalize('NFC').replace(/\.html?$/i, '');
  let best = null;
  const pick = f => { if (!best || f.getLastUpdated() > best.getLastUpdated()) best = f; };
  const ok = n => { n = String(n).normalize('NFC'); if (!/\.html?$/i.test(n)) return false; const base = n.replace(/\.html?$/i, '').replace(/\s*\(\d+\)$/, '').trim(); return base === want || n.indexOf('영어마을') >= 0 || /lesson\s*11-12/i.test(n); };
  const seen = {};
  const scan = it => { while (it.hasNext()) { const f = it.next(); if (seen[f.getId()] || f.isTrashed()) continue; seen[f.getId()] = 1; if (ok(f.getName())) pick(f); } };
  scan(DriveApp.getFilesByName(GAME_FILE));
  try { scan(DriveApp.searchFiles("title contains '영어마을' and trashed = false")); } catch (e) {}
  try { scan(DriveApp.searchFiles("title contains 'Lesson11-12' and trashed = false")); } catch (e) {}
  if (!best) scan(DriveApp.getFilesByType('text/html'));
  return best;
}
function listHtml_() {
  const out = []; const it = DriveApp.getFilesByType('text/html');
  while (it.hasNext() && out.length < 10) out.push(it.next().getName());
  return out.length ? out.join(', ') : '(없음)';
}

/* 가벼운 화면(게임 코드)을 스크립트 캐시에 나눠 저장 — 6시간 동안 다시 읽지 않음 */
function liteGet_(ver) {
  try {
    const c = CacheService.getScriptCache(), n = Number(c.get('lite_' + ver + '_n'));
    if (!n) return null;
    const keys = []; for (let i = 0; i < n; i++) keys.push('lite_' + ver + '_' + i);
    const m = c.getAll(keys); const out = [];
    for (let i = 0; i < n; i++) { const v = m[keys[i]]; if (v == null) return null; out.push(v); }
    return out.join('');
  } catch (e) { return null; }
}
function litePut_(ver, html) {
  try {
    const c = CacheService.getScriptCache(), o = {}, size = 25000; let n = 0;
    for (let i = 0; i < html.length; ) {
      let j = Math.min(html.length, i + size);
      const cc = html.charCodeAt(j - 1); if (j < html.length && cc >= 0xD800 && cc <= 0xDBFF) j--;  // 이모지가 반으로 잘리지 않게
      o['lite_' + ver + '_' + n] = html.slice(i, j); n++; i = j;
    }
    o['lite_' + ver + '_n'] = String(n);
    c.putAll(o, 21600);
  } catch (e) {}
}
const A_OPEN = '<script id="assets">var ASSETS=';
const PART = 900000;

/* ===== GitHub → 드라이브 자동 복사 =====
   GitHub(sslimgh/4)의 index.html이 바뀌면, 서버가 한 번만 받아서 드라이브의 게임 파일로 저장해요.
   학생들은 예전처럼 드라이브 파일로 게임을 받아요. (GitHub에 매번 묻지 않아 막히지 않음) */
const GH_GAME = 'https://raw.githubusercontent.com/sslimgh/4/main/index.html';
function ghOn_() { try { return PropertiesService.getScriptProperties().getProperty('gameSrc') !== 'drive'; } catch (e) { return true; } }
function ghTag_() {
  const c = CacheService.getScriptCache();
  let t = c.get('ghTag'); if (t) return t;
  try {
    const r = UrlFetchApp.fetch(GH_GAME + '?t=' + Date.now(), { headers: { Range: 'bytes=0-0' }, muteHttpExceptions: true });
    const code = r.getResponseCode(); if (code !== 206 && code !== 200) return null;
    const h = r.getAllHeaders(); t = String(h.ETag || h.Etag || h.etag || '').replace(/\W/g, '').slice(0, 40);
    if (!t) return null;
    c.put('ghTag', t, 300); return t;
  } catch (e) { return null; }
}
function ghSync_() {
  if (!ghOn_()) return;
  const P = PropertiesService.getScriptProperties();
  const tag = ghTag_(); if (!tag || P.getProperty('driveTag') === tag) return;
  const lock = LockService.getScriptLock(); if (!lock.tryLock(100)) return;   // 다른 학생이 이미 복사 중이면 기존 파일로 계속
  try {
    if (P.getProperty('driveTag') === tag) return;
    const r = UrlFetchApp.fetch(GH_GAME + '?t=' + tag, { muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) return;
    let html = r.getContentText('UTF-8');
    // 그림·소리는 따로 둔 assets-….js 파일이에요. 드라이브에는 예전처럼 한 파일로 합쳐서 저장해요.
    const X = html.match(/<script id="assets" src="(assets-[0-9a-f]+\.js)"[^\n]*<\/script>/);
    if (X) {
      const ra = UrlFetchApp.fetch(GH_GAME.replace('index.html', X[1]), { muteHttpExceptions: true });
      if (ra.getResponseCode() !== 200) return;
      const body = ra.getContentText('UTF-8').trim();
      if (body.indexOf('var ASSETS=') !== 0 || body.slice(-1) !== ';') return;
      html = html.replace(X[0], () => '<script id="assets">' + body + '</' + 'script>');
    }
    if (html.length < 100000 || html.indexOf(A_OPEN) < 0) return;
    const h0 = html.indexOf('<head>') + 6, m = html.indexOf('<meta charset="utf-8">');
    if (h0 > 5 && m > h0) html = html.slice(0, h0) + html.slice(m);   // 앱 연결 블록 빼기
    html = html.replace(/window\.APPN='\d+';/, "window.APPN='__APPN__';");
    const f = DriveApp.createFile(Utilities.newBlob(html, 'text/html', GAME_FILE));
    const old = P.getProperty('driveId');
    P.setProperties({ driveTag: tag, driveId: f.getId() });
    P.deleteProperty('syncErr');
    if (old && old !== f.getId()) { try { DriveApp.getFileById(old).setTrashed(true); } catch (e) {} }
    try { CacheService.getScriptCache().put('gameId', f.getId(), 600); } catch (e) {}
  } catch (e) { try { P.setProperty('syncErr', new Date().toISOString() + ' ' + String(e && e.message || e).slice(0, 300)); } catch (x) {}
  } finally { lock.releaseLock(); }
}
/* 선생님용: GitHub 자동 복사 끄기/켜기, 지금 바로 복사 */
function 게임파일_드라이브로() { PropertiesService.getScriptProperties().setProperty('gameSrc', 'drive'); Logger.log('GitHub 자동 복사를 껐어요. 드라이브 파일만 써요'); }
function 게임파일_GitHub로() { PropertiesService.getScriptProperties().deleteProperty('gameSrc'); CacheService.getScriptCache().remove('ghTag'); ghSync_(); Logger.log('GitHub 파일을 드라이브로 복사했어요'); }
/* 그림·소리 조각 하나를 돌려줌 (게임 화면이 여러 번 나눠 부름) */
function getAssetPart(i) {
  const cache = CacheService.getScriptCache();
  let f = null;
  const id = cache.get('gameId');
  if (id) { try { f = DriveApp.getFileById(id); } catch (e) { f = null; } }
  if (!f) { f = findGame_(); if (f) cache.put('gameId', f.getId(), 600); }
  if (!f) throw new Error('게임 파일 없음');
  const html = f.getBlob().getDataAsString('UTF-8');
  const a = html.indexOf(A_OPEN), b = html.indexOf('</script>', a);
  const json = html.slice(a + A_OPEN.length, b - 1);
  return json.slice(i * PART, (i + 1) * PART);
}

/* google.script.run 대신 doPost(rpc)로 부르는 짧은 코드 — GitHub 앱의 연결 블록과 같은 방식 */
function gsrShim_() {
  let url = '';
  try { url = ScriptApp.getService().getUrl() || ''; } catch (e) {}
  url = url.replace(/\/dev$/, '/exec');
  if (!/^https:\/\/script\.google\.com\//.test(url)) url = 'https://script.google.com/macros/s/AKfycbzqoouTfjwKWxpLjmvbFm7Tkk10Vyw0rGIzImp2MVfq1WyvL68fUg2QJCKVyIZC1_Jdew/exec';
  return '<script>(function(){var API=' + JSON.stringify(url) + ';' +
    'function call(fn,args,ok,bad,tries){var body=(fn==="C")?{rpc:1,c:args[0]||"",f:args[1],a:args[2]||[]}:{rpc:1,c:"",f:fn,a:args};' +
    'fetch(API,{method:"POST",body:JSON.stringify(body),credentials:"omit",redirect:"follow",cache:"no-store"})' +
    '.then(function(r){if(!r.ok)throw new Error("HTTP "+r.status);return r.text()})' +
    '.then(function(t){var j;try{j=JSON.parse(t)}catch(e){throw new Error("server")}if(j&&j.ok){ok&&ok(j.r===undefined?null:j.r)}else{throw new Error(j&&j.err||"server")}})' +
    '.catch(function(e){if((tries||0)<1&&/HTTP 5|Failed to fetch|NetworkError|server/.test(String(e&&e.message))){setTimeout(function(){call(fn,args,ok,bad,(tries||0)+1)},1200);return}bad&&bad(e)})}' +
    'function runner(ok,bad){return new Proxy({},{get:function(_,k){if(k==="withSuccessHandler")return function(h){return runner(h,bad)};if(k==="withFailureHandler")return function(h){return runner(ok,h)};if(k==="withUserObject")return function(){return runner(ok,bad)};return function(){call(k,Array.prototype.slice.call(arguments),ok,bad,0)}}})}' +
    'var g=window.google=window.google||{};var host=(g.script&&g.script.host)||{close:function(){}};g.script={run:runner(null,null),host:host,url:(g.script&&g.script.url)};})();</script>';
}

function esc_(s) { return String(s).replace(/[^\w ]/g, c => '\\u' + ('000' + c.charCodeAt(0).toString(16)).slice(-4)); }

/* 학생 진행 상황 전체 저장/불러오기 — 다른 기기나 학교 컴퓨터가 초기화돼도 이어서 할 수 있게 */
const ST_N = 10, ST_W = 45000;  // 기록은 10칸까지 나눠 저장 (한 칸에 45,000자)
function saveState_(name, state) {
  if (!state) return;
  if (state.length > ST_N * ST_W - 1000) { try { state = MOMO_MERGE.slim(JSON.parse(state), ST_N * ST_W - 1000); guardLog_(name, '기록 크기', '-', state.length, '오래된 활동 일지를 줄여서 저장'); } catch (e) { return; } }
  const sh = sheet_('저장(건드리지 마세요)', ['번호·이름', '저장 시각', '진행 상황'].concat(Array(ST_N - 1).fill('(이어서)')));
  const last = sh.getLastRow();
  let row = 0;
  if (last > 1) {
    const names = sh.getRange(2, 1, last - 1, 1).getValues();
    for (let i = 0; i < names.length; i++) if (String(names[i][0]) === name) { row = i + 2; break; }
  }
  if (!row) row = last + 1;
  const parts = []; for (let i = 0; i < ST_N; i++) { const t = state.slice(i * ST_W, (i + 1) * ST_W); parts.push(t ? "'" + t : ''); }
  sh.getRange(row, 1, 1, 2 + ST_N).setValues([[name, new Date()].concat(parts)]);
}
/* 선생님이 지운 학생: 저장 칸에 '지움' 표시(reset)가 있고, 들어온 기록이 그보다 예전이면 버림 */
function resetTsOf_(name) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nm_('저장(건드리지 마세요)')); if (!sh || sh.getLastRow() < 2) return 0;
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]) === name) { const s = String(v[i][2] || ''); if (s.length < 300 && s.indexOf('"reset":1') >= 0) { try { return Number(JSON.parse(s).ts) || 0; } catch (e) { return 0; } } return 0; }
  return 0;
}
function staleAfterReset_(name, state) {
  const rt = resetTsOf_(name); if (!rt) return false;
  let ts = 0, rs = 0; try { const o = JSON.parse(String(state || '{}')); ts = Number(o.ts) || 0; rs = Number(o.rs) || 0; } catch (e) {}
  return rs < rt;  // rs: 학생 기기가 '지움'을 받아들인 표시 (기기 시계가 달라도 안전)
}
/* 모든 학생 기록 초기화 (학생 명단·설정은 그대로) */
function resetAll_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), names = {};
  ['진도표', '저장(건드리지 마세요)'].forEach(t => { const sh = ss.getSheetByName(nm_(t)); if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().forEach(r => { if (r[0]) names[String(r[0]).replace(/^'/, '')] = 1; }); });
  ['진도표', '활동 기록'].forEach(t => { const sh = ss.getSheetByName(nm_(t)); if (sh && sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1); });
  const now = Date.now(); Object.keys(names).forEach(n => saveState_(n, JSON.stringify({ name: n, reset: 1, ts: now })));
  return Object.keys(names).length;
}
function adminResetAll(pin) { if (!pinOk_(pin)) return { ok: false }; return { ok: true, n: resetAll_() }; }
function resetAllMenu() {
  const ui = SpreadsheetApp.getUi();
  const L = classes_();
  if (L.length > 1) { const r = ui.prompt('어느 반을 초기화할까요?', '반 이름을 그대로 써 주세요: ' + L.join(', '), ui.ButtonSet.OK_CANCEL); if (r.getSelectedButton() !== ui.Button.OK) return; const want = String(r.getResponseText()).trim(); if (L.indexOf(want) < 0) { ui.alert('반 목록에 없는 이름이에요.'); return; } CLS = clsKey_(want); }
  if (ui.alert('모든 학생 기록 초기화', '모든 학생의 별·코인·카드·진도와 활동 기록이 지워지고 처음부터 시작해요. 학생 명단과 설정은 그대로예요. 되돌릴 수 없어요. 정말 할까요?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  ui.alert(resetAll_() + '명의 기록을 초기화했어요. 학생들이 다음에 들어오면 처음부터 시작해요.');
}
function loadState(name, pw) {
  if (!/^0번 /.test(String(name || '')) && !pwOk_(clean_(name, 20), pw)) return JSON.stringify({ pw: pw ? 'wrong' : 'need' });
  joinMerge_(clean_(name, 20));  // 예전에 다른 이름으로 쓰던 기록이 있으면 먼저 합쳐요
  return loadStateRaw_(name);
}
function loadStateRaw_(name) {
  name = clean_(name, 20);
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nm_('저장(건드리지 마세요)'));
  if (!sh || sh.getLastRow() < 2) return null;
  const names = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();  // 이름만 먼저 찾고 그 줄만 읽어요 (빠르게)
  for (let i = 0; i < names.length; i++) if (String(names[i][0]) === name) {
    const w = Math.max(1, Math.min(sh.getLastColumn(), 2 + ST_N) - 2);
    return sh.getRange(i + 2, 3, 1, w).getValues()[0].map(x => String(x == null ? '' : x)).join('') || null;
  }
  return null;
}

/* 「학생 명단」 탭의 이름 목록 (비어 있으면 누구나 들어올 수 있어요) */
function getRoster() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nm_('학생 명단'));
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues()
    .map(r => { const n = String(r[0]).replace(/\D/g, ''), nm = String(r[1]).replace(/\s+/g, ''); return n && nm ? Number(n) + '번 ' + nm : ''; })
    .filter(Boolean);
}

/* 학생 한 명의 기록 지우기 */
function deleteStudent() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('학생 기록 지우기', '지울 학생을 「번호번 이름」으로 써 주세요. (예: 22번 김혜화)\n별·코인·카드 등 모든 기록이 지워지고 처음부터 시작해요.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const m = String(r.getResponseText()).trim().match(/^(\d{1,2})\s*번?\s*(.+)$/);
  if (!m) { ui.alert('「22번 김혜화」처럼 써 주세요.'); return; }
  const name = Number(m[1]) + '번 ' + m[2].replace(/\s+/g, '');
  if (ui.alert('정말 지울까요?', name + ' 학생의 기록을 모두 지워요. 되돌릴 수 없어요.', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  const found = deleteStudent_(name);
  ui.alert(found ? name + ' 학생의 기록을 지웠어요. 다음에 들어오면 처음부터 시작해요.' : name + ' 학생의 진도표 줄은 없었어요. 다음에 들어오면 처음부터 시작해요.');
}

function deleteStudent_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let found = false;
  const pg = ss.getSheetByName(nm_('진도표'));
  if (pg && pg.getLastRow() > 1) {
    const v = pg.getRange(2, 1, pg.getLastRow() - 1, 1).getValues();
    for (let i = v.length - 1; i >= 0; i--) if (String(v[i][0]) === name) { pg.deleteRow(i + 2); found = true; }
  }
  // 학생 기기에 남은 기록도 다음 접속 때 지워지도록 '지움' 표시를 남김
  saveState_(name, JSON.stringify({ name: name, reset: 1, ts: Date.now() }));
  return found;
}

/* 시트 메뉴: 학생별 자동 로그인 주소와 QR 만들기 */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('🎮 모모 게임').addItem('🛟 기록 점검·복구', 'guardMenu').addSeparator().addItem('열 장소 정하기 (차시별)', 'setOpen').addItem('많이 틀린 문제 보기', 'analyze').addSeparator().addItem('학생별 자동 로그인 주소 만들기', 'makeLinks').addItem('학생 기록 지우기', 'deleteStudent').addItem('모든 학생 기록 초기화', 'resetAllMenu').addSeparator().addItem('반 목록 · 반별 비밀번호 보기', 'showPins').addToUi();
}
function makeLinks() {
  const ui = SpreadsheetApp.getUi();
  let url = ''; try { url = PropertiesService.getScriptProperties().getProperty('appUrl') || ''; } catch (e) {}
  if (!url) url = ScriptApp.getService().getUrl(); if (!url) { ui.alert('먼저 웹 앱으로 배포해 주세요.'); return; }
  const ss = SpreadsheetApp.getActiveSpreadsheet(), L = classes_(), made = [], empty = [];
  L.forEach((name, i) => {
    CLS = i === 0 ? '' : name;
    let sh = ss.getSheetByName(nm_('학생 명단'));
    if (!sh) { sh = ss.insertSheet(nm_('학생 명단')); sh.appendRow(['번호', '이름', '자동 로그인 주소', 'QR']); sh.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#fff2cc'); sh.setFrozenRows(1); empty.push(name); return; }
    const last = sh.getLastRow(); if (last < 2) { empty.push(name); return; }
    const v = sh.getRange(2, 1, last - 1, 2).getValues();
    const out = v.map((r, k) => {
      const n = String(r[0]).replace(/\D/g, ''), nm = String(r[1]).replace(/\s+/g, '');
      if (!n || !nm) return ['', ''];
      const link = url + '?' + (i === 0 ? '' : 'c=' + encodeURIComponent(name) + '&') + 'u=' + encodeURIComponent(Number(n) + '번 ' + nm);
      return [link, '=IMAGE("https://quickchart.io/qr?size=200&margin=1&text=" & ENCODEURL(C' + (k + 2) + '))'];
    });
    sh.getRange(2, 3, out.length, 2).setValues(out); sh.setColumnWidth(3, 420); sh.setColumnWidth(4, 130);
    for (let k = 0; k < out.length; k++) sh.setRowHeight(k + 2, 120);
    made.push(name);
  });
  CLS = '';
  ui.alert((made.length ? made.join(', ') + ' 학생별 주소와 QR을 만들었어요. 이 주소로 들어오면 반과 이름을 고르지 않아도 바로 시작해요.\n' : '') +
    (empty.length ? empty.join(', ') + '은(는) 명단이 비어 있어요. 「학생 명단」 탭(다른 반은 「학생 명단 [반 이름]」)의 A열에 번호, B열에 이름을 쓰고 메뉴를 한 번 더 눌러 주세요.' : ''));
}

function clean_(v, n) { return String(v == null ? '' : v).replace(/^[=+\-@]/, "'$&").slice(0, n || 40); }

function saveProgress(p) {
  if (!p || !p.name || /^0번 /.test(String(p.name))) return false;
  const r = saveProgress_(p, false); if (r !== 'lock') return r;
  const lock = LockService.getScriptLock(); lock.waitLock(25000);  // 처음 저장하는 학생만 줄을 새로 만들 때 잠가요
  try { return saveProgress_(p, true); } finally { try { SpreadsheetApp.flush(); } catch (e) {} lock.releaseLock(); }  // 다 적은 다음에 풀어야 같은 이름 줄이 두 개 생기지 않아요
}
function hasRow_(t, name) { const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nm_(t)); if (!sh || sh.getLastRow() < 2) return false; const v = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues(); for (let i = 0; i < v.length; i++) if (String(v[i][0]) === name) return true; return false; }
function saveProgress_(p, locked) {
  {
    const name = clean_(p.name, 20);
    if (!locked && (!hasRow_('진도표', name) || (p.state && !hasRow_('저장(건드리지 마세요)', name)))) return 'lock';
    if (!pwOk_(name, p.pw)) return 'pw';  // 비밀번호를 만든 학생은 비밀번호가 맞을 때만 저장
    if (staleAfterReset_(name, p.state)) return 'reset';  // 선생님이 지운 뒤에 예전 기기에서 보낸 기록은 받지 않음
    const sh = sheet_('진도표', HEAD);
    const last = sh.getLastRow();
    let row = 0;
    if (last > 1) {
      const names = sh.getRange(2, 1, last - 1, 1).getValues();
      for (let i = 0; i < names.length; i++) if (String(names[i][0]) === name) { row = i + 2; break; }
    }
    if (!row) row = last + 1;
    const pl = (p.places || []).slice(0, 6); while (pl.length < 6) pl.push('');
    const pl12 = (p.places12 || []).slice(0, 6); while (pl12.length < 6) pl12.push('');
    const pl9 = (p.places9 || []).slice(0, 6); while (pl9.length < 6) pl9.push('');
    const pl10 = (p.places10 || []).slice(0, 6); while (pl10.length < 6) pl10.push('');
    const pl6 = (p.places6 || []).slice(0, 3); while (pl6.length < 3) pl6.push('');
    const plx = (a, n) => { a = (a || []).slice(0, n); while (a.length < n) a.push(''); return a.map(x => clean_(x, 30)); };
    /* 🛟 서버에 있던 기록과 합쳐요: 별·카드·코인 등은 절대 줄지 않아요 */
    let inc = null, cur = null, merged = null, st = String(p.state || '');
    try { inc = st ? JSON.parse(st) : null; } catch (e) { inc = null; }
    try { const raw = loadStateRaw_(name); cur = raw ? JSON.parse(raw) : null; } catch (e) { cur = null; }
    if (inc && cur && !cur.reset && !inc.reset) {
      merged = MOMO_MERGE.merge(cur, inc);
      const dr = MOMO_MERGE.drops(cur, inc);
      if (dr.length) guardLog_(name, dr.map(d => d.what).join(', '), dr.map(d => d.had).join(', '), dr.map(d => d.got).join(', '), '줄어든 기록이 들어와서 큰 쪽으로 합쳐 저장');
      st = JSON.stringify(merged);
    } else if (inc) merged = inc;
    const ms = merged ? MOMO_MERGE.stat(merged) : null;
    const done = ms ? ms.done : (Number(p.done) || 0), total = Number(p.total) || 87;
    if (ms) { p.stars = ms.stars; p.coin = ms.coin; p.lv = 'Lv.' + ms.lv + ' ' + (LVN_[ms.lv - 1] || ''); }
    const vals = [name, new Date(), Number(p.stars) || 0, done + ' / ' + total].concat(pl.map(x => clean_(x, 30)))
      .concat([Number(p.listen) || 0, Number(p.rec) || 0, Number(p.min) || 0, Number(p.visits) || 0, Number(p.coin) || 0, clean_(p.cards, 12), Number(p.days) || 0, Number(p.today) || 0, Number(p.ta) || 0, clean_(p.lv, 20)]).concat(pl12.map(x => clean_(x, 30))).concat([clean_(p.pet, 20), clean_(p.basic, 20)]).concat(pl9.map(x => clean_(x, 30))).concat(pl10.map(x => clean_(x, 30))).concat(pl6.map(x => clean_(x, 30))).concat([Number(p.tower) || 0, Number(p.bwk) || 0, Number(p.bdmg) || 0]).concat(plx(p.places7, 6)).concat(plx(p.places8, 6)).concat(plx(p.places4, 3)).concat(plx(p.places5, 3));
    if (row <= last) keepUp_(vals, sh.getRange(row, 1, 1, vals.length).getValues()[0]);
    sh.getRange(row, 1, 1, vals.length).setValues([vals]);
    if (st) { saveState_(name, st); backup_(name, st, ms); }
    if (p.ev) {
      sheet_('활동 기록', LOGHEAD).appendRow([new Date(), name, clean_(p.ev.place, 30), clean_(p.ev.step, 40), Number(p.ev.stars) || 0, Number(p.ev.sec) || 0]);
    }
    if (merged && inc && MOMO_MERGE.differs(merged, inc)) return { ok: true, st: st };  // 게임에도 합친 기록을 돌려줘요
    return true;
  }
}

/* ===== 🔒 학생 비밀번호 (숫자 4자리, 만들고 싶은 학생만) — 선생님은 선생님 화면에서 보고 바꾸고 없앨 수 있어요 ===== */
function pwSheet_() { return sheet_('비밀번호', ['번호·이름', '비밀번호', '바꾼 때', '바꾼 사람']); }
function pwRow_(sh, name) { const n = sh.getLastRow(); if (n < 2) return 0; const v = sh.getRange(2, 1, n - 1, 1).getValues(); for (let i = 0; i < v.length; i++) if (String(v[i][0]).replace(/^'/, '') === name) return i + 2; return 0; }
function pwOf_(name) { const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nm_('비밀번호')); if (!sh || sh.getLastRow() < 2) return ''; const r = pwRow_(sh, clean_(name, 20)); if (!r) return ''; return String(sh.getRange(r, 2).getValue() == null ? '' : sh.getRange(r, 2).getValue()).replace(/^'/, '').trim(); }
function pwOk_(name, pw) { const p = pwOf_(name); return !p || String(pw == null ? '' : pw).trim() === p; }
function pwValid_(pw) { return /^\d{4}$/.test(String(pw)); }
function pwSet_(name, pw, who) {
  const sh = pwSheet_(); name = clean_(name, 20); let r = pwRow_(sh, name);
  if (!pw) { if (r) sh.deleteRow(r); return; }
  if (!r) r = sh.getLastRow() + 1;
  sh.getRange(r, 1, 1, 4).setValues([[name, "'" + pw, new Date(), who || '']]);
}
/* ===== 🎁 선생님 선물 (코인·활동권·상자·꾸미기) — 학생이 다음에 들어오면 받아요 ===== */
const GHEAD = ['번호', '보낸 때', '받는 사람', '선물', '수량', '한마디', '상태', '받은 때'];
function giftSheet_() { return sheet_('선물', GHEAD); }
function adminGiftSend(pin, names, item, qty, msg) {
  if (!pinOk_(pin)) return { ok: false };
  item = String(item || ''); if (!/^(coin|tk|box:[csr]|item:[\w-]+)$/.test(item)) return { ok: false, why: 'bad' };
  qty = Math.max(1, Math.min(item === 'coin' ? 500 : 10, parseInt(qty, 10) || 1)); msg = txClean_(msg, 40);
  const to = (Array.isArray(names) ? names : [names]).map(n => clean_(n, 20)).filter(n => n && !/^0번 /.test(n));
  if (!to.length) return { ok: false, why: 'who' };
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const sh = giftSheet_(); const n = sh.getLastRow(); let id = n > 1 ? Math.max.apply(null, sh.getRange(2, 1, n - 1, 1).getValues().map(r => Number(r[0]) || 0)) : 0; const now = new Date();
    const rows = to.map(t => [++id, now, t, item, qty, msg, '대기', '']);
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, GHEAD.length).setValues(rows);
    return { ok: true, n: rows.length, list: adminGiftList(pin).list };
  } finally { lock.releaseLock(); }
}
function adminGiftList(pin) {
  if (!pinOk_(pin)) return { ok: false };
  const sh = giftSheet_(), n = sh.getLastRow(); if (n < 2) return { ok: true, list: [] };
  const f = d => d instanceof Date ? Utilities.formatDate(d, 'Asia/Seoul', 'M/d HH:mm') : String(d || '');
  return { ok: true, list: sh.getRange(Math.max(2, n - 79), 1, Math.min(80, n - 1), GHEAD.length).getValues().reverse().map(r => ({ at: f(r[1]), to: String(r[2]), item: String(r[3]), qty: Number(r[4]) || 1, msg: String(r[5] || ''), st: String(r[6]), got: f(r[7]) })) };
}
function getGifts(name, pw) {
  name = clean_(name, 20); if (!name || /^0번 /.test(name) || !pwOk_(name, pw)) return { ok: false };
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nm_('선물')); if (!sh || sh.getLastRow() < 2) return { ok: true, list: [] };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const v = sh.getRange(2, 1, sh.getLastRow() - 1, GHEAD.length).getValues(), out = [], now = new Date();
    const cut = Date.now() - 30 * 864e5;
    v.forEach((r, i) => { if (String(r[2]) !== name) return; const wait = String(r[6]) === '대기'; const got = r[7] instanceof Date ? r[7].getTime() : 0;
      if (!wait && got < cut) return;
      out.push({ id: Number(r[0]) || 0, item: String(r[3]), qty: Number(r[4]) || 1, msg: String(r[5] || ''), st: wait ? 'new' : 'got' });
      if (wait) sh.getRange(i + 2, 7, 1, 2).setValues([['받음', now]]); });
    return { ok: true, list: out.slice(-100), rc: 1 };
  } finally { lock.releaseLock(); }
}
/* to: 예전 이름으로 들어왔을 때 바른 이름, known: 전에 들어온 적이 있는 이름인지, ask: 처음 보는 이름이면 물어볼지 */
function hasPw(name) {
  let req = false, ask = true; try { const c = getConfig(); req = !!c.pwReq; ask = c.nameAsk !== false; } catch (e) {}
  const nm = clean_(name, 20), to = aliasOf_(nm); let known = true;
  if (to === nm) try { known = hasRow_('저장(건드리지 마세요)', nm) || hasRow_('진도표', nm) || getRoster().indexOf(nm) >= 0; } catch (e) {}
  return { has: !!pwOf_(to), req: req, to: to === nm ? '' : to, known: known, ask: ask };
}

/* ===== 🔗 이름 잇기 =====
 * 같은 학생의 기록이 다른 이름(오타 등)으로 갈라졌을 때 「이름 잇기」 탭에 예전 이름과 바른 이름을 적으면
 * 바른 이름으로 들어올 때 두 기록을 합쳐요. 별·카드·코인은 큰 쪽으로 남고, 예전 이름의 기록도 지우지 않아요. */
const JN_TAB = '이름 잇기', JN_HEAD = ['예전 이름', '바른 이름', '합친 때', '처리'];
function joinsRaw_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nm_(JN_TAB)); if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().map((r, i) => ({ row: i + 2, from: String(r[0] || '').trim(), to: String(r[1] || '').trim(), at: r[2] instanceof Date ? r[2].getTime() : 0 })).filter(j => j.from && j.to && j.from !== j.to);
}
function joins_() {
  const ck = 'joins_' + (CLS || 'main'); let C = null;
  try { C = CacheService.getScriptCache(); const c = C.get(ck); if (c) return JSON.parse(c); } catch (e) {}
  const L = joinsRaw_(); try { C.put(ck, JSON.stringify(L), 60); } catch (e) {} return L;
}
function joinsDrop_() { try { CacheService.getScriptCache().remove('joins_' + (CLS || 'main')); } catch (e) {} }
function aliasOf_(name) { try { const L = joins_(); for (let k = 0; k < 3; k++) { const j = L.filter(x => x.from === name)[0]; if (!j) break; name = j.to; } } catch (e) {} return name; }
function aliasSet_() { const o = {}; try { joins_().forEach(j => { o[j.from] = 1; }); } catch (e) {} return o; }
/* 순위표·선생님 화면: 예전 이름 줄은 빼고, 같은 이름 줄이 여러 개면 별이 많은 줄 하나만 */
function oneRow_(rows) {
  const al = aliasSet_(), at = {}, out = [];
  rows.forEach(r => { const n = String(r[0] || ''); if (!n || al[n]) return; if (at[n] == null) { at[n] = out.length; out.push(r); } else if ((Number(r[2]) || 0) > (Number(out[at[n]][2]) || 0)) out[at[n]] = r; });
  return out;
}
function savedAt_(name) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nm_('저장(건드리지 마세요)')); if (!sh || sh.getLastRow() < 2) return 0;
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]) === name) return v[i][1] instanceof Date ? v[i][1].getTime() : 1;
  return 0;
}
function joinMerge_(to) {
  const need = j => { if (j.to !== to) return false; const s = savedAt_(j.from); return s > 0 && s > j.at; };  // 아직 안 합쳤거나, 합친 뒤에 예전 이름으로 더 한 것이 있을 때
  try { if (!joins_().some(need)) return 0; } catch (e) { return 0; }
  const lock = LockService.getScriptLock(); lock.waitLock(20000); let n = 0;
  try {
    joinsRaw_().filter(need).forEach(j => {
      const old = stateOf_(j.from), cur = stateOf_(to), sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nm_(JN_TAB));
      if (!old || old.reset) return;
      if (cur && cur.reset) return;  // 선생님이 지운 학생은 되살리지 않아요
      if (!cur && loadStateRaw_(to)) return;  // 기록을 읽지 못하면 건드리지 않아요
      let m = old;
      if (cur) {  // 많이 한 기록을 기준으로 합쳐요 (고른 캐릭터·단원 등)
        const a = MOMO_MERGE.stat(old), b = MOMO_MERGE.stat(cur), oldMain = a.stars >= b.stars, t = Date.now();
        old.ts = oldMain ? t : t - 1000; cur.ts = oldMain ? t - 1000 : t; m = MOMO_MERGE.merge(old, cur);
      }
      m.name = to; m.ts = Date.now();
      const ms = MOMO_MERGE.stat(m), st = JSON.stringify(m);
      saveState_(to, st); backup_(to, st, ms); sumRow_(to, ms);
      sh.getRange(j.row, 3, 1, 2).setValues([[new Date(), '별 ' + ms.stars + ', 카드 ' + ms.cards + '장으로 합침']]);
      guardLog_(to, '이름 잇기', '-', '-', j.from + ' 기록과 합쳐 저장'); n++;
    });
    SpreadsheetApp.flush();
  } finally { joinsDrop_(); lock.releaseLock(); }
  return n;
}
/* 선생님 화면에서 잇기 */
function adminJoin(t, from, to) {
  if (!pinOk_(t)) return { ok: false };
  if (from || to) {
    from = clean_(from, 20).trim(); to = clean_(to, 20).trim(); const ok = x => /^\d{1,2}번 \S/.test(x) && !/^0번 /.test(x);
    if (!ok(from) || !ok(to) || from === to) return { ok: false, why: 'form' };
    if (!savedAt_(from)) return { ok: false, why: 'none' };
    const L = joinsRaw_(); if (L.some(j => j.from === to || (j.from === from && j.to !== to))) return { ok: false, why: 'loop' };
    if (!L.some(j => j.from === from)) sheet_(JN_TAB, JN_HEAD).appendRow([from, to, '', '']);
    joinsDrop_(); joinMerge_(to);
  }
  return { ok: true, list: joinsRaw_().map(j => ({ from: j.from, to: j.to, at: j.at ? fmtD_(new Date(j.at), 'M/d HH:mm') : '' })) };
}
function pwCheck(name, pw) { return { ok: pwOk_(name, pw) }; }
function setMyPw(name, oldPw, newPw) {
  if (!name || /^0번 /.test(String(name))) return { ok: false, why: 'teacher' };
  newPw = String(newPw == null ? '' : newPw).trim(); if (newPw && !pwValid_(newPw)) return { ok: false, why: 'form' };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try { if (!pwOk_(name, oldPw)) return { ok: false, why: 'old' }; pwSet_(name, newPw, '학생'); return { ok: true, has: !!newPw }; } finally { lock.releaseLock(); }
}
function adminPwList(pin) {
  if (!pinOk_(pin)) return { ok: false };
  const names = {}; getRoster().forEach(n => names[n] = 1);
  const pg = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nm_('진도표'));
  if (pg && pg.getLastRow() > 1) pg.getRange(2, 1, pg.getLastRow() - 1, 1).getValues().forEach(r => { const n = String(r[0] || '').replace(/^'/, ''); if (n && !/^0번 /.test(n)) names[n] = 1; });
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nm_('비밀번호')), pw = {};
  if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().forEach(r => { const n = String(r[0] || '').replace(/^'/, ''); if (!n) return; names[n] = 1; pw[n] = { pw: String(r[1]).replace(/^'/, ''), at: r[2] instanceof Date ? Utilities.formatDate(r[2], 'Asia/Seoul', 'M/d HH:mm') : '', who: String(r[3] || '') }; });
  return { ok: true, list: Object.keys(names).sort((a, b) => (parseInt(a) || 0) - (parseInt(b) || 0)).map(n => ({ name: n, pw: pw[n] ? pw[n].pw : '', at: pw[n] ? pw[n].at : '', who: pw[n] ? pw[n].who : '' })) };
}
function adminPwSet(pin, name, pw) {
  if (!pinOk_(pin)) return { ok: false };
  pw = String(pw == null ? '' : pw).trim(); if (pw && !pwValid_(pw)) return { ok: false, why: 'form' };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try { pwSet_(name, pw, '선생님'); } finally { lock.releaseLock(); }
  return adminPwList(pin);
}

function getBoard() {
  const sh = sheet_('진도표', HEAD);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const n = Math.max(HEAD.length, sh.getLastColumn());
  const v = sh.getRange(2, 1, last - 1, n).getValues();
  const today = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
  return oneRow_(v).map(r => {
    const d = r[1] instanceof Date ? Utilities.formatDate(r[1], 'Asia/Seoul', 'yyyy-MM-dd') : '';
    return { name: String(r[0]), stars: Number(r[2]) || 0, done: parseInt(r[3], 10) || 0, listen: Number(r[10]) || 0, min: Number(r[12]) || 0,
      days: Number(r[16]) || 0, today: d === today ? (Number(r[17]) || 0) : 0, ta: Number(r[18]) || 0, lv: String(r[19] || ''), pet: String(r[26] || ''), tower: Number(r[43]) || 0, bwk: Number(r[44]) || 0, bdmg: Number(r[45]) || 0 };
  });
}

/* ===== 선생님 설정 (시트 「설정」 탭 — 선생님만 바꿀 수 있어요) ===== */
const CFG_ROWS = [['열린 장소 (1~6)', 6, '학생에게 열어 줄 장소 수. 예: 2면 ①②까지만 열려요.'],
  ['랭킹 보이기', '예', '「아니요」로 바꾸면 학생들은 자기 기록과 우리 반 목표만 봐요.'],
  ['우리 반 목표 (들은 문장)', 3000, '반 전체가 이 만큼 들으면 모두에게 선물을 줘요.']];
function cfgSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(nm_('설정'));
  if (!sh) {
    sh = ss.insertSheet(nm_('설정'));
    sh.getRange(1, 1, 1, 3).setValues([['항목', '값', '설명']]).setFontWeight('bold').setBackground('#fff2cc');
    sh.getRange(2, 1, CFG_ROWS.length, 3).setValues(CFG_ROWS);
    sh.setColumnWidth(1, 200); sh.setColumnWidth(3, 420);
  }
  if (sh.getLastRow() < 5) {  // 예전 설정 탭에 비밀번호 줄이 없으면 추가
    sh.getRange(5, 1, 1, 3).setValues([['선생님 비밀번호', String(1000 + Math.floor(Math.random() * 9000)), '게임에서 「0번 임근홍」으로 들어올 때 넣는 비밀번호예요. 학생들에게 알려 주지 마세요.']]);
  }
  if (sh.getLastRow() < 6) {  // 12과 열린 장소 줄
    sh.getRange(6, 1, 1, 3).setValues([['12과 열린 장소 (1~6)', 6, '12과(What Do You Do?)에서 학생에게 열어 줄 장소 수예요.']]);
  }
  if (sh.getLastRow() < 8) {  // 9과·10과 열린 장소 줄
    sh.getRange(7, 1, 2, 3).setValues([['9과 열린 장소 (1~6)', 6, '9과(Is This Your Bag?)에서 학생에게 열어 줄 장소 수예요.'], ['10과 열린 장소 (1~6)', 6, '10과(What Time Is It?)에서 학생에게 열어 줄 장소 수예요.']]);
  }
  if (sh.getLastRow() < 16) {  // 스페셜·보상 조절 줄 (게임 안 선생님 화면 → 설정에서 바꿀 수 있어요)
    const add = [['스페셜 6 열린 장소 (1~3)', 3, 'Special 6에서 학생에게 열어 줄 장소 수예요.'],
      ['선물 상자', '켜기', '「끄기」로 바꾸면 활동을 끝내도 선물 상자가 나오지 않아요.'],
      ['선물 상자 나올 확률 (%)', 30, '별 2개 이상 받은 활동을 끝냈을 때 상자가 나올 확률이에요.'],
      ['하루 선물 상자 수', 3, '하루에 활동으로 받을 수 있는 상자 수예요.'],
      ['놀이터 코인 받는 판 (하루)', 3, '놀이터 게임마다 하루에 코인을 받을 수 있는 판 수예요.'],
      ['오늘의 한 판', '켜기', '「끄기」로 바꾸면 지도에서 오늘의 한 판이 사라져요.'],
      ['주간 시즌', '켜기', '「끄기」로 바꾸면 이번 주 미션과 주간 선물이 사라져요.'],
      ['반 보스 체력', 1000, '일주일 동안 반 친구들이 맞힌 문제 수로 소리 도둑 보스의 체력을 깎아요.']];
    const from = Math.max(9, sh.getLastRow() + 1);
    sh.getRange(from, 1, 17 - from, 3).setValues(add.slice(from - 9));
  }
  if (sh.getLastRow() < 18) {  // 7과·8과 열린 장소 줄
    sh.getRange(17, 1, 2, 3).setValues([['7과 열린 장소 (1~6)', 6, '7과(It’s Wednesday)에서 학생에게 열어 줄 장소 수예요.'], ['8과 열린 장소 (1~6)', 6, '8과(How Much Is It?)에서 학생에게 열어 줄 장소 수예요.']]);
  }
  if (sh.getLastRow() < 19) {  // 담임 선생님 이름 줄 (처음 한 번: 1반 남윤수, 3반 강하은은 비밀번호 1111로 시작)
    const T0 = { '': '임근홍', '4학년 1반': '남윤수', '4학년 3반': '강하은' }, nm = T0[CLS] || '';
    sh.getRange(19, 1, 1, 3).setValues([['담임 선생님 이름', nm, '게임에서 「0번 ' + (nm || '이름') + '」으로 들어올 때 이름과 비밀번호가 둘 다 맞아야 선생님 화면이 열려요.' + (CLS ? '' : ' 이 반(첫 줄 반) 비밀번호로는 모든 반을 볼 수 있어요.')]]);
    if (CLS && T0[CLS]) sh.getRange(5, 2).setNumberFormat('@').setValue('1111');
  }
  if (sh.getLastRow() < 26) {  // 새 기능 켜고 끄기 (게임 안 선생님 화면 → ⚙ 설정에서 바꿔요)
    const add = [['겨울방학 시작일', '2027-01-06', '방학 복습 도장을 찍기 시작하는 날이에요. 예: 2027-01-06'],
      ['겨울방학 마지막 날', '2027-03-01', '방학 복습이 끝나는 날이에요. 개학 전날로 적어요. 예: 2027-03-01'],
      ['방학 복습', '켜기', '「끄기」로 바꾸면 놀이터와 지도에서 겨울방학 복습이 사라져요.'],
      ['단원평가 열린 단원', '', '비워 두면 7~12단원이 모두 열려요. 일부만 열려면 예: 7,8 / 모두 닫으려면: 닫힘'],
      ['단원평가 다시 보기', '켜기', '「끄기」로 바꾸면 한 단원 평가를 한 번만 볼 수 있어요.'],
      ['학생 비밀번호 만들기', '선택', '「필수」로 바꾸면 비밀번호가 없는 학생은 처음 들어올 때 꼭 만들어야 해요.'],
      ['알파벳 첫걸음', '켜기', '「끄기」로 바꾸면 기초 섬에서 🌱 알파벳 첫걸음 길이 사라져요.']];
    const from = Math.max(20, sh.getLastRow() + 1);
    sh.getRange(from, 2, 27 - from, 1).setNumberFormat('@');
    sh.getRange(from, 1, 27 - from, 3).setValues(add.slice(from - 20));
  }
  if (sh.getLastRow() < 33) {  // 상점·보상 조절 (게임 안 선생님 화면 → ⚙ 설정에서 바꿔요)
    const add = [['상점', '켜기', '「끄기」로 바꾸면 학생들이 상점에 들어갈 수 없어요.'],
      ['행운 뽑기', '켜기', '「끄기」로 바꾸면 상점의 🎁 뽑기가 닫혀요.'],
      ['뽑기 값 (코인)', 120, '행운 뽑기 한 번에 드는 코인이에요.'],
      ['상점 아이템 값 (%)', 100, '100이면 원래 값, 150이면 1.5배, 50이면 반값이에요.'],
      ['단원평가 처음 보상 (코인)', 15, '단원평가를 처음 볼 때 한 번만 주는 코인이에요.'],
      ['방학 복습 보상 (코인)', 10, '방학 복습을 하루에 처음 끝냈을 때 주는 코인이에요.'],
      ['방학 복습 다 맞힘 보너스 (코인)', 5, '10문제를 모두 맞히면 더 주는 코인이에요.']];
    const from = Math.max(27, sh.getLastRow() + 1);
    sh.getRange(from, 1, 34 - from, 3).setValues(add.slice(from - 27));
  }
  if (sh.getLastRow() < 36) {  // 단어 연습 (게임 안 선생님 화면 → ⚙ 설정에서 바꿔요)
    const add = [['단어 연습 단원 고르기', '켜기', '「끄기」로 바꾸면 단어 연습은 지금 지도의 단원 단어만 나와요.'],
      ['단어 연습 틀린 단어만', '켜기', '「끄기」로 바꾸면 「틀린 단어만」 버튼이 사라져요.'],
      ['단어 연습 단원', '', '비워 두면 모든 단원을 고를 수 있어요. 일부만: 예) 7,8,11']];
    const from = Math.max(34, sh.getLastRow() + 1);
    sh.getRange(from, 2, 37 - from, 1).setNumberFormat('@');
    sh.getRange(from, 1, 37 - from, 3).setValues(add.slice(from - 34));
  }
  if (sh.getLastRow() < 45) {  // 모모 키우기·황금 모모 (게임 안 선생님 화면 → ⚙ 설정에서 바꿔요)
    const add = [['황금 모모', '켜기', '「끄기」로 바꾸면 황금 모모가 나오지 않아요. 문제 푸는 화면에는 원래 나오지 않아요.'],
      ['황금 모모 확률 (%)', 5, '정답 한 번마다 나올 확률이에요. 결과 창이 뜰 때 나와요.'],
      ['황금 모모 코인', 30, '황금 모모를 잡으면 주는 코인이에요.'],
      ['황금 모모 하루 횟수', 3, '하루에 잡을 수 있는 횟수예요.'],
      ['방학에 동물 친구 쉬기', '켜기', '방학 기간에는 동물 친구가 배고파지거나 아프지 않아요.'],
      ['병원 그림 수 (2~4)', 4, '동물 병원 문제에서 고를 그림 수예요.'],
      ['전설까지 경험치', 1200, '클수록 동물 친구가 천천히 자라요.'],
      ['하루 성장 경험치', 40, '하루에 쌓을 수 있는 경험치예요. 넘으면 돌보기만 되고 자라지는 않아요.'],
      ['자랄 때 선물 (코인)', 20, '단계 × 이 숫자만큼 줘요. 20이면 3단계가 될 때 60코인이에요.']];
    const from = Math.max(37, sh.getLastRow() + 1);
    sh.getRange(from, 1, 46 - from, 3).setValues(add.slice(from - 37));
  }
  if (sh.getLastRow() < 50) {  // 소리 몬 잡기·내 기록 도전 (게임 안 선생님 화면 → ⚙ 설정에서 바꿔요)
    const add = [['소리 몬 잡기', '켜기', '「끄기」로 바꾸면 소리 몬 잡기가 사라져요.'],
      ['하루에 잡는 몬 수', 5, '하루에 이만큼 잡으면 내일 다시 할 수 있어요.'],
      ['전설 몬 확률 (%)', 10, '숲의 그림자가 전설일 확률이에요.'],
      ['내 기록 도전', '켜기', '「끄기」로 바꾸면 내 기록 도전이 사라져요.'],
      ['기록 도전 문제 수', 10, '달리기 한 판의 문제 수예요. (5~20)']];
    const from = Math.max(46, sh.getLastRow() + 1);
    sh.getRange(from, 1, 51 - from, 3).setValues(add.slice(from - 46));
  }
  if (sh.getLastRow() < 57) {  // 겨울방학 특집 (게임 안 선생님 화면 → ⚙ 설정에서 바꿔요)
    const add = [['겨울 특집', '켜기', '방학 기간에 「눈 내리는 모모 섬」이 열려요. 「끄기」로 바꾸면 사라져요.'],
      ['특집 듣기·낱말 문제 수', 5, '하루 할 일의 문제 수예요.'],
      ['특집 따라 말하기 수', 3, '하루 할 일의 말하기 수예요.'],
      ['눈꽃 도장 코인', 20, '하루 할 일을 다 하면 주는 코인이에요.'],
      ['반 눈사람 목표', 1000, '우리 반이 함께 맞힐 문제 수예요.'],
      ['눈사람 완성 코인', 100, '눈사람이 완성되면 참여한 학생에게 한 번 줘요.'],
      ['개학 선물 도장 수', '5,12,20,30', '선물 4개를 받는 데 필요한 도장 수예요.']];
    const from = Math.max(51, sh.getLastRow() + 1);
    sh.getRange(from, 1, 58 - from, 3).setValues(add.slice(from - 51));
    sh.getRange(57, 2).setNumberFormat('@').setValue('5,12,20,30');
  }
  if (sh.getLastRow() < 58) {
    sh.getRange(58, 1, 1, 3).setValues([['평소에도 복습 열기', '켜기', '방학이 아닐 때도 놀이터에서 복습 10문제를 풀 수 있어요. 도장·코인은 없어요.']]);
  }
  if (sh.getLastRow() < 60) {  // 소리 (게임 안 선생님 화면 → ⚙ 설정에서 바꿔요)
    sh.getRange(59, 1, 2, 3).setValues([['효과음', '켜기', '「끄기」로 바꾸면 딩동댕 같은 효과음만 꺼져요. 영어 말소리는 그대로 나와요.'], ['학생이 소리 끄기', '켜기', '「끄기」로 바꾸면 학생이 말소리를 완전히 끌 수 없어요.']]);
  }
  if (sh.getLastRow() < 61) {
    sh.getRange(61, 1, 1, 3).setValues([['처음 보는 이름 확인', '켜기', '기록이 없는 이름으로 들어오면 글자가 맞는지 한 번 물어봐요. 「끄기」로 바꾸면 묻지 않아요.']]);
  }
  return sh;
}
const APPV = '2026.12.31';  // 게임 화면의 버전과 같아야 해요. 다르면 ⚙ 설정에 빨간 글씨로 알려 줘요
function getConfig() {
  const ck = 'cfg_' + (CLS || 'main'); try { const c = CacheService.getScriptCache().get(ck); if (c) return JSON.parse(c); } catch (e) {}
  const o = getConfigRaw_(); try { CacheService.getScriptCache().put(ck, JSON.stringify(o), 30); } catch (e) {} return o;
}
function cfgDrop_() { try { CacheService.getScriptCache().remove('cfg_' + (CLS || 'main')); } catch (e) {} }
function getConfigRaw_() {
  const sh = cfgSheet_();
  const v = sh.getRange(2, 2, 60, 1).getValues();
  const dt = x => x instanceof Date ? Utilities.formatDate(x, 'Asia/Seoul', 'yyyy-MM-dd') : String(x || '').trim();
  const op = x => Math.max(1, Math.min(6, parseInt(x, 10) || 6)), on = x => !/끄|아니|off|no|x/i.test(String(x)), num = (x, d, lo, hi) => { const n = parseInt(x, 10); return isNaN(n) ? d : Math.max(lo, Math.min(hi, n)); };
  return { appv: APPV, open: op(v[0][0]), open12: op(v[4][0]), open9: op(v[5][0]), open10: op(v[6][0]), rank: !/아니|no|x/i.test(String(v[1][0])), goal: Number(v[2][0]) || 3000,
    open6: num(v[7][0], 3, 1, 3), box: on(v[8][0]), boxP: num(v[9][0], 30, 0, 100), boxN: num(v[10][0], 3, 0, 10), mgN: num(v[11][0], 3, 0, 10), today: on(v[12][0]), week: on(v[13][0]), bossHP: num(v[14][0], 1000, 100, 20000), open7: op(v[15][0]), open8: op(v[16][0]),
    vacFrom: dt(v[18][0]) || '2027-01-06', vacTo: dt(v[19][0]) || '2027-03-01', vac: on(v[20][0]),
    exam: (() => { const x = String(v[21][0] || '').trim(); if (!x) return [7, 8, 9, 10, 11, 12]; return x.split(/[^0-9]+/).map(Number).filter(n => n >= 7 && n <= 12); })(),
    examRe: on(v[22][0]), pwReq: String(v[23][0] || '').trim() === '필수', abc: on(v[24][0]),
    shop: on(v[25][0]), gachaOn: on(v[26][0]), gacha: num(v[27][0], 120, 1, 99999), shopPct: num(v[28][0], 100, 10, 1000), exCoin: num(v[29][0], 15, 0, 1000), vacCoin: num(v[30][0], 10, 0, 1000), vacBonus: num(v[31][0], 5, 0, 1000),
    wordPick: on(v[32][0]), wordWrong: on(v[33][0]), wordUnits: (() => { const x = String(v[34][0] || '').trim(); const A = [7, 8, 4, 9, 10, 5, 11, 12, 6]; if (!x) return A; const L = x.split(/[^0-9]+/).map(Number).filter(n => A.indexOf(n) >= 0); return L.length ? L : A; })(),
    gmOn: on(v[35][0]), gmP: num(v[36][0], 5, 0, 100), gmCoin: num(v[37][0], 30, 0, 1000), gmMax: num(v[38][0], 3, 0, 20), petVac: on(v[39][0]),
    clinicN: num(v[40][0], 4, 2, 4), petMax: num(v[41][0], 1200, 100, 20000), petXpDay: num(v[42][0], 40, 1, 1000), evoCoin: num(v[43][0], 20, 0, 1000),
    monOn: on(v[44][0]), monMax: num(v[45][0], 5, 1, 50), monRare: num(v[46][0], 10, 0, 100), rcOn: on(v[47][0]), rcN: num(v[48][0], 10, 5, 20),
    wvOn: on(v[49][0]), wvQ: num(v[50][0], 5, 1, 15), wvSay: num(v[51][0], 3, 1, 10), wvCoin: num(v[52][0], 20, 0, 200), wvGoal: num(v[53][0], 1000, 50, 20000), wvCls: num(v[54][0], 100, 0, 1000), wvGift: String(v[55][0] || '').trim() || '5,12,20,30', revAny: on(v[56][0]), sfxOn: on(v[57][0]), sndOff: on(v[58][0]), nameAsk: on(v[59][0]) };
}
/* 선생님 확인: 게임은 「이름|비밀번호」를 보내요. 이름은 그 반 담임 선생님 이름(설정 탭 19번째 줄)과 같아야 해요.
 * 첫 줄 반(4학년 2반) 담임은 자기 비밀번호로 모든 반을 볼 수 있고, 다른 반 담임은 자기 반만 볼 수 있어요. */
function tok_(t) { t = String(t || ''); const i = t.indexOf('|'); return i < 0 ? { name: '', pin: t.trim() } : { name: t.slice(0, i).replace(/^0번\s*/, '').replace(/\s+/g, '').trim(), pin: t.slice(i + 1).trim() }; }
function cfgPin_() { return String(cfgSheet_().getRange(5, 2).getValue()).trim(); }
function cfgName_() { return String(cfgSheet_().getRange(19, 2).getValue() || '').replace(/\s+/g, '').trim(); }
function clsPinOk_(t) { const k = tok_(t); if (!k.pin || k.pin !== cfgPin_()) return false; const n = cfgName_(); return !n || k.name === n; }
function mainPinOk_(t) { const keep = CLS; CLS = ''; try { return clsPinOk_(t); } finally { CLS = keep; } }
function pinOk_(t) { return mainPinOk_(t) || (CLS !== '' && clsPinOk_(t)); }

/* ===== 게임 안 선생님 화면 (0번 임근홍 + 비밀번호) ===== */
function adminData(pin) {
  if (!pinOk_(pin)) return { ok: false };
  const sh = sheet_('진도표', HEAD);
  const n = Math.max(HEAD.length, sh.getLastColumn());
  const rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, n).getValues() : [];
  const fmt = d => d instanceof Date ? Utilities.formatDate(d, 'Asia/Seoul', 'M/d HH:mm') : String(d || '');
  const students = oneRow_(rows).map(r => ({ name: String(r[0]), last: fmt(r[1]), stars: Number(r[2]) || 0, done: String(r[3] || ''),
    places: r.slice(4, 10).map(String), places12: r.slice(20, 26).map(String), listen: Number(r[10]) || 0, rec: Number(r[11]) || 0, min: Number(r[12]) || 0, visits: Number(r[13]) || 0,
    coin: Number(r[14]) || 0, cards: String(r[15] || ''), days: Number(r[16]) || 0, ta: Number(r[18]) || 0, lv: String(r[19] || ''), pet: String(r[26] || ''), basic: String(r[27] || ''), places9: r.slice(28, 34).map(String), places10: r.slice(34, 40).map(String), places6: r.slice(40, 43).map(String), places7: r.slice(46, 52).map(String), places8: r.slice(52, 58).map(String), places4: r.slice(58, 61).map(String), places5: r.slice(61, 64).map(String) }));
  return { ok: true, students: students, problems: analyzeData_().slice(0, 40), cfg: getConfig(), roster: getRoster() };
}
/* ===== 학생별 자세한 기록 (선생님 화면 「🔍 학생별 기록」) ===== */
function stateOf_(name) { try { const s = loadStateRaw_(name); return s ? JSON.parse(s) : null; } catch (e) { return null; } }
function ymdSeoul_(d) { return Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM-dd'); }
function adminStudent(pin, name) {
  if (!pinOk_(pin)) return { ok: false };
  name = String(name || '');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let row = null;
  const pg = ss.getSheetByName(nm_('진도표'));
  if (pg && pg.getLastRow() > 1) {
    const n = Math.max(HEAD.length, pg.getLastColumn());
    const v = pg.getRange(2, 1, pg.getLastRow() - 1, n).getValues();
    const fmt = d => d instanceof Date ? Utilities.formatDate(d, 'Asia/Seoul', 'M/d HH:mm') : String(d || '');
    for (let i = 0; i < v.length; i++) if (String(v[i][0]) === name) { const r = v[i];
      row = { last: fmt(r[1]), stars: Number(r[2]) || 0, done: String(r[3] || ''), listen: Number(r[10]) || 0, rec: Number(r[11]) || 0, min: Number(r[12]) || 0, visits: Number(r[13]) || 0, coin: Number(r[14]) || 0, days: Number(r[16]) || 0, lv: String(r[19] || '') }; break; }
  }
  const log = [], logDays = {};
  const lg = ss.getSheetByName(nm_('활동 기록'));
  if (lg && lg.getLastRow() > 1) {
    const v = lg.getRange(2, 1, lg.getLastRow() - 1, 6).getValues();
    for (let i = v.length - 1; i >= 0; i--) { const r = v[i]; if (String(r[1]) !== name) continue;
      if (r[0] instanceof Date) { const k = ymdSeoul_(r[0]); logDays[k] = (logDays[k] || 0) + 1; }
      if (log.length < 80) log.push([r[0] instanceof Date ? Utilities.formatDate(r[0], 'Asia/Seoul', 'M/d HH:mm') : String(r[0]), String(r[2]), String(r[3]), Number(r[4]) || 0, Number(r[5]) || 0]); }
  }
  const S = stateOf_(name) || {};
  const wrong = Object.keys(S.qs || {}).map(k => S.qs[k]).filter(q => (q.w || 0) > 0)
    .sort((a, b) => (b.m || b.w) - (a.m || a.w)).slice(0, 30).map(q => ({ s: q.s || '', t: q.t || '', ct: q.ct || '', w: q.w || 0, m: q.m || 0, r: q.r || 0 }));
  const pets = Object.keys(S.pets || {}).map(k => { const p = S.pets[k]; return { k: p.k, nm: p.nm, st: p.st || 0, ty: p.ty || '', xp: Math.round(p.xp || 0), cur: S.petCur === k,
    full: Math.round(p.full || 0), clean: Math.round(p.clean || 0), joy: Math.round(p.joy || 0), sick: !!p.sick, poop: p.poop || 0 }; });
  return { ok: true, row: row, log: log, logDays: logDays,
    st: { stars: S.stars || {}, log: S.log || {}, logw: S.logw || {}, listen: S.listen || 0, rec: S.rec || 0, xpx: S.xpx || 0, streak: S.streak || 0, days: S.days || 0, ttl: S.ttl || '', towerBest: S.towerBest || 0, bs: S.bs || {}, bch: S.bch || {}, hist: S.hist || {}, secOf: S.secOf || {}, wrong: wrong, pets: pets, tk: S.tk || {} } };
}
/* ===== 주간 참여 (선생님 화면 「📅 주간 참여」): 날짜별 공부 시간·끝낸 활동 수 ===== */
function adminWeek(pin) {
  if (!pinOk_(pin)) return { ok: false };
  const ss = SpreadsheetApp.getActiveSpreadsheet(), days = [], R = {};
  for (let i = 13; i >= 0; i--) days.push(ymdSeoul_(new Date(Date.now() - i * 86400000)));
  const first = days[0], get = n => R[n] || (R[n] = { name: n, n: {}, s: {} });
  const lg = ss.getSheetByName(nm_('활동 기록'));
  if (lg && lg.getLastRow() > 1) {
    const v = lg.getRange(2, 1, lg.getLastRow() - 1, 2).getValues();
    v.forEach(r => { if (!(r[0] instanceof Date) || !r[1]) return; const k = ymdSeoul_(r[0]); if (k < first) return; const o = get(String(r[1])); o.n[k] = (o.n[k] || 0) + 1; });
  }
  const st = ss.getSheetByName(nm_('저장(건드리지 마세요)'));
  if (st && st.getLastRow() > 1) {
    st.getRange(2, 1, st.getLastRow() - 1, 7).getValues().forEach(r => { if (!r[0]) return; let S; try { S = JSON.parse(r.slice(2).map(x => String(x || '')).join('')); } catch (e) { return; }
      if (!S || S.reset || !S.hist) return; const o = get(String(r[0])); Object.keys(S.hist).forEach(k => { if (k >= first) o.s[k] = S.hist[k].s || 0; }); });
  }
  return { ok: true, days: days, rows: Object.keys(R).map(k => R[k]) };
}
/* 우리 반 눈사람: 이번 겨울방학에 반 친구들이 맞힌 문제 수 (1분 동안 기억) */
function wvSum() {
  const k = getConfig().vacFrom, ck = 'wv_' + (CLS || 'main') + '_' + k, cache = CacheService.getScriptCache();
  try { const c = cache.get(ck); if (c) return JSON.parse(c); } catch (e) {}
  const out = { k: k, sum: 0, me: {} }, al = aliasSet_();
  const st = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nm_('저장(건드리지 마세요)'));
  if (st && st.getLastRow() > 1) st.getRange(2, 1, st.getLastRow() - 1, st.getLastColumn()).getValues().forEach(r => {
    const name = String(r[0] || '').replace(/^'/, ''); if (!name || /^0번 /.test(name) || al[name]) return;
    let S; try { S = JSON.parse(r.slice(2).map(x => String(x || '')).join('')); } catch (e) { return; }
    if (!S || S.reset || !S.wv || S.wv.k !== k) return; const n = Math.max(0, Math.min(10000, parseInt(S.wv.n, 10) || 0));
    out.sum += n; out.me[name] = n; });
  try { cache.put(ck, JSON.stringify(out), 60); } catch (e) {}
  return out;
}
function adminSet(pin, c) {
  if (!pinOk_(pin)) return { ok: false };
  const sh = cfgSheet_();
  if (c && c.open) sh.getRange(2, 2).setValue(Math.max(1, Math.min(6, parseInt(c.open, 10) || 6)));
  if (c && c.open12) { sh.getRange(6, 2).setValue(Math.max(1, Math.min(6, parseInt(c.open12, 10) || 6))); }
  if (c && c.open9) { sh.getRange(7, 2).setValue(Math.max(1, Math.min(6, parseInt(c.open9, 10) || 6))); }
  if (c && c.open10) { sh.getRange(8, 2).setValue(Math.max(1, Math.min(6, parseInt(c.open10, 10) || 6))); }
  if (c && typeof c.rank === 'boolean') sh.getRange(3, 2).setValue(c.rank ? '예' : '아니요');
  const N = (k, row, lo, hi) => { if (c && c[k] != null && c[k] !== '') sh.getRange(row, 2).setValue(Math.max(lo, Math.min(hi, parseInt(c[k], 10) || 0))); };
  const B = (k, row) => { if (c && typeof c[k] === 'boolean') sh.getRange(row, 2).setValue(c[k] ? '켜기' : '끄기'); };
  N('open6', 9, 1, 3); N('open7', 17, 1, 6); N('open8', 18, 1, 6); N('bossHP', 16, 100, 20000); B('box', 10); N('boxP', 11, 0, 100); N('boxN', 12, 0, 10); N('mgN', 13, 0, 10); B('today', 14); B('week', 15);
  if (c && c.goal) sh.getRange(4, 2).setValue(Math.max(100, parseInt(c.goal, 10) || 3000));
  const D = (k, row) => { if (c && typeof c[k] === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(c[k])) sh.getRange(row, 2).setNumberFormat('@').setValue(c[k]); };
  D('vacFrom', 20); D('vacTo', 21); B('vac', 22); B('examRe', 24);
  if (c && Array.isArray(c.exam)) { const ex = c.exam.map(Number).filter(n => n >= 7 && n <= 12).sort((a, b) => a - b); sh.getRange(23, 2).setNumberFormat('@').setValue(ex.length ? ex.join(',') : '닫힘'); }
  if (c && typeof c.pwReq === 'boolean') sh.getRange(25, 2).setValue(c.pwReq ? '필수' : '선택');
  B('abc', 26); B('shop', 27); B('gachaOn', 28); N('gacha', 29, 1, 99999); N('shopPct', 30, 10, 1000); N('exCoin', 31, 0, 1000); N('vacCoin', 32, 0, 1000); N('vacBonus', 33, 0, 1000); B('wordPick', 34); B('wordWrong', 35);
  B('gmOn', 37); N('gmP', 38, 0, 100); N('gmCoin', 39, 0, 1000); N('gmMax', 40, 0, 20); B('petVac', 41); N('clinicN', 42, 2, 4); N('petMax', 43, 100, 20000); N('petXpDay', 44, 1, 1000); N('evoCoin', 45, 0, 1000);
  B('monOn', 46); N('monMax', 47, 1, 50); N('monRare', 48, 0, 100); B('rcOn', 49); N('rcN', 50, 5, 20);
  B('wvOn', 51); N('wvQ', 52, 1, 15); N('wvSay', 53, 1, 10); N('wvCoin', 54, 0, 200); N('wvGoal', 55, 50, 20000); N('wvCls', 56, 0, 1000); B('revAny', 58); B('sfxOn', 59); B('sndOff', 60); B('nameAsk', 61);
  if (c && typeof c.wvGift === 'string' && /^\d+(,\d+){3}$/.test(c.wvGift)) sh.getRange(57, 2).setNumberFormat('@').setValue(c.wvGift);
  if (c && Array.isArray(c.wordUnits)) sh.getRange(36, 2).setNumberFormat('@').setValue(c.wordUnits.map(Number).filter(n => [4, 5, 6, 7, 8, 9, 10, 11, 12].indexOf(n) >= 0).join(','));
  cfgDrop_();
  return { ok: true, cfg: getConfig() };
}
function adminDelete(pin, name) {
  if (!pinOk_(pin)) return { ok: false };
  return { ok: true, found: deleteStudent_(String(name || '')) };
}

function setOpen() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('열 장소 정하기', '학생에게 열어 줄 장소 수를 써 주세요 (1~6).\n예: 2 → ① 우리 교실, ② Kate네 집까지 열려요.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const n = parseInt(r.getResponseText(), 10);
  if (!(n >= 1 && n <= 6)) { ui.alert('1부터 6까지의 숫자로 써 주세요.'); return; }
  cfgSheet_().getRange(2, 2).setValue(n);
  ui.alert('①부터 ' + '①②③④⑤⑥'.charAt(n - 1) + '까지 열었어요. 학생 화면에는 2분 안에 바뀌어요 (새로고침하면 바로).');
}

/* ===== 많이 틀린 문제 보기 ===== */
function analyzeData_() {
  const st = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nm_('저장(건드리지 마세요)'));
  if (!st || st.getLastRow() < 2) return [];
  const rows = st.getRange(2, 1, st.getLastRow() - 1, 7).getValues();
  const agg = {};
  rows.forEach(r => {
    let s; try { s = JSON.parse(r.slice(2).map(x => String(x || '')).join('')); } catch (e) { return; }
    const qs = (s && s.qs) || {};
    Object.keys(qs).forEach(k => {
      const q = qs[k]; const a = agg[k] || (agg[k] = { step: q.s || '', t: q.t || '', ct: q.ct || '', n: 0, w: 0, m: 0, who: [] });
      if ((q.r || 0) + (q.w || 0) > 0) a.n++;
      if (q.w > 0) { a.w++; a.who.push(String(r[0])); }
      a.m += q.m || 0;
    });
  });
  return Object.keys(agg).map(k => agg[k]).filter(a => a.n > 0).sort((a, b) => b.w / b.n - a.w / a.n || b.w - a.w);
}
function analyze() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const st = ss.getSheetByName(nm_('저장(건드리지 마세요)'));
  if (!st || st.getLastRow() < 2) { SpreadsheetApp.getUi().alert('아직 학생 기록이 없어요.'); return; }
  const rows = st.getRange(2, 1, st.getLastRow() - 1, 7).getValues();
  const agg = {};
  rows.forEach(r => {
    let s; try { s = JSON.parse(r.slice(2).map(x => String(x || '')).join('')); } catch (e) { return; }
    const qs = (s && s.qs) || {};
    Object.keys(qs).forEach(k => {
      const q = qs[k]; const a = agg[k] || (agg[k] = { step: q.s || '', t: q.t || '', ct: q.ct || '', n: 0, w: 0, m: 0, who: [] });
      if ((q.r || 0) + (q.w || 0) > 0) a.n++;
      if (q.w > 0) { a.w++; a.who.push(String(r[0])); }
      a.m += q.m || 0;
    });
  });
  const list = Object.keys(agg).map(k => agg[k]).filter(a => a.n > 0)
    .sort((a, b) => b.w / b.n - a.w / a.n || b.w - a.w);
  let sh = ss.getSheetByName(nm_('문제 분석'));
  if (!sh) sh = ss.insertSheet(nm_('문제 분석')); else sh.clear();
  const head = [['활동', '문제', '들은 문장', '푼 학생', '처음에 틀린 학생', '틀린 비율', '틀린 횟수(모두)', '처음에 틀린 학생 이름']];
  sh.getRange(1, 1, 1, 8).setValues(head).setFontWeight('bold').setBackground('#fff2cc');
  if (list.length) {
    const out = list.map(a => [a.step, a.t, a.ct, a.n, a.w, a.w / a.n, a.m, a.who.join(', ')]);
    sh.getRange(2, 1, out.length, 8).setValues(out);
    sh.getRange(2, 6, out.length, 1).setNumberFormat('0%');
    const red = SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThanOrEqualTo(0.4).setBackground('#ffd6d6').setRanges([sh.getRange(2, 6, out.length, 1)]).build();
    sh.setConditionalFormatRules([red]);
  }
  sh.setFrozenRows(1); sh.setColumnWidth(2, 320); sh.setColumnWidth(3, 220); sh.setColumnWidth(8, 360);
  ss.setActiveSheet(sh);
  SpreadsheetApp.getUi().alert('「문제 분석」 탭에 많이 틀린 문제부터 정리했어요. 틀린 비율 40% 이상은 빨간색이에요.');
}

const TX_PINROW = 5;
/* ===== 문구 고치기 · 우리 반 게시판 ===== */
function txMain_(t) { return mainPinOk_(t); }  // 게임 문구는 모든 반이 같이 쓰므로 첫 줄 반 담임만 고칠 수 있어요
function txSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('문구');
  if (!sh) { sh = ss.insertSheet('문구'); sh.getRange(1, 1, 1, 3).setValues([['원래 문구', '바꿀 문구', '고친 때']]).setFontWeight('bold').setBackground('#fff2cc'); sh.setColumnWidth(1, 380); sh.setColumnWidth(2, 380); sh.setFrozenRows(1); }
  return sh;
}
function getTexts() {
  const sh = txSheet_(); const n = sh.getLastRow(); if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, 2).getValues().filter(r => String(r[0]).trim() !== '').map(r => [String(r[0]).replace(/^'/, ''), String(r[1]).replace(/^'/, '')]);
}
function adminTextSet(pin, from, to) {
  if (!txMain_(pin)) return { ok: false, why: 'main' };
  from = String(from || '').slice(0, 300); to = String(to == null ? '' : to).slice(0, 300); if (!from.trim()) return { ok: false };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = txSheet_(); const n = sh.getLastRow(); let row = 0;
    if (n > 1) { const v = sh.getRange(2, 1, n - 1, 1).getValues(); for (let i = 0; i < v.length; i++) if (String(v[i][0]).replace(/^'/, '') === from) { row = i + 2; break; } }
    if (to === from) { if (row) sh.deleteRow(row); }
    else { if (!row) row = sh.getLastRow() + 1; sh.getRange(row, 1, 1, 3).setValues([["'" + from, "'" + to, new Date()]]); }
    return { ok: true, list: getTexts() };
  } finally { lock.releaseLock(); }
}
const BAD_ = ['씨발','시발','ㅅㅂ','ㅆㅂ','병신','ㅂㅅ','븅신','개새','새끼','ㅅㄲ','지랄','ㅈㄹ','닥쳐','꺼져','미친','ㅁㅊ','존나','졸라','ㅈㄴ','fuck','shit','바보','멍청','등신','찐따','죽어','엿먹'];
function badOk_(t) { const s = String(t).replace(/\s/g, '').toLowerCase(); return !BAD_.some(w => s.indexOf(w) >= 0); }
function txClean_(v, n) { return String(v == null ? '' : v).replace(/[\r\n]+/g, ' ').replace(/^[=+\-@]/, "'$&").slice(0, n || 40); }
function bSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(); let sh = ss.getSheetByName(nm_('게시판'));
  if (!sh) { sh = ss.insertSheet(nm_('게시판')); sh.getRange(1, 1, 1, 6).setValues([['번호', '시각', '이름', '글', '좋아요', '숨김']]).setFontWeight('bold').setBackground('#fff2cc'); sh.setFrozenRows(1); sh.setColumnWidth(4, 420); }
  return sh;
}
function bOpen_() { return PropertiesService.getScriptProperties().getProperty('board_' + (CLS || 'main')) !== 'off'; }
function getPosts() {
  const sh = bSheet_(); const n = sh.getLastRow(); const open = bOpen_();
  if (n < 2) return { open: open, posts: [] };
  const st = Math.max(2, n - 79);
  const v = sh.getRange(st, 1, n - st + 1, 6).getValues();
  const fmt = d => d instanceof Date ? Utilities.formatDate(d, 'Asia/Seoul', 'M/d HH:mm') : String(d || '');
  return { open: open, posts: v.filter(r => r[0] && !r[5]).map(r => { let L = []; try { L = JSON.parse(r[4] || '[]'); } catch (e) {} return { id: Number(r[0]), at: fmt(r[1]), name: String(r[2]), text: String(r[3]), likes: L }; }).reverse() };
}
function postBoard(name, text, pw) {
  name = txClean_(name, 20); text = String(text || '').replace(/[\r\n]+/g, ' ').trim().slice(0, 80);
  if (!/^\d+번 /.test(name) || !text) return { ok: false, why: 'empty' };
  if (!/^0번 /.test(name) && !pwOk_(name, pw)) return { ok: false, why: 'pw' };
  if (!bOpen_() && !/^0번 /.test(name)) return { ok: false, why: 'closed' };
  if (!badOk_(text)) return { ok: false, why: 'bad' };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const cache = CacheService.getScriptCache(), ck = 'bp_' + (CLS || 'main') + '_' + name;
    if (cache.get(ck) && !/^0번 /.test(name)) return { ok: false, why: 'fast' };
    const sh = bSheet_(); const n = sh.getLastRow(); const id = n > 1 ? (Number(sh.getRange(n, 1).getValue()) || n) + 1 : 1;
    sh.appendRow([id, new Date(), name, txClean_(text, 80), '[]', '']); cache.put(ck, '1', 20);
    return Object.assign({ ok: true }, getPosts());
  } finally { lock.releaseLock(); }
}
function likePost(id, name) {
  name = txClean_(name, 20); const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = bSheet_(); const n = sh.getLastRow(); if (n < 2) return getPosts();
    const v = sh.getRange(2, 1, n - 1, 1).getValues();
    for (let i = 0; i < v.length; i++) if (Number(v[i][0]) === Number(id)) {
      const c = sh.getRange(i + 2, 5); let L = []; try { L = JSON.parse(c.getValue() || '[]'); } catch (e) {}
      const k = L.indexOf(name); if (k >= 0) L.splice(k, 1); else L.push(name); c.setValue(JSON.stringify(L)); break;
    }
    return getPosts();
  } finally { lock.releaseLock(); }
}
function adminPostDel(pin, id) {
  if (!pinOk_(pin)) return { ok: false };
  const sh = bSheet_(); const n = sh.getLastRow();
  if (n > 1) { const v = sh.getRange(2, 1, n - 1, 1).getValues(); for (let i = 0; i < v.length; i++) if (Number(v[i][0]) === Number(id)) { sh.getRange(i + 2, 6).setValue('숨김'); break; } }
  return Object.assign({ ok: true }, getPosts());
}
function adminBoardOpen(pin, open) {
  if (!pinOk_(pin)) return { ok: false };
  PropertiesService.getScriptProperties().setProperty('board_' + (CLS || 'main'), open ? 'on' : 'off');
  return Object.assign({ ok: true }, getPosts());
}

/*MERGE-BEGIN*/
/* 기록 합치기: 두 기록(서버에 있던 것, 새로 들어온 것)을 하나로 합쳐요. 서버와 게임이 똑같은 규칙을 써요.
 * - 별·카드·아이템·최고 기록·레벨처럼 늘기만 하는 것은 큰 쪽을 남겨요 (절대 줄지 않아요)
 * - 코인·상자는 「모은 양」과 「쓴 양」을 따로 세어 합쳐요 (예전 기기가 보내도 되돌아가지 않아요)
 * - 오늘·이번 주 기록은 같은 날·같은 주면 큰 쪽, 다르면 더 최근 것
 * - 나머지(설정, 동물 친구 배고픔 등)는 더 나중에 저장된 쪽 */
var MOMO_MERGE = (function () {
  var UNION = { items: 1, unl: 1, puz: 1, chars: 1 };
  var MAXOBJ = { stars: 1, secOf: 1, mgBest: 1, cards: 1, ach: 1, sp: 1, wp: 1, heard: 1, petK: 1, hist: 1, qs: 1, bch: 1, vac: 1, bs: 1, ex: 1, gIn: 1, wm: 1, wk: 1, mons: 1 };
  var MAXNUM = { listen: 1, rec: 1, sec: 1, visits: 1, days: 1, taBest: 1, towerBest: 1, best: 1, xlv: 1, xpx: 1, lv: 1, bossWins: 1, story: 1, cg: 1, classGift: 1, tdCnt: 1 };
  var PERIOD = { D: 1, W: 1, BW: 1, TD: 1, pdy: 1, gst: 1, bxd: 1 };
  var LONGER = { log: 1, logw: 1 };
  var LGK = ['coin', 'bx.c', 'bx.s', 'bx.r'];
  var SKIP = { ts: 1, rs: 1, lg: 1, rv: 1 };
  function isO(x) { return !!x && typeof x === 'object' && !Array.isArray(x); }
  function num(x) { return typeof x === 'number' && isFinite(x); }
  function cp(x) { return x == null ? x : JSON.parse(JSON.stringify(x)); }
  function union(x, y) { var seen = {}, o = []; x.concat(y).forEach(function (v) { var s = JSON.stringify(v); if (!seen[s]) { seen[s] = 1; o.push(v); } }); return o; }
  function maxDeep(x, y) {
    if (num(x) && num(y)) return Math.max(x, y);
    if (isO(x) && isO(y)) { var o = {}, k; for (k in x) o[k] = cp(x[k]); for (k in y) o[k] = (k in x) ? maxDeep(x[k], y[k]) : cp(y[k]); return o; }
    if (Array.isArray(x) && Array.isArray(y)) return union(x, y);
    if (x === true || y === true) return true;
    return y === undefined || y === null ? cp(x) : cp(y);
  }
  function pkey(o) { return o.k != null ? o.k : (o.d != null ? o.d : ''); }
  function later(a, b) { return (num(a) && num(b)) ? a > b : String(a) > String(b); }
  function period(x, y) { if (!isO(x)) return cp(y); if (!isO(y)) return cp(x); var a = pkey(x), b = pkey(y); if (String(a) !== String(b)) return cp(later(a, b) ? x : y); return maxDeep(x, y); }
  function longer(x, y) { var o = {}, k; for (k in x) o[k] = cp(x[k]); for (k in y) { if (!(k in o) || (Array.isArray(y[k]) && Array.isArray(o[k]) && y[k].length > o[k].length)) o[k] = cp(y[k]); } return o; }
  function pets(x, y, yNewer) { var o = {}, k; for (k in x) o[k] = cp(x[k]); for (k in y) { if (!(k in o)) { o[k] = cp(y[k]); continue; } var a = x[k], b = y[k], m = cp(yNewer ? b : a); if (isO(a) && isO(b) && isO(m)) { ['xp', 'st'].forEach(function (f) { if (num(a[f]) && num(b[f])) m[f] = Math.max(a[f], b[f]); }); } o[k] = m; } return o; }
  function getP(s, k) { var p = k.split('.'), v = s; for (var i = 0; i < p.length; i++) { if (!isO(v)) return undefined; v = v[p[i]]; } return v; }
  function setP(s, k, v) { var p = k.split('.'), o = s; for (var i = 0; i < p.length - 1; i++) { if (!isO(o[p[i]])) o[p[i]] = {}; o = o[p[i]]; } o[p[p.length - 1]] = v; }
  /* 코인·상자 장부: 지난번보다 늘었으면 「모은 양」, 줄었으면 「쓴 양」에 더해요 */
  function tick(s) {
    if (!isO(s)) return s; if (!isO(s.lg)) s.lg = {};
    LGK.forEach(function (k) { var v = getP(s, k); if (!num(v)) return; var L = s.lg[k]; if (!isO(L) || !num(L.e) || !num(L.s) || !num(L.p)) { s.lg[k] = { e: v, s: 0, p: v }; return; } var d = v - L.p; if (d > 0) L.e += d; else if (d < 0) L.s -= d; L.p = v; });
    return s;
  }
  /* 단원(레슨)마다 따로: 열린 장소 수·스티커·완벽한 장소는 그 단원 것끼리만 합쳐요 (다른 단원 숫자가 섞이면 안 한 장소가 풀려요) */
  var LSF = ['open', 'last', 'at', 'stk', 'perfect'];
  function norm(s) { var n = s.les || 11; s['ls' + n] = { open: s.open || 1, last: s.last || null, at: s.at == null ? 0 : s.at, stk: Array.isArray(s.stk) ? s.stk : [], perfect: Array.isArray(s.perfect) ? s.perfect : [] }; }
  function lsMerge(x, y, yN) { var N = yN ? y : x; return { open: num(N.open) ? N.open : 1, last: cp(N.last == null ? null : N.last), at: N.at == null ? 0 : N.at, stk: union(Array.isArray(x.stk) ? x.stk : [], Array.isArray(y.stk) ? y.stk : []), perfect: union(Array.isArray(x.perfect) ? x.perfect : [], Array.isArray(y.perfect) ? y.perfect : []) }; }
  function merge(a, b) {
    if (!isO(a) || a.reset) return cp(b); if (!isO(b) || b.reset) return cp(a);
    a = tick(cp(a)); b = tick(cp(b)); norm(a); norm(b);
    var bN = (b.ts || 0) >= (a.ts || 0), N = bN ? b : a, O = bN ? a : b, m = {}, k;
    for (k in O) m[k] = cp(O[k]); for (k in N) m[k] = cp(N[k]);
    for (k in m) {
      if (SKIP[k]) continue;
      var x = a[k], y = b[k]; if (x === undefined || y === undefined) continue;
      if (UNION[k] && Array.isArray(x) && Array.isArray(y)) m[k] = union(x, y);
      else if (MAXOBJ[k] && isO(x) && isO(y)) m[k] = maxDeep(x, y);
      else if (MAXNUM[k] && num(x) && num(y)) m[k] = Math.max(x, y);
      else if (PERIOD[k]) m[k] = period(x, y);
      else if (LONGER[k] && isO(x) && isO(y)) m[k] = longer(x, y);
      else if (k === 'rc' && isO(x) && isO(y)) { var r = cp(x); for (var q in y) if (!r[q] || (y[q] && y[q][y[q].length - 1] < r[q][r[q].length - 1])) r[q] = cp(y[q]); m[k] = r; }
      else if (k === 'wv' && isO(x) && isO(y)) { if (x.k !== y.k) m[k] = cp(x.k > y.k ? x : y); else { var w = cp(x.d >= y.d ? x : y); w.st = {}; w.g = {}; var q; for (q in x.st) w.st[q] = 1; for (q in y.st) w.st[q] = 1; w.n = Math.max(x.n || 0, y.n || 0); w.cg = Math.max(x.cg || 0, y.cg || 0); if (x.d === y.d) { w.t = [0, 1, 2].map(function (i) { return (x.t && x.t[i]) || (y.t && y.t[i]) ? 1 : 0; }); w.dn = Math.max(x.dn || 0, y.dn || 0); } m[k] = w; } }
      else if (k === 'mday' && isO(x) && isO(y)) m[k] = x.d === y.d ? { d: x.d, n: Math.max(x.n || 0, y.n || 0) } : cp((b.ts || 0) >= (a.ts || 0) ? b.mday : a.mday);
      else if (k === 'pets' && isO(x) && isO(y)) m[k] = pets(x, y, bN);
      else if (/^ls\d+$/.test(k) && isO(x) && isO(y)) m[k] = lsMerge(x, y, bN);
    }
    var cur = m['ls' + (m.les || 11)]; if (isO(cur)) LSF.forEach(function (f) { m[f] = cp(cur[f]); });
    var la = a.lg || {}, lb = b.lg || {}; m.lg = {};
    LGK.forEach(function (key) {
      var A = la[key], B = lb[key]; if (!A && !B) return;
      var e = Math.max(A ? A.e : 0, B ? B.e : 0), s = Math.max(A ? A.s : 0, B ? B.s : 0), v = Math.max(0, e - s);
      m.lg[key] = { e: e, s: s, p: v }; setP(m, key, v);
    });
    m.ts = Math.max(a.ts || 0, b.ts || 0); m.rs = Math.max(a.rs || 0, b.rs || 0);
    return m;
  }
  /* 기록 크기 숫자로 보기 (점검·비교용) */
  var LVT = [0, 5, 10, 18, 26, 35, 45, 55, 63];
  function sumO(o) { var t = 0; if (isO(o)) for (var k in o) if (num(o[k])) t += o[k]; return t; }
  function stat(s) {
    s = isO(s) ? s : {}; var st = sumO(s.stars), lv = 0; LVT.forEach(function (t, i) { if (st >= t) lv = i; });
    var L = isO(s.lg) && isO(s.lg.coin) ? s.lg.coin : null;
    return { stars: st, done: isO(s.stars) ? Object.keys(s.stars).length : 0, lv: lv + 1, coin: num(s.coin) ? s.coin : 0, earned: L ? L.e : (num(s.coin) ? s.coin : 0),
      cards: sumO(s.cards), items: Array.isArray(s.items) ? s.items.length : 0, pets: isO(s.pets) ? Object.keys(s.pets).length : 0, tower: num(s.towerBest) ? s.towerBest : 0,
      listen: num(s.listen) ? s.listen : 0, mins: Math.round((num(s.sec) ? s.sec : 0) / 60) };
  }
  /* b가 a보다 줄어든 것 (늘기만 해야 하는 것들) */
  var WATCH = [['stars', '별'], ['done', '끝낸 활동'], ['cards', '카드'], ['items', '아이템'], ['pets', '동물 친구'], ['earned', '모은 코인'], ['tower', '듣기 탑 최고 층'], ['listen', '들은 문장']];
  function drops(a, b) { var A = stat(a), B = stat(b), out = []; WATCH.forEach(function (w) { if (B[w[0]] < A[w[0]]) out.push({ k: w[0], what: w[1], had: A[w[0]], got: B[w[0]] }); }); return out; }
  /* 합친 결과가 들어온 기록과 실제로 다른가 (저장 시각은 빼고) */
  function differs(m, b) { if (!isO(m) || !isO(b)) return false; var x = cp(m), y = cp(b); [x, y].forEach(function (o) { delete o.ts; delete o.rs; delete o.lg; }); return JSON.stringify(sortK(x)) !== JSON.stringify(sortK(y)); }
  function sortK(o) { if (Array.isArray(o)) return o.map(sortK); if (!isO(o)) return o; var r = {}; Object.keys(o).sort().forEach(function (k) { r[k] = sortK(o[k]); }); return r; }
  /* 기록이 너무 커지면 오래된 날의 활동 일지부터 줄여요 (저장이 멈추지 않게) */
  function slim(s, max) {
    var j = JSON.stringify(s); if (j.length <= max) return j; s = cp(s);
    ['log', 'logw'].forEach(function (k) { if (!isO(s[k])) return; var ks = Object.keys(s[k]).sort(); while (ks.length > 7 && JSON.stringify(s).length > max) delete s[k][ks.shift()]; });
    j = JSON.stringify(s); if (j.length > max && isO(s.qs)) { var q = Object.keys(s.qs); while (q.length && JSON.stringify(s).length > max) delete s.qs[q.shift()]; j = JSON.stringify(s); }
    return j;
  }
  return { merge: merge, tick: tick, stat: stat, drops: drops, differs: differs, slim: slim };
})();
/*MERGE-END*/

/* ===================== 🛟 기록 지킴이 =====================
 * 1) 저장할 때마다 서버 기록과 합쳐서, 별·카드·코인 등이 줄어든 기록은 받아들이지 않아요 (위 saveProgress)
 * 2) 학생마다 하루 한 칸씩 「백업」 탭에 21일 동안 기록을 남겨요
 * 3) 「기록 점검」은 지금 기록과 백업을 비교해 줄어든 학생을 찾고, 「복구」는 백업과 합쳐 되돌려요
 * 4) 막거나 복구한 일은 「기록 지킴이」 탭에 남아요 */
const LVN_ = ['영어 새싹', '영어 떡잎', '꼬마 탐험가', '영어 탐험가', '영어 기사', '영어 마법사', '영어 박사', '영어 영웅', '전설의 영어왕'];
const BK_DAYS = 21, BK_TAB = '백업(건드리지 마세요)', GD_TAB = '기록 지킴이';
function today_() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Seoul', 'yyyy-MM-dd'); }
/* 진도표 숫자 칸은 줄지 않게 (예전 기기가 보낸 요약이 와도) */
function keepUp_(vals, old) {
  const MAXC = ['총 별', '들은 문장 수', '녹음 횟수', '학습 시간(분)', '접속 횟수', '출석 일수', '타임어택 최고', '듣기 탑 최고층'].map(h => HEAD.indexOf(h)).filter(i => i >= 0);
  MAXC.forEach(i => { const a = Number(old[i]) || 0, b = Number(vals[i]) || 0; if (a > b) vals[i] = a; });
  const starN = x => { const m = /^★(\d+)\//.exec(String(x || '')); return m ? +m[1] : -1; };
  for (let i = 0; i < vals.length && i < old.length; i++) { if (starN(old[i]) > starN(vals[i]) && starN(old[i]) >= 0) vals[i] = old[i]; }
  const ci = HEAD.indexOf('모은 카드'), li = HEAD.indexOf('레벨');
  if (ci >= 0 && (parseInt(old[ci], 10) || 0) > (parseInt(vals[ci], 10) || 0)) vals[ci] = old[ci];
  const lvN = x => { const m = /Lv\.(\d+)/.exec(String(x || '')); return m ? +m[1] : 0; };
  if (li >= 0 && lvN(old[li]) > lvN(vals[li])) vals[li] = old[li];
}
function guardLog_(name, what, had, got, how) {
  try {
    const sh = sheet_(GD_TAB, ['시각', '번호·이름', '무엇', '서버에 있던 값', '들어온 값', '처리']);
    sh.appendRow([new Date(), name, String(what), "'" + had, "'" + got, how]);
    if (sh.getLastRow() > 3000) sh.deleteRows(2, 500);
  } catch (e) {}
}
/* 하루 한 칸 백업 (같은 날은 10분마다 또는 별이 늘면 고쳐 써요) */
function backup_(name, st, ms) {
  const lk = LockService.getScriptLock(), mine = !lk.hasLock();  // 백업 탭은 줄을 더하고 지우니까 잠깐만 잠가요 (못 잠그면 이번엔 건너뛰어요)
  if (mine && !lk.tryLock(5000)) return;
  try {
    if (!st || st.indexOf('"reset":1') >= 0 && st.length < 300) return;
    const sh = sheet_(BK_TAB, ['번호·이름', '날짜', '저장 시각', '별', '코인', '카드', '진행 상황'].concat(Array(ST_N - 1).fill('(이어서)')));
    const day = today_(), last = sh.getLastRow(), now = new Date();
    let row = 0, oldRows = [];
    const cut = Utilities.formatDate(new Date(Date.now() - BK_DAYS * 864e5), Session.getScriptTimeZone() || 'Asia/Seoul', 'yyyy-MM-dd');
    if (last > 1) {
      const v = sh.getRange(2, 1, last - 1, 4).getValues();
      for (let i = 0; i < v.length; i++) {
        if (String(v[i][0]) !== name) continue;
        const d = v[i][1] instanceof Date ? Utilities.formatDate(v[i][1], Session.getScriptTimeZone() || 'Asia/Seoul', 'yyyy-MM-dd') : String(v[i][1]);
        if (d === day) { row = i + 2; if (now - new Date(v[i][2]) < 10 * 60000 && ms && ms.stars <= (Number(v[i][3]) || 0)) return; }
        else if (d < cut) oldRows.push(i + 2);
      }
    }
    const parts = []; for (let i = 0; i < ST_N; i++) { const t = st.slice(i * ST_W, (i + 1) * ST_W); parts.push(t ? "'" + t : ''); }
    const vals = [name, "'" + day, now, ms ? ms.stars : 0, ms ? ms.coin : 0, ms ? ms.cards : 0].concat(parts);
    if (row) sh.getRange(row, 1, 1, vals.length).setValues([vals]); else sh.getRange(last + 1, 1, 1, vals.length).setValues([vals]);
    oldRows.reverse().forEach(r => sh.deleteRow(r));
  } catch (e) {} finally { if (mine) try { lk.releaseLock(); } catch (e) {} }
}
function backupsOf_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nm_(BK_TAB)), by = {};
  if (!sh || sh.getLastRow() < 2) return by;
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, Math.min(sh.getLastColumn(), 6 + ST_N)).getValues();
  v.forEach(r => { const n = String(r[0]); if (!n) return; try { const o = JSON.parse(r.slice(6).map(x => String(x == null ? '' : x)).join('')); (by[n] = by[n] || []).push({ day: String(r[1]), st: o }); } catch (e) {} });
  return by;
}
function allStates_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nm_('저장(건드리지 마세요)')), out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, Math.min(sh.getLastColumn(), 2 + ST_N)).getValues();
  v.forEach(r => { const n = String(r[0]); if (!n) return; try { out[n] = JSON.parse(r.slice(2).map(x => String(x == null ? '' : x)).join('')); } catch (e) { out[n] = { broken: 1 }; } });
  return out;
}
/* 지금 기록과 백업을 모두 합친 「가장 좋은 기록」 (선생님이 지운 뒤의 백업만 써요) */
function bestOf_(cur, snaps) {
  let best = cur && !cur.broken ? cur : null; const rs = cur && !cur.broken ? (cur.rs || 0) : 0;
  (snaps || []).forEach(b => { if ((b.st.rs || 0) < rs || b.st.reset) return; best = best ? MOMO_MERGE.merge(b.st, best) : b.st; });
  return best;
}
function guardScan_() {
  const S = allStates_(), B = backupsOf_(), list = [];
  Object.keys(S).forEach(n => {
    const cur = S[n]; if (cur && cur.reset) return;
    const best = bestOf_(cur, B[n]); if (!best) return;
    const dr = cur.broken ? [{ what: '저장 기록이 깨짐', had: '-', got: '-' }] : MOMO_MERGE.drops(best, cur);
    const a = cur.broken ? {} : MOMO_MERGE.stat(cur), b = MOMO_MERGE.stat(best);
    list.push({ name: n, ok: !dr.length, now: a, best: b, lost: dr.map(d => d.what + ' ' + d.had + '→' + d.got), backups: (B[n] || []).length });
  });
  list.sort((x, y) => (x.ok - y.ok) || String(x.name).localeCompare(String(y.name), 'ko', { numeric: true }));
  return list;
}
function restore_(names) {
  const S = allStates_(), B = backupsOf_(), done = [];
  names.forEach(n => {
    const cur = S[n]; if (!cur || cur.reset) return;
    const best = bestOf_(cur, B[n]); if (!best) return;
    const dr = cur.broken ? [{ what: '깨진 기록' }] : MOMO_MERGE.drops(best, cur); if (!dr.length) return;
    best.ts = Date.now(); const st = JSON.stringify(best), ms = MOMO_MERGE.stat(best);
    saveState_(n, st);
    const sh = sheet_('진도표', HEAD), last = sh.getLastRow();
    if (last > 1) { const v = sh.getRange(2, 1, last - 1, 1).getValues(); for (let i = 0; i < v.length; i++) if (String(v[i][0]) === n) {
      const r = i + 2, row = sh.getRange(r, 1, 1, HEAD.length).getValues()[0];
      row[2] = Math.max(Number(row[2]) || 0, ms.stars); row[3] = ms.done + ' / ' + (String(row[3]).split('/')[1] || '').trim(); row[14] = ms.coin; row[19] = 'Lv.' + ms.lv + ' ' + (LVN_[ms.lv - 1] || '');
      sh.getRange(r, 1, 1, HEAD.length).setValues([row]); break; } }
    guardLog_(n, dr.map(d => d.what).join(', '), '-', '-', '백업과 합쳐 복구');
    done.push(n);
  });
  return done;
}
function adminGuard(t) {
  if (!pinOk_(t)) return { ok: false };
  const list = guardScan_();
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nm_(GD_TAB)); let log = [];
  if (sh && sh.getLastRow() > 1) { const n = Math.min(30, sh.getLastRow() - 1); log = sh.getRange(sh.getLastRow() - n + 1, 1, n, 6).getValues().reverse().map(r => [Utilities.formatDate(new Date(r[0]), Session.getScriptTimeZone() || 'Asia/Seoul', 'M/d HH:mm'), String(r[1]), String(r[2]), String(r[3]), String(r[4]), String(r[5])]); }
  return { ok: true, list: list, log: log };
}
function adminRestore(t, names) {
  if (!pinOk_(t)) return { ok: false };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try { const L = names === 'all' || !names ? guardScan_().filter(x => !x.ok).map(x => x.name) : [].concat(names); return { ok: true, done: restore_(L) }; } finally { lock.releaseLock(); }
}
function guardMenu() {
  const ui = SpreadsheetApp.getUi(), L = classes_(), keep = CLS;
  let msg = [], bad = {};
  try {
    L.forEach((c, i) => { CLS = i === 0 ? '' : c; const r = guardScan_(), b = r.filter(x => !x.ok); bad[c] = b.map(x => x.name); msg.push(c + ': 학생 ' + r.length + '명 중 ' + (b.length ? '줄어든 기록 ' + b.length + '명 (' + b.map(x => x.name + ' — ' + x.lost.join(', ')).join(' / ') + ')' : '모두 정상')); });
  } finally { CLS = keep; }
  const n = Object.keys(bad).reduce((a, k) => a + bad[k].length, 0);
  if (!n) { ui.alert('🛟 기록 점검', msg.join('\n'), ui.ButtonSet.OK); return; }
  if (ui.alert('🛟 기록 점검', msg.join('\n') + '\n\n줄어든 기록을 백업과 합쳐 되돌릴까요?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  let fixed = 0;
  try { L.forEach((c, i) => { CLS = i === 0 ? '' : c; fixed += restore_(bad[c]).length; }); } finally { CLS = keep; }
  ui.alert(fixed + '명의 기록을 되돌렸어요. 학생이 다음에 들어오면 되돌린 기록으로 이어서 해요.');
}

/* ===================== 📊 주간 리포트 · 💾 기록 내려받기/올리기 ===================== */
function fmtD_(d, f) { try { return Utilities.formatDate(d instanceof Date ? d : new Date(d), Session.getScriptTimeZone() || 'Asia/Seoul', f || 'M/d'); } catch (e) { return String(d || ''); } }
function adminReport(t) {
  if (!pinOk_(t)) return { ok: false };
  const ss = SpreadsheetApp.getActiveSpreadsheet(), now = new Date(), from = new Date(now.getTime() - 7 * 864e5), fromDay = fmtD_(from, 'yyyy-MM-dd');
  const by = {}, mk = n => by[n] || (by[n] = { name: n, last: '', stars: 0, mins: 0, acts: 0, weekStars: 0, weekMin: 0, vac: 0, vacWeek: 0 });
  getRoster().forEach(n => { if (n && !/^0번 /.test(n)) mk(n); });
  const pg = ss.getSheetByName(nm_('진도표'));
  if (pg && pg.getLastRow() > 1) pg.getRange(2, 1, pg.getLastRow() - 1, 13).getValues().forEach(r => { const n = String(r[0] || '').replace(/^'/, ''); if (!n || /^0번 /.test(n)) return; const o = mk(n); o.last = r[1] ? fmtD_(r[1], 'M/d HH:mm') : ''; o.stars = Number(r[2]) || 0; o.mins = Number(r[12]) || 0; });
  const lg = ss.getSheetByName(nm_('활동 기록'));
  if (lg && lg.getLastRow() > 1) { const n = Math.min(6000, lg.getLastRow() - 1); lg.getRange(lg.getLastRow() - n + 1, 1, n, 6).getValues().forEach(r => { const d = new Date(r[0]); if (!(d >= from)) return; const nm = String(r[1] || ''); if (!nm || /^0번 /.test(nm)) return; const o = mk(nm); o.acts++; o.weekStars += Number(r[4]) || 0; o.weekMin += (Number(r[5]) || 0) / 60; }); }
  const S = allStates_(), hard = {};
  Object.keys(S).forEach(n => { const st = S[n]; if (!st || st.reset || st.broken || /^0번 /.test(n)) return; const o = mk(n);
    const v = st.vac || {}; o.vac = Object.keys(v).length; o.vacWeek = Object.keys(v).filter(d => d >= fromDay).length;
    Object.keys(st.qs || {}).forEach(k => { const q = st.qs[k]; if (!q || !(q.w > 0)) return; const key = (q.ct || q.t || k); const h = hard[key] || (hard[key] = { t: q.t || '', ct: q.ct || '', s: q.s || '', w: 0, n: 0 }); h.w += q.w; h.n++; }); });
  const list = Object.keys(by).map(k => by[k]); list.forEach(o => o.weekMin = Math.round(o.weekMin));
  list.sort((a, b) => String(a.name).localeCompare(String(b.name), 'ko', { numeric: true }));
  const top = Object.keys(hard).map(k => hard[k]).sort((a, b) => b.n - a.n || b.w - a.w).slice(0, 10);
  return { ok: true, cls: CLS || classes_()[0], from: fmtD_(from, 'M/d'), to: fmtD_(now, 'M/d'), list: list, absent: list.filter(o => !o.acts).map(o => o.name), hard: top };
}
function adminExport(t) {
  if (!pinOk_(t)) return { ok: false };
  const ss = SpreadsheetApp.getActiveSpreadsheet(), pg = ss.getSheetByName(nm_('진도표'));
  const rows = pg && pg.getLastRow() > 1 ? pg.getRange(2, 1, pg.getLastRow() - 1, Math.min(pg.getLastColumn(), HEAD.length)).getValues().map(r => r.map(x => x instanceof Date ? fmtD_(x, 'yyyy-MM-dd HH:mm') : x)) : [];
  return { ok: true, app: 'momo-english', cls: CLS || classes_()[0], at: fmtD_(new Date(), 'yyyy-MM-dd HH:mm'), head: HEAD, rows: rows, states: allStates_() };
}
function sumRow_(n, ms) {
  const sh = sheet_('진도표', HEAD), last = sh.getLastRow(); let r = 0;
  if (last > 1) { const v = sh.getRange(2, 1, last - 1, 1).getValues(); for (let i = 0; i < v.length; i++) if (String(v[i][0]) === n) { r = i + 2; break; } }
  const row = r ? sh.getRange(r, 1, 1, HEAD.length).getValues()[0] : HEAD.map(() => '');
  if (!r) { row[0] = n; row[1] = new Date(); }
  row[2] = Math.max(Number(row[2]) || 0, ms.stars); row[3] = ms.done + ' / ' + ((String(row[3]).split('/')[1] || '').trim() || '?'); row[14] = ms.coin; row[19] = 'Lv.' + ms.lv + ' ' + (LVN_[ms.lv - 1] || '');
  sh.getRange(r || last + 1, 1, 1, HEAD.length).setValues([row]);
}
/* 파일에서 되살리기: 지금 기록과 합쳐서 (줄어들지 않아요) */
function adminImport(t, data) {
  if (!pinOk_(t)) return { ok: false };
  if (!data || !data.states || typeof data.states !== 'object') return { ok: false, why: 'file' };
  const lock = LockService.getScriptLock(); lock.waitLock(30000); let n = 0;
  try {
    Object.keys(data.states).forEach(name => {
      const inc = data.states[name]; if (!inc || typeof inc !== 'object' || inc.broken || /^0번 /.test(name)) return;
      let cur = null; try { const raw = loadStateRaw_(name); cur = raw ? JSON.parse(raw) : null; } catch (e) {}
      if (cur && cur.reset) return;  // 선생님이 지운 학생은 되살리지 않아요
      const m = cur ? MOMO_MERGE.merge(cur, inc) : inc; if (cur && !MOMO_MERGE.differs(m, cur)) return;
      m.ts = Date.now(); const st = JSON.stringify(m); saveState_(name, st); sumRow_(name, MOMO_MERGE.stat(m)); guardLog_(name, '파일에서 되살리기', '-', '-', (data.at || '') + ' 파일과 합쳐 저장'); n++;
    });
  } finally { lock.releaseLock(); }
  return { ok: true, n: n };
}

/* ===== 📝 단원평가 결과 (학생 기록 S.ex에서 모아요) ===== */
function adminExam(t) {
  if (!pinOk_(t)) return { ok: false };
  const S = allStates_(), out = [];
  getRoster().forEach(n => { if (n && !/^0번 /.test(n) && !S[n]) S[n] = {}; });
  Object.keys(S).forEach(n => { const st = S[n]; if (!st || st.reset || st.broken || /^0번 /.test(n)) return; out.push({ name: n, ex: st.ex || {} }); });
  out.sort((a, b) => String(a.name).localeCompare(String(b.name), 'ko', { numeric: true }));
  return { ok: true, cls: CLS || classes_()[0], list: out };
}

/* ===== ⛄ 입구의 겨울방학 탭 =====
 * 날마다 출석과 접속 시간(분)만 읽어서 보내요. 학생 기록은 읽기만 하고 바꾸지 않아요.
 * 학생: vacMine(자기 것만), vacSum(3등까지 뽑을 때 쓰는 합계) · 선생님: adminVac(비밀번호가 맞을 때만 모두) */
function vacRange_(a, b) { return /^\d{4}-\d{2}-\d{2}$/.test(String(a)) && /^\d{4}-\d{2}-\d{2}$/.test(String(b)) && a <= b && (new Date(b) - new Date(a)) / 864e5 <= 120; }
function vacDays_(s, from, to) { const o = {}, H = s.hist || {}; Object.keys(H).forEach(k => { if (k >= from && k <= to) o[k] = Math.round((Number((H[k] || {}).s) || 0) / 60); }); return o; }
function vacAll_(from, to) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nm_('저장(건드리지 마세요)')), out = {}, al = aliasSet_();
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, Math.min(sh.getLastColumn(), 2 + ST_N)).getValues().forEach(r => {
    const n = String(r[0] || '').replace(/^'/, ''); if (!/^\d+번 /.test(n) || /^0번 /.test(n) || /^\d+번 손님/.test(n) || al[n]) return;
    let s; try { s = JSON.parse(r.slice(2).map(x => String(x == null ? '' : x).replace(/^'/, '')).join('')); } catch (e) { return; }
    if (s && !s.reset) out[n] = vacDays_(s, from, to);
  });
  return out;
}
function vacMine(name, from, to) {
  if (!vacRange_(from, to)) return { ok: false, why: 'range' };
  name = clean_(name, 20).slice(0, 20); if (/^0번 /.test(name)) return { ok: true, days: {} };
  let s = null; try { s = stateOf_(name); } catch (e) { s = null; }
  return { ok: true, days: s && !s.reset ? vacDays_(s, from, to) : {} };
}
/* 순위용 합계: 날마다 몇 분인지는 빼고, 출석한 날과 모두 더한 시간만 (10분 동안 기억) */
function vacSum(from, to) {
  if (!vacRange_(from, to)) return { ok: false, why: 'range' };
  const ck = 'vacsum_' + (CLS || 'main') + '_' + from + '_' + to; let C = null;
  try { C = CacheService.getScriptCache(); const c = C.get(ck); if (c) return JSON.parse(c); } catch (e) {}
  const A = vacAll_(from, to), out = { ok: true, list: Object.keys(A).map(n => ({ name: n, d: Object.keys(A[n]), m: Object.keys(A[n]).reduce((t, k) => t + A[n][k], 0) })).filter(x => x.d.length) };
  try { C.put(ck, JSON.stringify(out), 600); } catch (e) {}
  return out;
}
function adminVac(t, from, to) {
  if (!pinOk_(t)) return { ok: false };
  if (!vacRange_(from, to)) return { ok: false, why: 'range' };
  return { ok: true, days: vacAll_(from, to), roster: getRoster() };
}
