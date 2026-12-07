/**
 * 2026 대구미래역량교육과정 수행평가 워크숍 - 참여형 웹앱 서버 (Google Apps Script)
 * 구글 시트의 [확장 프로그램 > Apps Script]에 붙여 넣고 웹 앱으로 배포합니다.
 * 모든 응답은 이 시트의 '응답' 탭에 한 줄씩 저장됩니다.
 */
var SHEET = '응답';
// 진행자 비밀번호의 SHA-256 (index.html의 HOST_PW_HASH와 같은 값). 참여자 삭제에만 쓰입니다.
var HOST_PW_HASH = '043b901f48c813cfb6c1bb34ff866f0f73e2690a8181de6121a0278f31b6253d';
var TYPES = ['profile', 'ptype', 'parea', 'diag', 'quiz', 'rewrite', 'mct', 'dtype', 'order', 'plan3', 'cx', 'tq', 'hess', 'ladder', 'calc', 'area4', 'ind', 'qft', 'qcrit', 'qvote', 'qself', 'verb', 'vq', 'seo1', 'seo2', 'bridge', 'design', 'like', 'fb', 'qna'];

function json_(text) {
  return ContentService.createTextOutput(text).setMimeType(ContentService.MimeType.JSON);
}

// GitHub Pages 등 다른 주소에서 여는 화면은 ?api=list(GET)와 POST로 응답을 주고받습니다.
function doPost(e) {
  try {
    var body = JSON.parse(e.postData.contents);
    if (body.fn === 'save') return json_(save(body.rec));
    if (body.fn === 'removePid') return json_(removePid(body.rec, body.pw));
    return json_(JSON.stringify({ error: '알 수 없는 요청입니다.' }));
  } catch (err) {
    return json_(JSON.stringify({ error: String(err && err.message || err) }));
  }
}

function doGet(e) {
  if (e && e.parameter && e.parameter.api === 'list') {
    try { return json_(listAll()); } catch (err) { return json_(JSON.stringify({ error: String(err) })); }
  }
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('수행평가 워크숍')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s = ss.getSheetByName(SHEET);
  if (!s) {
    s = ss.insertSheet(SHEET);
    s.appendRow(['시각', '유형', '키', '참여자ID', '이름', '학교', '과목', '내용(JSON)']);
    s.setFrozenRows(1);
  }
  return s;
}

function cell_(v, max) {
  var t = String(v == null ? '' : v).slice(0, max || 100);
  return /^[=+\-@]/.test(t) ? "'" + t : t;
}

function parse_(v) {
  try { return JSON.parse(v); } catch (e) { return {}; }
}

function listAll() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get('all');
  if (hit) return hit;
  var s = sheet_();
  var n = s.getLastRow();
  var rows = [];
  if (n > 1) {
    rows = s.getRange(2, 1, n - 1, 8).getValues().map(function (r) {
      return { t: +new Date(r[0]), type: String(r[1]), key: String(r[2]), pid: String(r[3]),
        name: String(r[4]).replace(/^'/, ''), school: String(r[5]).replace(/^'/, ''),
        subject: String(r[6]).replace(/^'/, ''), data: parse_(r[7]) };
    });
  }
  var out = JSON.stringify(rows);
  try { cache.put('all', out, 4); } catch (e) { /* 100KB 초과 시 캐시 생략 */ }
  return out;
}

function save(rec) {
  if (!rec || TYPES.indexOf(rec.type) < 0) throw new Error('잘못된 요청입니다.');
  var key = String(rec.key || '').slice(0, 120);
  var data = JSON.stringify(rec.data || {});
  if (data.length > 30000) throw new Error('내용이 너무 깁니다.');
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var s = sheet_();
    var row = [new Date(), rec.type, key, cell_(rec.pid, 40), cell_(rec.name, 40), cell_(rec.school, 60), cell_(rec.subject, 40), data];
    var n = s.getLastRow();
    var found = -1;
    if (n > 1) {
      var tk = s.getRange(2, 2, n - 1, 2).getValues();
      for (var i = 0; i < tk.length; i++) {
        if (tk[i][0] === rec.type && String(tk[i][1]) === key) { found = i + 2; break; }
      }
    }
    if (found > 0) s.getRange(found, 1, 1, 8).setValues([row]);
    else s.appendRow(row);
    CacheService.getScriptCache().remove('all');
  } finally {
    lock.releaseLock();
  }
  return listAll();
}

function sha256_(text) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(text || ''), Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + ((b + 256) % 256).toString(16)).slice(-2); }).join('');
}

// 진행자 화면에서 참여자 한 명의 기록(참여 정보와 모든 응답)을 지웁니다.
function removePid(rec, pw) {
  if (sha256_(pw) !== HOST_PW_HASH) throw new Error('진행자 비밀번호가 맞지 않습니다.');
  var pid = String(rec && rec.pid || '');
  if (!pid) throw new Error('잘못된 요청입니다.');
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var s = sheet_();
    var n = s.getLastRow();
    if (n > 1) {
      var ids = s.getRange(2, 4, n - 1, 1).getValues();
      for (var i = ids.length - 1; i >= 0; i--) {
        if (String(ids[i][0]).replace(/^'/, '') === pid) s.deleteRow(i + 2);
      }
    }
    CacheService.getScriptCache().remove('all');
  } finally {
    lock.releaseLock();
  }
  return listAll();
}
