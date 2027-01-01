/**
 * 테스트 결과를 메일로 보내기
 * 전시 사이트 설명 페이지의 '테스트 결과 다운받기'에서 입력한 주소로, 그 작품의 기록만 엑셀로 만들어 보낸다.
 * 입력한 주소는 저장하지 않는다. 제목과 내용은 정해져 있어서 다른 글을 보내는 데 쓸 수 없다.
 */
var DAY_MAX = 80;      // 하루에 보낼 수 있는 최대 수 (개인 구글 계정 한도는 보통 하루 100명)
var BURST_MAX = 15;    // 10분 동안 보낼 수 있는 최대 수
var HEAD14 = ['기록 번호', '시각', '작품', '만든 사람', '구분', '단계', '내용', '결과', '걸린 시간(초)', '누른 횟수', '앱 전환 횟수', '정확도(%)', '점수', '만점'];

/** 기존 doPost 맨 위에서 부른다. 메일 요청이면 답을 돌려주고, 기록이면 null을 돌려줘서 원래 하던 저장을 계속한다 */
function mailRequest(e) {
  var d;
  try { d = JSON.parse(e.postData.contents); } catch (x) { return null; }
  if (!d || !d.mail) return null;
  var r;
  try { r = sendResult_(String(d.mail.to || '').trim(), String(d.mail.author || '')); }
  catch (x) { console.error(x); r = { ok: false, why: 'error' }; }
  return ContentService.createTextOutput(JSON.stringify(r)).setMimeType(ContentService.MimeType.JSON);
}

function sendResult_(to, author, sample) {
  if (to.length > 100 || !/^[^@\s,;<>"]+@[^@\s,;<>"]+\.[^@\s,;<>".]{2,}$/.test(to)) return { ok: false, why: 'error' };
  var rows = rowsOf_(author);
  if (!rows.length && sample) rows = sample;
  if (!rows.length) return { ok: false, why: 'none' };
  var cache = CacheService.getScriptCache(), prop = PropertiesService.getScriptProperties(), lock = LockService.getScriptLock();
  var one = 'sent' + Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, to.toLowerCase() + '|' + author, Utilities.Charset.UTF_8));
  var day = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
  lock.waitLock(20000);
  try {
    if (cache.get(one)) return { ok: false, why: 'soon' };         // 같은 주소, 같은 작품은 5분에 한 번
    var burst = Number(cache.get('burst') || 0), past = (prop.getProperty('mailDay') || '').split(' '), today = past[0] === day ? Number(past[1]) : 0;
    if (burst >= BURST_MAX || today >= DAY_MAX || MailApp.getRemainingDailyQuota() < 1) return { ok: false, why: 'many' };
    cache.put(one, '1', 300);
    cache.put('burst', String(burst + 1), 600);
    prop.setProperty('mailDay', day + ' ' + (today + 1));
  } finally { lock.releaseLock(); }
  try {
    MailApp.sendEmail({
      to: to,
      subject: '[26-2 UX Design 과제 전시] ' + author + ' 님 작품의 테스트 결과',
      body: '안녕하세요.\n\n' + author + ' 님 작품에 지금까지 쌓인 테스트 결과 ' + rows.length + '줄을 엑셀 파일로 첨부했어요.\n\n전시 사이트에서 이 주소를 입력해서 보내는 메일이에요. 직접 요청하지 않았다면 무시하셔도 돼요.\n\n26-2 UX Design 과제 전시',
      name: '26-2 UX Design 과제 전시',
      attachments: [toXlsx_(author, rows)]
    });
  } catch (x) { cache.remove(one); throw x; }
  return { ok: true, mailed: true };
}

/** 탭이 어떻게 나뉘어 있든 '만든 사람'이 같은 줄을 모두 모은다 */
function rowsOf_(author) {
  var out = [], seen = {};
  SpreadsheetApp.getActiveSpreadsheet().getSheets().forEach(function (sh) {
    if (!sh.getLastRow()) return;
    sh.getDataRange().getDisplayValues().forEach(function (r) {
      if (r[3] !== author || r[0] === HEAD14[0]) return;
      var row = HEAD14.map(function (_, i) { return r[i] === undefined ? '' : r[i]; }), k = JSON.stringify(row);
      if (!seen[k]) { seen[k] = 1; out.push(row); }
    });
  });
  return out.sort(function (a, b) { return a[1] < b[1] ? -1 : a[1] > b[1] ? 1 : 0; });
}

function toXlsx_(author, rows) {
  var name = author + ' 테스트 결과', ss = SpreadsheetApp.create(name), id = ss.getId();
  try {
    var sh = ss.getSheets()[0].setName('테스트 결과'), num = { 5: 1, 8: 1, 9: 1, 10: 1, 11: 1, 12: 1, 13: 1 };
    var body = rows.map(function (r) {
      return r.map(function (v, i) {
        if (num[i] && v !== '' && !isNaN(Number(v))) return Number(v);
        return /^[=+\-@]/.test(v) ? "'" + v : v;
      });
    });
    sh.getRange(1, 1, body.length + 1, HEAD14.length).setValues([HEAD14].concat(body));
    sh.getRange(1, 1, 1, HEAD14.length).setFontWeight('bold');
    sh.setFrozenRows(1);
    SpreadsheetApp.flush();
    var x = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + id + '/export?format=xlsx', { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } });
    return x.getBlob().setName(name + '.xlsx');
  } finally { DriveApp.getFileById(id).setTrashed(true); }
}

/** 처음 한 번 편집기에서 직접 실행해서 권한을 허용한다. 실행한 사람의 메일로 시험 파일이 간다 */
function testMail() {
  var me = Session.getEffectiveUser().getEmail();
  console.log(me, sendResult_(me, '시험', [HEAD14.map(function (h, i) { return i === 3 ? '시험' : ''; })]));
}
