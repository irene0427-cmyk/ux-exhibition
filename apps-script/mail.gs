/**
 * 테스트 결과를 만든 학생의 메일로 보내기
 * 전시 사이트 설명 페이지의 '테스트 결과 다운받기'가 보낸 학번을 확인하고,
 * 그 학생 작품의 기록만 엑셀로 만들어 등록된 메일로 보낸다.
 *
 * 학생명단은 이 시트에 '학생명단' 탭으로 둔다 (첫 줄: 이름, 학번, 메일).
 * 학번은 개인정보라 사이트 코드와 GitHub에는 적지 않는다.
 */
var ROSTER = '학생명단';
/* 기록 시트를 학생과 함께 본다면 명단은 다른 비공개 시트에 두고 그 시트 ID를 적는다. 비우면 이 시트에서 찾는다 */
var ROSTER_SHEET_ID = '';
var HEAD14 = ['기록 번호', '시각', '작품', '만든 사람', '구분', '단계', '내용', '결과', '걸린 시간(초)', '누른 횟수', '앱 전환 횟수', '정확도(%)', '점수', '만점'];

/** 기존 doPost 맨 위에서 부른다. 메일 요청이면 답을 돌려주고, 기록이면 null을 돌려줘서 원래 하던 저장을 계속한다 */
function mailRequest(e) {
  var d;
  try { d = JSON.parse(e.postData.contents); } catch (x) { return null; }
  if (!d || !d.mail) return null;
  var r;
  try { r = sendResult_(String(d.mail.id || ''), String(d.mail.author || '')); }
  catch (x) { console.error(x); r = { ok: false, why: 'error' }; }
  return ContentService.createTextOutput(JSON.stringify(r)).setMimeType(ContentService.MimeType.JSON);
}

function sendResult_(id, author) {
  var cache = CacheService.getScriptCache(), miss = Number(cache.get('miss') || 0);
  if (miss >= 30) return { ok: false, why: 'many' };               // 학번을 마구 넣어 보는 것을 막음
  var me = findStudent_(id, author);
  if (!me) { cache.put('miss', String(miss + 1), 600); return { ok: false, why: 'who' }; }
  if (!/^[^@\s]+@[^@\s]+$/.test(me.mail)) return { ok: false, why: 'error' };
  if (cache.get('sent' + id)) return { ok: false, why: 'soon' };   // 같은 사람에게는 5분에 한 번
  var rows = rowsOf_(author);
  if (!rows.length) return { ok: false, why: 'none' };
  cache.put('sent' + id, '1', 300);
  try {
    MailApp.sendEmail({
      to: me.mail,
      subject: '[26-2 UX Design 과제 전시] ' + author + ' 님 작품의 테스트 결과',
      body: author + ' 님, 안녕하세요.\n\n지금까지 쌓인 테스트 결과 ' + rows.length + '줄을 엑셀 파일로 첨부했어요.\n\n직접 요청하지 않았다면 이 메일은 무시하셔도 돼요.\n\n26-2 UX Design 과제 전시',
      name: '26-2 UX Design 과제 전시',
      attachments: [toXlsx_(author, rows)]
    });
  } catch (x) { cache.remove('sent' + id); throw x; }
  return { ok: true, mailed: true, to: hide_(me.mail) };
}

function findStudent_(id, author) {
  if (!/^\d{8}$/.test(id)) return null;
  var ss = ROSTER_SHEET_ID ? SpreadsheetApp.openById(ROSTER_SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(ROSTER);
  if (!sh) throw new Error("'" + ROSTER + "' 탭이 없어요");
  var v = sh.getDataRange().getDisplayValues();
  for (var i = 1; i < v.length; i++)
    if (v[i][0].trim() === author && v[i][1].trim() === id) return { mail: String(v[i][2] || '').trim() };
  return null;
}

/** 탭이 어떻게 나뉘어 있든 '만든 사람'이 같은 줄을 모두 모은다 */
function rowsOf_(author) {
  var out = [], seen = {};
  SpreadsheetApp.getActiveSpreadsheet().getSheets().forEach(function (sh) {
    if (sh.getName() === ROSTER || !sh.getLastRow()) return;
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

/** 2230****@school.ac.kr 처럼 가려서 화면에 보여 줌 */
function hide_(m) { var p = m.split('@'), a = p[0]; return a.slice(0, Math.min(4, Math.ceil(a.length / 2))) + '****@' + p[1]; }

/** 처음 한 번 편집기에서 직접 실행해서 권한을 허용한다. 학생명단 첫 번째 학생에게 실제로 메일이 가니, 첫 줄을 본인으로 두고 실행한다 */
function testMail() {
  var ss = ROSTER_SHEET_ID ? SpreadsheetApp.openById(ROSTER_SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  var v = ss.getSheetByName(ROSTER).getDataRange().getDisplayValues()[1];
  console.log(sendResult_(v[1].trim(), v[0].trim()));
}
