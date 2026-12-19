/**
 * 손해평가사 상담 신청 → 디비센스 DB수신URL 전송 + 구글 시트 기록
 * 시트에는 연락처 뒷자리 4개만 남기고, 실명·전체 번호는 저장하지 않습니다.
 */

var CONFIG = {
  RECEIVE_URL: 'https://dbsense.kr/l/cpa/receive.php',
  CID: 'm8r8qgccna',        // 디비센스 내캠페인 6번 손해평가사 자격증
  PID: '0123',              // 디비센스 확인 후 수정 (직접 연동 시 넣을 값)
  SHEET_NAME: '신청내역',
  ALERT_EMAIL: ''           // 접수 알림 메일 받을 주소 (비우면 메일 안 보냄)
};

var HEADERS = ['접수시간', '유입소재', '나이', '성별', '통화시간', '연락처 뒷자리', '테스트', '전송결과', '디비센스 응답'];

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var d = JSON.parse(e.postData.contents || '{}');
    var err = check_(d);
    if (err) return out_({ ok: false, msg: err });

    var params = {
      pid: CONFIG.PID,
      cid: CONFIG.CID,
      ip: d.ip || '',
      referer: d.referer || '',
      agent: d.agent || '',
      name: d.name,
      sex: d.sex,
      age: d.age,
      tel: d.tel,
      wish_time: d.wish_time
    };
    var url = CONFIG.RECEIVE_URL + '?' + Object.keys(params).map(function (k) {
      return encodeURIComponent(k) + '=' + encodeURIComponent(params[k]);
    }).join('&');

    var code = 0, body = '';
    try {
      var res = UrlFetchApp.fetch(url, { method: 'get', muteHttpExceptions: true, followRedirects: true });
      code = res.getResponseCode();
      body = res.getContentText().replace(/\s+/g, ' ').slice(0, 200);
    } catch (fe) {
      body = '전송 오류: ' + fe;
    }

    var sheet = sheet_();
    purgeOld_(sheet);
    var isTest = d.name === '테스트' ? 'Y' : '';
    sheet.appendRow([
      new Date(), String(d.src || 'direct'), Number(d.age), d.sex === '남자' ? '남' : '여', d.wish_time,
      "'" + d.tel.slice(-4), isTest, code === 200 ? '전송됨' : '실패(' + code + ')', body
    ]);

    if (CONFIG.ALERT_EMAIL) {
      MailApp.sendEmail(CONFIG.ALERT_EMAIL, '[손해평가사] 새 상담 신청 ' + (code === 200 ? '' : '- 전송 실패 확인 필요'),
        '유입: ' + (d.src || 'direct') + '\n나이: ' + d.age + '\n연락처 뒷자리: ' + d.tel.slice(-4) +
        '\n전송결과: ' + code + '\n응답: ' + body);
    }
    return out_({ ok: code === 200 });
  } catch (ex) {
    return out_({ ok: false, msg: String(ex) });
  } finally {
    lock.releaseLock();
  }
}

// 보관 기간(3개월)이 지난 접수 기록을 지움 — 신청이 들어올 때마다 자동 실행
function purgeOld_(sh) {
  var last = sh.getLastRow();
  if (last < 2) return;
  var limit = new Date(); limit.setDate(limit.getDate() - 90);
  var times = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = times.length - 1; i >= 0; i--) {
    var t = times[i][0];
    if (t instanceof Date && t < limit) sh.deleteRow(i + 2);
  }
}

function doGet(e) {
  // ?feed=1 : 페이지 하단 '실시간 신청 현황'용 — 최근 실제 접수 8건 (이름·연락처 없음, 테스트 제외)
  if (e && e.parameter && e.parameter.feed) {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_NAME);
    var list = [];
    if (sh && sh.getLastRow() > 1) {
      var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 7).getValues();
      for (var i = rows.length - 1; i >= 0 && list.length < 8; i--) {
        var r = rows[i];
        if (!(r[0] instanceof Date) || r[6] === 'Y') continue;
        list.push({
          date: Utilities.formatDate(r[0], 'Asia/Seoul', 'MM월 dd일'),
          age: Math.floor(Number(r[2]) / 10) * 10 + '대',
          sex: r[3] === '남' ? '남성' : (r[3] === '여' ? '여성' : '')
        });
      }
    }
    return out_({ ok: true, list: list });
  }
  return out_({ ok: true, msg: 'running' });
}

function check_(d) {
  if (!d.name || !/^[가-힣a-zA-Z\s]{2,20}$/.test(d.name)) return 'name';
  if (d.sex !== '남자' && d.sex !== '여자') return 'sex';
  var age = parseInt(d.age, 10);
  if (!(age >= 40 && age <= 65)) return 'age';
  if (!/^010-\d{4}-\d{4}$/.test(d.tel || '')) return 'tel';
  if (!d.wish_time) return 'wish_time';
  return '';
}

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(CONFIG.SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#eaf1fc');
    sh.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm');
  }
  return sh;
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
