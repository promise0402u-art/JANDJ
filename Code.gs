/**
 * JNJ 상담 신청 - 구글 시트 연동 (Google Apps Script)
 * 사용법은 SETUP.md 를 참고하세요.
 *
 * 관리자 비밀번호는 코드에 적지 말고
 * [프로젝트 설정 → 스크립트 속성] 에 ADMIN_PASSWORD 로 저장하세요.
 */

var SHEET_NAME = '상담신청';
var HEADERS = ['접수일시', 'ID', '이름', '연락처', '휴대폰종류', '희망모델', '통신사', '가입유형', '문의내용', '상태', '메모'];
var STATUSES = ['신규', '연락완료', '개통완료', '보류'];

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#0f1b33').setFontColor('#ffffff');
    sh.setColumnWidth(9, 320);
  }
  return sh;
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// 수식 주입 방지: = + - @ 로 시작하는 값은 앞에 ' 를 붙여 텍스트로 저장
function clean_(v, max) {
  var s = String(v == null ? '' : v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').trim();
  if (s.length > max) s = s.substring(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function checkPassword_(pw) {
  var saved = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
  if (!saved) return { ok: false, error: '관리자 비밀번호가 설정되지 않았습니다. (스크립트 속성 ADMIN_PASSWORD)' };
  if (String(pw || '') !== saved) {
    Utilities.sleep(800); // 무차별 대입 완화
    return { ok: false, error: '비밀번호가 올바르지 않습니다.' };
  }
  return { ok: true };
}

function findRow_(sh, id) {
  var last = sh.getLastRow();
  if (last < 2) return -1;
  var ids = sh.getRange(2, 2, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) return i + 2;
  }
  return -1;
}

function doGet() {
  return out_({ ok: true, message: 'JNJ API is running' });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var req = JSON.parse(e.postData.contents);
    var action = req.action;

    // 고객 상담 접수
    if (action === 'submit') {
      if (req.website) return out_({ ok: true }); // 스팸 봇(허니팟)은 조용히 무시
      if (req.agree !== true) return out_({ ok: false, error: '개인정보 수집 동의가 필요합니다.' });

      var name = clean_(req.name, 30);
      var phone = clean_(req.phone, 20);
      if (!name) return out_({ ok: false, error: '이름을 입력해 주세요.' });
      if (!/^01[0-9]-?\d{3,4}-?\d{4}$/.test(phone)) return out_({ ok: false, error: '연락처를 올바르게 입력해 주세요.' });

      var sh = getSheet_();
      var time = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
      var id = Utilities.getUuid();
      var rowData = [time, id, name, phone, clean_(req.kind, 20), clean_(req.model, 40),
                     clean_(req.carrier, 20), clean_(req.join, 20), clean_(req.memo, 1000), '신규', ''];
      var row = sh.getLastRow() + 1;
      sh.getRange(row, 1, 1, HEADERS.length).setNumberFormat('@').setValues([rowData]);
      return out_({ ok: true });
    }

    // ---- 이하 관리자 전용 ----
    var auth = checkPassword_(req.password);
    if (!auth.ok) return out_(auth);
    var sheet = getSheet_();

    if (action === 'list') {
      var last = sheet.getLastRow();
      var rows = [];
      if (last >= 2) {
        var values = sheet.getRange(2, 1, last - 1, HEADERS.length).getDisplayValues();
        for (var i = values.length - 1; i >= 0; i--) { // 최신순
          var v = values[i];
          rows.push({ time: v[0], id: v[1], name: v[2], phone: v[3], kind: v[4], model: v[5],
                      carrier: v[6], join: v[7], memoCustomer: v[8], status: v[9] || '신규', note: v[10] });
        }
      }
      return out_({ ok: true, rows: rows });
    }

    if (action === 'update') {
      var r = findRow_(sheet, req.id);
      if (r < 0) return out_({ ok: false, error: '해당 건을 찾을 수 없습니다.' });
      var status = STATUSES.indexOf(req.status) >= 0 ? req.status : '신규';
      sheet.getRange(r, 10, 1, 2).setNumberFormat('@').setValues([[status, clean_(req.note, 1000)]]);
      return out_({ ok: true });
    }

    if (action === 'delete') {
      var d = findRow_(sheet, req.id);
      if (d < 0) return out_({ ok: false, error: '해당 건을 찾을 수 없습니다.' });
      sheet.deleteRow(d);
      return out_({ ok: true });
    }

    return out_({ ok: false, error: '알 수 없는 요청입니다.' });
  } catch (err) {
    return out_({ ok: false, error: '서버 오류: ' + err.message });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}
