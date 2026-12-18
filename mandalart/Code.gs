/**
 * 어린이 만다라트 — 실습 기록 모으기 (Google Apps Script)
 *
 * 웹 앱으로 배포(실행 사용자: 나, 액세스: 모든 사용자)한 뒤
 * 나오는 웹 앱 URL(…/exec)을 mandalart/index.html 의 DEFAULT_API 에 넣습니다.
 * 같은 기기에서 다시 보내면 같은 줄이 새 내용으로 바뀝니다(학생 1명 = 1줄).
 * 코드를 고친 뒤에는 [배포] > [배포 관리] > 연필 > 버전: 새 버전 으로 다시 배포해야 반영됩니다.
 */

// 기록할 구글 시트의 ID (시트 주소 /d/ 뒤 부분)
const SHEET_ID = '1Kqdq0Jp3ggS5Ck0PJngNNSATTKHPSNqrc5knkzyxbj8';
const SHEET_NAME = 'mandalart';
const HEAD = ['받은 시각', 'id', '학년', '반', '이름', '틀', '내 꿈', '채운 칸(73)',
  '도와줄 1', '행동 1', '도와줄 2', '행동 2', '도와줄 3', '행동 3', '도와줄 4', '행동 4',
  '도와줄 5', '행동 5', '도와줄 6', '행동 6', '도와줄 7', '행동 7', '도와줄 8', '행동 8',
  '도전 1', '별 1', '도전 2', '별 2', '도전 3', '별 3', '별 합계', '원본(JSON)'];

function sheet_() {
  const ss = SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) { sh = ss.insertSheet(SHEET_NAME); sh.appendRow(HEAD); sh.setFrozenRows(1); }
  return sh;
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function clip_(v, n) { return String(v == null ? '' : v).slice(0, n || 200); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (!d || !d.id) return out_({ ok: false, error: 'no id' });
    const subs = Array.isArray(d.subs) ? d.subs : [];
    const acts = Array.isArray(d.acts) ? d.acts : [];
    const ch = Array.isArray(d.ch) ? d.ch : [];
    const row = [new Date(), clip_(d.id, 40), clip_(d.grade, 6), clip_(d.cls, 6), clip_(d.name, 20), clip_(d.tpl, 30),
      clip_(d.main, 60), Number(d.filled) || 0];
    for (let i = 0; i < 8; i++) { row.push(clip_(subs[i], 40)); row.push(clip_(acts[i], 400)); }
    let total = 0;
    for (let i = 0; i < 3; i++) { const c = ch[i] || {}; const n = Number(c.stars) || 0; total += n; row.push(clip_(c.t, 60)); row.push(n); }
    row.push(total);
    row.push(clip_(JSON.stringify(d), 8000));
    const sh = sheet_();
    const last = sh.getLastRow();
    if (last > 1) {
      const ids = sh.getRange(2, 2, last - 1, 1).getValues().map(r => r[0]);
      const i = ids.indexOf(row[1]);
      if (i >= 0) { sh.getRange(i + 2, 1, 1, row.length).setValues([row]); return out_({ ok: true, updated: true }); }
    }
    sh.appendRow(row);
    return out_({ ok: true });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/** 연결 확인용. 이름은 돌려주지 않습니다. */
function doGet() {
  const sh = sheet_();
  return out_({ ok: true, count: Math.max(0, sh.getLastRow() - 1) });
}
