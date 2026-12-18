/**
 * 바이브코딩 기초 연수 · 진행 현황 수집용 앱스스크립트
 * 구글 시트 → 확장 프로그램 → Apps Script 에 통째로 붙여넣고
 * 배포 → 새 배포 → 웹 앱 (실행: 나, 액세스: 모든 사용자)
 *
 * ▼ 관리자 코드를 바꾸세요. 이 파일을 공개 저장소에 올릴 때는 실제 코드를 지우세요.
 */
const ADMIN_KEY = 'CHANGE_ME';
const SHEET = '진행현황';
const HEAD = ['id', '이름', '학교/교과', '단계(JSON)', '진행률', '캔버스 앱',
  '1차 GitHub', '1차 시각', '2차 Vercel', '2차 시각', '3차 앱스스크립트', '3차 시각', '마지막 저장'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.appendRow(HEAD);
    sh.setFrozenRows(1);
  }
  return sh;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}

// 수강자 페이지에서 체크·과제 제출 때마다 호출 (id 기준으로 한 줄 덮어쓰기)
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const b = JSON.parse(e.postData.contents);
    if (!b.id || !b.name) return out_({ ok: false, error: 'id·이름 없음' });
    const a = (b.a || []).concat([{}, {}, {}]).slice(0, 3);
    const row = [String(b.id).slice(0, 64), String(b.name).slice(0, 30), String(b.school || '').slice(0, 30),
      JSON.stringify(b.steps || {}), Number(b.pct) || 0, String(b.u1 || '').slice(0, 100)];
    a.forEach(x => row.push(String((x && x.url) || '').slice(0, 300), String((x && x.t) || '')));
    row.push(new Date().toISOString());
    const sh = sheet_();
    const ids = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => r[0]) : [];
    const i = ids.indexOf(row[0]);
    if (i >= 0) sh.getRange(i + 2, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);
    return out_({ ok: true });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// 강사용 현황판(#dash)에서 ?key=관리자코드 로 호출
function doGet(e) {
  if (!e.parameter.key || e.parameter.key !== ADMIN_KEY) return out_({ ok: false, error: '관리자 코드가 틀렸습니다' });
  const sh = sheet_();
  const v = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, HEAD.length).getValues() : [];
  const rows = v.map(r => {
    let st = {};
    try { st = JSON.parse(r[3]); } catch (x) {}
    const t = d => (d instanceof Date ? d.toISOString() : String(d || ''));
    return {
      name: r[1], school: r[2], steps: Object.keys(st).map(k => st[k]), pct: r[4], u1: r[5],
      a: [{ url: r[6], t: t(r[7]) }, { url: r[8], t: t(r[9]) }, { url: r[10], t: t(r[11]) }],
      last: t(r[12])
    };
  });
  return out_({ ok: true, rows: rows });
}
