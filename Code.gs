// 강동구 상권 수첩 저장소 (구글 시트용 Apps Script)
// 1) 아래 TOKEN 값을 나만 아는 문구로 바꾸세요. 사이트 설정의 "비밀 문구"와 같아야 합니다.
const TOKEN = '여기에-나만-아는-문구';
const SHEET = 'kv';

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
}
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function rows_() {
  const s = sheet_();
  if (s.getLastRow() === 0) return [];
  return s.getRange(1, 1, s.getLastRow(), 2).getValues();
}
function doGet(e) {
  const p = e.parameter;
  if (p.token !== TOKEN) return out_({ error: 'auth' });
  const v = rows_();
  if (p.action === 'list') {
    const pre = p.prefix || '';
    return out_({ rows: v.filter(r => String(r[0]).indexOf(pre) === 0).map(r => [r[0], r[1]]) });
  }
  if (p.action === 'get') {
    const r = v.find(r => r[0] === p.key);
    return out_({ value: r ? r[1] : null });
  }
  return out_({ error: 'action' });
}
function doPost(e) {
  const b = JSON.parse(e.postData.contents);
  if (b.token !== TOKEN) return out_({ error: 'auth' });
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const s = sheet_();
    const keys = rows_().map(r => r[0]);
    const items = b.action === 'setMany' ? b.items : b.action === 'set' ? [[b.key, b.value]] : [];
    const appends = [];
    items.forEach(([k, val]) => {
      const i = keys.indexOf(k);
      if (i < 0) { appends.push([k, val, new Date()]); keys.push(k); }
      else s.getRange(i + 1, 1, 1, 3).setValues([[k, val, new Date()]]);
    });
    if (appends.length) s.getRange(s.getLastRow() + 1, 1, appends.length, 3).setValues(appends);
    if (b.action === 'delete') {
      const i = keys.indexOf(b.key);
      if (i >= 0) s.deleteRow(i + 1);
    }
    return out_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}
