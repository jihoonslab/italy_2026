/** @OnlyCurrentDoc  — 이 스크립트가 붙은 스프레드시트 하나에만 접근 권한 요청 */

/**
 * 여행준비물 동기화 서버 (Google Apps Script 웹 앱)
 *
 * 설정 방법은 apps-script/README.md 참고.
 * 시트 '준비물' : id | 분류 | 품목 | 비고 | JH | JM   (체크: ''=미체크, o=챙김, x=제외)
 *  - 분류 순서는 시트에서 처음 나오는 순서, 분류 안 품목 순서는 시트 행 순서.
 *  - 시트에서 직접 고쳐도 됩니다(id 칸은 비우지 말 것. 새 행을 직접 넣을 때는 아무 고유한 값).
 *
 * 읽기(GET)는 누구나, 쓰기(POST)는 편집 비밀번호가 맞을 때만.
 */
const EDIT_KEY = 'CHANGE_ME';   // ← 편집 비밀번호로 바꾸세요. (바꾼 값은 GitHub에 올리지 마세요)
const SHEET = '준비물';
const HEAD = ['id', '분류', '품목', '비고', 'JH', 'JM'];
const W = 6;

function sheet_() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(SHEET);
  if (!s) {
    s = ss.insertSheet(SHEET);
    s.getRange('A:F').setNumberFormat('@');           // '12/6', '1' 같은 값이 날짜·숫자로 바뀌지 않도록
    s.getRange(1, 1, 1, W).setValues([HEAD]).setFontWeight('bold');
    s.setFrozenRows(1);
  }
  return s;
}

function read_(s) {
  const n = s.getLastRow();
  if (n < 2) return [];
  return s.getRange(2, 1, n - 1, W).getDisplayValues()
    .map(r => ({ id: r[0], c: r[1], i: r[2], n: r[3], h: ck_(r[4]), m: ck_(r[5]) }))
    .filter(x => x.id && x.c && x.i);
}

function ck_(v) { return v === 'o' || v === 'x' ? v : ''; }
function txt_(v) { v = String(v == null ? '' : v).trim().slice(0, 200); return /^[=+@]/.test(v) ? "'" + v : v; }
function row_(s, id) {
  const n = s.getLastRow();
  if (n < 2) return 0;
  const i = s.getRange(2, 1, n - 1, 1).getDisplayValues().findIndex(r => r[0] === id);
  return i < 0 ? 0 : i + 2;
}
const VERSION = 2;   // 2 = batch(여러 변경 한 번에) 지원
function out_(o) { o.v = VERSION; return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doGet() { return out_({ ok: true, items: read_(sheet_()) }); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const b = JSON.parse(e.postData.contents);
    if (EDIT_KEY === 'CHANGE_ME') return out_({ ok: false, error: 'setkey' });
    if (b.key !== EDIT_KEY) return out_({ ok: false, error: 'auth' });
    const s = sheet_();
    if (b.op === 'batch') {           // 여러 변경을 한 번에 (동기화 버튼)
      for (const o of b.ops || []) { const err = apply_(s, o); if (err) return out_({ ok: false, error: err }); }
    } else {
      const err = apply_(s, b); if (err) return out_({ ok: false, error: err });
    }
    return out_({ ok: true, items: read_(s) });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/* 변경 1건 적용 · 문제 있으면 오류 문자열 반환 */
function apply_(s, b) {
    let r, v;
    switch (b.op) {
      case 'ping': break;
      case 'seed':   // 시트가 비어 있을 때만 초기 목록 올리기
        if (!read_(s).length && b.items && b.items.length)
          s.getRange(2, 1, b.items.length, W).setNumberFormat('@')
            .setValues(b.items.map(x => [txt_(x.id), txt_(x.c), txt_(x.i), txt_(x.n), ck_(x.h), ck_(x.m)]));
        break;
      case 'set':
        if ((r = row_(s, b.id)) && (b.who === 'h' || b.who === 'm')) s.getRange(r, b.who === 'h' ? 5 : 6).setValue(ck_(b.s));
        break;
      case 'add':
        // after(id) 행 바로 아래에 삽입, 없으면 맨 끝
        r = b.after ? row_(s, b.after) : 0;
        if (r) s.insertRowAfter(r); r = r ? r + 1 : s.getLastRow() + 1;
        s.getRange(r, 1, 1, W).setNumberFormat('@').setValues([[txt_(b.item.id), txt_(b.item.c), txt_(b.item.i), txt_(b.item.n), '', '']]);
        break;
      case 'edit':
        if ((r = row_(s, b.id))) s.getRange(r, 2, 1, 3).setValues([[txt_(b.c), txt_(b.i), txt_(b.n)]]);
        break;
      case 'del':
        if ((r = row_(s, b.id))) s.deleteRow(r);
        break;
      case 'renameCat':
        v = s.getDataRange().getDisplayValues();
        for (r = 1; r < v.length; r++) if (v[r][1] === b.from) s.getRange(r + 1, 2).setValue(txt_(b.to));
        break;
      case 'delCat':
        v = s.getDataRange().getDisplayValues();
        for (r = v.length - 1; r >= 1; r--) if (v[r][1] === b.c) s.deleteRow(r + 1);
        break;
      case 'reset':
        if (s.getLastRow() > 1) s.getRange(2, 5, s.getLastRow() - 1, 2).clearContent();
        break;
      default:
        return 'op';
    }
    return '';
}
