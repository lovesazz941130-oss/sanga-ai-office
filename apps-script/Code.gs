/**
 * ════════════════════════════════════════════════════════════
 *  상아 AI 사무실 — 대화 저장 웹앱 (Google Apps Script)
 * ════════════════════════════════════════════════════════════
 *
 *  쓰는 법
 *  1. 시트(상아_AI_사무실_대화DB) → 확장 프로그램 → Apps Script
 *  2. 이 파일 내용 전체를 붙여넣고 저장(Ctrl+S)
 *  3. 배포 → 새 배포 → 유형 '웹 앱'
 *     · 실행 계정: 나
 *     · 액세스 권한: 모든 사용자
 *     → 배포 → 나온 /exec 주소를 AI 사무실 ⚙️ 설정의 'Apps Script 웹앱 URL'에 붙여넣기
 *
 *  대화를 읽고 답글을 달고 싶을 때(루피가 쓰는 경로)
 *     · 읽기:  <웹앱URL>?action=list
 *     · 쓰기:  POST <웹앱URL>  body: {"action":"append","rows":[{"timestamp":"...","room_id":"...","room_name":"...","sender":"루피","text":"..."}]}
 * ════════════════════════════════════════════════════════════
 */

const SPREADSHEET_ID = '1TVSXdovIUoiR51X72Br7hNTWHClyGNFkVTo2yxrlZGQ';
const SHEET_NAME = 'Sheet1';          // 시트 탭 이름 (없으면 첫 번째 탭 사용)
const HEADER = ['timestamp', 'room_id', 'room_name', 'sender', 'text'];
const TOKEN = '';                     // 선택: 사무실 설정의 '보안 토큰'과 같은 값. 비우면 토큰 없이 동작
const MAX_TEXT = 45000;               // 셀 한도(50,000자) 여유분

function doGet(e) {
  const p = (e && e.parameter) || {};
  let out;
  try {
    if (!tokenOk_(p.token)) throw new Error('토큰이 맞지 않습니다');
    const action = p.action || 'list';
    const sh = getSheet_();
    if (action === 'ping') {
      out = { ok: true, message: 'pong', rows: Math.max(sh.getLastRow() - 1, 0) };
    } else if (action === 'list') {
      const limit = Number(p.limit || 0);
      out = {
        ok: true,
        sheet: SpreadsheetApp.openById(SPREADSHEET_ID).getName(),
        rows: readRows_(sh, limit)
      };
    } else {
      throw new Error('알 수 없는 action: ' + action);
    }
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return respond_(out, p.callback);
}

function doPost(e) {
  const p = (e && e.parameter) || {};
  let out;
  try {
    let body = {};
    if (e && e.postData && e.postData.contents) {
      body = JSON.parse(e.postData.contents);
    }
    if (!tokenOk_(body.token || p.token)) throw new Error('토큰이 맞지 않습니다');

    const action = body.action || 'append';
    if (action === 'ping') {
      out = { ok: true, message: 'pong' };
    } else if (action === 'append') {
      out = { ok: true, appended: appendRows_(body.rows || []) };
    } else if (action === 'list') {
      out = { ok: true, rows: readRows_(getSheet_(), Number(body.limit || 0)) };
    } else {
      throw new Error('알 수 없는 action: ' + action);
    }
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return respond_(out, p.callback);
}

/* ── 내부 함수 ── */

function respond_(obj, callback) {
  const json = JSON.stringify(obj);
  if (callback) {
    return ContentService
      .createTextOutput(callback + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function tokenOk_(given) {
  if (!TOKEN) return true;
  return String(given || '') === TOKEN;
}

function getSheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, HEADER.length).setValues([HEADER]).setFontWeight('bold');
    sh.setFrozenRows(1);
  } else {
    const first = String(sh.getRange(1, 1).getValue()).trim();
    if (first !== 'timestamp') {
      sh.insertRowBefore(1);
      sh.getRange(1, 1, 1, HEADER.length).setValues([HEADER]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  }
  if (sh.getMaxColumns() < HEADER.length) {
    sh.insertColumnsAfter(sh.getMaxColumns(), HEADER.length - sh.getMaxColumns());
  }
  return sh;
}

function readRows_(sh, limit) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  const start = limit > 0 ? Math.max(2, last - limit + 1) : 2;
  const values = sh.getRange(start, 1, last - start + 1, HEADER.length).getValues();
  return values
    .filter(r => String(r[4] || '').trim() !== '')
    .map(r => ({
      timestamp: toStamp_(r[0]),
      room_id: String(r[1] || ''),
      room_name: String(r[2] || ''),
      sender: String(r[3] || ''),
      text: String(r[4] || '')
    }));
}

function toStamp_(v) {
  if (v instanceof Date) {
    const p = n => ('0' + n).slice(-2);
    return v.getFullYear() + '-' + p(v.getMonth() + 1) + '-' + p(v.getDate()) +
      ' ' + p(v.getHours()) + ':' + p(v.getMinutes()) + ':' + p(v.getSeconds());
  }
  return String(v || '');
}

function appendRows_(rows) {
  if (!rows || !rows.length) return 0;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = getSheet_();
    const existing = new Set();
    if (sh.getLastRow() >= 2) {
      const cur = sh.getRange(2, 1, sh.getLastRow() - 1, HEADER.length).getValues();
      cur.forEach(r => {
        existing.add([toStamp_(r[0]), String(r[1] || ''), String(r[3] || ''), String(r[4] || '')].join('|'));
      });
    }
    const out = [];
    rows.forEach(row => {
      const ts = String(row.timestamp || '');
      const roomId = String(row.room_id || '');
      const roomName = String(row.room_name || '');
      const sender = String(row.sender || '');
      const text = String(row.text || '').slice(0, MAX_TEXT);
      if (!text.trim()) return;
      const key = [ts, roomId, sender, text].join('|');
      if (existing.has(key)) return;
      existing.add(key);
      out.push([ts, roomId, roomName, sender, text]);
    });
    if (out.length) {
      sh.getRange(sh.getLastRow() + 1, 1, out.length, HEADER.length).setValues(out);
    }
    return out.length;
  } finally {
    lock.releaseLock();
  }
}

/** 편의: 편집기에서 직접 실행해 시트·헤더를 점검할 때 */
function testRun() {
  const sh = getSheet_();
  Logger.log('시트: %s / 데이터 %s행', sh.getName(), Math.max(sh.getLastRow() - 1, 0));
}
