/**
 * 1월 밴드 워크샵 투표 — 구글 시트 저장용 Apps Script
 *
 * 1) 구글 시트를 새로 만들고 [확장 프로그램] > [Apps Script] 를 엽니다.
 * 2) 이 파일 내용을 Code.gs 에 붙여 넣고 저장합니다.
 * 3) [프로젝트 설정(톱니바퀴)] > [스크립트 속성] 에
 *    ADMIN_PASSWORD = (관리자 비밀번호) 를 추가합니다.
 * 4) [배포] > [새 배포] > 유형 "웹 앱"
 *    - 다음 사용자로 실행: 나
 *    - 액세스 권한: 모든 사용자
 *    배포 후 나오는 웹 앱 URL(…/exec)을 config.js 의 VOTE_API_URL 에 넣습니다.
 *
 * 날짜는 중복 선택 가능 — 시트의 "날짜" 칸에 "1월 6일 (수), 1월 13일 (수)" 처럼 쉼표로 저장됩니다.
 *
 * 공개 요청(summary)은 선택지별 득표 수만 돌려주고,
 * 이름·의견이 담긴 명단(admin)은 비밀번호가 맞을 때만 돌려줍니다.
 */

const VERSION = 3; // 2: 날짜 중복 선택, 3: 관리자 삭제
const SHEET_NAME = '투표';
const HEADER = ['이름', '날짜', '장소', '기타 의견', '처음 제출', '마지막 제출', '수정 횟수'];

const DATES = { '2027-01-06': '1월 6일 (수)', '2027-01-13': '1월 13일 (수)' };
const VENUES = { greenharmony: '그린하모니', artpie: '아트파이 라이브하우스', azit: '스튜디오 아지트' };

function doGet() {
  return json_(summary_(readRecords_()));
}

function doPost(e) {
  let p;
  try {
    p = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (err) {
    return json_({ ok: false, error: '잘못된 요청입니다.' });
  }

  if (p.action === 'summary') return json_(summary_(readRecords_()));
  if (p.action === 'vote') return json_(vote_(p));
  if (p.action === 'admin') return json_(admin_(p));
  if (p.action === 'delete') return json_(delete_(p));
  return json_({ ok: false, error: '알 수 없는 요청입니다.' });
}

function vote_(p) {
  const name = String(p.name || '').trim();
  const comment = String(p.comment || '').trim();
  if (!name) return { ok: false, error: '이름을 입력해 주세요.' };
  if (name.length > 30) return { ok: false, error: '이름은 30자 이내로 입력해 주세요.' };
  // 날짜 중복 선택 (예전 페이지가 보내는 단일 date 도 받아 줌)
  let dates = Array.isArray(p.dates) && p.dates.length ? p.dates : (p.date ? [p.date] : []);
  dates = Object.keys(DATES).filter(function (id) { return dates.indexOf(id) >= 0; });
  if (!dates.length) return { ok: false, error: '가능한 날짜를 하나 이상 골라 주세요.' };
  const dateText = dates.map(function (id) { return DATES[id]; }).join(', ');
  if (!VENUES[p.venue]) return { ok: false, error: '장소를 골라 주세요.' };
  if (comment.length > 1000) return { ok: false, error: '의견은 1000자 이내로 입력해 주세요.' };

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = sheet_();
    const values = sh.getDataRange().getValues();
    const key = norm_(name);
    const now = new Date();
    let rowIndex = -1;
    for (let i = 1; i < values.length; i++) {
      if (norm_(values[i][0]) === key) { rowIndex = i; break; }
    }
    if (rowIndex > 0) {
      const old = values[rowIndex];
      sh.getRange(rowIndex + 1, 1, 1, HEADER.length).setValues([[
        safe_(name), dateText, VENUES[p.venue], safe_(comment), old[4], now, (Number(old[6]) || 0) + 1,
      ]]);
    } else {
      sh.appendRow([safe_(name), dateText, VENUES[p.venue], safe_(comment), now, now, 0]);
    }
    SpreadsheetApp.flush();
    return { ok: true, updated: rowIndex > 0, summary: summary_(readRecords_()) };
  } finally {
    lock.releaseLock();
  }
}

function checkAdmin_(p) {
  const pw = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
  if (!pw) return { ok: false, error: '스크립트 속성에 ADMIN_PASSWORD 가 설정되지 않았습니다.' };
  if (String(p.password || '') !== pw) {
    Utilities.sleep(800); // 비밀번호 대입 속도 늦추기
    return { ok: false, error: 'unauthorized' };
  }
  return null;
}

function admin_(p) {
  const denied = checkAdmin_(p);
  if (denied) return denied;
  return { ok: true, records: readRecords_() };
}

// 관리자 전용: 이름이 일치하는 투표 한 줄을 시트에서 삭제
function delete_(p) {
  const denied = checkAdmin_(p);
  if (denied) return denied;
  const key = norm_(p.name);
  if (!key) return { ok: false, error: '삭제할 이름이 없습니다.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = sheet_();
    const values = sh.getDataRange().getValues();
    for (let i = values.length - 1; i >= 1; i--) {
      if (norm_(values[i][0]) === key) {
        sh.deleteRow(i + 1);
        SpreadsheetApp.flush();
        return { ok: true, deleted: true, records: readRecords_() };
      }
    }
    return { ok: false, error: '해당 이름의 투표를 찾지 못했습니다.' };
  } finally {
    lock.releaseLock();
  }
}

function summary_(records) {
  const dates = {}, venues = {};
  Object.keys(DATES).forEach(function (k) { dates[k] = 0; });
  Object.keys(VENUES).forEach(function (k) { venues[k] = 0; });
  records.forEach(function (r) {
    r.dates.forEach(function (d) { if (d in dates) dates[d]++; });
    if (r.venue in venues) venues[r.venue]++;
  });
  return { ok: true, v: VERSION, total: records.length, dates: dates, venues: venues };
}

function readRecords_() {
  const values = sheet_().getDataRange().getValues();
  const dateId = invert_(DATES), venueId = invert_(VENUES);
  const out = [];
  for (let i = 1; i < values.length; i++) {
    const v = values[i];
    if (!String(v[0]).trim()) continue;
    out.push({
      name: String(v[0]),
      dates: String(v[1] || '').split(/\s*,\s*/).filter(String).map(function (t) { return dateId[t] || t; }),
      venue: venueId[v[2]] || String(v[2]),
      comment: String(v[3] || ''),
      createdAt: iso_(v[4]),
      updatedAt: iso_(v[5]),
      edits: Number(v[6]) || 0,
    });
  }
  return out;
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADER);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADER.length).setFontWeight('bold');
  }
  return sh;
}

function norm_(s) { return String(s || '').replace(/\s+/g, '').toLowerCase(); }
// 수식으로 해석될 수 있는 입력(=, +, -, @ 로 시작)은 글자로만 저장
function safe_(s) { return /^[=+\-@]/.test(s) ? "'" + s : s; }
function invert_(o) { const r = {}; Object.keys(o).forEach(function (k) { r[o[k]] = k; }); return r; }
function iso_(v) { return v instanceof Date ? v.toISOString() : String(v || ''); }
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
