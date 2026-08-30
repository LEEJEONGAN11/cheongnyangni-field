/**
 * 청량리역 요진 와이시티 — 호실 AS·유지보수 요청 관리 시스템
 * Google Apps Script 백엔드 (Code.gs)
 *
 * 이 파일을 그대로 Apps Script 편집기에 붙여넣고 배포하면 됩니다.
 * 자세한 설치 방법은 함께 받은 "설치_가이드.md"를 참고하세요.
 */

// ============================================================
// 0. 설정
// ============================================================

var ISSUE_SHEET_NAME = '이슈';
var COMPANY_SHEET_NAME = '업체';
var CATEGORY_SHEET_NAME = '카테고리';
var PHOTO_FOLDER_NAME = 'AS시스템_사진';
var CACHE_SECONDS = 25;   // 목록 조회 캐시 (초). 등록·수정하면 즉시 지워집니다.

// 코드 버전. 이 숫자가 올라가면 시트 열 제목을 자동으로 맞춰줍니다.
// (setupSheets 를 손으로 실행하지 않아도 됩니다)
var SCHEMA_VERSION = 4;

var ISSUE_HEADERS = [
  'issue_id', '등록일시', '동', '호수', '카테고리', '문제설명', '요청사진',
  '우선순위', '담당업체', '담당업체연락처', '지시사항', '희망완료일',
  '상태', '완료사진', '업체메모', '확인자', '확인일', '반려사유', '반려횟수', '위치',
  '취소사유', '수정이력'
];

var COMPANY_HEADERS = ['업체명', 'PIN', '연락처', '공종'];
var CATEGORY_HEADERS = ['카테고리', '분류'];

// 처음 만들 때 넣어드리는 기본 카테고리입니다.
// 시트에서 자유롭게 추가·수정·삭제하시면 화면에 바로 반영됩니다.
var DEFAULT_CATEGORIES = [
  ['형틀', '골조'], ['철근', '골조'], ['콘크리트 타설', '골조'], ['해체·정리', '골조'],
  ['조적', '마감'], ['미장', '마감'], ['방수', '마감'], ['타일', '마감'],
  ['도장', '마감'], ['도배', '마감'], ['바닥재', '마감'], ['창호·유리', '마감'],
  ['목공·가구', '마감'], ['설비·배관', '설비'], ['누수', '설비'], ['전기', '설비'],
  ['소방', '설비'], ['통신', '설비'], ['청소', '기타'], ['자재정리', '기타'], ['기타', '기타']
];

var STATUS = {
  REGISTERED: '등록됨',
  IN_PROGRESS: '진행중',
  PENDING_CONFIRM: '완료확인대기',
  DONE: '완료',
  REJECTED: '반려',
  CANCELLED: '취소됨'
};

// 상태별로 고칠 수 있는 항목.
// 업체가 이미 작업 중인데 호수가 바뀌면 곤란하므로 단계마다 범위를 좁힙니다.
var EDITABLE = {
  '등록됨': ['동', '호수', '카테고리', '문제설명', '우선순위', '희망완료일',
            '지시사항', '위치', '담당업체', '담당업체연락처'],
  '진행중': ['카테고리', '문제설명', '우선순위', '희망완료일', '지시사항', '위치',
            '담당업체', '담당업체연락처'],
  '완료확인대기': ['우선순위', '희망완료일', '지시사항'],
  '완료': [],
  '취소됨': []
};

// ============================================================
// 1. 최초 설정용 — Apps Script 편집기에서 이 함수를 한 번 실행하세요
// ============================================================

function setupSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var issueSheet = ss.getSheetByName(ISSUE_SHEET_NAME);
  if (!issueSheet) {
    issueSheet = ss.insertSheet(ISSUE_SHEET_NAME);
  }
  if (issueSheet.getLastRow() === 0) {
    issueSheet.appendRow(ISSUE_HEADERS);
    issueSheet.setFrozenRows(1);
  } else {
    // 이미 쓰던 시트라면 새로 늘어난 열의 제목만 채워 넣습니다 (기존 데이터는 그대로).
    var head = issueSheet.getRange(1, 1, 1, ISSUE_HEADERS.length).getValues()[0];
    var added = [];
    for (var c = 0; c < ISSUE_HEADERS.length; c++) {
      if (String(head[c] || '').trim() !== ISSUE_HEADERS[c]) {
        issueSheet.getRange(1, c + 1).setValue(ISSUE_HEADERS[c]);
        added.push(ISSUE_HEADERS[c]);
      }
    }
    if (added.length) Logger.log('열 제목 보정: ' + added.join(', '));
  }

  var companySheet = ss.getSheetByName(COMPANY_SHEET_NAME);
  if (!companySheet) {
    companySheet = ss.insertSheet(COMPANY_SHEET_NAME);
  }
  if (companySheet.getLastRow() === 0) {
    companySheet.appendRow(COMPANY_HEADERS);
    companySheet.setFrozenRows(1);
    companySheet.appendRow(['한빛설비(예시)', '1234', '010-0000-0000', '설비']);
  }

  var catSheet = ss.getSheetByName(CATEGORY_SHEET_NAME);
  if (!catSheet) {
    catSheet = ss.insertSheet(CATEGORY_SHEET_NAME);
  }
  if (catSheet.getLastRow() === 0) {
    catSheet.appendRow(CATEGORY_HEADERS);
    catSheet.setFrozenRows(1);
    DEFAULT_CATEGORIES.forEach(function (row) { catSheet.appendRow(row); });
  }

  // 기본 시트(Sheet1)가 남아있고 비어있으면 정리
  var defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && defaultSheet.getLastRow() === 0) {
    ss.deleteSheet(defaultSheet);
  }

  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('ADMIN_PIN')) {
    props.setProperty('ADMIN_PIN', '0000');
  }

  Logger.log('설정 완료. 관리자 PIN은 스크립트 속성(ADMIN_PIN)에서 확인/변경하세요. 기본값: 0000');
}

// ============================================================
// 1-1. 스키마 자동 보정
// ============================================================

/**
 * 코드 버전이 올라갔으면 시트 열 제목을 자동으로 맞춥니다.
 * 한 번 맞추고 나면 기록해두기 때문에 매 요청마다 돌지 않습니다.
 * 기존 데이터는 건드리지 않습니다.
 */
function ensureSchema() {
  var props;
  try { props = PropertiesService.getScriptProperties(); } catch (e) { return; }
  if (String(props.getProperty('SCHEMA_VERSION')) === String(SCHEMA_VERSION)) return;
  try {
    setupSheets();
    props.setProperty('SCHEMA_VERSION', String(SCHEMA_VERSION));
    clearIssueCache();
    Logger.log('스키마를 v' + SCHEMA_VERSION + ' 로 자동 보정했습니다.');
  } catch (err) {
    Logger.log('스키마 자동 보정 실패(무시하고 진행): ' + err);
  }
}

// ============================================================
// 2. 진입점 — doGet / doPost
// ============================================================

function doGet(e) {
  try {
    ensureSchema();
    var action = e.parameter.action;
    if (action === 'listIssues') return jsonOut(handleListIssues(e.parameter));
    if (action === 'stats') return jsonOut(handleStats(e.parameter));
    if (action === 'listCompanies') return jsonOut(handleListCompanies(e.parameter));
    if (action === 'listCategories') return jsonOut(handleListCategories());
    if (action === 'getPhoto') return jsonOut(handleGetPhoto(e.parameter));
    if (action === 'ping') return jsonOut({ ok: true, time: new Date().toISOString() });
    return jsonOut({ ok: false, error: '알 수 없는 action: ' + action });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  try {
    ensureSchema();
    var action = e.parameter.action;
    var body = {};
    if (e.postData && e.postData.contents) {
      body = JSON.parse(e.postData.contents);
    }
    if (action === 'createIssue') return jsonOut(handleCreateIssue(body));
    if (action === 'assignIssue') return jsonOut(handleAssignIssue(body));
    if (action === 'reportCompletion') return jsonOut(handleReportCompletion(body));
    if (action === 'confirmCompletion') return jsonOut(handleConfirmCompletion(body));
    if (action === 'updateIssue') return jsonOut(handleUpdateIssue(body));
    if (action === 'cancelIssue') return jsonOut(handleCancelIssue(body));
    if (action === 'deleteIssue') return jsonOut(handleDeleteIssue(body));
    return jsonOut({ ok: false, error: '알 수 없는 action: ' + action });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

function jsonOut(obj) {
  // 화면이 "서버가 아직 예전 버전"인지 알 수 있도록 버전을 함께 보냅니다.
  if (obj && typeof obj === 'object') obj.v = SCHEMA_VERSION;
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ============================================================
// 3. 인증 헬퍼
// ============================================================

function checkAdminPin(pin) {
  var real = PropertiesService.getScriptProperties().getProperty('ADMIN_PIN');
  return pin && real && String(pin) === String(real);
}

/** 업체 이름으로 찾기 (업체 화면이 PIN 없이 목록에서 고를 때 씁니다) */
function findCompanyByName(name) {
  if (!name) return null;
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(COMPANY_SHEET_NAME);
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === String(name).trim()) {
      return { name: data[i][0], pin: data[i][1], contact: data[i][2] };
    }
  }
  return null;
}

function findCompanyByPin(pin) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(COMPANY_SHEET_NAME);
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][1]) === String(pin)) {
      return { name: data[i][0], pin: data[i][1], contact: data[i][2] };
    }
  }
  return null;
}

// ============================================================
// 4. 이슈 목록 / 통계 / 업체 목록
// ============================================================

function issueRowToObj(row) {
  var obj = {};
  for (var i = 0; i < ISSUE_HEADERS.length; i++) {
    obj[ISSUE_HEADERS[i]] = row[i];
  }
  return obj;
}

// ---- 목록 캐시 -------------------------------------------------
// 시트를 매번 통째로 읽으면 느려서, 짧게 캐시해두고 씁니다.
// 등록·배정·완료보고·승인 등 쓰기가 일어나면 바로 지웁니다.
function clearIssueCache() {
  try { CacheService.getScriptCache().remove('issues_v1'); } catch (e) {}
}

function getAllIssues() {
  var cache = null;
  try { cache = CacheService.getScriptCache(); } catch (e) { cache = null; }

  if (cache) {
    var cached = cache.get('issues_v1');
    if (cached) {
      try { return JSON.parse(cached); } catch (e) {}
    }
  }

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ISSUE_SHEET_NAME);
  var data = sheet.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < data.length; i++) {
    if (!data[i][0]) continue; // 빈 행 스킵
    out.push(issueRowToObj(data[i]));
  }

  if (cache) {
    try {
      var payload = JSON.stringify(out);
      // 캐시 1건당 100KB 제한이 있어서, 넘치면 캐시하지 않고 그냥 씁니다.
      if (payload.length < 90000) cache.put('issues_v1', payload, CACHE_SECONDS);
    } catch (e) {}
  }
  return out;
}

function handleListCategories() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(CATEGORY_SHEET_NAME);
  if (!sheet) return { ok: true, categories: [] };
  var data = sheet.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    out.push({ name: String(data[i][0]), group: String(data[i][1] || '') });
  }
  return { ok: true, categories: out };
}

function handleListIssues(params) {
  var all = getAllIssues();

  if (params.adminPin) {
    if (!checkAdminPin(params.adminPin)) {
      return { ok: false, error: '관리자 PIN이 올바르지 않습니다.' };
    }
    // 관리팀 — 전체 열람
    return { ok: true, issues: all.reverse() };
  }

  if (params.pin) {
    var company = findCompanyByPin(params.pin);
    if (!company) {
      return { ok: false, error: 'PIN이 올바르지 않습니다.' };
    }
    var mine = all.filter(function (i) { return i['담당업체'] === company.name; });
    return { ok: true, companyName: company.name, issues: mine.reverse() };
  }

  // 업체 화면 — 목록에서 고른 업체 이름으로 조회 (비밀번호 없음)
  // 자기 업체 작업만 서버에서 걸러서 보냅니다.
  if (params.company) {
    var byName = findCompanyByName(params.company);
    if (!byName) return { ok: false, error: '등록되지 않은 업체입니다: ' + params.company };
    var rows = all.filter(function (i) { return i['담당업체'] === byName.name; });
    return { ok: true, companyName: byName.name, issues: rows.reverse() };
  }

  return { ok: false, error: '업체를 골라주세요.' };
}

function handleStats(params) {
  if (!checkAdminPin(params.adminPin)) {
    return { ok: false, error: '관리자 PIN이 올바르지 않습니다.' };
  }
  var all = getAllIssues();
  var byCompany = {};

  all.forEach(function (issue) {
    if (issue['상태'] === STATUS.CANCELLED) return;   // 취소된 건은 통계에서 뺍니다
    var name = issue['담당업체'] || '미배정';
    if (!byCompany[name]) {
      byCompany[name] = { 업체명: name, 전체: 0, 완료: 0, 진행중: 0, 반려경험건수: 0, 완료소요일합: 0, 완료소요일건수: 0 };
    }
    var s = byCompany[name];
    s.전체++;
    if (issue['상태'] === STATUS.DONE) s.완료++;
    if (issue['상태'] === STATUS.IN_PROGRESS) s.진행중++;
    if (Number(issue['반려횟수']) > 0) s.반려경험건수++;

    if (issue['상태'] === STATUS.DONE && issue['등록일시'] && issue['확인일']) {
      var start = new Date(issue['등록일시']);
      var end = new Date(issue['확인일']);
      var days = Math.max(0, Math.round((end - start) / 86400000));
      s.완료소요일합 += days;
      s.완료소요일건수++;
    }
  });

  var stats = Object.keys(byCompany).map(function (name) {
    var s = byCompany[name];
    return {
      업체명: s.업체명,
      전체건수: s.전체,
      완료건수: s.완료,
      진행중건수: s.진행중,
      반려율: s.전체 > 0 ? Math.round((s.반려경험건수 / s.전체) * 100) : 0,
      평균완료소요일: s.완료소요일건수 > 0 ? Math.round((s.완료소요일합 / s.완료소요일건수) * 10) / 10 : null
    };
  });

  return { ok: true, stats: stats, totalIssues: all.length };
}

function handleListCompanies(params) {
  var isAdmin = checkAdminPin(params.adminPin);
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(COMPANY_SHEET_NAME);
  var data = sheet.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    if (isAdmin) {
      out.push({ name: data[i][0], contact: data[i][2], trade: data[i][3] || '' });
    } else {
      // 업체 화면에서 고르는 용도 — 이름과 직종만 보냅니다. (PIN·연락처는 안 나갑니다)
      out.push({ name: data[i][0], trade: data[i][3] || '' });
    }
  }
  return { ok: true, companies: out, admin: isAdmin };
}

// ============================================================
// 5. 이슈 생성 / 배정 (관리팀 전용)
// ============================================================

function generateIssueId() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ISSUE_SHEET_NAME);
  var data = sheet.getDataRange().getValues();
  var max = 0;
  for (var i = 1; i < data.length; i++) {
    var id = String(data[i][0] || '');
    var m = id.match(/AS-(\d+)/);
    if (m) max = Math.max(max, parseInt(m[1], 10));
  }
  var next = max + 1;
  var padded = String(next);
  while (padded.length < 4) padded = '0' + padded;
  return 'AS-' + padded;
}

function handleCreateIssue(body) {
  if (!checkAdminPin(body.adminPin)) {
    return { ok: false, error: '관리자 PIN이 올바르지 않습니다.' };
  }
  if (!body.동 || !body.호수) {
    return { ok: false, error: '동/호수는 필수입니다.' };
  }

  var photoUrls = [];
  if (body.photos && body.photos.length) {
    photoUrls = savePhotos(body.photos, '요청사진');
  }

  var issueId = generateIssueId();
  var now = new Date();

  var row = [
    issueId, now, body.동, body.호수, body.카테고리 || '', body.문제설명 || '',
    photoUrls.join(','), body.우선순위 || '보통',
    body.담당업체 || '', body.담당업체연락처 || '', body.지시사항 || '', body.희망완료일 || '',
    body.담당업체 ? STATUS.IN_PROGRESS : STATUS.REGISTERED,
    '', '', '', '', '', 0, body.위치 || '', '', ''
  ];

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ISSUE_SHEET_NAME);
  sheet.appendRow(row);
  clearIssueCache();

  // 새로 타이핑한 카테고리는 목록에 자동으로 쌓아둡니다 (다음부터 골라 쓸 수 있게)
  rememberCategory(body.카테고리);

  return { ok: true, issue_id: issueId };
}

/** 처음 보는 카테고리면 카테고리 시트에 추가해둡니다. */
function rememberCategory(name) {
  if (!name) return;
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(CATEGORY_SHEET_NAME);
    if (!sheet) return;
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === String(name).trim()) return;  // 이미 있음
    }
    sheet.appendRow([String(name).trim(), '직접입력']);
  } catch (err) {
    Logger.log('카테고리 저장 실패(무시): ' + err);
  }
}

function handleAssignIssue(body) {
  if (!checkAdminPin(body.adminPin)) {
    return { ok: false, error: '관리자 PIN이 올바르지 않습니다.' };
  }
  var rowIndex = findIssueRowIndex(body.issue_id);
  if (rowIndex < 0) return { ok: false, error: '이슈를 찾을 수 없습니다: ' + body.issue_id };

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ISSUE_SHEET_NAME);
  var col = colIndex();
  if (String(sheet.getRange(rowIndex, col.상태).getValue()) === STATUS.CANCELLED) {
    return { ok: false, error: '취소된 건에는 배정할 수 없습니다.' };
  }

  if (body.담당업체 !== undefined) sheet.getRange(rowIndex, col.담당업체).setValue(body.담당업체);
  if (body.담당업체연락처 !== undefined) sheet.getRange(rowIndex, col.담당업체연락처).setValue(body.담당업체연락처);
  if (body.지시사항 !== undefined) sheet.getRange(rowIndex, col.지시사항).setValue(body.지시사항);
  if (body.희망완료일 !== undefined) sheet.getRange(rowIndex, col.희망완료일).setValue(body.희망완료일);
  if (body.우선순위 !== undefined) sheet.getRange(rowIndex, col.우선순위).setValue(body.우선순위);
  // 위치는 새로 찍은 게 있을 때만 저장합니다 (기존 표시를 실수로 지우지 않도록)
  if (body.위치) sheet.getRange(rowIndex, col.위치).setValue(body.위치);
  sheet.getRange(rowIndex, col.상태).setValue(STATUS.IN_PROGRESS);

  clearIssueCache();
  return { ok: true };
}

// ============================================================
// 6. 완료 보고 (업체) / 완료 확인 (관리팀)
// ============================================================

function handleReportCompletion(body) {
  var company = body.pin ? findCompanyByPin(body.pin) : findCompanyByName(body.company);
  if (!company) return { ok: false, error: '업체 확인에 실패했습니다. 다시 골라주세요.' };

  var rowIndex = findIssueRowIndex(body.issue_id);
  if (rowIndex < 0) return { ok: false, error: '이슈를 찾을 수 없습니다: ' + body.issue_id };

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ISSUE_SHEET_NAME);
  var col = colIndex();
  var owner = sheet.getRange(rowIndex, col.담당업체).getValue();
  if (owner !== company.name) {
    return { ok: false, error: '이 이슈는 귀사에 배정된 작업이 아닙니다.' };
  }
  if (String(sheet.getRange(rowIndex, col.상태).getValue()) === STATUS.CANCELLED) {
    return { ok: false, error: '취소된 작업입니다. 관리팀에 확인해주세요.' };
  }

  var photoUrls = [];
  if (body.photos && body.photos.length) {
    photoUrls = savePhotos(body.photos, '완료사진');
  }

  sheet.getRange(rowIndex, col.완료사진).setValue(photoUrls.join(','));
  sheet.getRange(rowIndex, col.업체메모).setValue(body.업체메모 || '');
  sheet.getRange(rowIndex, col.상태).setValue(STATUS.PENDING_CONFIRM);

  clearIssueCache();
  return { ok: true };
}

function handleConfirmCompletion(body) {
  if (!checkAdminPin(body.adminPin)) {
    return { ok: false, error: '관리자 PIN이 올바르지 않습니다.' };
  }
  var rowIndex = findIssueRowIndex(body.issue_id);
  if (rowIndex < 0) return { ok: false, error: '이슈를 찾을 수 없습니다: ' + body.issue_id };

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ISSUE_SHEET_NAME);
  var col = colIndex();
  var now = new Date();

  sheet.getRange(rowIndex, col.확인자).setValue(body.확인자 || '관리팀');
  sheet.getRange(rowIndex, col.확인일).setValue(now);

  if (body.approve) {
    sheet.getRange(rowIndex, col.상태).setValue(STATUS.DONE);
    sheet.getRange(rowIndex, col.반려사유).setValue('');
  } else {
    sheet.getRange(rowIndex, col.상태).setValue(STATUS.IN_PROGRESS);
    sheet.getRange(rowIndex, col.반려사유).setValue(body.반려사유 || '');
    var countCell = sheet.getRange(rowIndex, col.반려횟수);
    var prevCount = Number(countCell.getValue()) || 0;
    countCell.setValue(prevCount + 1);
  }

  clearIssueCache();
  return { ok: true };
}

// ============================================================
// 6-1. 수정 · 취소 · 삭제 (관리팀 전용)
// ============================================================

/** 시트에 기록할 짧은 시각 문자열 */
function stampNow() {
  var d = new Date();
  function p2(v) { return (v < 10 ? '0' : '') + v; }
  return d.getFullYear() + '-' + p2(d.getMonth() + 1) + '-' + p2(d.getDate()) +
         ' ' + p2(d.getHours()) + ':' + p2(d.getMinutes());
}

/** 수정이력 칸에 한 줄 덧붙입니다 (최근 것이 아래로 쌓임) */
function appendHistory(sheet, rowIndex, col, text) {
  var cell = sheet.getRange(rowIndex, col.수정이력);
  var prev = String(cell.getValue() || '');
  var line = stampNow() + ' ' + text;
  cell.setValue(prev ? (prev + '\n' + line) : line);
}

/**
 * 이슈 수정.
 * 상태에 따라 허용된 항목만 반영하고, 무엇이 바뀌었는지 이력에 남깁니다.
 */
function handleUpdateIssue(body) {
  if (!checkAdminPin(body.adminPin)) {
    return { ok: false, error: '관리자 PIN이 올바르지 않습니다.' };
  }
  var rowIndex = findIssueRowIndex(body.issue_id);
  if (rowIndex < 0) return { ok: false, error: '이슈를 찾을 수 없습니다: ' + body.issue_id };

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ISSUE_SHEET_NAME);
  var col = colIndex();
  var status = String(sheet.getRange(rowIndex, col.상태).getValue() || '');
  var allowed = EDITABLE[status];
  if (!allowed) allowed = [];
  if (!allowed.length) {
    return { ok: false, error: '"' + status + '" 상태에서는 수정할 수 없습니다.' };
  }

  var changed = [];
  var blocked = [];
  Object.keys(body).forEach(function (key) {
    if (key === 'adminPin' || key === 'issue_id') return;
    if (col[key] === undefined) return;              // 시트에 없는 항목은 무시
    if (allowed.indexOf(key) < 0) { blocked.push(key); return; }

    var cell = sheet.getRange(rowIndex, col[key]);
    var before = String(cell.getValue() == null ? '' : cell.getValue());
    var after = String(body[key] == null ? '' : body[key]);
    if (before === after) return;
    cell.setValue(after);
    changed.push(key);
  });

  if (changed.length) {
    appendHistory(sheet, rowIndex, col, changed.join('·') + ' 수정');
    clearIssueCache();
  }
  return { ok: true, changed: changed, blocked: blocked };
}

/**
 * 이슈 취소.
 * 행을 지우지 않고 상태만 "취소됨"으로 바꿔서 이력을 남깁니다.
 */
function handleCancelIssue(body) {
  if (!checkAdminPin(body.adminPin)) {
    return { ok: false, error: '관리자 PIN이 올바르지 않습니다.' };
  }
  if (!body.취소사유) return { ok: false, error: '취소 사유를 입력해주세요.' };

  var rowIndex = findIssueRowIndex(body.issue_id);
  if (rowIndex < 0) return { ok: false, error: '이슈를 찾을 수 없습니다: ' + body.issue_id };

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ISSUE_SHEET_NAME);
  var col = colIndex();
  var status = String(sheet.getRange(rowIndex, col.상태).getValue() || '');
  if (status === STATUS.CANCELLED) return { ok: false, error: '이미 취소된 건입니다.' };
  if (status === STATUS.DONE) return { ok: false, error: '완료된 건은 취소할 수 없습니다.' };

  sheet.getRange(rowIndex, col.상태).setValue(STATUS.CANCELLED);
  sheet.getRange(rowIndex, col.취소사유).setValue(body.취소사유);
  appendHistory(sheet, rowIndex, col, '취소 (' + body.취소사유 + ')');
  clearIssueCache();
  return { ok: true };
}

/**
 * 이슈 완전 삭제.
 * 실수로 지우는 것을 막기 위해 "취소됨" 상태인 건만 지울 수 있습니다.
 */
function handleDeleteIssue(body) {
  if (!checkAdminPin(body.adminPin)) {
    return { ok: false, error: '관리자 PIN이 올바르지 않습니다.' };
  }
  var rowIndex = findIssueRowIndex(body.issue_id);
  if (rowIndex < 0) return { ok: false, error: '이슈를 찾을 수 없습니다: ' + body.issue_id };

  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ISSUE_SHEET_NAME);
  var col = colIndex();
  var status = String(sheet.getRange(rowIndex, col.상태).getValue() || '');
  if (status !== STATUS.CANCELLED) {
    return { ok: false, error: '취소된 건만 삭제할 수 있습니다. 먼저 취소해주세요. (현재: ' + status + ')' };
  }
  sheet.deleteRow(rowIndex);
  clearIssueCache();
  return { ok: true };
}

// ============================================================
// 7. 유틸리티
// ============================================================

function colIndex() {
  var map = {};
  for (var i = 0; i < ISSUE_HEADERS.length; i++) {
    map[ISSUE_HEADERS[i]] = i + 1; // 1-based
  }
  return map;
}

function findIssueRowIndex(issueId) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ISSUE_SHEET_NAME);
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(issueId)) {
      return i + 1; // 1-based row number
    }
  }
  return -1;
}

function getPhotoFolder() {
  var folders = DriveApp.getFoldersByName(PHOTO_FOLDER_NAME);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(PHOTO_FOLDER_NAME);
}

/**
 * photos: [{ data: 'base64...', mimeType: 'image/jpeg', name: 'photo1.jpg' }, ...]
 * 프론트엔드에서 이미 리사이즈/압축된 상태로 보내야 합니다.
 */
function savePhotos(photos, prefix) {
  var folder = getPhotoFolder();
  var urls = [];
  photos.forEach(function (p, idx) {
    try {
      var bytes = Utilities.base64Decode(p.data);
      var blob = Utilities.newBlob(bytes, p.mimeType || 'image/jpeg', (prefix || 'photo') + '_' + Date.now() + '_' + idx + '.jpg');
      var file = folder.createFile(blob);
      // 링크 공유 설정이 조직 정책 등으로 막혀도 저장 자체는 계속 진행합니다.
      // (화면에서 불러오지 못하면 아래 getPhoto API로 우회해서 표시합니다)
      try {
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      } catch (shareErr) {
        Logger.log('사진 공유 설정 실패(무시하고 진행): ' + shareErr);
      }
      // 주의: 예전에 쓰던 "uc?export=view" 주소는 구글이 이미지 직접 링크를 막아서
      // <img>에서 깨집니다. thumbnail 주소를 사용합니다.
      urls.push('https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1600');
    } catch (err) {
      Logger.log('사진 저장 실패: ' + err);
    }
  });
  return urls;
}

/**
 * 사진을 API가 직접 읽어서 base64로 돌려줍니다.
 * 드라이브 직접 링크가 막혀 있어도 이 경로로는 항상 표시됩니다.
 */
function handleGetPhoto(params) {
  var allowed = checkAdminPin(params.adminPin) ||
                !!findCompanyByPin(params.pin) ||
                !!findCompanyByName(params.company);
  if (!allowed) return { ok: false, error: '권한이 없습니다.' };
  if (!params.id) return { ok: false, error: 'id가 필요합니다.' };
  try {
    var file = DriveApp.getFileById(params.id);
    var blob = null;

    // 목록 썸네일처럼 작게만 필요할 때는 드라이브가 만들어둔 작은 미리보기를 씁니다.
    // 원본보다 훨씬 가벼워서 목록 로딩이 빨라집니다.
    if (params.thumb === '1') {
      try {
        blob = file.getThumbnail();
      } catch (thumbErr) {
        blob = null;
      }
    }
    if (!blob) blob = file.getBlob();

    return {
      ok: true,
      dataUrl: 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes())
    };
  } catch (err) {
    return { ok: false, error: String(err) };
  }
}
