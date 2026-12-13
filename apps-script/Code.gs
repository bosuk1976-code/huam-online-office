/**
 * ============================================================================
 *  후암초 온라인 교무실 — 구글 시트 저장용 Apps Script (Code.gs)
 * ============================================================================
 *  웹 화면(https://bosuk1976-code.github.io/huam-online-office/)에서 선생님이
 *  직접 공지·업무·일정을 쓰고 체크·수정·삭제하면 이 스크립트가 구글 시트에
 *  바로 저장합니다.
 *
 *  시트: 후암초 온라인 교무실
 *        https://docs.google.com/spreadsheets/d/1N3IfMsm6uSWDRNTxaSFG9VSqoNJGNWY3T8D6kV9acfg/edit
 *
 *  ── 설치 3단계 (처음 한 번만) ─────────────────────────────────────────
 *   1) 시트를 연 상태에서  [확장 프로그램] → [Apps Script] 를 누릅니다.
 *      (왼쪽 코드 칸의 내용을 모두 지우고 이 파일 전체를 붙여넣고 저장 Ctrl+S)
 *   2) 위쪽 함수 고르는 칸에서  setup  을 고르고 [실행] 을 누릅니다.
 *      → 처음 한 번은 권한 승인 창이 뜹니다.  계정 선택 → 고급 → (안전하지 않음)으로 이동 → 허용
 *      → 실행 로그에 "준비 완료" 가 보이면 성공입니다. (시트에 ID 칸이 생기고 숨겨집니다)
 *   3) [배포] → [새 배포] → 톱니바퀴에서 [웹 앱] 선택
 *        · 설명: 후암초 온라인 교무실
 *        · 다음 사용자로 실행: 나
 *        · 액세스 권한: 모든 사용자
 *      → [배포] → 나온 웹 앱 URL( …/exec )을 복사합니다.
 *      → 그 주소를 웹 화면 상단 [연결] 칸에 붙여넣거나, 벤에게 보내 주세요.
 *         (index.html 안의 APPS_SCRIPT_URL 한 줄에 넣으면 모든 선생님 화면에 적용됩니다)
 *
 *  ── 다시 배포할 때 ───────────────────────────────────────────────────
 *   코드를 고쳤다면 [배포] → [배포 관리] → 연필(수정) → 버전: 새 버전 → [배포].
 *   (새 배포를 만들면 주소가 바뀌므로, 기존 배포를 수정하는 쪽이 안전합니다)
 *
 *  ── 알아 두세요 ─────────────────────────────────────────────────────
 *   · 액세스 권한을 '모든 사용자'로 두면 이 주소를 아는 사람은 누구나 읽고 쓸 수
 *     있습니다. 주소 자체가 열쇠와 같으니 게시판·SNS에 그대로 올리지 마세요.
 *   · 개인 연락처·비밀번호 같은 민감 정보는 이 시트에 넣지 마세요.
 *   · 웹 화면은 한글 칸 이름(부서, 업무명 …)을 보고 값을 읽습니다. 시트에서 열
 *     순서를 바꾸거나 칸을 옮겨도 그대로 동작합니다.
 * ============================================================================
 */

var SHEET_ID = '1N3IfMsm6uSWDRNTxaSFG9VSqoNJGNWY3T8D6kV9acfg';
var ID_HEADER = 'ID';
/* 날짜는 한국 시간 기준으로 적는다. (이 시트의 시간대 설정이 GMT로 되어 있어도
   한국 날짜로 저장되도록 스크립트에서 직접 정한다) */
var TZ = 'Asia/Seoul';

/** 웹에서 다루는 다섯 가지 목록과, 시트 칸 이름들 */
var TYPES = {
  notice: {
    sheet: '공지·전달사항',
    headers: ['작성일', '부서', '공지 제목', '전달 내용', '비고', '고정'],
    cols: {
      date: ['작성일', '날짜'],
      dept: ['부서', '작성자/부서', '작성자'],
      title: ['공지 제목', '제목'],
      body: ['전달 내용', '내용'],
      note: ['비고'],
      pin: ['고정', '중요']
    },
    required: ['title']
  },
  task: {
    sheet: '부서별 업무',
    headers: ['부서', '업무명', '마감일', '상태', '비고'],
    cols: {
      dept: ['부서'],
      title: ['업무명', '업무', '할 일'],
      due: ['마감일', '기한', '마감'],
      status: ['상태'],
      note: ['비고', '담당', '담당·메모']
    },
    required: ['title']
  },
  event: {
    sheet: '학교 일정',
    headers: ['날짜', '요일', '일정명', '시간·장소', '담당', '비고'],
    cols: {
      date: ['날짜'],
      dow: ['요일'],
      title: ['일정명', '일정'],
      place: ['시간·장소', '시간 및 장소'],
      owner: ['담당', '부서'],
      note: ['비고']
    },
    required: ['title', 'date']
  },
  link: {
    sheet: '자료·바로가기',
    headers: ['분류', '자료명', '설명', '링크', '비고'],
    cols: {
      category: ['분류'],
      title: ['자료명', '제목'],
      desc: ['설명'],
      url: ['링크', '주소', 'URL'],
      note: ['비고']
    },
    required: ['title']
  },
  res: {
    sheet: '특별실 예약',
    headers: ['날짜', '특별실', '교시', '학반·용도', '비고'],
    cols: {
      date: ['날짜'],
      room: ['특별실', '장소'],
      period: ['교시'],
      label: ['학반·용도', '학반', '용도'],
      note: ['비고']
    },
    required: ['date', 'room', 'period', 'label']
  }
};

/* ==========================================================================
 *  웹 화면이 부르는 두 곳 — doGet(읽기) / doPost(쓰기)
 * ========================================================================== */

function doGet(e) {
  var p = (e && e.parameter) || {};
  try {
    if (p.action === 'ping') return json_({ ok: true, pong: true, time: nowStr_() });
    return json_(readAll_());
  } catch (err) {
    return json_({ ok: false, error: 'exception', message: errText_(err) });
  }
}

function doPost(e) {
  var body = {};
  var raw = (e && e.postData && e.postData.contents) || '';
  if (!raw && e && e.parameter) raw = e.parameter.payload || '';
  try {
    body = JSON.parse(raw || '{}');
  } catch (err) {
    return json_({ ok: false, error: 'bad_json', message: '보낸 내용을 읽지 못했어요.' });
  }

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) {
    return json_({
      ok: false, error: 'busy',
      message: '다른 선생님이 저장하는 중이에요. 잠시 뒤 다시 눌러 주세요.'
    });
  }
  try {
    var res = write_(body);
    SpreadsheetApp.flush();
    return json_(res);
  } catch (err) {
    return json_({ ok: false, error: 'exception', message: errText_(err) });
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
}

/* ==========================================================================
 *  처음 한 번 실행 — 칸 정리 + ID 채우기
 * ========================================================================== */

function setup() {
  var log = [];
  var names = Object.keys(TYPES);
  for (var i = 0; i < names.length; i++) {
    var type = names[i];
    var t = TYPES[type];
    var sh = sheet_(t, true);
    var layout = ensureLayout_(sh, t);
    var filled = fillIds_(sh, layout, type);
    log.push('· ' + t.sheet + ' — 칸 ' + (layout.header.length) +
      '개, ID 새로 붙인 줄 ' + filled + '개');
  }
  var msg = '준비 완료! 웹 화면과 연결할 수 있습니다.\n' + log.join('\n');
  try { Logger.log(msg); } catch (ignore) {}
  return msg;
}

/** 연결이 잘 됐는지 확인하고 싶을 때 실행 */
function diagnose() {
  var out = readAll_();
  var msg = '공지 ' + out.notices.length + '건 · 업무 ' + out.tasks.length +
    '건 · 일정 ' + out.events.length + '건 · 자료 ' + out.links.length + '건' +
    ' · 특별실 예약 ' + (out.reservations || []).length + '건';
  try { Logger.log(msg); } catch (ignore) {}
  return msg;
}

/* ==========================================================================
 *  읽기
 * ========================================================================== */

function readAll_() {
  var out = {
    ok: true,
    updated: nowStr_(),
    sheet: {
      id: SHEET_ID,
      url: 'https://docs.google.com/spreadsheets/d/' + SHEET_ID + '/edit'
    }
  };
  var names = Object.keys(TYPES);
  var bucket = { notice: [], task: [], event: [], link: [], res: [] };
  for (var i = 0; i < names.length; i++) {
    var type = names[i];
    bucket[type] = readType_(type);
  }
  out.notices = bucket.notice;
  out.tasks = bucket.task;
  out.events = bucket.event;
  out.links = bucket.link;
  out.reservations = bucket.res;
  out.resTab = TYPES.res.sheet;

  var tt = readTimetable_();
  if (tt.schedule.length) out.schedule = tt.schedule;
  if (tt.hours.length) out.hours = tt.hours;
  return out;
}

function readType_(type) {
  var t = TYPES[type];
  var sh = sheet_(t, false);
  if (!sh) return [];
  var layout = ensureLayout_(sh, t);
  return readRows_(sh, layout, t);
}

function readRows_(sh, layout, t) {
  var lastRow = sh.getLastRow();
  if (lastRow < 2) return [];
  var width = Math.max(layout.header.length, layout.idCol + 1);
  var vals = sh.getRange(2, 1, lastRow - 1, width).getValues();
  var out = [];
  for (var r = 0; r < vals.length; r++) {
    var row = vals[r];
    var item = { row: r + 2, id: idAt_(row, layout) };
    var hasContent = false;
    for (var key in layout.map) {
      var v = row[layout.map[key]];
      item[key] = v instanceof Date ? isoDate_(v) : trim_(v);
      if (key !== 'pin' && key !== 'dow' && item[key]) hasContent = true;
    }
    if (!hasContent) continue;
    normalise_(item, t);
    out.push(item);
  }
  return out;
}

/** 시트 값을 웹 화면이 쓰는 모양으로 다듬기 */
function normalise_(item, t) {
  if (item.date) item.date = isoDate_(item.date);
  if (item.due) item.due = shortDue_(item.due);
  if (item.pin !== undefined) {
    var p = String(item.pin || '').trim().toUpperCase();
    item.pin = (p === 'Y' || p === 'TRUE' || p === 'O' || p === '고정' || p === '1');
  }
  if (item.status !== undefined) {
    item.status = normalStatus_(item.status);
    item.done = item.status === '완료';
  }
  if (item.dow !== undefined && !item.dow && item.date) item.dow = dowOf_(item.date);
}

/* ==========================================================================
 *  쓰기
 * ========================================================================== */

function write_(body) {
  var type = String(body.type || '');
  var t = TYPES[type];
  if (!t) return { ok: false, error: 'bad_type', message: '어떤 목록인지 알 수 없어요.' };
  var action = String(body.action || '');
  var item = body.item || {};
  var sh = sheet_(t, false);
  if (!sh) return { ok: false, error: 'no_sheet', message: '시트에 「' + t.sheet + '」 탭이 없어요.' };
  var layout = ensureLayout_(sh, t);
  var width = Math.max(layout.header.length, layout.idCol + 1);

  if (action === 'add') return add_(sh, layout, t, item, width);
  if (action === 'update') return update_(sh, layout, t, body, item, width);
  if (action === 'delete') return remove_(sh, layout, body);
  if (action === 'toggle') return toggle_(sh, layout, body);
  return { ok: false, error: 'bad_action', message: '무엇을 할지 알 수 없어요.' };
}

function add_(sh, layout, t, item, width) {
  var missing = missingFields_(t, item);
  if (missing.length) {
    return { ok: false, error: 'missing', message: missing.join(', ') + ' 칸이 비어 있어요.' };
  }
  var id = newId_(t);
  var values = cleanValues_(t, item, null);
  var row = packRow_(layout, width, values, id);
  var target = lastDataRow_(sh, layout) + 1;
  sh.getRange(target, 1, 1, width).setValues([row]);
  var saved = { row: target, id: id };
  for (var key in values) saved[key] = values[key];
  when_(saved, t);
  return { ok: true, action: 'add', type: typeOf_(t), item: saved };
}

function update_(sh, layout, t, body, item, width) {
  var row = findRow_(sh, layout, body);
  if (!row) return notFound_();
  var current = sh.getRange(row, 1, 1, width).getValues()[0];
  var id = idAt_(current, layout) || String(body.id || '') || newId_(t);
  var merged = {};
  // 기존 값 유지 + 웹에서 보낸 칸만 덮어쓰기
  for (var key in layout.map) {
    var idx = layout.map[key];
    var v = current[idx];
    merged[key] = v instanceof Date ? isoDate_(v) : trim_(v);
  }
  var values = cleanValues_(t, item, merged);
  var missing = missingFields_(t, values);
  if (missing.length) {
    return { ok: false, error: 'missing', message: missing.join(', ') + ' 칸이 비어 있어요.' };
  }
  var packed = packRow_(layout, width, values, id);
  sh.getRange(row, 1, 1, width).setValues([packed]);
  var saved = { row: row, id: id };
  for (var k in values) saved[k] = values[k];
  when_(saved, t);
  return { ok: true, action: 'update', type: typeOf_(t), item: saved };
}

function remove_(sh, layout, body) {
  var row = findRow_(sh, layout, body);
  if (!row) return notFound_();
  sh.deleteRow(row);
  return { ok: true, action: 'delete', row: row };
}

function toggle_(sh, layout, body) {
  var row = findRow_(sh, layout, body);
  if (!row) return notFound_();
  var col = layout.map.status;
  if (col === undefined) {
    return { ok: false, error: 'no_status', message: '시트에 「상태」 칸이 없어요.' };
  }
  var cell = sh.getRange(row, col + 1);
  var now = normalStatus_(cell.getValue());
  var wantDone = body.done === undefined ? now !== '완료' : truthy_(body.done);
  var next = wantDone ? '완료' : (now === '완료' ? '진행중' : now || '진행중');
  cell.setValue(next);
  return {
    ok: true, action: 'toggle', row: row, id: idAt_(
      sh.getRange(row, 1, 1, Math.max(layout.header.length, layout.idCol + 1)).getValues()[0], layout),
    item: { row: row, status: next, done: next === '완료' }
  };
}

/** 웹에서 온 값 정리 — 날짜·요일·고정·상태를 시트에 맞는 모양으로 */
function cleanValues_(t, item, base) {
  var out = {};
  for (var key in t.cols) {
    var v = item[key];
    if (v === undefined) {
      if (base && base[key] !== undefined) out[key] = base[key];
      continue;
    }
    if (v === null) { out[key] = ''; continue; }
    out[key] = String(v);
  }
  if (t === TYPES.notice) {
    out.date = out.date ? dateCell_(out.date, 'short') : dateCell_(nowDate_(), 'short');
    out.pin = truthy_(item.pin !== undefined ? item.pin : (base && base.pin)) ? 'Y' : '';
  }
  if (t === TYPES.task) {
    out.status = normalStatus_(out.status);
    if (out.due) out.due = shortDue_(out.due);
  }
  if (t === TYPES.event) {
    out.date = out.date ? dateCell_(out.date, 'iso') : '';
    out.dow = out.date ? dowOf_(out.date) : '';
  }
  if (t === TYPES.res) {
    out.date = out.date ? dateCell_(out.date, 'iso') : '';
    out.period = String(out.period || '').replace(/[^0-9]/g, '');
  }
  return out;
}

function packRow_(layout, width, values, id) {
  var row = [];
  for (var i = 0; i < width; i++) row.push('');
  for (var key in values) {
    if (layout.map[key] !== undefined) row[layout.map[key]] = values[key];
  }
  row[layout.idCol] = id;
  return row;
}

function missingFields_(t, item) {
  var out = [];
  var type = typeOf_(t);
  for (var i = 0; i < t.required.length; i++) {
    var key = t.required[i];
    if (!trim_(item[key])) out.push(koreanField_(key, type));
  }
  return out;
}

function koreanField_(key, type) {
  var names = {
    title: { notice: '제목', task: '업무명', event: '일정명', link: '자료명' },
    date: { notice: '작성일', event: '날짜', link: '분류' }
  };
  var byType = names[key];
  if (byType && byType[type]) return byType[type];
  if (key === 'dept') return '부서';
  return key;
}

function notFound_() {
  return {
    ok: false, error: 'not_found',
    message: '시트에서 그 줄을 찾지 못했어요. 새로고침을 한 번 누른 뒤 다시 해 주세요.'
  };
}

function typeOf_(t) {
  for (var k in TYPES) if (TYPES[k] === t) return k;
  return '';
}

/** 날짜는 넣을 때 한 번 더 다듬기 (학교 일정은 요일까지 자동) */
function when_(saved, t) {
  if (t !== TYPES.event || !saved.date) return;
  saved.dow = dowOf_(saved.date);
}

/* ==========================================================================
 *  시트 다루기
 * ========================================================================== */

function book_() {
  var ss = null;
  try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (ignore) {}
  if (!ss) ss = SpreadsheetApp.openById(SHEET_ID);
  return ss;
}

function sheet_(t, create) {
  var ss = book_();
  var sh = ss.getSheetByName(t.sheet);
  if (!sh && create) sh = ss.insertSheet(t.sheet);
  return sh;
}

/** 칸 이름 → 열 위치 지도. 없는 칸은 끝에 만들어 붙인다. (ID 칸은 숨김) */
function ensureLayout_(sh, t) {
  var used = sh.getLastColumn();          // 값이 있는 마지막 열 수
  var header = [];
  var blankHeader = true;
  if (used >= 1) {
    header = sh.getRange(1, 1, 1, Math.max(used, t.headers.length)).getValues()[0].map(trim_);
    for (var i = 0; i < header.length; i++) { if (header[i]) { blankHeader = false; break; } }
  }

  // 새 탭이거나 머리글이 비어 있으면 표준 머리글을 그대로 깐다
  if (blankHeader) {
    sh.getRange(1, 1, 1, t.headers.length).setValues([t.headers]);
    header = t.headers.slice();
    used = t.headers.length;
  }

  var map = {};
  for (var key in t.cols) {
    var aliases = t.cols[key];
    for (var a = 0; a < aliases.length; a++) {
      var idx = header.indexOf(aliases[a]);
      if (idx >= 0) { map[key] = idx; break; }
    }
  }

  // 시트에 아직 없는 표준 칸은 빈 열에 채워 넣는다
  var next = used;                        // 다음에 채울 0-based 열 위치
  for (var h = 0; h < t.headers.length; h++) {
    var name = t.headers[h];
    var keyOfHeader = keyForHeader_(t, name);
    if (!keyOfHeader || map[keyOfHeader] !== undefined) continue;
    while (next < header.length && header[next]) next++;
    if (next >= header.length) header.push(name); else header[next] = name;
    sh.getRange(1, next + 1).setValue(name);
    map[keyOfHeader] = next;
    next++;
    used = Math.max(used, next);
  }

  var idCol = header.indexOf(ID_HEADER);
  if (idCol < 0) {
    while (next < header.length && header[next]) next++;
    idCol = next;
    sh.getRange(1, idCol + 1).setValue(ID_HEADER);
    try { sh.hideColumns(idCol + 1); } catch (ignore) {}
    header.push(ID_HEADER);
    used = Math.max(used, idCol + 1);
  }
  return { header: header, map: map, idCol: idCol };
}

function keyForHeader_(t, name) {
  for (var key in t.cols) {
    if (t.cols[key].indexOf(name) >= 0) return key;
  }
  return '';
}

/** 빈 ID 칸을 한 번에 채운다. 채운 개수를 돌려준다. */
function fillIds_(sh, layout, type) {
  var lastRow = sh.getLastRow();
  if (lastRow < 2) return 0;
  var width = Math.max(layout.header.length, layout.idCol + 1);
  var vals = sh.getRange(2, 1, lastRow - 1, width).getValues();
  var ids = [];
  var seen = {};
  var changed = 0;
  for (var r = 0; r < vals.length; r++) {
    var row = vals[r];
    var hasContent = false;
    for (var c = 0; c < width; c++) {
      if (c !== layout.idCol && trim_(row[c])) { hasContent = true; break; }
    }
    var id = trim_(row[layout.idCol]);
    if (!id && hasContent) {
      do { id = newId_(TYPES[type]); } while (seen[id]);
      seen[id] = true;
      changed += 1;
    }
    if (id) seen[id] = true;
    ids.push([id]);
  }
  if (changed) sh.getRange(2, layout.idCol + 1, ids.length, 1).setValues(ids);
  return changed;
}

function lastDataRow_(sh, layout) {
  var lastRow = sh.getLastRow();
  if (lastRow < 2) return 1;
  var width = Math.max(layout.header.length, layout.idCol + 1);
  var vals = sh.getRange(2, 1, lastRow - 1, width).getValues();
  for (var r = vals.length - 1; r >= 0; r--) {
    for (var c = 0; c < width; c++) {
      if (trim_(vals[r][c])) return r + 2;
    }
  }
  return 1;
}

function findRow_(sh, layout, body) {
  var lastRow = sh.getLastRow();
  if (lastRow < 2) return 0;
  var id = trim_(body.id);
  if (id) {
    var ids = sh.getRange(2, layout.idCol + 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) {
      if (trim_(ids[i][0]) === id) return i + 2;
    }
    return 0;
  }
  var r = Number(body.row || 0);
  if (r >= 2 && r <= lastRow) return r;
  return 0;
}

function idAt_(row, layout) {
  var v = row[layout.idCol];
  return v === undefined || v === null ? '' : String(v);
}

/** 시간표·시정표 탭은 읽기만 한다 (구분 | 내용 | 시간·장소 | 비고) */
function readTimetable_() {
  var out = { schedule: [], hours: [] };
  var sh = sheet_({ sheet: '시간표·시정표' }, false);
  if (!sh) return out;
  var lastRow = sh.getLastRow();
  if (lastRow < 2) return out;
  var vals = sh.getRange(2, 1, lastRow - 1, 4).getValues();
  for (var r = 0; r < vals.length; r++) {
    var gubun = trim_(vals[r][0]);
    var name = trim_(vals[r][1]);
    var time = trim_(vals[r][2]);
    var note = trim_(vals[r][3]);
    if (!gubun || !name) continue;
    if (gubun === '시정표') {
      out.schedule.push({ name: name, time: time, note: note });
    } else if (gubun.indexOf('교시수') >= 0) {
      var vals2 = parseHours_(time || note);
      if (vals2) out.hours.push({ grade: name, vals: vals2 });
    }
  }
  return out;
}

function parseHours_(text) {
  var days = ['월', '화', '수', '목', '금'];
  var nums = [];
  var s = String(text);
  for (var i = 0; i < days.length; i++) {
    var m = s.match(new RegExp(days[i] + '\\s*([1-7])'));
    nums.push(m ? Number(m[1]) : 0);
  }
  if (!nums[0] && !nums[1] && !nums[2] && !nums[3] && !nums[4]) return null;
  return nums;
}

/* ==========================================================================
 *  작은 도구들
 * ========================================================================== */

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function trim_(v) {
  if (v === null || v === undefined) return '';
  return String(v).replace(/\u00a0/g, ' ').trim();
}

function truthy_(v) {
  if (v === true) return true;
  var s = trim_(v).toUpperCase();
  return s === 'Y' || s === 'TRUE' || s === 'O' || s === '1' || s === '고정' || s === '예';
}

function normalStatus_(v) {
  var s = trim_(v);
  if (!s) return '진행중';
  if (s.indexOf('완료') >= 0 || s === 'O' || s.toUpperCase() === 'TRUE') return '완료';
  if (s.indexOf('예정') >= 0) return '예정';
  return '진행중';
}

var __idSeq = 0;
function newId_(t) {
  var prefix = t === TYPES.notice ? 'n' : t === TYPES.task ? 't' : t === TYPES.event ? 'e'
    : t === TYPES.res ? 'r' : 'l';
  __idSeq = (__idSeq + 1) % 1000000;
  return prefix + '-' + Date.now().toString(36) + '-' +
    __idSeq.toString(36) + '-' + Math.random().toString(36).slice(2, 6);
}

function nowDate_() {
  return new Date();
}

function nowStr_() {
  try {
    return Utilities.formatDate(new Date(), tz_(), "yyyy-MM-dd'T'HH:mm:ss");
  } catch (err) {
    return String(new Date());
  }
}

function tz_() {
  return TZ;
}

function isoDate_(v) {
  if (v instanceof Date) {
    try { return Utilities.formatDate(v, tz_(), 'yyyy-MM-dd'); } catch (err) {}
    return v.getFullYear() + '-' + pad2_(v.getMonth() + 1) + '-' + pad2_(v.getDate());
  }
  var s = trim_(v);
  if (!s) return '';
  var m = s.match(/^(\d{4})[-./](\d{1,2})[-./](\d{1,2})/);
  if (m) return m[1] + '-' + pad2_(m[2]) + '-' + pad2_(m[3]);
  m = s.match(/^(\d{1,2})[-./](\d{1,2})\.?$/);
  if (m) return '2026-' + pad2_(m[1]) + '-' + pad2_(m[2]);
  return s;
}

/** 날짜를 시트에 넣을 모양으로 — 'short'는 12/08, 'iso'는 2026-12-08 */
function dateCell_(v, mode) {
  var iso = isoDate_(v);
  var m = iso.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return String(v || '');
  return mode === 'iso' ? iso : m[2] + '/' + m[3];
}

/** 마감일은 학교 시트 관례대로 12/08 꼴로 */
function shortDue_(v) {
  if (v instanceof Date) return dateCell_(v, 'short');
  var s = trim_(v);
  var m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (m) return pad2_(m[2]) + '/' + pad2_(m[3]);
  m = s.match(/^(\d{1,2})[-./](\d{1,2})\.?$/);
  if (m) return pad2_(m[1]) + '/' + pad2_(m[2]);
  return s;
}

function dowOf_(v) {
  var iso = isoDate_(v);
  var m = iso.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return '';
  var d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  return ['일', '월', '화', '수', '목', '금', '토'][d.getDay()];
}

function pad2_(n) {
  n = String(n);
  return n.length < 2 ? '0' + n : n;
}

function errText_(err) {
  if (!err) return '알 수 없는 오류';
  return String(err.message || err);
}
