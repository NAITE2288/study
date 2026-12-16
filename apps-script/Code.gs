/**
 * YUJIN'S STUDY PLAN — 구글 드라이브 자동 저장 서버 (앱스 스크립트)
 *
 * 하는 일
 *  - 내 구글 드라이브에 「study」 폴더를 만들고, 그 안의 「학습기록」 시트에 기록을 쌓아요.
 *  - 앱에서 기록을 저장·삭제하면 이 스크립트가 시트에 반영하고, 앱을 열면 시트 내용을 돌려줘요.
 *  - 각 기록에는 고유 ID(L열)가 붙어서, 삭제는 행 번호가 아니라 ID로 해요.
 *  - 부모님이 남긴 응원 메모는 같은 시트의 「응원메모」 탭에 저장돼요.
 *  - 연결 키가 맞아야만 읽고 쓸 수 있어요(주소를 알아도 키 없이는 못 씀).
 *
 * 처음 한 번
 *  1) 위 함수 목록에서 setup 을 골라 ▶실행 → 권한 허용
 *  2) 실행 로그에 나온 「연결 키」 복사
 *  3) 배포 → 새 배포 → 유형: 웹 앱 / 실행 계정: 나 / 액세스: 모든 사용자 → 배포
 *  4) 웹 앱 주소(…/exec)와 연결 키를 앱 「설정」 탭에 붙여 넣기
 */

const FOLDER_NAME = 'study';
const SHEET_NAME = '학습기록';         // 스프레드시트 파일 이름
const TAB_LOG = '기록';
const TAB_EXAM = '시험일정';
const TAB_NOTE = '응원메모';
const NOTE_HEADERS = ['날짜', '보낸 사람', '스티커', '메모', '하트', '등록시각', 'ID'];
const NOTE_NCOL = NOTE_HEADERS.length;   // 7, ID는 G열
const TZ = 'Asia/Seoul';
const HEADERS = ['날짜', '요일', '과목', '학습범위', '목표시간(분)', '실제시간(분)', '집중도', '완료여부', '오답노트', '비고', '등록시각', 'ID'];
const NCOL = HEADERS.length;           // 12, ID는 L열
const DAYS = ['일', '월', '화', '수', '목', '금', '토'];

function setup() {
  const props = PropertiesService.getScriptProperties();
  let key = props.getProperty('KEY');
  if (!key) {
    key = Utilities.getUuid().replace(/-/g, '').slice(0, 20);
    props.setProperty('KEY', key);
  }
  const ss = book_();
  Logger.log('준비 끝! 드라이브 「' + FOLDER_NAME + '」 폴더: ' + folder_().getUrl());
  Logger.log('기록 시트: ' + ss.getUrl());
  Logger.log('연결 키: ' + key);
}

function doGet() {
  return out_({ ok: true, app: 'study', msg: '학습기록 서버가 켜져 있어요.' });
}

function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const key = PropertiesService.getScriptProperties().getProperty('KEY');
    if (!key || req.key !== key) return out_({ ok: false, error: 'key' });
    if (req.op === 'ping') return out_({ ok: true, folder: folder_().getUrl() });
    if (req.op !== 'sync') return out_({ ok: false, error: 'op' });

    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const ss = book_();
      const log = ss.getSheetByName(TAB_LOG);
      ensureIds_(log);
      if (Array.isArray(req.add) && req.add.length) addRows_(log, req.add);
      if (Array.isArray(req.del) && req.del.length) deleteRows_(log, req.del);
      const examTab = ss.getSheetByName(TAB_EXAM);
      if (Array.isArray(req.exams)) writeExams_(examTab, req.exams);
      const noteTab = ss.getSheetByName(TAB_NOTE);
      if (Array.isArray(req.noteAdd) && req.noteAdd.length) addNotes_(noteTab, req.noteAdd);
      if (Array.isArray(req.noteLike) && req.noteLike.length) likeNotes_(noteTab, req.noteLike);
      if (Array.isArray(req.noteDel) && req.noteDel.length) deleteNotes_(noteTab, req.noteDel);
      return out_({ ok: true, entries: readRows_(log), exams: readExams_(examTab), notes: readNotes_(noteTab), at: Date.now() });
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return out_({ ok: false, error: String((err && err.message) || err) });
  }
}

/* ---------- 시트 읽기·쓰기 ---------- */

function addRows_(sh, list) {
  const have = new Set(idColumn_(sh));
  const rows = [];
  list.forEach(function (en) {
    if (!en || !en.id || have.has(String(en.id))) return;   // 같은 기록 두 번 들어오지 않게
    have.add(String(en.id));
    const date = String(en.date || '');
    rows.push([
      date,
      weekday_(date),
      String(en.subject || ''),
      String(en.content || ''),
      num_(en.target),
      num_(en.actual),
      num_(en.focus),
      en.done ? '완료' : '미완료',
      en.redo ? 'Y' : 'N',
      String(en.note || ''),
      new Date(Number(en.createdAt) || Date.now()),
      String(en.id)
    ]);
  });
  if (!rows.length) return;
  const start = sh.getLastRow() + 1;
  sh.getRange(start, 1, rows.length, 1).setNumberFormat('@');
  sh.getRange(start, 1, rows.length, NCOL).setValues(rows);
}

function deleteRows_(sh, ids) {
  const del = new Set(ids.map(String));
  const col = idColumn_(sh);
  for (let i = col.length - 1; i >= 0; i--) {              // 아래에서부터 지워야 행 번호가 안 어긋남
    if (del.has(col[i])) sh.deleteRow(i + 2);
  }
}

function readRows_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  const tz = sh.getParent().getSpreadsheetTimeZone() || TZ;
  return sh.getRange(2, 1, last - 1, NCOL).getValues().map(function (r) {
    const date = r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'yyyy-MM-dd') : String(r[0] || '').trim();
    return {
      id: String(r[11] || ''),
      date: date,
      weekday: r[1] || weekday_(date),
      subject: String(r[2] || ''),
      content: String(r[3] || ''),
      target: r[4] === '' ? '' : Number(r[4]) || 0,
      actual: r[5] === '' ? '' : Number(r[5]) || 0,
      focus: Number(r[6]) || 0,
      done: r[7] === '완료',
      redo: r[8] === 'Y',
      note: String(r[9] || ''),
      createdAt: r[10] instanceof Date ? r[10].getTime() : (Number(r[10]) || 0)
    };
  }).filter(function (en) { return en.date && en.id; });
}

// 시트에 직접 붙여 넣은 줄(예전 기록 옮기기)에 ID가 없으면 채워 줌
function ensureIds_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return;
  const rng = sh.getRange(2, 1, last - 1, NCOL);
  const vals = rng.getValues();
  const ids = sh.getRange(2, NCOL, last - 1, 1).getValues();
  let changed = false;
  vals.forEach(function (r, i) {
    if (r[0] !== '' && !r[11]) { ids[i][0] = Utilities.getUuid(); changed = true; }
  });
  if (changed) sh.getRange(2, NCOL, last - 1, 1).setValues(ids);
}

function idColumn_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, NCOL, last - 1, 1).getValues().map(function (r) { return String(r[0] || ''); });
}

function writeExams_(sh, exams) {
  const last = sh.getLastRow();
  if (last >= 2) sh.getRange(2, 1, last - 1, 3).clearContent();
  const rows = exams.filter(function (x) { return x && x.start; }).map(function (x) {
    return [String(x.name || '시험'), String(x.start), String(x.end || x.start)];
  });
  if (!rows.length) return;
  sh.getRange(2, 1, rows.length, 3).setNumberFormat('@').setValues(rows);
}

function readExams_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  const tz = sh.getParent().getSpreadsheetTimeZone() || TZ;
  const d = function (v) { return v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : String(v || '').trim(); };
  return sh.getRange(2, 1, last - 1, 3).getValues()
    .map(function (r) { return { name: String(r[0] || '시험'), start: d(r[1]), end: d(r[2]) || d(r[1]) }; })
    .filter(function (x) { return x.start; });
}

/* ---------- 응원 메모 ---------- */

function noteIds_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, NOTE_NCOL, last - 1, 1).getValues().map(function (r) { return String(r[0] || ''); });
}

function addNotes_(sh, list) {
  const have = new Set(noteIds_(sh));
  const rows = [];
  list.forEach(function (n) {
    if (!n || !n.id || have.has(String(n.id)) || !String(n.text || '').trim()) return;
    have.add(String(n.id));
    rows.push([
      String(n.date || ''),
      String(n.from || '').slice(0, 20),
      String(n.sticker || '').slice(0, 8),
      String(n.text || '').slice(0, 500),
      n.liked ? 'Y' : 'N',
      new Date(Number(n.createdAt) || Date.now()),
      String(n.id)
    ]);
  });
  if (!rows.length) return;
  const start = sh.getLastRow() + 1;
  sh.getRange(start, 1, rows.length, 1).setNumberFormat('@');
  sh.getRange(start, 1, rows.length, NOTE_NCOL).setValues(rows);
}

function likeNotes_(sh, ids) {
  const like = new Set(ids.map(String));
  noteIds_(sh).forEach(function (id, i) {
    if (like.has(id)) sh.getRange(i + 2, 5).setValue('Y');
  });
}

function deleteNotes_(sh, ids) {
  const del = new Set(ids.map(String));
  const col = noteIds_(sh);
  for (let i = col.length - 1; i >= 0; i--) {
    if (del.has(col[i])) sh.deleteRow(i + 2);
  }
}

function readNotes_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  const tz = sh.getParent().getSpreadsheetTimeZone() || TZ;
  return sh.getRange(2, 1, last - 1, NOTE_NCOL).getValues().map(function (r) {
    return {
      id: String(r[6] || ''),
      date: r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'yyyy-MM-dd') : String(r[0] || '').trim(),
      from: String(r[1] || ''),
      sticker: String(r[2] || ''),
      text: String(r[3] || ''),
      liked: r[4] === 'Y',
      createdAt: r[5] instanceof Date ? r[5].getTime() : (Number(r[5]) || 0)
    };
  }).filter(function (n) { return n.id && n.text; });
}

/* ---------- 드라이브 폴더·시트 준비 ---------- */

function folder_() {
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
}

function book_() {
  const props = PropertiesService.getScriptProperties();
  let ss = null;
  const id = props.getProperty('SHEET_ID');
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    const folder = folder_();
    const it = folder.getFilesByName(SHEET_NAME);
    if (it.hasNext()) {
      ss = SpreadsheetApp.openById(it.next().getId());
    } else {
      ss = SpreadsheetApp.create(SHEET_NAME);
      DriveApp.getFileById(ss.getId()).moveTo(folder);
    }
    props.setProperty('SHEET_ID', ss.getId());
  }
  if (ss.getSpreadsheetTimeZone() !== TZ) ss.setSpreadsheetTimeZone(TZ);
  let log = ss.getSheetByName(TAB_LOG);
  if (!log) {
    log = ss.getSheets()[0];
    if (log.getLastRow() > 0 && log.getName() !== TAB_LOG) log = ss.insertSheet(TAB_LOG, 0);
    else log.setName(TAB_LOG);
  }
  if (log.getLastRow() === 0) {
    log.getRange(1, 1, 1, NCOL).setValues([HEADERS]).setFontWeight('bold');
    log.setFrozenRows(1);
    log.getRange('A:A').setNumberFormat('@');
  }
  let ex = ss.getSheetByName(TAB_EXAM);
  if (!ex) {
    ex = ss.insertSheet(TAB_EXAM);
    ex.getRange(1, 1, 1, 3).setValues([['시험 이름', '시작일', '종료일']]).setFontWeight('bold');
    ex.setFrozenRows(1);
    ex.getRange('B:C').setNumberFormat('@');
  }
  let nt = ss.getSheetByName(TAB_NOTE);
  if (!nt) {
    nt = ss.insertSheet(TAB_NOTE);
    nt.getRange(1, 1, 1, NOTE_NCOL).setValues([NOTE_HEADERS]).setFontWeight('bold');
    nt.setFrozenRows(1);
    nt.getRange('A:A').setNumberFormat('@');
  }
  return ss;
}

/* ---------- 작은 도우미 ---------- */

function weekday_(iso) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso || '');
  if (!m) return '';
  return DAYS[new Date(Date.UTC(+m[1], +m[2] - 1, +m[3])).getUTCDay()];
}
function num_(v) { return v === '' || v == null || isNaN(Number(v)) ? '' : Number(v); }
function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
