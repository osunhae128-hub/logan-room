/**
 * 준4급 한자 공부 — 기록 저장용 구글 앱스크립트 (웹앱)
 * 시트 탭 이름: kid1, kid2, admin  (없으면 자동으로 만듭니다)
 * 각 탭의 A1 칸에 그 사람의 기록(JSON)을 저장합니다.
 * 쓰기는 '스크립트 속성'의 WRITE_KEY가 맞아야만 됩니다.
 */
const WRITE_PROP = 'WRITE_KEY';
const ALLOWED = ['kid1', 'kid2', 'admin'];

function doGet(e) {
  const p = e.parameter || {};
  if (p.action !== 'get') return out({ error: 'unknown action' });
  const name = docName(p.doc);
  const raw = getSheet(name).getRange('A1').getValue();
  return out({ data: raw ? JSON.parse(raw) : null });
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return out({ error: 'bad json' }); }
  const key = PropertiesService.getScriptProperties().getProperty(WRITE_PROP);
  if (!key || body.key !== key) return out({ error: 'denied' });
  const name = docName(body.doc);
  const text = JSON.stringify(body.data);
  if (text.length > 49000) return out({ error: 'too large' });
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    getSheet(name).getRange('A1').setValue(text);
    return out({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

function docName(doc) {
  const parts = String(doc || '').split('/');
  const n = parts[parts.length - 1];
  if (ALLOWED.indexOf(n) < 0) throw new Error('unknown doc');
  return n;
}

function getSheet(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ===== 주간 자동 백업 ===== */
const BACKUP_FOLDER = '클로드작업 백업';
const BACKUP_PREFIX = '공부적립 백업 ';
/* 이전 이름('한자공부기록 백업 ')의 백업 파일은 그대로 두며, 이 정리 규칙은 새 이름의 백업만 세어요. */
const KEEP_BACKUPS = 12;

/* 매주 한 번 실행됩니다. 시트 사본을 만들고 오래된 사본은 휴지통으로 보냅니다. */
function weeklyBackup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const folder = getBackupFolder();
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const copy = DriveApp.getFileById(ss.getId()).makeCopy(BACKUP_PREFIX + stamp, folder);
  pruneBackups(folder);
  return copy.getName();
}

/* '클로드작업 백업' 폴더를 찾고, 없으면 만듭니다. */
function getBackupFolder() {
  const it = DriveApp.getFoldersByName(BACKUP_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(BACKUP_FOLDER);
}

/* 백업 사본을 최신순으로 정렬해서 KEEP_BACKUPS개만 남기고 나머지는 휴지통으로 보냅니다. */
function pruneBackups(folder) {
  const files = [];
  const it = folder.getFiles();
  while (it.hasNext()) {
    const f = it.next();
    if (f.getName().indexOf(BACKUP_PREFIX) === 0 && !f.isTrashed()) files.push(f);
  }
  files.sort((a, b) => b.getDateCreated().getTime() - a.getDateCreated().getTime());
  files.slice(KEEP_BACKUPS).forEach(f => f.setTrashed(true));
  return { kept: Math.min(files.length, KEEP_BACKUPS), trashed: Math.max(0, files.length - KEEP_BACKUPS) };
}

/* 부모 구글 계정에서 '한 번만' 실행하세요. 매주 월요일 새벽 3시 트리거를 만듭니다. (중복 방지) */
function setupWeeklyTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'weeklyBackup') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('weeklyBackup').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(3).create();
}
