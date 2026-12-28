/**
 * قافلة المجرّة: مستقبِل أحداث اللعب.
 * يُلصق في Google Apps Script المرتبط بجدول Google Sheets (الإضافات ← Apps Script)،
 * ثم يُنشر تطبيق ويب (انظر analytics/README.md).
 * كل حدث يصل من اللعبة يصير صفاً في ورقة "events".
 */
const SHEET = 'events';
const COLS = [
  'received', 'client_time', 'version', 'device', 'session', 'seq', 'event',
  'level', 'world', 'result', 'seconds', 'boss_seconds', 'vehicles', 'vehicles_max',
  'wave', 'waves', 'boss', 'boss_left_pct', 'boss_shield', 'boss_split', 'cause',
  'coins_earned', 'stars', 'caps', 'stacks', 'wallet', 'unlocked',
  'up_dmg', 'up_rate', 'up_start', 'item', 'item_level', 'cost', 'platform', 'screen', 'extra'
];
const FROM_BATCH = { version: 'v', device: 'd', session: 's' };
const MAX_EVENTS = 60;   // أقصى عدد أحداث في الطلب الواحد
const MAX_TEXT = 80;     // أقصى طول لأي نص

function doPost(e) {
  let data;
  try { data = JSON.parse(e.postData.contents); } catch (err) { return reply('bad json'); }
  if (!data || !Array.isArray(data.ev) || !data.ev.length) return reply('no events');
  const now = new Date();
  const rows = data.ev.slice(0, MAX_EVENTS)
    .filter(ev => ev && typeof ev === 'object' && typeof ev.event === 'string')
    .map(ev => COLS.map(c => cell(c, ev, data, now)));
  if (!rows.length) return reply('no events');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet();
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, COLS.length).setValues(rows);
  } finally {
    lock.releaseLock();
  }
  return reply('ok ' + rows.length);
}

function doGet() { return reply('galaxy-convoy analytics: ok'); }

function cell(col, ev, data, now) {
  if (col === 'received') return now;
  if (col === 'client_time') return typeof ev.ts === 'number' ? new Date(ev.ts) : '';
  if (col === 'extra') {
    const rest = {};
    Object.keys(ev).forEach(k => { if (COLS.indexOf(k) < 0 && k !== 'ts') rest[k] = ev[k]; });
    return Object.keys(rest).length ? clean(JSON.stringify(rest)) : '';
  }
  const v = col in FROM_BATCH ? data[FROM_BATCH[col]] : ev[col];
  return clean(v);
}

// أرقام وقيم منطقية كما هي، والنصوص تُقصّ ولا يُسمح لها أن تبدأ بصيغة جدول.
function clean(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'number') return isFinite(v) ? v : '';
  if (typeof v === 'boolean') return v ? 1 : 0;
  let s = String(v).slice(0, MAX_TEXT);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function sheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) sh = ss.insertSheet(SHEET);
  if (sh.getLastRow() === 0) {
    sh.appendRow(COLS);
    sh.setFrozenRows(1);
  }
  return sh;
}

function reply(text) {
  return ContentService.createTextOutput(text).setMimeType(ContentService.MimeType.TEXT);
}
