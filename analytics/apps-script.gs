/**
 * قافلة المجرّة: مستقبِل إحصاءات اللعب (النسخة 2).
 * يُلصق في Google Apps Script المرتبط بجدول Google Sheets (الإضافات ← Apps Script)،
 * ثم يُنشر تطبيق ويب (انظر analytics/README.md).
 *
 * - ورقة "levels": صف واحد لكل محاولة مرحلة.
 * - ورقة "events": بقية الأحداث (الفتح، الموافقة، الشراء، التصفير، الخروج، الأخطاء).
 *
 * الكتابة بحسب اسم العمود في صف العناوين لا بحسب ترتيبه: إذا أُضيف حقل جديد هنا يُضاف عموده
 * في آخر الورقة وحده، ولا تتحرك الأعمدة ولا الصفوف القديمة.
 */
const VERSION = 2;
const LEVELS = 'levels';
const EVENTS = 'events';
const COMMON = ['received', 'client_time', 'version', 'device', 'session', 'seq', 'os'];
const LEVEL_COLS = COMMON.concat([
  'attempt', 'level', 'world', 'result', 'cause', 'seconds', 'stars', 'coins_earned',
  'wave', 'waves', 'leaked', 'leaks_by_wave', 'vehicles_lost',
  'points_caught', 'points_missed', 'blue_caught', 'blue_missed', 'gold_caught', 'gold_missed',
  'flee_caught', 'flee_missed', 'red_caught', 'red_avoided',
  'vehicles', 'vehicles_max', 'vehicles_gained', 'curve', 'stacks', 'caps', 'guards', 'got_dmg', 'got_rate', 'got_spread',
  'boss', 'boss_vehicles', 'boss_seconds', 'boss_left_pct', 'boss_shield', 'boss_split',
  'kills_norm', 'kills_zig', 'kills_split', 'kills_mini', 'kills_big',
  'leaked_norm', 'leaked_zig', 'leaked_split', 'leaked_mini', 'leaked_big',
  'off_road_pct', 'leaves', 'fps_avg', 'fps_low',
  'up_dmg', 'up_rate', 'up_start', 'wallet', 'unlocked', 'extra', 'heat'
]);
const EVENT_COLS = COMMON.concat([
  'event', 'item', 'item_level', 'cost', 'attempt', 'level', 'wave', 'seconds', 'message',
  'platform', 'screen', 'stars', 'wallet', 'unlocked', 'up_dmg', 'up_rate', 'up_start', 'extra'
]);
const FROM_BATCH = { version: 'v', device: 'd', session: 's', os: 'o' };
const TIME_COLS = ['received', 'client_time'];
// نصّ صريح: حتى لا يحوّل الجدول قيمة مثل "2,9" إلى رقم أو تاريخ
const TEXT_COLS = ['version', 'device', 'session', 'attempt', 'curve', 'leaks_by_wave', 'screen', 'message', 'extra'];
const LONG_COLS = ['curve', 'leaks_by_wave', 'message', 'extra'];
const MAX_EVENTS = 60;   // أقصى عدد أحداث في الطلب الواحد
const MAX_TEXT = 80;     // أقصى طول للنص العادي
const MAX_LONG = 300;    // أقصى طول للأعمدة الطويلة

function doPost(e) {
  let data;
  try { data = JSON.parse(e.postData.contents); } catch (err) { return reply('bad json'); }
  if (!data || !Array.isArray(data.ev)) return reply('no events');
  const evs = data.ev.slice(0, MAX_EVENTS)
    .filter(ev => ev && typeof ev === 'object' && /^[a-z_]{1,20}$/.test(ev.event));
  if (!evs.length) return reply('no events');
  const now = new Date();
  const levels = evs.filter(ev => ev.event === 'level_end');
  const others = evs.filter(ev => ev.event !== 'level_end');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (levels.length) writeLevels(levels, data, now);
    if (others.length) append(openSheet(EVENTS, EVENT_COLS), others, data, now);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return reply('ok ' + evs.length);
}

function doGet() { return reply('galaxy-convoy analytics: ok (v' + VERSION + ')'); }

/* صف واحد لكل محاولة: إذا أخفى اللاعب الصفحة أثناء المرحلة يُسجَّل صف نتيجته leave،
   فإن عاد وأكمل يُستبدل الصف نفسه بالنتيجة الأخيرة. leaves > 0 تعني أن للمحاولة صفاً سابقاً محتملاً. */
function writeLevels(evs, data, now) {
  const t = openSheet(LEVELS, LEVEL_COLS);
  const latest = {};
  evs.forEach(ev => { if (ev.attempt) latest[ev.attempt] = ev; });
  const fresh = [];
  evs.filter(ev => !ev.attempt || latest[ev.attempt] === ev).forEach(ev => {
    const row = ev.leaves > 0 ? findAttempt(t, ev.attempt) : 0;
    if (!row) { fresh.push(ev); return; }
    const old = t.sheet.getRange(row, 1, 1, t.header.length).getValues()[0];
    if (Number(old[t.header.indexOf('seq')]) > Number(ev.seq)) return; // وصل متأخراً: الصف أحدث منه
    const vals = t.header.map((h, i) => LEVEL_COLS.indexOf(h) < 0 ? old[i] : cell(h, ev, data, now, t.header));
    write(t, row, [vals]);
  });
  if (fresh.length) append(t, fresh, data, now);
}

function findAttempt(t, id) {
  const last = t.sheet.getLastRow();
  if (!id || last < 2) return 0;
  const hit = t.sheet.getRange(2, t.header.indexOf('attempt') + 1, last - 1, 1)
    .createTextFinder(String(id)).matchEntireCell(true).findNext();
  return hit ? hit.getRow() : 0;
}

/* يفتح الورقة أو ينشئها، ويضيف في آخرها أي عمود ناقص من cols */
function openSheet(name, cols) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(name) || ss.insertSheet(name);
  const width = sheet.getLastColumn();
  const header = width ? sheet.getRange(1, 1, 1, width).getValues()[0].map(String) : [];
  const missing = cols.filter(c => header.indexOf(c) < 0);
  if (missing.length) {
    const short = header.length + missing.length - sheet.getMaxColumns();
    if (short > 0) sheet.insertColumnsAfter(sheet.getMaxColumns(), short);
    sheet.getRange(1, header.length + 1, 1, missing.length).setValues([missing]);
    sheet.setFrozenRows(1);
  }
  return { sheet: sheet, header: header.concat(missing) };
}

function append(t, evs, data, now) {
  const rows = evs.map(ev => t.header.map(h => cell(h, ev, data, now, t.header)));
  const first = t.sheet.getLastRow() + 1;
  const short = first + rows.length - 1 - t.sheet.getMaxRows();
  if (short > 0) t.sheet.insertRowsAfter(t.sheet.getMaxRows(), short + 200); // الورقة تبدأ بـ 1000 صف فقط
  write(t, first, rows);
}

function write(t, row, rows) {
  t.header.forEach((h, i) => {
    const format = TEXT_COLS.indexOf(h) >= 0 ? '@' : TIME_COLS.indexOf(h) >= 0 ? 'yyyy-mm-dd hh:mm:ss' : '';
    if (format) t.sheet.getRange(row, i + 1, rows.length, 1).setNumberFormat(format);
  });
  t.sheet.getRange(row, 1, rows.length, t.header.length).setValues(rows);
}

function cell(col, ev, data, now, header) {
  if (col === 'received') return now;
  if (col === 'client_time') return typeof ev.ts === 'number' && isFinite(ev.ts) ? new Date(ev.ts) : '';
  if (col === 'extra') {
    const rest = {};
    Object.keys(ev).forEach(k => {
      if (header.indexOf(k) < 0 && k !== 'ts' && !(k === 'event' && ev.event === 'level_end')) rest[k] = ev[k];
    });
    return Object.keys(rest).length ? clean(JSON.stringify(rest), MAX_LONG) : '';
  }
  return clean(col in FROM_BATCH ? data[FROM_BATCH[col]] : ev[col], LONG_COLS.indexOf(col) >= 0 ? MAX_LONG : MAX_TEXT);
}

// أرقام وقيم منطقية كما هي، والنصوص تُقصّ ولا يُسمح لها أن تبدأ بصيغة جدول.
function clean(v, max) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'number') return isFinite(v) ? v : '';
  if (typeof v === 'boolean') return v ? 1 : 0;
  let s = typeof v === 'object' ? JSON.stringify(v) : String(v);
  s = s.slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function reply(text) {
  return ContentService.createTextOutput(text).setMimeType(ContentService.MimeType.TEXT);
}
