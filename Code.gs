/**
 * Доод эгнээний үсгүүд — Google Sheet сервер
 * Google Sheet > Extensions (Өргөтгөл) > Apps Script дотор хуулна.
 * Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 */

// Багшийн нууц үг. Солих бол энд өөрчлөөд дахин Deploy (New version) хийнэ.
const TEACHER_PASS = 'Dornod1234';

const SHEET_NAME = 'Сурагчид';
const HEAD = ['ID', 'Сургууль', 'Анги', 'Нэр',
              'Дасгал 12·1', 'Дасгал 12·2', 'Дасгал 13', 'Одоо',
              'Тест', 'Түвшин', 'Сайн хийсэн', 'Хэцүү байсан', 'Анхаарах', 'Сүүлд', 'data'];
const DATA_COL = HEAD.length - 1;
const EX = { '12a': 'Дасгал 12·1', '12b': 'Дасгал 12·2', '13': 'Дасгал 13' };
const LEVELS = ['', 'Түвшин I', 'Түвшин II', 'Түвшин III', 'Түвшин IV'];

function sheet_() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(SHEET_NAME);
  if (!s) {
    s = ss.insertSheet(SHEET_NAME);
    s.appendRow(HEAD);
    s.setFrozenRows(1);
    s.getRange(1, 1, 1, HEAD.length).setFontWeight('bold');
  }
  return s;
}
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function rows_() {
  const s = sheet_();
  const n = s.getLastRow();
  if (n < 2) return [];
  return s.getRange(2, 1, n - 1, HEAD.length).getValues();
}
function parse_(r) { try { return JSON.parse(r[DATA_COL]); } catch (e) { return null; } }
function txt_(v) { return "'" + String(v == null ? '' : v); }

function exCell_(r) {
  if (!r) return '';
  if (r.done && r.best) return '✓ ' + r.best.wpm + ' үг/мин · ' + r.best.acc + '%';
  if (r.len) return 'бичиж байна';
  return '';
}
function now_(st) {
  const w = st.cur && st.cur.where;
  if (w === 'fin') return 'Үнэлгээ илгээсэн';
  if (w === 'assess') return 'Үнэлгээ рүү';
  if (w && w.indexOf('next:') === 0) return '→ ' + (EX[w.slice(5)] || '');
  if (EX[w]) return EX[w];
  return 'Бүртгүүлсэн';
}
function toRow_(st) {
  const ex = st.ex || {};
  const a = st.asm;
  return [
    st.sid, txt_(st.school), txt_(st.cls), txt_(st.name),
    txt_(exCell_(ex['12a'])), txt_(exCell_(ex['12b'])), txt_(exCell_(ex['13'])), txt_(now_(st)),
    txt_(a ? a.score + '/' + (a.total || 8) : ''), txt_(a ? LEVELS[a.level] || '' : ''),
    txt_(a ? a.best : ''), txt_(a ? a.hard : ''), txt_(a ? a.next : ''),
    new Date(st.updated || Date.now()),
    JSON.stringify(st)
  ];
}
function valid_(st) {
  return st && typeof st.sid === 'string' && /^s[a-z0-9]{4,30}$/.test(st.sid)
    && typeof st.name === 'string' && st.name.length <= 80
    && typeof st.school === 'string' && st.school.length <= 60
    && typeof st.cls === 'string' && st.cls.length <= 12
    && JSON.stringify(st).length < 40000;
}

function doGet() {
  return out_({ status: 'ok', hello: 'Доод эгнээний үсгүүд сервер ажиллаж байна' });
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (x) { return out_({ status: 'error' }); }
  const a = b.action;

  if (a === 'auth') return out_({ status: b.pass === TEACHER_PASS ? 'ok' : 'bad' });

  if (a === 'list') {
    if (b.pass !== TEACHER_PASS) return out_({ status: 'bad' });
    return out_({ status: 'ok', students: rows_().map(parse_).filter(Boolean) });
  }

  if (a === 'get') {
    const st = rows_().map(parse_).find(s => s && s.sid === b.sid);
    return out_({ status: 'ok', student: st || null });
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (a === 'save') {
      const st = b.student;
      if (!valid_(st)) return out_({ status: 'error' });
      const s = sheet_();
      const i = rows_().findIndex(r => r[0] === st.sid);
      const row = toRow_(st);
      if (i < 0) s.appendRow(row);
      else s.getRange(i + 2, 1, 1, row.length).setValues([row]);
      return out_({ status: 'ok' });
    }
    if (a === 'delete') {
      if (b.pass !== TEACHER_PASS) return out_({ status: 'bad' });
      const ids = Array.isArray(b.sids) ? b.sids : [];
      const s = sheet_();
      const all = rows_();
      for (let i = all.length - 1; i >= 0; i--) if (ids.indexOf(all[i][0]) >= 0) s.deleteRow(i + 2);
      return out_({ status: 'ok' });
    }
  } finally {
    lock.releaseLock();
  }
  return out_({ status: 'error' });
}
