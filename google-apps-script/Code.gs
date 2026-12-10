/**
 * הוצאות ירח דבש: Google Sheets כמסד נתונים
 *
 * 1. שנו את TOKEN לסיסמה ארוכה משלכם (את אותה סיסמה מקלידים באפליקציה).
 * 2. Deploy → New deployment → Web app → Execute as: Me, Who has access: Anyone → Deploy.
 * 3. מעתיקים את כתובת ה-Web app לאפליקציה (מסך "סנכרון וגיבוי").
 */
const TOKEN = 'CHANGE-ME-to-a-long-random-password';

const SHEET = 'הוצאות';
const COLS = [
  ['id', 'מזהה'],
  ['date', 'תאריך חיוב'],
  ['on', 'מתי קרה'],
  ['onEnd', "עד (צ'ק-אאוט)"],
  ['cat', 'קטגוריה'],
  ['desc', 'תיאור'],
  ['amount', 'סכום'],
  ['cur', 'מטבע'],
  ['rate', 'שער'],
  ['ils', 'בש"ח'],
  ['country', 'מדינה'],
  ['created', 'נוצר'],
  ['updated', 'עודכן'],
];
const CAT_NAMES = {
  flights: 'טיסות', hotels: 'מלונות', attractions: 'אטרקציות', food: 'אוכל ושתייה',
  transport: 'תחבורה', other: 'קניות ואחר', cash: 'משיכת מזומן',
};
const CAT_IDS = Object.fromEntries(Object.entries(CAT_NAMES).map(([k, v]) => [v, k]));
const DATE_KEYS = ['date', 'on', 'onEnd'];

function doGet() {
  return json({ ok: true, hint: 'POST only' });
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json({ ok: false, error: 'bad json' }); }
  if (!body || body.token !== TOKEN) return json({ ok: false, error: 'bad token' });

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_();
    const ops = Array.isArray(body.ops) ? body.ops : [];

    // current rows
    let rows = readAll_(sh);
    const index = new Map(rows.map((r, i) => [r.id, i]));

    // upserts (newer "updated" wins)
    const toAppend = [];
    ops.filter(o => o && o.op === 'upsert' && o.item && typeof o.item.id === 'string').forEach(o => {
      const item = o.item;
      if (index.has(item.id)) {
        const i = index.get(item.id);
        if ((+item.updated || 0) >= (+rows[i].updated || 0)) {
          sh.getRange(i + 2, 1, 1, COLS.length).setValues([toRow_(item)]);
          rows[i] = item;
        }
      } else {
        index.set(item.id, -1);
        toAppend.push(toRow_(item));
      }
    });
    if (toAppend.length) {
      sh.getRange(sh.getLastRow() + 1, 1, toAppend.length, COLS.length).setValues(toAppend);
    }

    // deletes: remove the row from the sheet
    const delIds = new Set(ops.filter(o => o && o.op === 'delete' && typeof o.id === 'string').map(o => o.id));
    if (delIds.size) {
      const ids = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0])) : [];
      for (let i = ids.length - 1; i >= 0; i--) {
        if (delIds.has(ids[i])) sh.deleteRow(i + 2);
      }
    }

    // rates live in script properties
    const props = PropertiesService.getScriptProperties();
    if (body.rates && typeof body.rates === 'object') props.setProperty('rates', JSON.stringify(body.rates));
    const rates = JSON.parse(props.getProperty('rates') || 'null');

    SpreadsheetApp.flush();
    return json({ ok: true, expenses: readAll_(sh), rates });
  } finally {
    lock.releaseLock();
  }
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS.map(c => c[1])]).setFontWeight('bold').setBackground('#f3f3f3');
    sh.setFrozenRows(1);
    sh.setRightToLeft(true);
    sh.getRange('B:D').setNumberFormat('@'); // dates kept as plain yyyy-mm-dd text
    sh.getRange('J:J').setNumberFormat('"₪"#,##0');
  }
  return sh;
}

function readAll_(sh) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  return sh.getRange(2, 1, n, COLS.length).getValues()
    .filter(r => r[0] !== '' && r[0] != null)
    .map(r => {
      const o = {};
      COLS.forEach(([k], i) => {
        let v = r[i];
        if (v instanceof Date) v = Utilities.formatDate(v, tz, 'yyyy-MM-dd');
        if (v === '') v = null;
        o[k] = v;
      });
      o.id = String(o.id);
      o.cat = CAT_IDS[o.cat] || o.cat || 'other';
      ['amount', 'rate', 'ils', 'created', 'updated'].forEach(k => { o[k] = o[k] == null ? null : Number(o[k]); });
      DATE_KEYS.forEach(k => { if (o[k] != null) o[k] = String(o[k]); });
      return o;
    });
}

function toRow_(item) {
  return COLS.map(([k]) => {
    let v = item[k];
    if (k === 'cat') v = CAT_NAMES[v] || v;
    if (v == null) return '';
    if (typeof v === 'string' && /^[=+\-@]/.test(v)) v = "'" + v; // keep text as text
    return v;
  });
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
