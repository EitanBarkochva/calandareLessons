/**
 * מקבל דפי נוכחות מהאתר וכותב אותם לגיליון של המקצוע.
 *
 * עותק אחד של הקוד משרת את כל המקצועות: בטבלה SHEETS כותבים לכל מקצוע את המזהה של הגיליון שלו
 * (החלק בכתובת הגיליון שבין /d/ לבין /edit). מקצוע שאין לו מזהה נכתב לגיליון שהקוד מוצמד אליו.
 *
 * הנתונים נכתבים ללשונית שבה A1 הוא "תאריך" (או ללשונית "נוכחות", שתיווצר אם אין כזו),
 * לפי העמודות: תאריך, נושא, תלמיד, סטטוס, תרגל, הערה, מפגש.
 * שליחה חוזרת של אותו מפגש מחליפה את השורות הקודמות שלו ולא מכפילה אותן.
 */
const SHEETS = {
  mech: '',  // פיזיקה – מכניקה
  elec: '',  // פיזיקה – חשמל
  cs:   ''   // מדעי המחשב
};
const SHEET_NAME = 'נוכחות';
const HEADERS = ['תאריך', 'נושא', 'תלמיד', 'סטטוס', 'תרגל', 'הערה', 'מפגש'];
const COL_N = 7; // עמודת "מפגש"

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const data = JSON.parse(e.postData.contents);
    const ss = book_(data.course);

    if (data.ping) {
      const t = ss.getSheetByName('בדיקה') || ss.insertSheet('בדיקה');
      t.appendRow([new Date(), 'החיבור עובד', data.courseName || '']);
      return ok_();
    }

    const sh = sheet_(ss);

    // מחיקת שורות קודמות של אותו מפגש (מלמטה למעלה)
    const last = sh.getLastRow();
    if (last > 1) {
      const nums = sh.getRange(2, COL_N, last - 1, 1).getValues();
      for (let i = nums.length - 1; i >= 0; i--) {
        if (nums[i][0] !== '' && Number(nums[i][0]) === Number(data.n)) sh.deleteRow(i + 2);
      }
    }

    const date = toDate_(data.date);
    const rows = (data.rows || []).map(r => [date, data.topic, r.name, r.status, r.task, r.note, data.n]);
    if (rows.length) {
      const start = sh.getLastRow() + 1;
      sh.getRange(start, 1, rows.length, HEADERS.length).setValues(rows);
      sh.getRange(start, 1, rows.length, 1).setNumberFormat('d/m/yyyy');
    }

    // מיון לפי תאריך ואז לפי מספר המפגש
    if (sh.getLastRow() > 2) {
      sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.length).sort([{column: 1, ascending: true}, {column: COL_N, ascending: true}]);
    }
    return ok_();
  } finally {
    lock.releaseLock();
  }
}

function book_(course) {
  const id = SHEETS[course];
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}

/* הלשונית שהכותרת הראשונה שלה היא "תאריך"; אם אין – לשונית "נוכחות" חדשה */
function sheet_(ss) {
  let sh = ss.getSheets().find(s => String(s.getRange(1, 1).getValue()).trim() === HEADERS[0]);
  if (!sh) {
    sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  }
  // משלים כותרות חסרות (למשל "מפגש") בלי לשנות כותרות קיימות
  const head = sh.getRange(1, 1, 1, HEADERS.length);
  const cur = head.getValues()[0];
  if (cur.some(v => v === '')) head.setValues([cur.map((v, i) => v === '' ? HEADERS[i] : v)]);
  head.setFontWeight('bold');
  sh.setFrozenRows(1);
  sh.setRightToLeft(true);
  return sh;
}

function toDate_(s) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s || '');
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : (s || '');
}

function doGet() {
  return ContentService.createTextOutput('גיליון הנוכחות מחובר ופועל.');
}

function ok_() {
  return ContentService.createTextOutput(JSON.stringify({ok: true})).setMimeType(ContentService.MimeType.JSON);
}
