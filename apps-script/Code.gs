/**
 * מקבל דפי נוכחות מהאתר וכותב אותם לגיליון.
 * מדביקים את הקוד הזה בגיליון הנוכחות של כל מקצוע: הרחבות ← Apps Script.
 * שליחה חוזרת של אותו מפגש מחליפה את השורות הקודמות שלו ולא מכפילה אותן.
 */
const SHEET_NAME = 'נוכחות';
const HEADERS = ['זמן שליחה', 'מפגש', 'תאריך המפגש', 'נושא', 'שם התלמיד', 'נוכחות', 'ביצע מטלה', 'הערה', 'מזהה תלמיד'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const data = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    if (data.ping) {
      const t = ss.getSheetByName('בדיקה') || ss.insertSheet('בדיקה');
      t.appendRow([new Date(), 'החיבור עובד', data.courseName || '']);
      return ok_();
    }

    let sh = ss.getSheetByName(SHEET_NAME);
    if (!sh) {
      sh = ss.insertSheet(SHEET_NAME);
      sh.appendRow(HEADERS);
      sh.setFrozenRows(1);
      sh.setRightToLeft(true);
      sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#dbe8f5');
    }

    // מחיקת שורות קודמות של אותו מפגש (מלמטה למעלה)
    const last = sh.getLastRow();
    if (last > 1) {
      const nums = sh.getRange(2, 2, last - 1, 1).getValues();
      for (let i = nums.length - 1; i >= 0; i--) {
        if (Number(nums[i][0]) === Number(data.n)) sh.deleteRow(i + 2);
      }
    }

    const sent = new Date(data.sentAt);
    const rows = (data.rows || []).map(r => [sent, data.n, data.date, data.topic, r.name, r.status, r.task, r.note, r.sid]);
    if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, HEADERS.length).setValues(rows);

    // מיון לפי מספר המפגש
    if (sh.getLastRow() > 2) sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.length).sort({column: 2, ascending: true});
    return ok_();
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return ContentService.createTextOutput('גיליון הנוכחות מחובר ופועל.');
}

function ok_() {
  return ContentService.createTextOutput(JSON.stringify({ok: true})).setMimeType(ContentService.MimeType.JSON);
}
