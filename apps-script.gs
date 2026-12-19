/**
 * Google Apps Script — מקבל תשובות מהמטלה וכותב שורה אחת לכל משתתף בגיליון.
 * התקנה: ראו README.md
 */
const SHEET_NAME = "data";

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);                       // מונע התנגשות כשכמה אנשים שולחים בו-זמנית
  try {
    const data = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);

    // כותרות: נוצרות בשליחה הראשונה (ומתווספות אם מופיע שדה חדש)
    let header = sheet.getLastColumn() > 0
      ? sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0] : [];
    Object.keys(data).forEach(k => { if (header.indexOf(k) === -1) header.push(k); });
    sheet.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight("bold");
    sheet.setFrozenRows(1);

    // מניעת כפילות אם אותו משתתף נשלח פעמיים (למשל ניסיון חוזר)
    const idCol = header.indexOf("participant_id") + 1;
    if (sheet.getLastRow() > 1) {
      const ids = sheet.getRange(2, idCol, sheet.getLastRow() - 1, 1).getValues().flat();
      if (ids.indexOf(data.participant_id) !== -1) return out({ ok: true, duplicate: true });
    }

    sheet.appendRow(header.map(h => (h in data ? data[h] : "")));
    return out({ ok: true });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() { return out({ ok: true, info: "endpoint is alive" }); }

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
