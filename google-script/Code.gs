// פתקים לבריף – receives notes and incidents from the app and writes them to the sheet.
// Notes → first tab. Incidents → tab "אירועים" (Claude moves them to the incident log).
const SHEET_ID = '1uj8luip63Nq7_eukryeZQmGeO39hGOyVtC78ebJEwPo';

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() { return out_({ ok: true, app: "brief-notes", v: 2 }); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const inc = d.kind === 'incident';
    let sh = inc ? ss.getSheetByName('אירועים') : ss.getSheets()[0];
    if (!sh) {
      sh = ss.insertSheet('אירועים');
      sh.appendRow(['נשלח', 'שבוע (עד יום א\')', 'אירוע', 'מזהה', 'נרשם ביומן']);
      sh.setFrozenRows(1); sh.setRightToLeft(true);
    }
    const id = String(d.id || '').slice(0, 64);
    const last = sh.getLastRow();
    const ids = last > 1 ? sh.getRange(2, 4, last - 1, 1).getValues().map(r => String(r[0])) : [];

    if (d.action === 'delete') {
      const i = id ? ids.indexOf(id) : -1;
      if (i < 0) return out_({ ok: true, gone: true });
      if (String(sh.getRange(i + 2, 5).getValue()).trim()) return out_({ ok: false, error: 'used' });
      sh.deleteRow(i + 2);
      return out_({ ok: true });
    }

    let text = String(d.text || '').trim().slice(0, 5000);
    if (!text) return out_({ ok: false, error: 'empty' });
    if (id && ids.indexOf(id) >= 0) return out_({ ok: true, dup: true });
    if (/^[=+\-@]/.test(text)) text = "'" + text;
    const at = Number(d.at) ? new Date(Number(d.at)) : new Date();
    sh.appendRow([at, String(d.week || '').slice(0, 10), text, id, '']);
    return out_({ ok: true });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
