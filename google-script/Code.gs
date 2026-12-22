// פתקים לבריף – receives notes and incidents from the app and writes them to the sheet.
// Notes → first tab. Incidents → tab "אירועים" (Claude moves them to the incident log).
const SHEET_ID = '1uj8luip63Nq7_eukryeZQmGeO39hGOyVtC78ebJEwPo';
const LOG_ID = '14bkPtjn7qJVTYnpgnTgl0iqzD8v0Tf9RLUXRD_TCwls'; // יומן אירועים חריגים - אנדורה 2027
const STATUSES = ['טרם דווח', 'דווח', 'בטיפול', 'סגור'];

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() { return out_({ ok: true, app: "brief-notes", v: 5 }); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    // One-time access code: set Script property CODE (Project settings → Script properties). If empty, anyone with the link may post.
    const need = PropertiesService.getScriptProperties().getProperty('CODE');
    if (need && String(d.code || '') !== need) return out_({ ok: false, error: 'code' });
    const ss = SpreadsheetApp.openById(SHEET_ID);

    if (d.action === 'check') { // what happened to each item the app sent: column E (used) and F (status)
      const maps = {}, states = {};
      const get_ = isInc => {
        const k = isInc ? 'i' : 'n';
        if (!maps[k]) {
          const s = isInc ? ss.getSheetByName('אירועים') : ss.getSheets()[0]; const m = {};
          if (s && s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, 6).getValues().forEach(r => { m[String(r[3])] = { e: String(r[4] || ''), f: String(r[5] || '') }; });
          maps[k] = m;
        }
        return maps[k];
      };
      (d.items || []).slice(0, 300).forEach(it => { const v = get_(it.kind === 'incident')[String(it.id)]; if (v) states[it.id] = v; });
      let banner = '';
      const ms = ss.getSheetByName('מצב'); // tab "מצב": A = week (YYYY-MM-DD), B = text shown in the app (e.g. the draft to Tal is ready)
      if (ms && ms.getLastRow() > 0 && d.week) ms.getRange(1, 1, ms.getLastRow(), 2).getDisplayValues().forEach(r => { if (r[0] === String(d.week)) banner = r[1]; });
      return out_({ ok: true, states, banner });
    }

    if (d.action === 'guests') { // tab "אורחים": A group (arrival Sunday YYYY-MM-DD) | B name | C PNR | D hotel
      const gs = ss.getSheetByName('אורחים'); let list = [];
      if (gs && gs.getLastRow() > 1) list = gs.getRange(2, 1, gs.getLastRow() - 1, 4).getDisplayValues().filter(r => r[0] === String(d.group) && r[1]).map(r => [r[1], r[2], r[3]]);
      return out_({ ok: true, guests: list.slice(0, 800) });
    }

    const inc = d.kind === 'incident';
    let sh = inc ? ss.getSheetByName('אירועים') : ss.getSheets()[0];
    if (!sh) {
      sh = ss.insertSheet('אירועים');
      sh.appendRow(['נשלח', 'שבוע (עד יום א\')', 'אירוע', 'מזהה', 'נרשם ביומן', 'סטטוס דיווח', 'תאריך האירוע']);
      sh.setFrozenRows(1); sh.setRightToLeft(true);
    }
    if (inc && !sh.getRange(1, 6).getValue()) sh.getRange(1, 6).setValue('סטטוס דיווח');
    if (inc && !sh.getRange(1, 7).getValue()) sh.getRange(1, 7).setValue('תאריך האירוע');
    const id = String(d.id || '').slice(0, 64);
    const last = sh.getLastRow();
    const ids = last > 1 ? sh.getRange(2, 4, last - 1, 1).getValues().map(r => String(r[0])) : [];

    if (d.action === 'status') {
      const i = id ? ids.indexOf(id) : -1;
      const st = STATUSES.indexOf(d.status) >= 0 ? d.status : '';
      if (i < 0 || !st) return out_({ ok: false, error: 'not-found' });
      sh.getRange(i + 2, 6).setValue(st);
      // already in the incident log? update its status column (I) too
      const m = String(sh.getRange(i + 2, 5).getValue()).match(/שורה\s*(\d+)/);
      if (m) {
        const log = SpreadsheetApp.openById(LOG_ID);
        (log.getSheetByName('גיליון1') || log.getSheets()[0]).getRange(Number(m[1]), 9).setValue(st);
      }
      return out_({ ok: true, logged: !!m });
    }

    if (d.action === 'edit') { // change the text of an item that has not been used yet
      const i = id ? ids.indexOf(id) : -1;
      if (i < 0) return out_({ ok: false, error: 'not-found' });
      if (String(sh.getRange(i + 2, 5).getValue()).trim()) return out_({ ok: false, error: 'used' });
      let t = String(d.text || '').trim().slice(0, 5000);
      if (!t) return out_({ ok: false, error: 'empty' });
      if (/^[=+\-@]/.test(t)) t = "'" + t;
      sh.getRange(i + 2, 3).setValue(t);
      return out_({ ok: true });
    }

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
    if (inc && /^\d{4}-\d{2}-\d{2}$/.test(String(d.date || ''))) { // the day the incident happened, kept as text DD/MM/YYYY
      const p = d.date.split('-'); sh.getRange(sh.getLastRow(), 7).setNumberFormat('@').setValue(p[2] + '/' + p[1] + '/' + p[0]);
    }
    return out_({ ok: true });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
