/**
 * BRWSM Agency — onboarding receiver (Google Apps Script)
 * Saves every portal autosave/submission to the sheet "Submissions" (one row per client, updated in place)
 * and emails NOTIFY when a client submits.
 */
const NOTIFY = 'info@browsomepro.com';
const SHEET = 'Submissions';

function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const a = d.answers || {};
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
    const head = ['id','status','updated','company','contact_name','contact_email','website','model','services','budget','unknown','access','answers_json'];
    if (sh.getLastRow() === 0) { sh.appendRow(head); sh.setFrozenRows(1); }
    const row = [d.id, d.status, new Date(), a.company||'', a.contact_name||'', a.contact_email||'', a.website||'',
      [].concat(a.model||[]).join(', '), [].concat(a.services||[]).join(', '), a.budget||'',
      (d.unknown||[]).join(', '), JSON.stringify(d.access||{}), JSON.stringify(d)];
    const ids = sh.getLastRow() > 1 ? sh.getRange(2,1,sh.getLastRow()-1,1).getValues().map(r=>r[0]) : [];
    const i = ids.indexOf(d.id);
    const wasSubmitted = i >= 0 && sh.getRange(i+2,2).getValue() === 'submitted';
    if (i >= 0) sh.getRange(i+2,1,1,row.length).setValues([row]); else sh.appendRow(row);
    if (d.status === 'submitted' && !wasSubmitted) {
      MailApp.sendEmail(NOTIFY, 'New onboarding submitted: ' + (a.company||'client'),
        (a.contact_name||'') + ' (' + (a.contact_email||'') + ') submitted the onboarding questionnaire.\n\n' +
        'Open the sheet: ' + ss.getUrl() + '\n\nPaste the answers_json cell into BRWSM client intelligence to analyse.');
    }
    return ContentService.createTextOutput('ok');
  } finally { lock.releaseLock(); }
}

function doGet() { return ContentService.createTextOutput('BRWSM onboarding receiver is running.'); }
