/**
 * Who's on the line? — results collector
 * Paste into Extensions → Apps Script of your Google Sheet,
 * then Deploy → New deployment → Web app (Execute as: Me, Who has access: Anyone).
 */
const SHEETS = {
  login:    ['Time', 'Name', 'Email'],
  result:   ['Time', 'Name', 'Email', 'Call', 'Caller', 'Guess', 'Points', 'Bonus', 'Score', 'Max', 'Hints', 'Seconds', 'Answers'],
  complete: ['Time', 'Name', 'Email', 'Total', 'Max']
};
const TAB = { login: 'Logins', result: 'Results', complete: 'Completed' };

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    const kind = SHEETS[d.action] ? d.action : null;
    if (!kind) return out({ ok: false, error: 'unknown action' });
    const sheet = getSheet(TAB[kind], SHEETS[kind]);
    const row = {
      login:    [new Date(), d.name, d.email],
      result:   [new Date(), d.name, d.email, d.call, d.caller, d.guess, d.points, d.bonus, d.score, d.max, d.hints, d.seconds, d.path],
      complete: [new Date(), d.name, d.email, d.total, d.max]
    }[kind].map(clean);
    sheet.appendRow(row);
    return out({ ok: true });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  }
}

function doGet() { return out({ ok: true, service: 'whos-on-the-line' }); }

function getSheet(name, header) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(header);
    sh.getRange(1, 1, 1, header.length).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

// Stops values that start with = + - @ from running as formulas in the sheet
function clean(v) {
  if (typeof v === 'string') {
    v = v.slice(0, 2000);
    if (/^[=+\-@]/.test(v)) v = "'" + v;
  }
  return v;
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
