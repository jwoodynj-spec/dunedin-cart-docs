// Google Apps Script: receives beta sign-ups from beta.html and appends a row to the sheet.
// Setup: open the "CartDunedin Beta Sign-ups" sheet > Extensions > Apps Script, paste this,
// then Deploy > New deployment > Web app > Execute as: Me, Who has access: Anyone.
// Copy the web app URL into FORM_ENDPOINT in beta.html.
var SHEET_NAME = 'Sheet1';
var TERMS_VERSION = '2026-12-11 v1'; // bump if the acceptance wording on beta.html changes

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var d = JSON.parse(e.postData.contents);
    var email = String(d.apple_account_email || '').trim();
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) || d.agreed_to_beta_terms !== 'yes' || d.over_18 !== 'yes') {
      return out({ ok: false });
    }
    var sh = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
    // Plain text so names/devices starting with = + - @ are never treated as formulas.
    var row = [new Date(), d.name, email, d.device, d.carplay, 'Yes', 'Yes', TERMS_VERSION, d.agreed_at, 'New', '']
      .map(function (v, i) { v = (v === undefined || v === null) ? '' : v; return (typeof v === 'string' && /^[=+\-@]/.test(v)) ? "'" + v : v; });
    sh.appendRow(row);
    return out({ ok: true });
  } finally { lock.releaseLock(); }
}
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
