// Google Apps Script: receives beta sign-ups from beta.html and appends a row to the sheet.
// Setup: open the "CartDunedin Beta Sign-ups" sheet > Extensions > Apps Script, paste this,
// then Deploy > New deployment > Web app > Execute as: Me, Who has access: Anyone.
// Copy the web app URL into FORM_ENDPOINT in beta.html.
// To change this script later: Deploy > Manage deployments > Edit > New version (keeps the same URL).
//
// Optional CAPTCHA (Cloudflare Turnstile): add a Script Property named TURNSTILE_SECRET
// (Project Settings > Script Properties) and put the matching site key in beta.html.
var SHEET_NAME = 'Sheet1';
var TERMS_VERSION = '2026-12-11 v1'; // bump if the acceptance wording on beta.html changes
var MIN_FILL_MS = 4000;              // faster than this = a bot
var MAX_PER_HOUR = 30;               // overall cap; real sign-ups are far below this

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var d = JSON.parse(e.postData.contents);
    var email = String(d.apple_account_email || '').trim().toLowerCase();
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) || email.length > 120 ||
        d.agreed_to_beta_terms !== 'yes' || d.over_18 !== 'yes') return out({ ok: false });
    if (!(Number(d.elapsed_ms) >= MIN_FILL_MS)) return out({ ok: false });

    var secret = PropertiesService.getScriptProperties().getProperty('TURNSTILE_SECRET');
    if (secret) {
      var r = UrlFetchApp.fetch('https://challenges.cloudflare.com/turnstile/v0/siteverify',
        { method: 'post', payload: { secret: secret, response: String(d.turnstile || '') }, muteHttpExceptions: true });
      if (!JSON.parse(r.getContentText()).success) return out({ ok: false });
    }

    var cache = CacheService.getScriptCache();
    var hour = Utilities.formatDate(new Date(), 'UTC', 'yyyyMMddHH');
    var count = Number(cache.get('n' + hour) || 0);
    if (count >= MAX_PER_HOUR) return out({ ok: false });
    cache.put('n' + hour, String(count + 1), 3600);

    var sh = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
    // Skip a repeat of the same email (one row per person).
    if (sh.getRange('C:C').createTextFinder(email).matchEntireCell(true).matchCase(false).findNext()) return out({ ok: true });

    // Cap lengths, and keep text starting with = + - @ from being treated as a formula.
    var row = [new Date(), d.name, email, d.device, d.carplay, 'Yes', 'Yes', TERMS_VERSION, d.agreed_at, 'New', '']
      .map(function (v) {
        v = (v === undefined || v === null) ? '' : v;
        if (typeof v === 'string') { v = v.slice(0, 200); if (/^[=+\-@]/.test(v)) v = "'" + v; }
        return v;
      });
    sh.appendRow(row);
    return out({ ok: true });
  } finally { lock.releaseLock(); }
}
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
