// Google Apps Script: receives beta sign-ups from beta.html, appends a row to the sheet,
// and emails the person a confirmation link. Clicking it marks the row "Verified".
//
// Setup: open the "CartDunedin Beta Sign-ups" sheet > Extensions > Apps Script, paste this,
// then Deploy > New deployment > Web app > Execute as: Me, Who has access: Anyone.
// Copy the web app URL into FORM_ENDPOINT in beta.html.
// To change this script later: Deploy > Manage deployments > Edit > New version (keeps the same URL).
// The first deploy asks you to authorize sending email and contacting external services.
//
// Optional CAPTCHA (Cloudflare Turnstile): add a Script Property named TURNSTILE_SECRET
// (Project Settings > Script Properties) and put the matching site key in beta.html.
//
// Sheet columns (A-M). L and M are added automatically if missing.
// A Submitted | B Name | C Apple Account email | D iPhone / iOS | E CarPlay | F Accepted terms
// G Confirmed 18+ | H Terms version | I Accepted at (browser) | J Status | K Notes
// L Verification token | M Verified at
// Status values: "Pending verification" -> "Verified" (by link) -> you set "Invited".
var SHEET_NAME = 'Sheet1';
var TERMS_VERSION = '2026-12-11 v1'; // bump if the acceptance wording on beta.html changes
var MIN_FILL_MS = 4000;              // faster than this = a bot
var MAX_PER_HOUR = 30;               // overall cap on new sign-ups
var RESEND_MIN = 10;                 // minutes before a repeat sign-up re-sends the email
var REPLY_TO = 'support@cartdunedin.net';
var SENDER_NAME = 'CartDunedin Beta';
var COL = { EMAIL: 3, STATUS: 10, TOKEN: 12, VERIFIED: 13 };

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

    var sh = sheet_();
    var name = String(d.name || '').slice(0, 100);

    // Repeat sign-up: if still unverified, re-send the same link (at most once per RESEND_MIN minutes).
    var existing = sh.getRange('C:C').createTextFinder(email).matchEntireCell(true).matchCase(false).findNext();
    if (existing) {
      var rowNum = existing.getRow();
      var status = sh.getRange(rowNum, COL.STATUS).getValue();
      var token = sh.getRange(rowNum, COL.TOKEN).getValue();
      var cache = CacheService.getScriptCache();
      if (status === 'Pending verification' && token && !cache.get('rs' + email)) {
        cache.put('rs' + email, '1', RESEND_MIN * 60);
        sendConfirmation_(email, name, token);
      }
      return out({ ok: true });
    }

    var cache2 = CacheService.getScriptCache();
    var hour = Utilities.formatDate(new Date(), 'UTC', 'yyyyMMddHH');
    var count = Number(cache2.get('n' + hour) || 0);
    if (count >= MAX_PER_HOUR) return out({ ok: false });
    cache2.put('n' + hour, String(count + 1), 3600);

    var token2 = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
    var row = [new Date(), name, email, d.device, d.carplay, 'Yes', 'Yes', TERMS_VERSION, d.agreed_at, 'Pending verification', '', token2, '']
      .map(function (v) {
        v = (v === undefined || v === null) ? '' : v;
        // Cap lengths and keep text starting with = + - @ from being treated as a formula.
        if (typeof v === 'string') { v = v.slice(0, 200); if (/^[=+\-@]/.test(v)) v = "'" + v; }
        return v;
      });
    sh.appendRow(row);
    sendConfirmation_(email, name, token2);
    cache2.put('rs' + email, '1', RESEND_MIN * 60);
    return out({ ok: true });
  } finally { lock.releaseLock(); }
}

// The link in the email lands here.
function doGet(e) {
  var token = String((e && e.parameter && e.parameter.verify) || '').trim();
  if (!/^[0-9a-f]{64}$/.test(token)) return page_('CartDunedin beta', 'This link isn’t valid. If you signed up, check your email for the confirmation link.');
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sh = sheet_();
    var cell = sh.getRange(1, COL.TOKEN, sh.getMaxRows(), 1).createTextFinder(token).matchEntireCell(true).findNext();
    if (!cell) return page_('CartDunedin beta', 'This link isn’t valid or has expired. Please sign up again at cartdunedin.net/beta.html.');
    var rowNum = cell.getRow();
    if (sh.getRange(rowNum, COL.STATUS).getValue() === 'Pending verification') {
      sh.getRange(rowNum, COL.STATUS).setValue('Verified');
      sh.getRange(rowNum, COL.VERIFIED).setValue(new Date());
    }
    return page_('You’re confirmed', 'Thanks! Your email is confirmed. We’ll add you to the CartDunedin beta, and Apple will email you a TestFlight invitation, usually within a day. Check your spam folder if you don’t see it.');
  } finally { lock.releaseLock(); }
}

function sendConfirmation_(email, name, token) {
  var link = ScriptApp.getService().getUrl() + '?verify=' + token;
  var hi = name ? 'Hi ' + esc_(name) + ',' : 'Hi,';
  MailApp.sendEmail({
    to: email,
    subject: 'Confirm your email for the CartDunedin beta',
    name: SENDER_NAME,
    replyTo: REPLY_TO,
    body: 'Thanks for signing up for the CartDunedin beta.\n\nConfirm your email: ' + link +
          '\n\nAfter you confirm, we’ll add you to TestFlight and Apple will email you an invitation. ' +
          'If you didn’t sign up, ignore this message.\n\nCartDunedin',
    htmlBody: '<p>' + hi + '</p><p>Thanks for signing up for the CartDunedin beta.</p>' +
              '<p><a href="' + link + '" style="display:inline-block;padding:12px 22px;background:#F7820D;color:#fff;border-radius:22px;text-decoration:none;font-weight:bold">Confirm my email</a></p>' +
              '<p>After you confirm, we’ll add you to TestFlight and Apple will email you an invitation.</p>' +
              '<p style="color:#667">If you didn’t sign up, ignore this message.</p><p>CartDunedin</p>'
  });
}

// Finds the sign-up tab and makes sure the two extra columns have headers.
function sheet_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sh.getRange(1, COL.TOKEN).getValue()) sh.getRange(1, COL.TOKEN, 1, 2).setValues([['Verification token', 'Verified at']]);
  return sh;
}
function esc_(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
function page_(title, msg) {
  return HtmlService.createHtmlOutput('<div style="font:16px -apple-system,Segoe UI,sans-serif;max-width:480px;margin:48px auto;padding:0 20px;color:#0F2C41"><h2>' +
    esc_(title) + '</h2><p style="line-height:1.6">' + esc_(msg) + '</p></div>').setTitle('CartDunedin beta');
}
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
