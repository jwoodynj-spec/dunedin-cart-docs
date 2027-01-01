// Google Apps Script: receives beta sign-ups from beta.html, appends a row to the sheet,
// and emails the person a confirmation link. Clicking it marks the row "Verified".
//
// Setup: open the "CartDunedin Beta Sign-ups" sheet > Extensions > Apps Script, paste this,
// then Deploy > New deployment > Web app > Execute as: Me, Who has access: Anyone.
// Copy the web app URL into FORM_ENDPOINT in beta.html.
// To change this script later: Deploy > Manage deployments > Edit > New version (keeps the same URL).
// The first deploy asks you to authorize sending email and contacting external services.
// Before deploying a change to the sender, run checkSender once (it also asks for the Gmail permission).
//
// This project also needs four HTML files (Files > + > HTML), named exactly, with the contents of the
// same-named files in beta-setup/apps-script/ of the repo:
//   verification-email  confirm-success  confirm-invalid-or-expired  confirm-no-link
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
var TERMS_VERSION = '2026-12-13 v2'; // bump if the acceptance wording on beta.html changes
var MIN_FILL_MS = 1500;              // faster than this = a bot (iPhone autofill can be quick)
var MAX_PER_HOUR = 30;               // overall cap on new sign-ups
var RESEND_MIN = 10;                 // minutes before a repeat sign-up re-sends the email
var FROM_EMAIL = 'beta@cartdunedin.net'; // must be a "Send mail as" address in the Gmail account that runs this
// Page on our own site that forwards to this script's doGet. Gmail rejected emails that linked to script.google.com.
var CONFIRM_URL = 'https://cartdunedin.net/confirm.html';
var REPLY_TO = 'support@cartdunedin.net';
var SENDER_NAME = 'CartDunedin Beta';
var COL = { SUBMITTED: 1, NAME: 2, EMAIL: 3, STATUS: 10, NOTES: 11, TOKEN: 12, VERIFIED: 13 };
// Sign-ups before this got the old email that Gmail rejected (see previewResend and resendPending).
var RESEND_BEFORE = new Date('2027-01-01T18:38:00Z');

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

// The link in the email lands here, by way of confirm.html on cartdunedin.net.
function doGet(e) {
  var token = String((e && e.parameter && e.parameter.verify) || '').trim();
  if (!/^[0-9a-f]{64}$/.test(token)) return page_('confirm-no-link', 'Check your email · CartDunedin beta');
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sh = sheet_();
    var cell = sh.getRange(1, COL.TOKEN, sh.getMaxRows(), 1).createTextFinder(token).matchEntireCell(true).findNext();
    if (!cell) return page_('confirm-invalid-or-expired', 'Link didn’t work · CartDunedin beta');
    var rowNum = cell.getRow();
    if (sh.getRange(rowNum, COL.STATUS).getValue() === 'Pending verification') {
      sh.getRange(rowNum, COL.STATUS).setValue('Verified');
      sh.getRange(rowNum, COL.VERIFIED).setValue(new Date());
    }
    return page_('confirm-success', 'You’re confirmed · CartDunedin beta');
  } finally { lock.releaseLock(); }
}

function sendConfirmation_(email, name, token) {
  var link = CONFIRM_URL + '#' + token;
  var greet = name ? 'Hi ' + esc_(name) + ',' : 'Hi there,';
  // Function replacer, so a "$" in a name is never read as a replacement pattern.
  var html = HtmlService.createHtmlOutputFromFile('verification-email').getContent()
    .replace('Hi {{NAME}},', function () { return greet; })
    .split('{{LINK}}').join(link);
  var text = (name ? 'Hi ' + name + ',' : 'Hi there,') + '\n\n' +
    'Thanks for signing up for the CartDunedin beta. Confirm your email with this link:\n\n' + link + '\n\n' +
    'What happens next\n1. After you confirm, you are on the beta list.\n' +
    '2. When your spot is ready, Apple emails you a TestFlight invitation.\n' +
    '3. Open that email on your iPhone and tap View in TestFlight to install.\n\n' +
    "You'll need Apple's TestFlight app on your iPhone:\nhttps://apps.apple.com/app/testflight/id899247664\n\n" +
    "If you didn't sign up, you can ignore this email.\n\n--\nCartDunedin, Dunedin, Florida\nsupport@cartdunedin.net\nhttps://cartdunedin.net";
  // GmailApp, not MailApp: only GmailApp can send from an alias. It throws if FROM_EMAIL isn't set up.
  GmailApp.sendEmail(email, 'Confirm your email for the CartDunedin beta', text,
    { from: FROM_EMAIL, name: SENDER_NAME, replyTo: REPLY_TO, htmlBody: html });
}

// Run this from the Apps Script editor before deploying. It asks for the Gmail permission and
// checks that FROM_EMAIL can be used. It sends nothing.
function checkSender() {
  var aliases = GmailApp.getAliases().map(function (a) { return a.toLowerCase(); });
  if (aliases.indexOf(FROM_EMAIL) === -1) {
    throw new Error(FROM_EMAIL + ' is not a "Send mail as" address in this Gmail account. Found: ' + (aliases.join(', ') || 'none'));
  }
  console.log('OK: confirmation emails can be sent from ' + FROM_EMAIL);
}

// Re-send the confirmation email to people who signed up before RESEND_BEFORE and are still
// "Pending verification". Run from the editor: previewResend lists them and sends nothing;
// resendPending sends. Each row sent is marked in Notes, so running it again skips that row.
function previewResend() {
  var list = resendList_(sheet_());
  console.log(list.length + ' to resend:\n' + list.map(function (p) { return 'Row ' + p.row + ': ' + p.name + ' <' + p.email + '>'; }).join('\n'));
}
function resendPending() {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sh = sheet_();
    var list = resendList_(sh);
    list.forEach(function (p) {
      sendConfirmation_(p.email, p.name, p.token);
      sh.getRange(p.row, COL.NOTES).setValue((p.notes ? p.notes + '; ' : '') + 'Resent ' + Utilities.formatDate(new Date(), 'America/New_York', 'yyyy-MM-dd HH:mm'));
      console.log('Sent to ' + p.email);
    });
    console.log('Done: ' + list.length + ' sent.');
  } finally { lock.releaseLock(); }
}
function resendList_(sh) {
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, COL.VERIFIED).getValues().map(function (v, i) {
    return { row: i + 2, submitted: v[COL.SUBMITTED - 1], name: String(v[COL.NAME - 1]), email: String(v[COL.EMAIL - 1]).trim(),
      status: v[COL.STATUS - 1], notes: String(v[COL.NOTES - 1]), token: String(v[COL.TOKEN - 1]) };
  }).filter(function (p) {
    return p.status === 'Pending verification' && /^[0-9a-f]{64}$/.test(p.token) &&
      p.submitted instanceof Date && p.submitted < RESEND_BEFORE && p.notes.indexOf('Resent ') === -1;
  });
}

// Finds the sign-up tab and makes sure the two extra columns have headers.
function sheet_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sh.getRange(1, COL.TOKEN).getValue()) sh.getRange(1, COL.TOKEN, 1, 2).setValues([['Verification token', 'Verified at']]);
  return sh;
}
function esc_(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
// Serves one of the HTML files in this project. addMetaTag is required: HtmlService ignores the
// viewport tag inside the file, and without it the page renders zoomed out on iPhone.
function page_(file, title) {
  return HtmlService.createHtmlOutputFromFile(file)
    .setTitle(title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
