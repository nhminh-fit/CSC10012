/**
 * "Ask Ms. Minh" backend for the CSC10012 Final Review page.
 *
 * Setup (once):
 *  1. Create a new Google Sheet (e.g. "CSC10012 - Ask Ms. Minh").
 *  2. Extensions → Apps Script. Delete the sample code, paste this file, Save.
 *  3. Deploy → New deployment → type "Web app".
 *       Execute as: Me      Who has access: Anyone
 *     Click Deploy, allow the permissions, copy the Web app URL (…/exec).
 *  4. Put that URL into ASK_URL in index.html.
 *
 * Every question is logged as a row in the "Questions" tab (no email per question).
 * Reply to students from your own mailbox using the Email column.
 *
 * Each finished quiz topic is logged in the "Activity" tab (name, topic, right/total, score).
 *
 * Daily reminder: in the Apps Script editor pick "setupDailyDigest" in the function
 * menu and click Run (once). Every evening around 20:00 you get ONE email listing the
 * questions that came in since the last reminder; no new questions → no email.
 * After editing this code: Deploy → Manage deployments → Edit → Version: New version.
 */

const SHEET_NAME = 'Questions';
const ACTIVITY_SHEET = 'Activity';
const ACTIVITY_DAILY_CAP = 5000; // max quiz-result rows per day
const DAILY_CAP = 300; // max rows per day; extra submissions are dropped
const DIGEST_HOUR = 20; // hour (0–23, Vietnam time) of the daily reminder

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    if (d.type === 'result') return logResult_(d);
    if (d.hp) return out_({ ok: true }); // honeypot filled → bot, pretend success

    const name = clip_(d.name, 80);
    const email = clip_(d.email, 120);
    const topic = clip_(d.topic, 60) || 'General';
    const message = clip_(d.message, 2000);
    if (!name || !message || !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email)) {
      return out_({ ok: false, error: 'invalid input' });
    }

    // throttle: one message per email every 20 s
    const cache = CacheService.getScriptCache();
    const key = 'ask_' + email.toLowerCase();
    if (cache.get(key)) return out_({ ok: false, error: 'too fast' });
    cache.put(key, '1', 20);

    // global cap per day (limits damage if the URL is abused)
    const day = 'day_' + Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyyMMdd');
    const used = Number(cache.get(day) || 0);
    if (used >= DAILY_CAP) return out_({ ok: false, error: 'daily limit' });
    cache.put(day, String(used + 1), 21600);

    const now = new Date();
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      sheet_().appendRow([now, safe_(name), safe_(email), safe_(topic), safe_(message), 'new']);
    } finally {
      lock.releaseLock();
    }

    return out_({ ok: true });
  } catch (err) {
    console.error(err);
    return out_({ ok: false, error: 'server error' });
  }
}

/** Run once from the editor to turn the daily reminder on (re-running is safe). */
function setupDailyDigest() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'dailyDigest')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('dailyDigest').timeBased().everyDays(1).atHour(DIGEST_HOUR)
    .inTimezone('Asia/Ho_Chi_Minh').create();
  PropertiesService.getScriptProperties().setProperty('lastDigest', String(Date.now()));
}

/** Sends one email with the questions received since the previous reminder. */
function dailyDigest() {
  const props = PropertiesService.getScriptProperties();
  const since = Number(props.getProperty('lastDigest') || 0);
  const now = Date.now();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rows = sheet_().getDataRange().getValues().slice(1)
    .filter(r => r[0] instanceof Date && r[0].getTime() > since);
  props.setProperty('lastDigest', String(now));
  if (!rows.length) return;

  const fmt = d => Utilities.formatDate(d, 'Asia/Ho_Chi_Minh', 'dd/MM HH:mm');
  const short = s => { s = String(s).replace(/^'/, ''); return s.length > 140 ? s.slice(0, 140) + '…' : s; };
  const n = rows.length;
  const lines = rows.map(r => '• ' + fmt(r[0]) + ' · ' + short(r[1]) + ' · ' + short(r[3]) + '\n  ' + short(r[4]));
  const html = rows.map(r =>
    '<tr><td style="padding:6px 8px;color:#6e6e6e;white-space:nowrap;vertical-align:top">' + fmt(r[0]) +
    '</td><td style="padding:6px 8px;vertical-align:top"><b>' + esc_(short(r[1])) + '</b> · ' + esc_(short(r[3])) +
    '<br>' + esc_(short(r[4])) + '</td></tr>').join('');

  MailApp.sendEmail({
    to: Session.getEffectiveUser().getEmail(),
    name: 'CSC10012 · Ask Ms. Minh',
    subject: '[CSC10012] ' + n + ' new question' + (n > 1 ? 's' : '') + ' today',
    body: n + ' new question(s) since the last reminder:\n\n' + lines.join('\n') + '\n\nOpen the sheet: ' + ss.getUrl(),
    htmlBody: '<div style="font-family:Arial,sans-serif;font-size:14px;color:#1e1e1e">' +
      '<p><b>' + n + '</b> new question' + (n > 1 ? 's' : '') + ' since the last reminder.</p>' +
      '<table style="border-collapse:collapse">' + html + '</table>' +
      '<p><a href="' + ss.getUrl() + '" style="display:inline-block;background:#1561B8;color:#fff;' +
      'padding:9px 16px;text-decoration:none;font-weight:bold">Open the sheet</a></p></div>'
  });
}

/** One row per finished topic: time, name, topic, right/n, score. */
function logResult_(d) {
  const name = clip_(d.name, 80), topic = clip_(d.topic, 60);
  const right = Number(d.right), n = Number(d.n), score = Number(d.score);
  if (!name || !topic || !isFinite(right) || !isFinite(n) || n <= 0 || n > 200 || right < 0 || right > n) {
    return out_({ ok: false, error: 'invalid input' });
  }
  const cache = CacheService.getScriptCache();
  const day = 'act_' + Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyyMMdd');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const used = Number(cache.get(day) || 0);
    if (used >= ACTIVITY_DAILY_CAP) return out_({ ok: false, error: 'daily limit' });
    cache.put(day, String(used + 1), 21600);
    let sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ACTIVITY_SHEET);
    if (!sh) {
      sh = SpreadsheetApp.getActiveSpreadsheet().insertSheet(ACTIVITY_SHEET);
      sh.appendRow(['Time', 'Name / Student ID', 'Topic', 'Right', 'Total', 'Result', 'Score']);
      sh.setFrozenRows(1);
      sh.getRange('A1:G1').setFontWeight('bold');
    }
    sh.appendRow([new Date(), safe_(name), safe_(topic), right, n, "'" + right + '/' + n, isFinite(score) ? score : '']);
  } finally {
    lock.releaseLock();
  }
  return out_({ ok: true });
}

function doGet() {
  return ContentService.createTextOutput('Ask Ms. Minh endpoint is running.');
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['Time', 'Name / Student ID', 'Email', 'Topic', 'Message', 'Status']);
    sh.setFrozenRows(1);
    sh.getRange('A1:F1').setFontWeight('bold');
    sh.setColumnWidth(5, 480);
  }
  return sh;
}

// stop Sheets from treating text that starts with = + - @ as a formula
function safe_(s) { return /^[=+\-@\t\r]/.test(s) ? "'" + s : s; }
function esc_(s) {
  return String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}
function clip_(v, n) { return String(v == null ? '' : v).trim().slice(0, n); }
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
