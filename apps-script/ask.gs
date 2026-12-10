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
 * Every question is logged as a row in the "Questions" tab (no email is sent).
 * Reply to students from your own mailbox using the Email column.
 * After editing this code: Deploy → Manage deployments → Edit → Version: New version.
 */

const SHEET_NAME = 'Questions';
const DAILY_CAP = 300; // max rows per day; extra submissions are dropped

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents || '{}');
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
function clip_(v, n) { return String(v == null ? '' : v).trim().slice(0, n); }
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
