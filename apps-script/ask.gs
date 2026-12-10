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
 * Every question is emailed to the account that deployed this script
 * (Reply-To = the student's email) and logged as a row in the "Questions" tab.
 * After editing this code: Deploy → Manage deployments → Edit → Version: New version.
 */

const SHEET_NAME = 'Questions';
const SEND_TO = ''; // leave empty to send to the deploying account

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

    const now = new Date();
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      sheet_().appendRow([now, name, email, topic, message, 'new']);
    } finally {
      lock.releaseLock();
    }

    const to = SEND_TO || Session.getEffectiveUser().getEmail();
    const when = Utilities.formatDate(now, 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm');
    MailApp.sendEmail({
      to: to,
      replyTo: email,
      name: 'CSC10012 · Ask Ms. Minh',
      subject: '[CSC10012] ' + topic + ' · ' + name,
      body: 'From: ' + name + ' <' + email + '>\nTopic: ' + topic + '\nTime: ' + when +
            '\n\n' + message + '\n\n(Reply to this email to answer the student.)',
      htmlBody:
        '<div style="font-family:Arial,sans-serif;font-size:14px;color:#1e1e1e">' +
        '<p style="margin:0 0 4px"><b>From:</b> ' + esc_(name) + ' &lt;' + esc_(email) + '&gt;</p>' +
        '<p style="margin:0 0 4px"><b>Topic:</b> ' + esc_(topic) + '</p>' +
        '<p style="margin:0 0 12px;color:#6e6e6e"><b>Time:</b> ' + when + '</p>' +
        '<div style="border-left:3px solid #1561B8;padding:8px 12px;background:#f3f6fb;white-space:pre-wrap">' +
        esc_(message) + '</div>' +
        '<p style="color:#6e6e6e;font-size:12px">Reply to this email to answer the student.</p></div>'
    });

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

function clip_(v, n) { return String(v == null ? '' : v).trim().slice(0, n); }
function esc_(s) {
  return s.replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
