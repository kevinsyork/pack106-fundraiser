/*
 * ==========================================
 * NOTIFY LIST: "tell me about the next sale"
 * ==========================================
 *
 * Sheet tab "Notify List" (created on first sign-up):
 *   A Signed Up | B Name | C Email | D Status | E Token |
 *   F Last Announcement | G Last Sent At
 *
 * Status is "Subscribed" or "Unsubscribed". Token is the private key
 * used in each person's unsubscribe link.
 */

const NOTIFY_HEADERS = [
  'Signed Up', 'Name', 'Email', 'Status', 'Token',
  'Last Announcement', 'Last Sent At'
];


function getNotifySheet_() {

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(NOTIFY_SHEET);

  if (!sheet) {
    sheet = ss.insertSheet(NOTIFY_SHEET);
    sheet.getRange(1, 1, 1, NOTIFY_HEADERS.length)
      .setValues([NOTIFY_HEADERS])
      .setFontWeight('bold');
    sheet.setFrozenRows(1);
  }

  return sheet;

}


/*
 * Public sign-up (from /notify on the website).
 */
function addSignup_(payload) {

  // Hidden "website" field: real people leave it empty, bots fill it in.
  if (payload.website) {
    return { success: true };
  }

  const name = String(payload.name || '').trim().slice(0, 100);
  const email = String(payload.email || '').trim().toLowerCase().slice(0, 254);

  if (!name) {
    throw new Error('Please enter your name.');
  }

  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    throw new Error('Please enter a valid email address.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {

    const sheet = getNotifySheet_();
    const data = sheet.getDataRange().getValues();

    // Already on the list? Update the name and re-subscribe.
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][2]).toLowerCase() === email) {
        sheet.getRange(i + 1, 2).setValue(name);
        sheet.getRange(i + 1, 4).setValue('Subscribed');
        return { success: true, alreadySignedUp: true };
      }
    }

    sheet.appendRow([
      new Date(), name, email, 'Subscribed', Utilities.getUuid(), '', ''
    ]);

    return { success: true };

  } finally {
    lock.releaseLock();
  }

}


/*
 * Public unsubscribe (from the link in each announcement email).
 */
function unsubscribe_(token) {

  token = String(token || '').trim();

  if (!token) {
    throw new Error('This unsubscribe link is not valid.');
  }

  const sheet = getNotifySheet_();
  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][4]) === token) {
      sheet.getRange(i + 1, 4).setValue('Unsubscribed');
      return { success: true };
    }
  }

  throw new Error('This unsubscribe link is not valid or has expired.');

}


/*
 * Admin: counts for the Notify List panel.
 */
function getNotifyStats(token) {

  verifyAdmin(token);

  const data = getNotifySheet_().getDataRange().getValues();
  let subscribed = 0;
  let unsubscribed = 0;

  for (let i = 1; i < data.length; i++) {
    if (!data[i][2]) continue;
    if (data[i][3] === 'Subscribed') subscribed++;
    else unsubscribed++;
  }

  return {
    subscribed: subscribed,
    unsubscribed: unsubscribed,
    dailyQuotaLeft: MailApp.getRemainingDailyQuota()
  };

}


/*
 * Admin: send a test of the announcement to one address typed in the admin page.
 * (Deliberately does not look up the owner's address: that needs an extra
 * Google permission and would force re-authorizing the whole web app.)
 */
function sendAnnouncementTest(subject, message, testEmail, token) {

  verifyAdmin(token);
  checkAnnouncement_(subject, message);

  const to = String(testEmail || '').trim();

  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(to)) {
    throw new Error('Enter a valid email address to send the test to.');
  }

  sendAnnouncementEmail_(to, 'Test', subject, message, SITE_URL + '/notify');

  return { sentTo: to };

}


/*
 * Admin: email everyone who is subscribed.
 *
 * Each person is marked with the announcement once sent, so running
 * this again with the same subject (the same year) only sends to people
 * who haven't had it yet. If Google's daily email limit is reached, the
 * rest can be sent the next day by pressing Send again.
 */
function sendAnnouncement(subject, message, token) {

  verifyAdmin(token);
  checkAnnouncement_(subject, message);

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {

    const key = new Date().getFullYear() + ': ' + String(subject).trim();
    const sheet = getNotifySheet_();
    const data = sheet.getDataRange().getValues();

    let quota = MailApp.getRemainingDailyQuota();
    let sent = 0;
    let remaining = 0;
    let failed = 0;

    for (let i = 1; i < data.length; i++) {

      const row = data[i];
      const email = String(row[2]).trim();

      if (!email || row[3] !== 'Subscribed' || row[5] === key) {
        continue;
      }

      if (quota <= 0) {
        remaining++;
        continue;
      }

      try {
        sendAnnouncementEmail_(
          email,
          String(row[1]),
          subject,
          message,
          SITE_URL + '/notify?unsubscribe=' + encodeURIComponent(row[4])
        );
        sheet.getRange(i + 1, 6, 1, 2).setValues([[key, new Date()]]);
        sent++;
        quota--;
      } catch (error) {
        console.error('Announcement to ' + email + ' failed: ' + error.message);
        failed++;
      }

    }

    return {
      sent: sent,
      remaining: remaining,
      failed: failed,
      dailyQuotaLeft: MailApp.getRemainingDailyQuota()
    };

  } finally {
    lock.releaseLock();
  }

}


function checkAnnouncement_(subject, message) {

  if (!String(subject || '').trim()) {
    throw new Error('Please enter a subject.');
  }

  if (!String(message || '').trim()) {
    throw new Error('Please enter a message.');
  }

}


function sendAnnouncementEmail_(email, name, subject, message, unsubscribeUrl) {

  const firstName = String(name || '').trim().split(/\s+/)[0];
  const greeting = firstName ? 'Hi ' + firstName + ',' : 'Hello,';

  const plainText =
    greeting + '\n\n' +
    message + '\n\n' +
    'Visit: ' + SITE_URL + '\n\n' +
    'Thank you for supporting Pack 106!\n\n' +
    '---\n' +
    "You're getting this because you asked to hear about Pack 106 fundraisers.\n" +
    'Unsubscribe: ' + unsubscribeUrl + '\n';

  const htmlBody =
    '<div style="font-family:Arial,Helvetica,sans-serif;max-width:650px;margin:auto;color:#222;">' +

      '<div style="background:#003f87;color:#fff;padding:22px;text-align:center;' +
      'border-bottom:6px solid #fdc116;">' +
        '<div style="font-size:28px;font-weight:900;">Pack 106</div>' +
        '<div style="font-size:18px;font-weight:700;">Boston Butt Fundraiser</div>' +
      '</div>' +

      '<div style="padding:24px;font-size:16px;line-height:1.5;">' +
        '<p>' + escapeHtml_(greeting) + '</p>' +
        '<p>' + escapeHtml_(message).replace(/\r?\n/g, '<br>') + '</p>' +
        '<p style="text-align:center;margin:28px 0;">' +
          '<a href="' + SITE_URL + '" style="display:inline-block;background:#fdc116;' +
          'color:#002855;padding:14px 22px;border-radius:6px;text-decoration:none;' +
          'font-weight:900;">VISIT PACK106.UCHEELODGE.COM</a>' +
        '</p>' +
        '<p style="color:#003f87;font-weight:900;text-align:center;">' +
          'Thank you for supporting Pack 106!' +
        '</p>' +
      '</div>' +

      '<div style="padding:14px 24px;font-size:12px;color:#777;text-align:center;' +
      'border-top:1px solid #ddd;">' +
        "You're getting this because you asked to hear about Pack 106 fundraisers. " +
        '<a href="' + unsubscribeUrl + '" style="color:#777;">Unsubscribe</a>' +
      '</div>' +

    '</div>';

  MailApp.sendEmail({
    to: email,
    subject: subject,
    body: plainText,
    htmlBody: htmlBody,
    name: 'Pack 106'
  });

}
