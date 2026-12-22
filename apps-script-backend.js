/**
 * Vegas Fire Dancers — Jam Request Backend
 * Google Apps Script (deployed as a Web App)
 *
 * WHAT IT DOES:
 * 1. Someone fills out the "Request to Come" form on the site.
 * 2. Their request is added to the "Registrations" tab of the Google Sheet.
 * 3. Caroline gets a text (and a backup email) with their name, phone number,
 *    the Sunday they want, and what they told us.
 * 4. Caroline texts them back herself to approve them and send the location.
 *
 * There is no automatic approval, confirmation text or location message any more.
 *
 * JAM FEEDBACK (feedback.html):
 * 1. Someone who has been to a jam writes up to 1,500 characters about it, with their
 *    name and, if they want, an Instagram handle, a link to an Instagram post from a
 *    jam, and one photo.
 * 2. It is added to the "Feedback" tab of the same Google Sheet. The tab is created
 *    the first time someone sends feedback, so there is nothing to set up by hand.
 * 3. A photo is saved to the "Vegas Fire Dancers Feedback Photos" folder in Google Drive
 *    and its link goes in the sheet's Photo column.
 * 4. Caroline gets an email with the feedback, with the photo attached if there is one.
 *    No text is sent for feedback.
 * The feedback code is the self-contained block at the bottom of this file. The live
 * script has that same block and serves it from its own deployment named "feedback"
 * (the URL in feedback.html). After editing the block in the live script, update that
 * deployment: Deploy > Manage deployments > feedback > edit > New version > Deploy.
 *
 * UPDATING THE LIVE SCRIPT (the site keeps the same Web App URL):
 * 1. Open the project at https://script.google.com and replace Code.gs with this file.
 * 2. Project Settings > Script Properties, add:
 *      ADMIN_PHONE   the mobile number that should get the request texts, e.g. +17025551234
 *      TWILIO_AUTH   the Auth Token from the Twilio Console
 *    Keep both out of this file: this repository is public.
 * 3. Deploy > Manage deployments > edit the existing deployment > Version: New version > Deploy.
 * 4. Triggers: delete the old "sendDayBeforeConfirmations" and "onEdit" triggers.
 *    (Both functions are kept below as empty stubs so a leftover trigger does nothing.)
 * 5. Run testAdminText once from the editor to check that the text arrives.
 * 6. Run testFeedback once to check that a row lands in the "Feedback" tab, then delete that row.
 *
 * SHEET: the "Registrations" tab keeps its existing columns:
 *   Timestamp | Week Date | Week Label | Name | Email | Phone | Activities |
 *   Donations/Sharing | Social Media | Referral | Consent | Status | (older columns unused)
 * The "Feedback" tab has:
 *   Timestamp | Name | Instagram | Feedback | Characters | Instagram Post | Photo
 */

// ===================== CONFIG =====================
const CONFIG = {
  SPREADSHEET_ID: '1VSNr-SUocsMek2fmjjwMerSP5fFJ4F74D_M3Zhy5Kbo',
  TWILIO_SID: 'AC3710e1af3d457327b4d622247a30a079',
  TWILIO_MESSAGING_SID: 'MGc141149365714dcf2101d99cb36fe788',
  ADMIN_EMAIL: 'caroline@hwtalentllc.com',
  FROM_NAME: 'Vegas Fire Dancers',
};

/** Secrets live in Script Properties, never in this file. */
function getSecret(key) {
  return PropertiesService.getScriptProperties().getProperty(key) || '';
}
// ==================================================

/**
 * Handle POST requests: the site's request form (JSON), the feedback form
 * (form-urlencoded with type=feedback) or an incoming text from Twilio.
 */
function doPost(e) {
  try {
    const contentType = e.postData.type || '';

    // Twilio and the feedback form send form-urlencoded; the request form sends JSON
    if (contentType.includes('urlencoded')) {
      if (e.parameter && e.parameter.type === 'feedback') {
        return handleFeedback(e.parameter);
      }
      return handleIncomingSMS(e);
    }

    return handleRequest(e);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ success: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * A new request to come: log it, then text and email Caroline.
 */
function handleRequest(e) {
  const data = JSON.parse(e.postData.contents);
  const activities = (data.activities || []).join(', ');
  const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName('Registrations');

  sheet.appendRow([
    data.timestamp,
    data.weekDate,
    data.weekLabel,
    data.name,
    data.email || '',
    data.phone,
    activities,
    data.donate || '',
    data.social || '',
    data.referral || '',
    'YES',
    'PENDING'
  ]);

  // The text and the email are independent, so one failing never blocks the other
  // or the "request sent" message on the site.
  let texted = false;
  try {
    texted = sendAdminText(buildAdminText(data, activities));
  } catch (err) {
    Logger.log('Admin text failed: ' + err.message);
  }

  try {
    MailApp.sendEmail({
      to: CONFIG.ADMIN_EMAIL,
      subject: 'Jam request (' + data.weekLabel + '): ' + data.name + (texted ? '' : ' [text not sent]'),
      htmlBody: buildAdminEmail(data, activities, texted)
    });
  } catch (err) {
    Logger.log('Admin email failed: ' + err.message);
  }

  return ContentService
    .createTextOutput(JSON.stringify({ success: true }))
    .setMimeType(ContentService.MimeType.JSON);
}

function buildAdminText(data, activities) {
  const lines = [
    'Vegas Fire Dancers request',
    data.name + ' - ' + data.phone,
    'Wants: ' + data.weekLabel
  ];
  if (data.social) lines.push('Social: ' + data.social);
  if (data.referral) lines.push('Knows you via: ' + data.referral);
  if (activities) lines.push('Practice: ' + activities);
  if (data.donate) lines.push('Bringing: ' + data.donate);
  lines.push('Text them back to approve.');
  return lines.join('\n');
}

/**
 * Text Caroline. Returns true if Twilio accepted the message.
 */
function sendAdminText(body) {
  const adminPhone = getSecret('ADMIN_PHONE');
  if (!adminPhone) {
    Logger.log('ADMIN_PHONE is not set in Script Properties, so no text was sent.');
    return false;
  }
  return sendSMS(adminPhone, body);
}

/**
 * Someone texted the Twilio number. It is not monitored, so say so.
 */
function handleIncomingSMS(e) {
  const twiml = '<?xml version="1.0" encoding="UTF-8"?>' +
    '<Response><Message>' +
    escapeXml('Vegas Fire Dancers: this number is not monitored. Caroline will text you from her own number.') +
    '</Message></Response>';

  return ContentService
    .createTextOutput(twiml)
    .setMimeType(ContentService.MimeType.XML);
}

function escapeXml(str) {
  return str.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&apos;');
}

/**
 * Health check
 */
function doGet(e) {
  return ContentService
    .createTextOutput(JSON.stringify({ status: 'ok' }))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Send SMS via Twilio. Returns true if Twilio accepted the message.
 */
function sendSMS(to, body) {
  const auth = getSecret('TWILIO_AUTH');
  if (!auth) {
    Logger.log('TWILIO_AUTH is not set in Script Properties, so no text was sent.');
    return false;
  }

  const url = 'https://api.twilio.com/2010-04-01/Accounts/' + CONFIG.TWILIO_SID + '/Messages.json';

  let phone = to.toString().replace(/[^0-9+]/g, '');
  if (!phone.startsWith('+')) phone = '+1' + phone;

  const options = {
    method: 'post',
    headers: {
      'Authorization': 'Basic ' + Utilities.base64Encode(CONFIG.TWILIO_SID + ':' + auth)
    },
    payload: {
      'To': phone,
      'MessagingServiceSid': CONFIG.TWILIO_MESSAGING_SID,
      'Body': body
    },
    muteHttpExceptions: true
  };

  const response = UrlFetchApp.fetch(url, options);
  const result = JSON.parse(response.getContentText());

  if (response.getResponseCode() >= 300 || result.error_code || result.code) {
    Logger.log('Twilio error for ' + phone + ': ' + (result.error_message || result.message || response.getContentText()));
    return false;
  }

  return true;
}

/**
 * Run this once from the Apps Script editor after setting the Script Properties.
 */
function testAdminText() {
  const ok = sendAdminText('Vegas Fire Dancers: test text. Jam requests from the site will arrive like this.');
  Logger.log(ok ? 'Text accepted by Twilio.' : 'Text NOT sent. Check ADMIN_PHONE, TWILIO_AUTH and the Twilio logs.');
}

// Stubs for the old approval flow, kept so leftover triggers do nothing instead of failing.
function onEdit(e) {}
function sendDayBeforeConfirmations() {}

// ===================== EMAIL TEMPLATE =====================

function escapeHtml(value) {
  return String(value == null ? '' : value)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function buildAdminEmail(data, activities, texted) {
  const row = (label, value) =>
    '<tr><td style="padding:8px;border-bottom:1px solid #eee;font-weight:bold">' + label +
    '</td><td style="padding:8px;border-bottom:1px solid #eee">' + (escapeHtml(value) || 'None') + '</td></tr>';

  return '<div style="font-family:Arial,sans-serif;max-width:500px;margin:0 auto">' +
    '<h2 style="color:#FF4500">Jam request: ' + escapeHtml(data.weekLabel) + '</h2>' +
    '<table style="width:100%;border-collapse:collapse">' +
    row('Sunday', data.weekLabel + ' (' + data.weekDate + ')') +
    row('Name', data.name) +
    row('Phone', data.phone) +
    row('Wants to practice', activities) +
    row('Bringing', data.donate) +
    row('Social media', data.social) +
    row('Knows you via', data.referral) +
    row('Waiver and rules', 'Accepted') +
    '</table>' +
    '<p style="margin-top:16px;color:#666">' +
    (texted ? 'This request was also texted to you. ' : 'The text did NOT go out, so this email is the only notice. ') +
    'Text them back to approve them and send the location.</p>' +
    '</div>';
}

// ===================== JAM FEEDBACK (feedback.html) =====================
// People who have been to a jam leave up to 1,500 characters about it, with their
// name and, if they want, an Instagram handle, a link to an Instagram post from a
// jam, and one photo. Each one is added to the "Feedback" tab of the sheet (the tab
// is created the first time it is needed) and emailed to the admin address. A photo
// is saved to the "Vegas Fire Dancers Feedback Photos" folder in Google Drive, with
// its link in the sheet's Photo column, and is also attached to the email. No text
// is sent for feedback.

var FEEDBACK_SHEET_NAME = 'Feedback';
var FEEDBACK_MAX_CHARS = 1500;
var FEEDBACK_MAX_PHOTO_B64 = 6000000;  // about 4.5 MB; the page shrinks photos well below this
var FEEDBACK_PHOTO_FOLDER_NAME = 'Vegas Fire Dancers Feedback Photos';
var FEEDBACK_HEADERS = ['Timestamp', 'Name', 'Instagram', 'Feedback', 'Characters', 'Instagram Post', 'Photo'];

function handleFeedback(params) {
  var reply = function (obj) {
    obj.type = 'feedback';
    return ContentService
      .createTextOutput(JSON.stringify(obj))
      .setMimeType(ContentService.MimeType.JSON);
  };

  // The hidden "website" field is only ever filled in by bots. Say thanks and keep nothing.
  if (params.website) return reply({ success: true });

  var name = String(params.name || '').trim().slice(0, 80);
  var feedback = String(params.feedback || '').trim();
  var instagram = String(params.instagram || '').trim().replace(/^@+/, '');
  instagram = /^[A-Za-z0-9._]{1,30}$/.test(instagram) ? '@' + instagram : '';
  var post = String(params.post || '').trim();
  post = /^https:\/\/www\.instagram\.com\/(?:[A-Za-z0-9._]+\/)?(?:p|reel|reels|tv)\/[A-Za-z0-9_-]+\/?$/.test(post) ? post : '';

  if (!name) return reply({ success: false, error: 'Name is required.' });
  if (!feedback) return reply({ success: false, error: 'Feedback is required.' });
  if (feedback.length > FEEDBACK_MAX_CHARS) {
    return reply({ success: false, error: 'Feedback is over ' + FEEDBACK_MAX_CHARS + ' characters.' });
  }

  var photoSent = !!params.photo;
  var photo = photoSent ? readFeedbackPhoto(params.photo, name) : null;

  // The photo goes to Drive and is attached to the email, so one failing doesn't lose it.
  var photoUrl = '';
  if (photo) {
    try {
      photoUrl = saveFeedbackPhoto(photo);
    } catch (err) {
      Logger.log('Saving the feedback photo to Drive failed: ' + err.message);
    }
  }

  var emailed = false;
  try {
    var mail = {
      to: CONFIG.ADMIN_EMAIL,
      subject: 'Jam feedback: ' + name + (photo ? ' (photo attached)' : ''),
      htmlBody: buildFeedbackEmail(name, instagram, feedback, post,
        !photoSent ? '' : !photo ? 'Could not be read' :
        photoUrl ? 'Attached, and saved to Drive: <a href="' + feedbackEscapeHtml(photoUrl) + '">open the photo</a>' : 'Attached to this email (it could not be saved to Drive)')
    };
    if (photo) mail.attachments = [photo];
    MailApp.sendEmail(mail);
    emailed = true;
  } catch (err) {
    Logger.log('Feedback email failed: ' + err.message);
  }

  // What the sheet's Photo column says: the Drive link when there is one.
  var photoNote = !photoSent ? '' : !photo ? 'Photo could not be read' :
    photoUrl ? photoUrl : emailed ? 'Attached to the email (not saved to Drive)' : 'Photo NOT received';

  // One at a time, so two people sending at once can't both try to create the tab.
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = getFeedbackSheet();
    sheet.appendRow([new Date(), feedbackPlainText(name), instagram, feedbackPlainText(feedback), feedback.length, post, photoNote]);
  } finally {
    lock.releaseLock();
  }

  return reply({ success: true });
}

// The "Feedback" tab, created with its header row the first time it is needed.
// A tab made before the post link and photo existed gets the two extra headers.
function getFeedbackSheet() {
  var ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  var sheet = ss.getSheetByName(FEEDBACK_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(FEEDBACK_SHEET_NAME);
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 150);
    sheet.setColumnWidth(2, 180);
    sheet.setColumnWidth(3, 160);
    sheet.setColumnWidth(4, 640);
    sheet.getRange('D:D').setWrap(true);
  }
  var header = sheet.getRange(1, 1, 1, FEEDBACK_HEADERS.length);
  if (header.getValues()[0].join('|') !== FEEDBACK_HEADERS.join('|')) {
    header.setValues([FEEDBACK_HEADERS]).setFontWeight('bold');
    sheet.setColumnWidth(6, 300);
    sheet.setColumnWidth(7, 190);
  }
  return sheet;
}

// The page always sends a JPEG it has already shrunk. Anything else is dropped
// rather than attached to an email.
function readFeedbackPhoto(base64, name) {
  var data = String(base64 || '');
  if (!data || data.length > FEEDBACK_MAX_PHOTO_B64) return null;
  var bytes;
  try {
    bytes = Utilities.base64Decode(data);
  } catch (err) {
    return null;
  }
  // JPEG files start with the bytes FF D8 FF.
  if (bytes.length < 4 || (bytes[0] & 255) !== 255 || (bytes[1] & 255) !== 216 || (bytes[2] & 255) !== 255) return null;
  var safe = name.replace(/[^A-Za-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 40) || 'photo';
  return Utilities.newBlob(bytes, 'image/jpeg', 'jam-photo-' + safe + '.jpg');
}

// Saves the photo in the feedback photos folder and returns its link. The file is
// private to this Google account until it is shared from Drive.
function saveFeedbackPhoto(photo) {
  var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HHmm');
  var file = getFeedbackPhotoFolder().createFile(photo);
  file.setName(stamp + ' ' + photo.getName());
  return file.getUrl();
}

// The Drive folder for feedback photos. Its ID is remembered in Script Properties;
// if the folder was deleted, a new one is made.
function getFeedbackPhotoFolder() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('FEEDBACK_PHOTO_FOLDER_ID');
  if (id) {
    try {
      var existing = DriveApp.getFolderById(id);
      if (!existing.isTrashed()) return existing;
    } catch (err) {
      Logger.log('Feedback photo folder not found, making a new one: ' + err.message);
    }
  }
  var folder = DriveApp.createFolder(FEEDBACK_PHOTO_FOLDER_NAME);
  props.setProperty('FEEDBACK_PHOTO_FOLDER_ID', folder.getId());
  return folder;
}

// Run this once from the editor after adding the photo code. Google asks for
// permission to use Drive, then this makes the photo folder and logs its link.
function setUpFeedbackPhotos() {
  Logger.log('Feedback photos folder: ' + getFeedbackPhotoFolder().getUrl());
}

// Anyone can type into the feedback form, so text that Sheets would read as a
// formula (starting with = + - or @) is stored as plain text instead.
function feedbackPlainText(value) {
  var text = String(value);
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

function feedbackEscapeHtml(value) {
  return String(value == null ? '' : value)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function buildFeedbackEmail(name, instagram, feedback, post, photoLine) {
  var line = function (label, value) {
    return value ? '<p style="color:#666;margin:0 0 6px">' + label + ': ' + value + '</p>' : '';
  };
  return '<div style="font-family:Arial,sans-serif;max-width:500px;margin:0 auto">' +
    '<h2 style="color:#FF4500">Jam feedback from ' + feedbackEscapeHtml(name) + '</h2>' +
    line('Instagram', feedbackEscapeHtml(instagram)) +
    line('Instagram post', post ? '<a href="' + feedbackEscapeHtml(post) + '">' + feedbackEscapeHtml(post) + '</a>' : '') +
    line('Photo', photoLine) +
    '<p style="white-space:pre-wrap;line-height:1.5;margin-top:12px">' + feedbackEscapeHtml(feedback) + '</p>' +
    '<p style="margin-top:16px;color:#666">' + feedback.length + ' characters. ' +
    'Saved to the "Feedback" tab of the Vegas Fire Dancers sheet.</p>' +
    '</div>';
}

// Run this once from the editor to check the feedback path. It adds one row to
// the "Feedback" tab (delete it afterwards) and sends one email.
function testFeedback() {
  var result = handleFeedback({
    name: 'Test Person',
    instagram: '@vegasfiredancers',
    feedback: 'Test feedback from the Apps Script editor. Delete this row.'
  });
  Logger.log(result.getContent());
}
