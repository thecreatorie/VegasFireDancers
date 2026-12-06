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
 *
 * SHEET: the "Registrations" tab keeps its existing columns:
 *   Timestamp | Week Date | Week Label | Name | Email | Phone | Activities |
 *   Donations/Sharing | Social Media | Referral | Consent | Status | (older columns unused)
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
 * Handle POST requests: the site's request form (JSON) or an incoming text from Twilio.
 */
function doPost(e) {
  try {
    const contentType = e.postData.type || '';

    // Twilio sends form-urlencoded; the site's form sends JSON
    if (contentType.includes('urlencoded')) {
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
