/**
 * PNP Leads – Google Apps Script (web app)
 * Receives the enrollment-form data from the landing pages and appends one row
 * per submission to the sheet tab named "pnp leads".
 *
 * SETUP
 * 1. Open your Google Sheet → Extensions → Apps Script. Paste this whole file.
 * 2. Click Deploy → New deployment → type "Web app".
 *      Execute as:      Me
 *      Who has access:  Anyone
 * 3. Copy the Web app URL (ends with /exec) and paste it into CONFIG.leadsUrl
 *    in all three HTML pages.
 * 4. If you change this script later: Deploy → Manage deployments → Edit →
 *    Version: New version → Deploy (the URL stays the same).
 */

var SHEET_NAME = "pnp leads";
var TIMEZONE = "Asia/Kolkata";

var HEADERS = [
  "Submission ID", "Date", "Time (IST)", "Timestamp (ISO)",
  "Name", "Email", "Phone",
  "UTM Source", "UTM Medium", "UTM Campaign", "UTM Term", "UTM Content",
  "Channel (derived)",
  "gclid", "gbraid", "wbraid", "fbclid",
  "Referrer", "Landing URL", "Page",
  "Device", "Screen", "Language", "User Agent"
];

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var p = (e && e.parameter) || {};
    var sheet = getSheet_();

    // Ignore duplicate submissions (same Submission ID sent twice)
    var id = clean_(p.submission_id) || Utilities.getUuid();
    var last = sheet.getLastRow();
    if (last > 1) {
      var ids = sheet.getRange(Math.max(2, last - 200), 1, Math.min(201, last - 1), 1).getValues();
      for (var i = 0; i < ids.length; i++) {
        if (String(ids[i][0]) === id) return json_({ ok: true, duplicate: true });
      }
    }

    var now = new Date();
    var row = [
      id,
      Utilities.formatDate(now, TIMEZONE, "dd-MMM-yyyy"),
      Utilities.formatDate(now, TIMEZONE, "hh:mm:ss a"),
      now.toISOString(),
      clean_(p.name),
      clean_(p.email),
      cleanPhone_(p.phone),
      clean_(p.utm_source),
      clean_(p.utm_medium),
      clean_(p.utm_campaign),
      clean_(p.utm_term),
      clean_(p.utm_content),
      deriveChannel_(p),
      clean_(p.gclid),
      clean_(p.gbraid),
      clean_(p.wbraid),
      clean_(p.fbclid),
      clean_(p.referrer),
      clean_(p.landing_url),
      clean_(p.page),
      clean_(p.device),
      clean_(p.screen),
      clean_(p.language),
      clean_(p.user_agent)
    ];

    // Write as plain text so "+91 98765…" is kept exactly as sent
    var r = sheet.getLastRow() + 1;
    var range = sheet.getRange(r, 1, 1, row.length);
    range.setNumberFormat("@");
    range.setValues([row]);
    return json_({ ok: true, id: id });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

// Opening the URL in a browser just confirms the web app is live.
function doGet() {
  return json_({ ok: true, message: "PNP leads endpoint is live." });
}

/* ---------- helpers ---------- */

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
      .setFontWeight("bold").setBackground("#ff6b00").setFontColor("#ffffff");
    sheet.setFrozenRows(1);
    // Keep phone / date / time as plain text so nothing gets reformatted
    sheet.getRange(2, 2, sheet.getMaxRows() - 1, 2).setNumberFormat("@");
    sheet.getRange(2, 7, sheet.getMaxRows() - 1, 1).setNumberFormat("@");
  }
  return sheet;
}

// Trim, cap length, and neutralise spreadsheet formulas (= + - @).
function clean_(v) {
  if (v === undefined || v === null) return "";
  var s = String(v).trim().slice(0, 1000);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

// Phone: country code + number, e.g. "+91 9876543210" (digits, +, spaces only).
function cleanPhone_(v) {
  return String(v || "").replace(/[^\d+ ]/g, "").trim().slice(0, 30);
}

function deriveChannel_(p) {
  var src = String(p.utm_source || "").toLowerCase();
  var med = String(p.utm_medium || "").toLowerCase();
  var ref = String(p.referrer || "").toLowerCase();
  var paid = /(cpc|ppc|paid|display|cpm|retarget|remarket)/.test(med);

  if (p.gclid || p.gbraid || p.wbraid) return "Google Ads";
  if (p.fbclid) return paid || src ? "Meta Ads" : "Meta (Facebook/Instagram)";
  if (/(google)/.test(src) && paid) return "Google Ads";
  if (/(facebook|fb|instagram|ig|meta)/.test(src) && paid) return "Meta Ads";
  if (/(youtube|yt)/.test(src)) return paid ? "YouTube Ads" : "YouTube";
  if (/linkedin/.test(src)) return paid ? "LinkedIn Ads" : "LinkedIn";
  if (/(whatsapp|wa)/.test(src)) return "WhatsApp";
  if (/(telegram|tg)/.test(src)) return "Telegram";
  if (/(email|mail|newsletter)/.test(med + " " + src)) return "Email";
  if (/(sms)/.test(med + " " + src)) return "SMS";
  if (paid) return "Paid (" + (src || "other") + ")";
  if (src) return "Campaign: " + src;

  if (ref) {
    if (/(google\.|bing\.|duckduckgo\.|yahoo\.)/.test(ref)) return "Organic Search";
    if (/(facebook\.|instagram\.|l\.instagram|t\.co|twitter\.|x\.com|linkedin\.|youtube\.|t\.me|telegram)/.test(ref)) return "Organic Social";
    return "Referral";
  }
  return "Direct";
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
