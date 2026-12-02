/** RSVP backend for Levi & Pradi wedding invitation.
 * Bind this script to a PRIVATE Google Sheet, then deploy as a Web App.
 * The website only sends: full name, attending yes/no, guest count, timestamp.
 */
function doGet() {
  return HtmlService.createHtmlOutput("Wedding RSVP endpoint is ready.");
}

function doPost(e) {
  try {
    const p = (e && e.parameter) || {};
    // Quietly ignore bot submissions through the hidden honeypot field.
    if (String(p.website || "").trim()) return response_("wedding-rsvp-success");

    const name = cleanText_(p.guestName, 100);
    const attending = String(p.attending || "");
    let count = Number(p.guestCount || 0);

    if (!name || (attending !== "yes" && attending !== "no")) {
      return response_("wedding-rsvp-error");
    }
    if (!Number.isInteger(count) || count < 1 || count > 10) {
      return response_("wedding-rsvp-error");
    }
    if (attending === "no") count = 0;

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) return response_("wedding-rsvp-error");
    let sheet = ss.getSheetByName("אישורי הגעה");
    if (!sheet) sheet = ss.insertSheet("אישורי הגעה");

    if (sheet.getLastRow() === 0) {
      sheet.appendRow(["תאריך ושעה", "שם מלא", "אישור הגעה", "מספר מגיעים"]);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, 4).setFontWeight("bold");
      sheet.getRange("A:A").setNumberFormat("dd/mm/yyyy hh:mm");
      sheet.autoResizeColumns(1, 4);
    }

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      sheet.appendRow([new Date(), name, attending === "yes" ? "מגיעים" : "לא מגיעים", count]);
    } finally {
      lock.releaseLock();
    }
    return response_("wedding-rsvp-success");
  } catch (err) {
    return response_("wedding-rsvp-error");
  }
}

function cleanText_(value, maxLength) {
  let s = String(value || "").trim().replace(/[\\r\\n\\t]/g, " ");
  s = s.replace(/\\s+/g, " ").slice(0, maxLength);
  // Prevent spreadsheet formula injection in names.
  if (/^[=+@-]/.test(s)) s = "'" + s;
  return s;
}

function response_(message) {
  const html = '<!doctype html><html><meta charset="utf-8"><body><script>' +
    'try{parent.postMessage(' + JSON.stringify(message) + ', "*");}catch(e){}' +
    '</script></body></html>';
  return HtmlService.createHtmlOutput(html)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}