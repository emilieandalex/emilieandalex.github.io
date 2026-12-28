// Saves each RSVP as a row in the Google Sheet this script belongs to.
const FIELDS = ["names", "email", "wedding", "wedding_count", "dietary", "song",
  "drinks", "drinks_count", "drinks_arrival", "lift", "pickup", "message"];

function doPost(e) {
  const p = e.parameter;
  if (p.website) return reply(true); // spam trap
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    if (sheet.getLastRow() === 0) sheet.appendRow(["received"].concat(FIELDS));
    const row = FIELDS.map(function (f) {
      const v = String(p[f] || "").slice(0, 1000);
      return /^[=+\-@]/.test(v) ? "'" + v : v; // stop text running as a formula
    });
    sheet.appendRow([new Date()].concat(row));
  } finally {
    lock.releaseLock();
  }
  return reply(true);
}

function reply(ok) {
  return ContentService.createTextOutput(JSON.stringify({ ok: ok }))
    .setMimeType(ContentService.MimeType.JSON);
}
