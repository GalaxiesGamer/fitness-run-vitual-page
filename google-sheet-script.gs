/**
 * Registrations ko Google Sheet me save karta hai.
 *
 * 1. Nayi Google Sheet banayein > Extensions > Apps Script.
 * 2. Ye poora code paste karke Save karein.
 * 3. Deploy > New deployment > type: Web app
 *      Execute as: Me
 *      Who has access: Anyone
 * 4. Web app URL copy karke virtual-run.html me REGISTRATION_ENDPOINT = '...' me paste karein.
 *
 * "Payment Status" column aap UPI app/bank statement dekhkar khud bharein.
 * Sheet ko public share na karein (isme logon ke phone aur email hain).
 */
var HEADERS = ['Time', 'Registration ID', 'Full Name', 'Date of Birth', 'Gender', 'Phone', 'Email', 'T-shirt', 'Payment Status'];

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var p = e.parameter;
    if (!p.registrationId || !p.fullName || !/^[6-9]\d{9}$/.test(p.phone)) return reply(false);

    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    if (sheet.getLastRow() === 0) sheet.appendRow(HEADERS);

    var row = [new Date()].concat(
      [p.registrationId, p.fullName, p.dob, p.gender, p.phone, p.email, p.tshirtSize].map(safe)
    );

    var ids = sheet.getRange(1, 2, sheet.getLastRow(), 1).getValues();
    for (var i = 1; i < ids.length; i++) {
      if (ids[i][0] === p.registrationId) {
        // Participant ne details edit ki: wahi row update, payment status waisa hi
        sheet.getRange(i + 1, 1, 1, row.length).setValues([row]);
        return reply(true);
      }
    }
    sheet.appendRow(row.concat('Pending'));
    return reply(true);
  } finally {
    lock.releaseLock();
  }
}

// Sheet formula injection se bachav
function safe(value) {
  var text = String(value || '').slice(0, 100);
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

function reply(ok) {
  return ContentService.createTextOutput(JSON.stringify({ ok: ok }))
    .setMimeType(ContentService.MimeType.JSON);
}
