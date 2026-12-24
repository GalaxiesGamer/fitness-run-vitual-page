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

// Address columns: header naam se dhoonde jaate hain, na milein to aakhri column ke baad bante hain
var ADDRESS_COLUMNS = [
  ['Address Line 1', 'addressLine1'], ['Address Line 2', 'addressLine2'], ['City', 'city'],
  ['State', 'state'], ['PIN Code', 'pinCode'], ['Country', 'country']
];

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

    // Purana (cached) page address nahi bhejta: tab address cells ko chhedna nahi
    var address = p.addressLine1 === undefined ? [] : addressCells(sheet, p);

    var ids = sheet.getRange(1, 2, sheet.getLastRow(), 1).getValues();
    for (var i = 1; i < ids.length; i++) {
      if (ids[i][0] === p.registrationId) {
        // Participant ne details edit ki: wahi row update, payment status waisa hi
        sheet.getRange(i + 1, 1, 1, row.length).setValues([row]);
        address.forEach(function (cell) { sheet.getRange(i + 1, cell.column).setValue(cell.value); });
        return reply(true);
      }
    }
    var newRow = row.concat('Pending');
    address.forEach(function (cell) {
      while (newRow.length < cell.column) newRow.push('');
      newRow[cell.column - 1] = cell.value;
    });
    sheet.appendRow(newRow);
    return reply(true);
  } finally {
    lock.releaseLock();
  }
}

function addressCells(sheet, p) {
  var width = Math.max(sheet.getLastColumn(), HEADERS.length);
  if (sheet.getMaxColumns() < width) sheet.insertColumnsAfter(sheet.getMaxColumns(), width - sheet.getMaxColumns());
  var headers = sheet.getRange(1, 1, 1, width).getValues()[0];

  return ADDRESS_COLUMNS.map(function (item) {
    var column = headers.indexOf(item[0]) + 1;
    if (!column) {
      column = headers.push(item[0]);
      if (column > sheet.getMaxColumns()) sheet.insertColumnAfter(sheet.getMaxColumns());
      sheet.getRange(1, column).setValue(item[0]);
    }
    return { column: column, value: safe(p[item[1]]) };
  });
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
