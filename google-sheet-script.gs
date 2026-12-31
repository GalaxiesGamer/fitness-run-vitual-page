/**
 * Registrations aur Running Proof uploads ko Google Sheet + Google Drive me save karta hai.
 *
 * SETUP / UPDATE KARNE KE STEPS:
 * 1. Apni existing Virtual Run Google Sheet kholein > Extensions > Apps Script.
 * 2. Ye poora code paste karke Save karein.
 * 3. Function dropdown me "setup" chunein aur Run dabayein (Google Drive permission Allow karein).
 * 4. Deploy > Manage deployments > Edit (pencil icon) > Version: "New version" > Deploy.
 *    (Isse aapka existing /exec URL wahi rahega — website ka URL badalne ki zaroorat nahi!)
 *    Agar pehli baar deploy kar rahe hain: Deploy > New deployment > Web app
 *      Execute as: Me
 *      Who has access: Anyone
 * 5. /exec URL ko browser me khol kar check karein:
 *    {"ok":true,"event":"virtual-fitness-run","message":"virtual-fitness-run ready","proofUpload":true}
 *
 * "Payment Status" aur "Verification Status" columns aap manually verify karke update karein.
 * Sheet aur Drive folder ko public share na karein (isme logon ke phone, email aur screenshots hain).
 */
var HEADERS = ['Time', 'Registration ID', 'Full Name', 'Date of Birth', 'Gender', 'Phone', 'Email', 'T-shirt', 'Payment Status'];

// Address columns: header naam se dhoonde jaate hain, na milein to aakhri column ke baad bante hain
var ADDRESS_COLUMNS = [
  ['Address Line 1', 'addressLine1'], ['Address Line 2', 'addressLine2'], ['City', 'city'],
  ['State', 'state'], ['PIN Code', 'pinCode'], ['Country', 'country']
];

/* Running proof upload settings (Offline Fitness Run Code.gs se replicate kiya gaya hai) */
var PROOF_SHEET_NAME = 'Running Proof Submissions';
var PROOF_HEADERS = [
  'Submission Timestamp',
  'Submission ID',
  'Full Name',
  'Registered Mobile Number',
  'Registration Match',
  'Images Count',
  'Proof Image URLs',
  'Verification Status'
];
var PROOF_FOLDER_NAME = 'RUN INTO 2027 - Virtual Run Proof Screenshots';
var PROOF_FOLDER_ID_KEY = 'PROOF_FOLDER_ID';
var MAX_PROOF_BYTES = 5 * 1024 * 1024; // 5 MB per image
var MAX_PROOF_FILES = 5;
var PENDING_VERIFICATION = 'Pending Verification';

/** Ek baar Apps Script editor se Run karein: Proof sheet tab aur Drive folder banata hai aur permission leta hai. */
function setup() {
  var proofSheet = getProofSheet_();
  var folder = getProofFolder_();
  Logger.log('Spreadsheet: ' + SpreadsheetApp.getActiveSpreadsheet().getName());
  Logger.log('Proof sheet tab: ' + proofSheet.getName());
  Logger.log('Proof Drive folder: ' + folder.getUrl());
}

/** Browser me /exec URL kholne par health check response dikhata hai. */
function doGet() {
  return replyJson_({
    ok: true,
    event: 'virtual-fitness-run',
    message: 'virtual-fitness-run ready',
    proofUpload: true
  });
}

function doPost(e) {
  if (!e || !e.parameter) return replyJson_({ ok: false, error: 'No form data received.' });
  var p = e.parameter;

  // Running Proof image upload route (existing registration flow ko disturb kiye bina)
  if (p.action === 'uploadRunningProof') {
    return uploadRunningProof_(p);
  }

  // Existing registration logic (unchanged)
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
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

/**
 * Running proof screenshot ko private Google Drive folder me save karta hai aur
 * "Running Proof Submissions" tab me participant details ke saath link karta hai.
 * Multi-image submissions ek hi submissionId share karke sequential POST me bheje jaate hain.
 */
function uploadRunningProof_(p) {
  var submissionId = text_(p.submissionId, 40);
  var fullName = text_(p.fullName, 100);
  var phone = cleanPhone_(p.phone);
  var fileIndex = Math.max(1, parseInt(p.fileIndex, 10) || 1);
  var totalFiles = Math.max(1, Math.min(MAX_PROOF_FILES, parseInt(p.totalFiles, 10) || 1));

  if (!/^VP27-[A-Z0-9-]{4,32}$/.test(submissionId)) {
    return failProof_('Invalid submission ID. Please refresh the page and try again.');
  }
  if (fullName.length < 2) {
    return failProof_('Please enter your full name.');
  }
  if (!/^[6-9]\d{9}$/.test(phone)) {
    return failProof_('Please enter a valid 10-digit registered mobile number.');
  }
  if (fileIndex > MAX_PROOF_FILES) {
    return failProof_('You can upload up to ' + MAX_PROOF_FILES + ' images per submission.');
  }

  var data = String(p.fileData || '');
  if (!data) return failProof_('Please choose at least one screenshot image to upload.');
  if (data.length > Math.ceil(MAX_PROOF_BYTES / 3) * 4 + 16) {
    return failProof_('Each image must be 5 MB or smaller.');
  }

  try {
    var bytes = Utilities.base64Decode(data);
    if (!bytes.length) return failProof_('The selected file appears to be empty.');
    if (bytes.length > MAX_PROOF_BYTES) return failProof_('Each image must be 5 MB or smaller.');

    var imgInfo = imageType_(bytes);
    if (!imgInfo) return failProof_('Only JPG, JPEG, PNG, and WEBP image files are accepted.');

    // MD5 fingerprint: retry par duplicate file banne se bachata hai (same as offline Code.gs)
    var hash = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, bytes)
      .map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
    var nameSlug = fullName.replace(/[^A-Za-z0-9]+/g, '_').replace(/^_+|_+$/g, '').slice(0, 30) || 'Runner';
    var driveFileName = nameSlug + '_' + phone + '_' + submissionId + '_img' + fileIndex + '_' + hash.slice(0, 10) + imgInfo.ext;

    var folder = getProofFolder_();
    var existing = folder.getFilesByName(driveFileName);
    var file = existing.hasNext()
      ? existing.next()
      : folder.createFile(Utilities.newBlob(bytes, imgInfo.mime, driveFileName));
    var fileUrl = file.getUrl();

    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      var sh = getProofSheet_();
      var regMatch = findRegistrationMatch_(phone);
      var lastRow = sh.getLastRow();
      var now = new Date();
      var matchedRow = -1;
      var existingUrlsText = '';
      var existingStatus = '';

      if (lastRow > 1) {
        var rows = sh.getRange(2, 1, lastRow - 1, PROOF_HEADERS.length).getDisplayValues();
        for (var i = 0; i < rows.length; i++) {
          if (rows[i][1] === submissionId) {
            matchedRow = i + 2;
            existingUrlsText = rows[i][6] || '';
            existingStatus = rows[i][7] || '';
            break;
          }
        }
      }

      var urls = existingUrlsText
        ? existingUrlsText.split(/\r?\n/).map(function (u) { return u.trim(); }).filter(Boolean)
        : [];
      if (urls.indexOf(fileUrl) === -1) urls.push(fileUrl);

      var statusToKeep = existingStatus && existingStatus.trim().toLowerCase() !== 'pending verification'
        ? existingStatus
        : PENDING_VERIFICATION;

      var rowValues = [
        now,
        safe(submissionId),
        safe(fullName),
        safe(phone),
        safe(regMatch),
        urls.length,
        urls.join('\n'),
        statusToKeep
      ];

      if (matchedRow > 0) {
        sh.getRange(matchedRow, 1, 1, rowValues.length).setValues([rowValues]);
      } else {
        sh.appendRow(rowValues);
      }
      SpreadsheetApp.flush();

      return replyJson_({
        ok: true,
        event: 'virtual-fitness-run',
        action: 'uploadRunningProof',
        submissionId: submissionId,
        fileIndex: fileIndex,
        totalFiles: totalFiles,
        fileUrl: fileUrl,
        imageCount: urls.length,
        verificationStatus: statusToKeep
      });
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    console.error(err);
    return failProof_('Your screenshot could not be saved to Google Drive. Please try again.');
  }
}

/** Main registration tab (sheet 0) me phone number dhoondh kar team ki manual verification aasaan banata hai. */
function findRegistrationMatch_(phone) {
  try {
    var regSheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    if (!regSheet || regSheet.getName() === PROOF_SHEET_NAME) return 'Manual Check';
    var lastRow = regSheet.getLastRow();
    if (lastRow < 2) return 'Not Found — Check Manually';
    var data = regSheet.getRange(2, 2, lastRow - 1, 5).getDisplayValues(); // B: Registration ID .. F: Phone
    for (var i = 0; i < data.length; i++) {
      var rowPhone = cleanPhone_(data[i][4]);
      if (rowPhone === phone) {
        return data[i][0] || 'Matched';
      }
    }
    return 'Not Found — Check Manually';
  } catch (err) {
    console.warn(err);
    return 'Manual Check';
  }
}

/** Private Drive folder: iska ID Script Properties me save rehta hai, rename/move karne par bhi safe. */
function getProofFolder_() {
  var props = PropertiesService.getScriptProperties();
  var savedId = props.getProperty(PROOF_FOLDER_ID_KEY);
  if (savedId) {
    try {
      var existing = DriveApp.getFolderById(savedId);
      if (!existing.isTrashed()) return existing;
    } catch (err) {
      console.warn(err);
    }
  }
  var folder = DriveApp.createFolder(PROOF_FOLDER_NAME);
  props.setProperty(PROOF_FOLDER_ID_KEY, folder.getId());
  return folder;
}

/** Dedicated "Running Proof Submissions" sheet tab (registration sheet ko touch nahi karta). */
function getProofSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(PROOF_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(PROOF_SHEET_NAME);
  }
  if (sh.getLastRow() === 0) {
    sh.appendRow(PROOF_HEADERS);
    sh.setFrozenRows(1);
  }
  return sh;
}

/** File extension ke bajaye actual file bytes (magic header) se image type verify karta hai. */
function imageType_(bytes) {
  if (!bytes || bytes.length < 12) return null;
  var b = function (i) { return bytes[i] & 255; };
  if (b(0) === 255 && b(1) === 216 && b(2) === 255) {
    return { mime: 'image/jpeg', ext: '.jpg' };
  }
  if (b(0) === 137 && b(1) === 80 && b(2) === 78 && b(3) === 71) {
    return { mime: 'image/png', ext: '.png' };
  }
  // WEBP: RIFF....WEBP
  if (b(0) === 82 && b(1) === 73 && b(2) === 70 && b(3) === 70 &&
      b(8) === 87 && b(9) === 69 && b(10) === 66 && b(11) === 80) {
    return { mime: 'image/webp', ext: '.webp' };
  }
  return null;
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

function text_(value, maxLen) {
  return String(value || '').trim().slice(0, maxLen || 100);
}

function cleanPhone_(value) {
  return String(value || '').replace(/[\s\-]/g, '').replace(/^(\+91|91(?=\d{10}$)|0(?=\d{10}$))/, '');
}

// Sheet formula injection se bachav
function safe(value) {
  var text = String(value || '').slice(0, 100);
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

function reply(ok) {
  return replyJson_({ ok: ok });
}

function failProof_(message) {
  return replyJson_({ ok: false, event: 'virtual-fitness-run', action: 'uploadRunningProof', error: message });
}

function replyJson_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
