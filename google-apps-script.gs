/**
 * Government Dental College & Hospital, Cuddalore Dt
 * Inter-College Sports Registration — Google Sheets + Google Drive Receiver
 *
 * HOW TO DEPLOY (2 Minutes):
 * 1. Create a new Google Sheet in your College Gmail (e.g. "GDCH Inter-College Sports 2026 Registrations").
 * 2. Click Extensions -> Apps Script.
 * 3. Delete any existing code and paste this entire file, then click Save.
 * 4. Click Deploy -> New deployment -> Select type: "Web app".
 *    - Description: GDCH Sports Registration
 *    - Execute as: Me (your college Gmail)
 *    - Who has access: Anyone
 * 5. Click Deploy -> Authorize access -> Copy the Web App URL (ends with /exec).
 * 6. Paste that Web App URL into index.html (GOOGLE_SHEET_WEBAPP_URL).
 */

const SHEET_NAME = 'Registrations';
const ROOT_FOLDER_NAME = 'GDCH Inter-College Sports 2026';
const PHOTOS_FOLDER_NAME = 'Participant_Photos';
const RECEIPTS_FOLDER_NAME = 'Payment_Receipts';

const HEADERS = [
  'Registration No',
  'Submitted At',
  'Full Name',
  'Age',
  'Gender',
  'Email',
  'Phone Number',
  'College Name',
  'Selected Sports',
  'Team Name',
  'Total Fee (INR)',
  'Transaction ID',
  'Participant Photo (Drive Link)',
  'Payment Receipt (Drive Link)',
  'Verification Status',
];

function doGet(e) {
  try {
    const params = (e && e.parameter) ? e.parameter : {};
    const action = String(params.action || '').toLowerCase();

    // 1. Fetch all registrations from the Google Sheet (used by the Staff ID Card Generator page)
    if (action === 'list') {
      const sheet = getOrCreateSheet_();
      const lastRow = sheet.getLastRow();
      const rows = [];
      if (lastRow >= 2) {
        const values = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
        for (let i = 0; i < values.length; i++) {
          const r = values[i];
          if (!r[0]) continue;
          const photoUrl = String(r[12] || '');
          rows.push({
            rowNumber: i + 2,
            registrationId: String(r[0] || ''),
            submittedAt: String(r[1] || ''),
            fullName: String(r[2] || ''),
            age: r[3],
            gender: String(r[4] || ''),
            email: String(r[5] || ''),
            phone: String(r[6] || '').replace(/^'/, ''),
            collegeName: String(r[7] || ''),
            selectedSports: String(r[8] || ''),
            teamName: String(r[9] || ''),
            totalFee: Number(r[10] || 0),
            transactionId: String(r[11] || ''),
            photoUrl: photoUrl,
            photoFileId: extractDriveFileId_(photoUrl),
            receiptUrl: String(r[13] || ''),
            status: String(r[14] || 'PENDING VERIFICATION'),
          });
        }
      }
      return jsonResponse({ ok: true, count: rows.length, registrations: rows });
    }

    // 2. Fetch a participant's Drive photo as base64 Data URL (for crisp PNG ID Card export without CORS issues)
    if (action === 'photo' && params.fileId) {
      const file = DriveApp.getFileById(String(params.fileId).trim());
      const blob = file.getBlob();
      const b64 = Utilities.base64Encode(blob.getBytes());
      const mime = blob.getContentType() || 'image/jpeg';
      return jsonResponse({
        ok: true,
        fileId: params.fileId,
        dataUrl: 'data:' + mime + ';base64,' + b64,
      });
    }

    return jsonResponse({
      ok: true,
      message: 'GDCH Inter-College Sports Registration Receiver is active.',
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: 'Error: ' + err.message });
  }
}

function extractDriveFileId_(url) {
  if (!url) return '';
  const m = String(url).match(/\/d\/([a-zA-Z0-9_-]+)/) || String(url).match(/[?&]id=([a-zA-Z0-9_-]+)/);
  return m ? m[1] : '';
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);

    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const data = JSON.parse(raw);

    const fullName = String(data.fullName || '').trim();
    const age = Number(data.age || 0);
    const gender = String(data.gender || '').trim();
    const email = String(data.email || '').trim().toLowerCase();
    const phone = String(data.phone || '').trim();
    const collegeName = String(data.collegeName || '').trim();
    const collegeCode = String(data.collegeCode || '01').replace(/\D/g, '').padStart(2, '0');
    const teamName = String(data.teamName || '').trim();
    const transactionId = String(data.transactionId || '').trim().toUpperCase();
    const selectedSports = Array.isArray(data.selectedSports) ? data.selectedSports : [];
    const totalFee = Number(data.totalFee || 0);

    if (!fullName || !age || !gender || !email || !phone || !collegeName || !transactionId || selectedSports.length === 0) {
      return jsonResponse({
        ok: false,
        error: 'Please fill all required fields (Name, Age, Gender, Email, Phone, College, Sport, and Transaction ID).',
      });
    }

    const sheet = getOrCreateSheet_();

    // Prevent duplicate Transaction IDs & compute next sequential student number for this college (THIRAN 01-001, 01-002...)
    const lastRow = sheet.getLastRow();
    const idPrefix = 'THIRAN ' + collegeCode + '-';
    let maxCollegeSeq = 0;

    if (lastRow >= 2) {
      const existingIds = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      const txnValues = sheet.getRange(2, 12, lastRow - 1, 1).getValues();
      for (let i = 0; i < existingIds.length; i++) {
        const regNo = String(existingIds[i][0] || '').trim().toUpperCase();
        if (regNo.indexOf(idPrefix) === 0) {
          const numPart = parseInt(regNo.substring(idPrefix.length), 10);
          if (!isNaN(numPart) && numPart > maxCollegeSeq) {
            maxCollegeSeq = numPart;
          }
        }
        if (String(txnValues[i][0] || '').trim().toUpperCase() === transactionId) {
          return jsonResponse({
            ok: false,
            error: 'Transaction ID "' + transactionId + '" is already registered under ' + regNo + '.',
          });
        }
      }
    }

    const nextSeq = String(maxCollegeSeq + 1).padStart(3, '0');
    const registrationId = idPrefix + nextSeq; // e.g. THIRAN 01-001

    const rootFolder = getOrCreateFolder_(DriveApp.getRootFolder(), ROOT_FOLDER_NAME);
    const photosFolder = getOrCreateFolder_(rootFolder, PHOTOS_FOLDER_NAME);
    const receiptsFolder = getOrCreateFolder_(rootFolder, RECEIPTS_FOLDER_NAME);

    const safeRegId = registrationId.replace(/\s+/g, '_');
    const safeName = fullName.replace(/[^a-zA-Z0-9]+/g, '_').slice(0, 35);
    const safeCollege = collegeName.replace(/[^a-zA-Z0-9]+/g, '_').slice(0, 25);

    const photoLink = saveDataUrlToDrive_(
      data.photoDataUrl,
      photosFolder,
      safeRegId + '_' + safeName + '_' + safeCollege
    );

    const receiptLink = saveDataUrlToDrive_(
      data.receiptDataUrl,
      receiptsFolder,
      safeRegId + '_TXN_' + transactionId.replace(/[^a-zA-Z0-9]+/g, '_')
    );

    const sportsList = selectedSports.map(function (s) {
      return typeof s === 'string' ? s : (s.title || '');
    }).filter(Boolean).join(', ');

    const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Kolkata', 'dd-MMM-yyyy hh:mm a');

    sheet.appendRow([
      registrationId,
      timestamp,
      fullName,
      age,
      gender,
      email,
      "'" + phone,
      collegeName,
      sportsList,
      teamName || '-',
      totalFee,
      transactionId,
      photoLink || 'Not Uploaded',
      receiptLink || 'Not Uploaded',
      'PENDING VERIFICATION',
    ]);

    return jsonResponse({
      ok: true,
      registrationId: registrationId,
      photoLink: photoLink,
      receiptLink: receiptLink,
    });
  } catch (err) {
    return jsonResponse({
      ok: false,
      error: 'Server error: ' + err.message,
    });
  } finally {
    lock.releaseLock();
  }
}

function getOrCreateSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    const headerRange = sheet.getRange(1, 1, 1, HEADERS.length);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#0B2A8F');
    headerRange.setFontColor('#FFFFFF');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getOrCreateFolder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function saveDataUrlToDrive_(dataUrl, folder, baseName) {
  if (!dataUrl || typeof dataUrl !== 'string' || dataUrl.indexOf('data:image/') !== 0) {
    return '';
  }
  const match = dataUrl.match(/^data:(image\/(png|jpeg|jpg|webp));base64,(.+)$/i);
  if (!match) return '';

  const mimeType = match[1].toLowerCase();
  const ext = match[2].toLowerCase() === 'jpeg' ? 'jpg' : match[2].toLowerCase();
  const bytes = Utilities.base64Decode(match[3]);
  const blob = Utilities.newBlob(bytes, mimeType, baseName + '.' + ext);
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getUrl();
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

