/**
 * Government Dental College & Hospital, Cuddalore Dt
 * திறன் '27 (THIRAN'27) Inter-College Sports Registration — Google Sheets + Google Drive Receiver
 *
 * ANTI-FRAUD PROTECTION INCLUDED:
 * - Blocks duplicate Transaction IDs (normalizes spaces, dashes, and case so cheating tricks fail!)
 * - Blocks duplicate Payment Screenshots (SHA-256 image hash check!)
 * - Stores AI Payment Verification verdict, extracted screenshot time & match details
 * - Sequential ordering: THIRAN-2027-001, THIRAN-2027-002, THIRAN-2027-003...
 *
 * HOW TO UPDATE EXISTING DEPLOYMENT (20 Seconds — Keeps Exact Same URL!):
 * 1. Replace all code in Extensions -> Apps Script with this file and press Ctrl+S.
 * 2. Click Deploy -> Manage deployments -> Edit (pencil icon).
 * 3. Change Version to "New version" (keep Execute as: Me, Who has access: Anyone).
 * 4. Click Deploy.
 */

const SHEET_NAME = 'Registrations';
const ROOT_FOLDER_NAME = 'GDCH THIRAN 27 Sports Registrations';
const PHOTOS_FOLDER_NAME = 'Participant_Photos';
const COLLEGE_IDS_FOLDER_NAME = 'College_ID_Cards';
const GOVT_IDS_FOLDER_NAME = 'Government_IDs';
const RECEIPTS_FOLDER_NAME = 'Payment_Receipts';

const HEADERS = [
  'Registration ID',
  'Submitted At',
  'Full Name',
  'Designation / Year',
  'Age',
  'Gender',
  'Email',
  'Phone Number',
  'College Name',
  'Entry Type',
  'Selected Sports',
  'Team Name',
  'Total Fee (INR)',
  'Transaction ID',
  'Participant Photo (Drive Link)',
  'Payment Receipt (Drive Link)',
  'AI Payment Verification',
  'AI Check Details',
  'Screenshot Hash',
  'Verification Status',
  'College ID Card (Drive Link)',
  'Government ID (Drive Link)',
];

function normalizeTxn_(raw) {
  return String(raw || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
}

function doGet(e) {
  try {
    const params = (e && e.parameter) ? e.parameter : {};
    const action = String(params.action || '').toLowerCase();

    // 1. Fetch all registrations from Google Sheet (used by Organizing Committee ID Card Desk & App Sync)
    if (action === 'list') {
      const sheet = getOrCreateSheet_();
      const lastRow = sheet.getLastRow();
      const rows = [];
      if (lastRow >= 2) {
        const numCols = Math.max(HEADERS.length, sheet.getLastColumn());
        const values = sheet.getRange(2, 1, lastRow - 1, numCols).getValues();
        for (let i = 0; i < values.length; i++) {
          const r = values[i];
          if (!r[0]) continue;
          // Auto-detect old 19-column rows (saved before 'Entry Type' column was added at index 9):
          // In old rows, r[13] holds the Participant Photo Drive Link instead of r[14]!
          const col13Str = String(r[13] || '').trim();
          const col14Str = String(r[14] || '').trim();
          const isLegacyShiftedRow = col13Str.indexOf('drive.google.com') !== -1 ||
            (col13Str.indexOf('http') === 0 && col14Str.indexOf('drive.google.com') === -1);

          const entryType = isLegacyShiftedRow ? 'Sports Participant' : String(r[9] || 'Participant');
          const selectedSports = isLegacyShiftedRow ? String(r[9] || '') : String(r[10] || '');
          const teamName = isLegacyShiftedRow ? String(r[10] || '') : String(r[11] || '');
          const totalFee = isLegacyShiftedRow ? Number(r[11] || 0) : Number(r[12] || 0);
          const transactionId = isLegacyShiftedRow ? String(r[12] || '') : col13Str;
          const photoUrl = isLegacyShiftedRow ? col13Str : col14Str;
          const receiptUrl = isLegacyShiftedRow ? col14Str : String(r[15] || '');
          const aiStatus = isLegacyShiftedRow ? String(r[15] || '') : String(r[16] || '');
          const aiDetails = isLegacyShiftedRow ? String(r[16] || '') : String(r[17] || '');
          const status = isLegacyShiftedRow
            ? String(r[18] || r[17] || 'PENDING VERIFICATION')
            : String(r[19] || 'PENDING VERIFICATION');
          const collegeIdUrl = isLegacyShiftedRow ? '' : String(r[20] || '');
          const govtIdUrl = isLegacyShiftedRow ? '' : String(r[21] || '');

          rows.push({
            rowNumber: i + 2,
            registrationId: String(r[0] || ''),
            submittedAt: String(r[1] || ''),
            fullName: String(r[2] || ''),
            designation: String(r[3] || ''),
            age: r[4],
            gender: String(r[5] || ''),
            email: String(r[6] || ''),
            phone: String(r[7] || '').replace(/^'/, ''),
            collegeName: String(r[8] || ''),
            entryType: entryType,
            selectedSports: selectedSports,
            teamName: teamName,
            totalFee: isNaN(totalFee) ? 0 : totalFee,
            transactionId: transactionId,
            photoUrl: photoUrl,
            photoFileId: extractDriveFileId_(photoUrl),
            receiptUrl: receiptUrl,
            collegeIdUrl: collegeIdUrl,
            govtIdUrl: govtIdUrl,
            aiStatus: aiStatus,
            aiDetails: aiDetails,
            status: status,
          });
        }
      }
      return jsonResponse({ ok: true, count: rows.length, registrations: rows });
    }

    // 2. Fetch participant Drive photo as base64 Data URL (for crisp PNG ID Card export without CORS issues)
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

    // 3. Quick Transaction ID duplicate pre-check endpoint
    if (action === 'check_txn' && params.txn) {
      const cleanTxn = normalizeTxn_(params.txn);
      const sheet = getOrCreateSheet_();
      const lastRow = sheet.getLastRow();
      let duplicate = false;
      if (lastRow >= 2 && cleanTxn) {
        const txnValues = sheet.getRange(2, 14, lastRow - 1, 1).getValues();
        for (let i = 0; i < txnValues.length; i++) {
          if (normalizeTxn_(txnValues[i][0]) === cleanTxn) {
            duplicate = true;
            break;
          }
        }
      }
      return jsonResponse({ ok: true, duplicate: duplicate });
    }

    return jsonResponse({
      ok: true,
      message: "GDCH THIRAN'27 Sports Registration Receiver is active.",
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: 'Error: ' + err.message });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);

    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const data = JSON.parse(raw);

    const fullName = String(data.fullName || '').trim();
    const designation = String(data.designation || 'Participant').trim();
    const age = Number(data.age || 0);
    const gender = String(data.gender || '').trim();
    const email = String(data.email || '').trim().toLowerCase();
    const phone = String(data.phone || '').trim();
    const collegeName = String(data.collegeName || '').trim();
    const entryType = String(data.entryType || 'Sports Participant').trim();
    const teamName = String(data.teamName || '').trim();
    const transactionId = String(data.transactionId || '').trim().toUpperCase();
    const normalizedTxn = normalizeTxn_(transactionId);
    const selectedSports = Array.isArray(data.selectedSports) ? data.selectedSports : [];
    const totalFee = Number(data.totalFee || 0);
    const aiStatus = String(data.aiVerificationStatus || 'UNVERIFIED').trim();
    const aiDetails = String(data.aiVerificationDetails || '').trim();
    const receiptHash = String(data.receiptHash || '').trim().toLowerCase();

    if (!fullName || !age || !gender || !email || !phone || !collegeName || !normalizedTxn || normalizedTxn.length < 6 || !data.photoDataUrl || !data.collegeIdDataUrl || !data.govtIdDataUrl || !data.receiptDataUrl) {
      return jsonResponse({
        ok: false,
        error: 'Please fill all required fields including Participant Photo, College ID Card, Government-Issued ID, valid Transaction ID, and Payment Screenshot.',
      });
    }

    if (totalFee <= 0) {
      return jsonResponse({
        ok: false,
        error: 'Minimum registration entry fee is required.',
      });
    }

    const sheet = getOrCreateSheet_();
    const lastRow = sheet.getLastRow();
    const idPrefix = 'THIRAN-2027-';
    let maxSeq = 0;

    // STRICT ANTI-FRAUD CHECK: Block duplicate Transaction IDs AND duplicate Payment Screenshot Hashes!
    if (lastRow >= 2) {
      const existingIds = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      const txnValues = sheet.getRange(2, 14, lastRow - 1, 1).getValues();
      const hashValues = sheet.getRange(2, 19, lastRow - 1, 1).getValues();

      for (let i = 0; i < existingIds.length; i++) {
        const regNo = String(existingIds[i][0] || '').trim().toUpperCase();
        if (regNo.indexOf(idPrefix) === 0) {
          const numPart = parseInt(regNo.substring(idPrefix.length), 10);
          if (!isNaN(numPart) && numPart > maxSeq) {
            maxSeq = numPart;
          }
        }
        // 1. Strict Normalized Duplicate Transaction ID Check
        if (normalizeTxn_(txnValues[i][0]) === normalizedTxn) {
          return jsonResponse({
            ok: false,
            error: 'DUPLICATE TRANSACTION ID: "' + transactionId + '" has already been used for another registration (' + regNo + '). Each participant must submit a unique payment transaction.',
          });
        }
        // 2. Strict Duplicate Payment Screenshot Image Hash Check
        if (receiptHash && String(hashValues[i][0] || '').trim().toLowerCase() === receiptHash) {
          return jsonResponse({
            ok: false,
            error: 'DUPLICATE SCREENSHOT DETECTED: This exact payment screenshot was already submitted under ' + regNo + '. Reusing screenshots is not allowed.',
          });
        }
      }
    }

    const nextSeq = String(maxSeq + 1).padStart(3, '0');
    const registrationId = idPrefix + nextSeq; // THIRAN-2027-001, THIRAN-2027-002...

    const rootFolder = getOrCreateFolder_(DriveApp.getRootFolder(), ROOT_FOLDER_NAME);
    const photosFolder = getOrCreateFolder_(rootFolder, PHOTOS_FOLDER_NAME);
    const collegeIdsFolder = getOrCreateFolder_(rootFolder, COLLEGE_IDS_FOLDER_NAME);
    const govtIdsFolder = getOrCreateFolder_(rootFolder, GOVT_IDS_FOLDER_NAME);
    const receiptsFolder = getOrCreateFolder_(rootFolder, RECEIPTS_FOLDER_NAME);

    const safeName = fullName.replace(/[^a-zA-Z0-9]+/g, '_').slice(0, 35);
    const safeCollege = collegeName.replace(/[^a-zA-Z0-9]+/g, '_').slice(0, 25);

    const photoLink = saveDataUrlToDrive_(
      data.photoDataUrl,
      photosFolder,
      registrationId + '_' + safeName + '_' + safeCollege
    );

    const collegeIdLink = saveDataUrlToDrive_(
      data.collegeIdDataUrl,
      collegeIdsFolder,
      registrationId + '_COLLEGE_ID_' + safeName
    );

    const govtIdLink = saveDataUrlToDrive_(
      data.govtIdDataUrl,
      govtIdsFolder,
      registrationId + '_GOVT_ID_' + safeName
    );

    const receiptLink = saveDataUrlToDrive_(
      data.receiptDataUrl,
      receiptsFolder,
      registrationId + '_TXN_' + normalizedTxn
    );

    const sportsList = selectedSports.length > 0
      ? selectedSports.map(function (s) { return typeof s === 'string' ? s : (s.title || ''); }).filter(Boolean).join(', ')
      : 'Common Sports Pass';

    const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Kolkata', 'dd-MMM-yyyy hh:mm a');
    const initialStatus = aiStatus === 'AI_VERIFIED' ? 'AI VERIFIED — PENDING FINAL CHECK' : 'PENDING MANUAL REVIEW';

    sheet.appendRow([
      registrationId,
      timestamp,
      fullName,
      designation,
      age,
      gender,
      email,
      "'" + phone,
      collegeName,
      entryType,
      sportsList,
      teamName || '-',
      totalFee,
      transactionId,
      photoLink || 'Not Uploaded',
      receiptLink || 'Not Uploaded',
      aiStatus,
      aiDetails,
      receiptHash,
      initialStatus,
      collegeIdLink || 'Not Uploaded',
      govtIdLink || 'Not Uploaded',
    ]);

    return jsonResponse({
      ok: true,
      registrationId: registrationId,
      photoLink: photoLink,
      collegeIdLink: collegeIdLink,
      govtIdLink: govtIdLink,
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
  } else if (sheet.getLastColumn() < HEADERS.length) {
    // Auto-add new College ID & Govt ID header columns to existing sheet without shifting old columns!
    for (let c = sheet.getLastColumn() + 1; c <= HEADERS.length; c++) {
      const cell = sheet.getRange(1, c);
      cell.setValue(HEADERS[c - 1]);
      cell.setFontWeight('bold');
      cell.setBackground('#0B2A8F');
      cell.setFontColor('#FFFFFF');
    }
  }
  return sheet;
}

function extractDriveFileId_(url) {
  if (!url) return '';
  const m = String(url).match(/\/d\/([a-zA-Z0-9_-]+)/) || String(url).match(/[?&]id=([a-zA-Z0-9_-]+)/);
  return m ? m[1] : '';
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
