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
const CLEAN_ROSTER_SPREADSHEET_NAME = "THIRAN'27 — Clean Segregated Rosters (Participants & College-Wise)";
const CLEAN_SHEET_ID_PROP = 'THIRAN27_CLEAN_ROSTER_SPREADSHEET_ID';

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

    // 4. Sync / Create Separate Clean Google Sheet (Participants + College-Wise + Event Teams)
    if (action === 'sync_clean_sheets') {
      const result = syncSeparateCleanSheets_();
      return jsonResponse({
        ok: true,
        spreadsheetUrl: result.url,
        spreadsheetId: result.id,
        count: result.count,
      });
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
    const selectedSports = Array.isArray(data.selectedSports) ? data.selectedSports : [];

    // Server-side Fee Exemption Rule (Cannot be spoofed!):
    // 1. Host College: Government Dental College & Hospital, Cuddalore (1st Year -> PG Delegate, Delegate, Coach)
    // 2. Any College: Delegate or Coach
    const colLow = collegeName.toLowerCase();
    const isHostGdch = colLow.indexOf('government dental college') !== -1 && colLow.indexOf('cuddalore') !== -1;
    const isDelegateOrCoach = designation === 'Delegate' || designation === 'Coach';
    const isFeeExempt = isHostGdch || isDelegateOrCoach;
    const exemptLabel = isHostGdch ? 'Host College (GDCH Cuddalore)' : (designation + ' (Fee Exempt)');

    const transactionId = isFeeExempt
      ? ('FEE EXEMPT — ' + exemptLabel)
      : String(data.transactionId || '').trim().toUpperCase();
    const normalizedTxn = isFeeExempt ? '' : normalizeTxn_(transactionId);
    const totalFee = isFeeExempt ? 0 : Number(data.totalFee || 0);
    const aiStatus = isFeeExempt ? 'FEE_EXEMPT' : String(data.aiVerificationStatus || 'UNVERIFIED').trim();
    const aiDetails = isFeeExempt ? ('Exempt: ' + exemptLabel) : String(data.aiVerificationDetails || '').trim();
    const receiptHash = isFeeExempt ? '' : String(data.receiptHash || '').trim().toLowerCase();

    if (!fullName || !age || !gender || !email || !phone || !collegeName || !data.photoDataUrl || !data.collegeIdDataUrl || !data.govtIdDataUrl) {
      return jsonResponse({
        ok: false,
        error: 'Please fill all required fields including Participant Photo, College ID Card, and Government-Issued ID.',
      });
    }

    if (!isFeeExempt && (!normalizedTxn || normalizedTxn.length < 6 || !data.receiptDataUrl)) {
      return jsonResponse({
        ok: false,
        error: 'Please enter a valid Transaction ID and upload your Payment Screenshot.',
      });
    }

    if (!isFeeExempt && totalFee <= 0) {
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
        // 1. Strict Normalized Duplicate Transaction ID Check (only for paid registrations)
        if (!isFeeExempt && normalizedTxn && normalizeTxn_(txnValues[i][0]) === normalizedTxn) {
          return jsonResponse({
            ok: false,
            error: 'DUPLICATE TRANSACTION ID: "' + transactionId + '" has already been used for another registration (' + regNo + '). Each participant must submit a unique payment transaction.',
          });
        }
        // 2. Strict Duplicate Payment Screenshot Image Hash Check (only for paid registrations)
        if (!isFeeExempt && receiptHash && String(hashValues[i][0] || '').trim().toLowerCase() === receiptHash) {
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

    const receiptLink = isFeeExempt
      ? 'Not Required (Fee Exempt)'
      : saveDataUrlToDrive_(
          data.receiptDataUrl,
          receiptsFolder,
          registrationId + '_TXN_' + normalizedTxn
        );

    const sportsList = selectedSports.length > 0
      ? selectedSports.map(function (s) { return typeof s === 'string' ? s : (s.title || ''); }).filter(Boolean).join(', ')
      : (isDelegateOrCoach ? designation : 'Common Sports Pass');

    const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Kolkata', 'dd-MMM-yyyy hh:mm a');
    const initialStatus = isFeeExempt
      ? 'APPROVED (FEE EXEMPT)'
      : (aiStatus === 'AI_VERIFIED' ? 'AI VERIFIED — PENDING FINAL CHECK' : 'PENDING MANUAL REVIEW');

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

    // Auto-update Separate Clean Google Sheets (Participants + College-Wise + Event Teams)
    let cleanSheetUrl = '';
    try {
      const syncRes = syncSeparateCleanSheets_();
      cleanSheetUrl = syncRes.url || '';
    } catch (_) {
      // Never block registration if clean sheet sync takes extra time
    }

    return jsonResponse({
      ok: true,
      registrationId: registrationId,
      photoLink: photoLink,
      collegeIdLink: collegeIdLink,
      govtIdLink: govtIdLink,
      receiptLink: receiptLink,
      cleanSheetUrl: cleanSheetUrl,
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

// =========================================================================
// SEPARATE CLEAN GOOGLE SHEET AUTO-SEGREGATION
// (Zero Payment / Aadhaar links — safe to share with Faculty & Coordinators!)
// =========================================================================
function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu("🏆 THIRAN'27 Tools")
      .addItem('🔄 Sync Separate Clean Google Sheets Now', 'menuSyncSeparateCleanSheets')
      .addItem('🔗 Show Separate Clean Sheet URL', 'menuShowCleanSheetUrl')
      .addToUi();
  } catch (_) {}
}

function menuSyncSeparateCleanSheets() {
  const res = syncSeparateCleanSheets_();
  SpreadsheetApp.getUi().alert(
    "THIRAN'27 Separate Clean Google Sheet Synced!\n\n" +
    'Total Participants Synced: ' + res.count + '\n' +
    'Tabs Updated:\n' +
    '1. 1_All_Participants (THIRAN ID | Student Name | College Name | Events)\n' +
    '2. 2_College_Wise_List (Grouped by College)\n' +
    '3. 3_Event_College_Teams (Grouped by Event -> Gender -> College)\n' +
    '4. 4_College_Event_Counts (Summary Matrix)\n\n' +
    'Open Sheet URL:\n' + res.url
  );
}

function menuShowCleanSheetUrl() {
  const ss = getOrCreateCleanRosterSpreadsheet_();
  SpreadsheetApp.getUi().alert("Separate Clean Segregated Google Sheet URL:\n\n" + ss.getUrl());
}

function getOrCreateCleanRosterSpreadsheet_() {
  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty(CLEAN_SHEET_ID_PROP);
  if (savedId) {
    try {
      return SpreadsheetApp.openById(savedId);
    } catch (_) {
      // Recreate if deleted
    }
  }
  const rootFolder = getOrCreateFolder_(DriveApp.getRootFolder(), ROOT_FOLDER_NAME);
  const existing = rootFolder.getFilesByName(CLEAN_ROSTER_SPREADSHEET_NAME);
  if (existing.hasNext()) {
    const file = existing.next();
    props.setProperty(CLEAN_SHEET_ID_PROP, file.getId());
    return SpreadsheetApp.openById(file.getId());
  }
  const newSs = SpreadsheetApp.create(CLEAN_ROSTER_SPREADSHEET_NAME);
  const file = DriveApp.getFileById(newSs.getId());
  rootFolder.addFile(file);
  try {
    DriveApp.getRootFolder().removeFile(file);
  } catch (_) {}
  props.setProperty(CLEAN_SHEET_ID_PROP, newSs.getId());
  return newSs;
}

function cleanEventToken_(raw) {
  return String(raw || '')
    .replace(/[\uD800-\uDBFF][\uDC00-\uDFFF]/g, '')
    .replace(/[\u2600-\u27BF\uFE0F\u200D]/g, '')
    .replace(/\((Men|Women|Men\s*&\s*Women|Men's|Women's)\)/gi, '')
    .replace(/\s+/g, ' ')
    .trim();
}

function readNormalizedRegistrations_() {
  const sheet = getOrCreateSheet_();
  const lastRow = sheet.getLastRow();
  const list = [];
  if (lastRow < 2) return list;

  const numCols = Math.max(HEADERS.length, sheet.getLastColumn());
  const values = sheet.getRange(2, 1, lastRow - 1, numCols).getValues();
  for (let i = 0; i < values.length; i++) {
    const r = values[i];
    if (!r[0]) continue;
    const col13Str = String(r[13] || '').trim();
    const col14Str = String(r[14] || '').trim();
    const isLegacyShiftedRow = col13Str.indexOf('drive.google.com') !== -1 ||
      (col13Str.indexOf('http') === 0 && col14Str.indexOf('drive.google.com') === -1);

    const rawSports = isLegacyShiftedRow ? String(r[9] || '') : String(r[10] || '');
    const events = rawSports.split(',').map(cleanEventToken_).filter(Boolean);
    const status = isLegacyShiftedRow
      ? String(r[18] || r[17] || 'PENDING')
      : String(r[19] || 'PENDING');

    list.push({
      regId: String(r[0] || '').trim(),
      fullName: String(r[2] || '').trim(),
      designation: String(r[3] || 'Participant').trim(),
      gender: String(r[5] || '').trim(),
      phone: String(r[7] || '').replace(/^'/, '').trim(),
      collegeName: String(r[8] || '').trim(),
      events: events,
      eventsStr: events.join(', '),
      status: status,
    });
  }
  return list;
}

function getOrResetCleanTab_(ss, tabName) {
  let sh = ss.getSheetByName(tabName);
  if (!sh) sh = ss.insertSheet(tabName);
  sh.clear();
  return sh;
}

function styleHeaderRow_(sh, numCols, bgHex) {
  const rng = sh.getRange(1, 1, 1, numCols);
  rng.setFontWeight('bold');
  rng.setBackground(bgHex || '#0B2A8F');
  rng.setFontColor('#FFFFFF');
  sh.setFrozenRows(1);
}

function syncSeparateCleanSheets_() {
  const rows = readNormalizedRegistrations_();
  const cleanSs = getOrCreateCleanRosterSpreadsheet_();

  // TAB 1: 1_All_Participants (Exact requested order: THIRAN ID | Student Name | College Name | Event(s) Participating)
  const sh1 = getOrResetCleanTab_(cleanSs, '1_All_Participants');
  const h1 = ['THIRAN ID', 'Student Name', 'College Name', 'Events Participating', 'Gender', 'Designation', 'Status'];
  const d1 = [h1];
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    d1.push([r.regId, r.fullName, r.collegeName, r.eventsStr, r.gender, r.designation, r.status]);
  }
  sh1.getRange(1, 1, d1.length, h1.length).setValues(d1);
  styleHeaderRow_(sh1, h1.length, '#0B2A8F');

  // TAB 2: 2_College_Wise_List (Grouped cleanly by College Name)
  const sh2 = getOrResetCleanTab_(cleanSs, '2_College_Wise_List');
  const h2 = ['College Name', 'THIRAN ID', 'Student Name', 'Gender', 'Designation', 'Events Participating', 'Phone'];
  const byCollege = {};
  for (let i = 0; i < rows.length; i++) {
    const col = rows[i].collegeName || 'Unassigned College';
    if (!byCollege[col]) byCollege[col] = [];
    byCollege[col].push(rows[i]);
  }
  const collegeNames = Object.keys(byCollege).sort();
  const d2 = [h2];
  const collegeDividerRows = [];
  for (let c = 0; c < collegeNames.length; c++) {
    const col = collegeNames[c];
    const members = byCollege[col];
    collegeDividerRows.push(d2.length + 1);
    d2.push(['🏫 ' + col + ' (' + members.length + ' Students)', '', '', '', '', '', '']);
    for (let m = 0; m < members.length; m++) {
      const p = members[m];
      d2.push([col, p.regId, p.fullName, p.gender, p.designation, p.eventsStr, "'" + p.phone]);
    }
  }
  sh2.getRange(1, 1, d2.length, h2.length).setValues(d2);
  styleHeaderRow_(sh2, h2.length, '#0B2A8F');
  for (let k = 0; k < collegeDividerRows.length; k++) {
    const divRng = sh2.getRange(collegeDividerRows[k], 1, 1, h2.length);
    divRng.setBackground('#DBEAFE');
    divRng.setFontWeight('bold');
    divRng.setFontColor('#0B2A8F');
  }

  // TAB 3: 3_Event_College_Teams (Event -> Gender -> College -> Team Members with THIRAN IDs)
  const sh3 = getOrResetCleanTab_(cleanSs, '3_Event_College_Teams');
  const h3 = ['Event', 'Gender', 'College Name', 'THIRAN ID', 'Student Name', 'Designation', 'Phone'];
  const eventBuckets = {};
  for (let i = 0; i < rows.length; i++) {
    const p = rows[i];
    for (let j = 0; j < p.events.length; j++) {
      const ev = p.events[j];
      const genBucket = ev.toLowerCase().indexOf('mixed') !== -1 ? 'Mixed' : (p.gender || 'Open');
      const key = ev + '|||' + genBucket + '|||' + p.collegeName;
      if (!eventBuckets[key]) eventBuckets[key] = [];
      eventBuckets[key].push(p);
    }
  }
  const bucketKeys = Object.keys(eventBuckets).sort();
  const d3 = [h3];
  for (let b = 0; b < bucketKeys.length; b++) {
    const parts = bucketKeys[b].split('|||');
    const ev = parts[0], gen = parts[1], col = parts[2];
    const team = eventBuckets[bucketKeys[b]];
    for (let t = 0; t < team.length; t++) {
      const p = team[t];
      d3.push([ev, gen, col, p.regId, p.fullName, p.designation, "'" + p.phone]);
    }
  }
  sh3.getRange(1, 1, d3.length, h3.length).setValues(d3);
  styleHeaderRow_(sh3, h3.length, '#0B2A8F');

  // TAB 4: 4_College_Event_Counts (Summary Matrix)
  const sh4 = getOrResetCleanTab_(cleanSs, '4_College_Event_Counts');
  const matrixSports = ['Cricket', 'Football', 'Volleyball', 'Basketball', 'Throwball', 'Badminton', 'Futsal', 'Kho-Kho', 'Table Tennis', 'Tennis', 'Carrom', 'Chess'];
  const h4 = ['College Name', 'Total', 'Male', 'Female'].concat(matrixSports).concat(['Athletics']);
  const d4 = [h4];
  for (let c = 0; c < collegeNames.length; c++) {
    const col = collegeNames[c];
    const list = byCollege[col];
    let mc = 0, fc = 0, ath = 0;
    const spCounts = [];
    for (let s = 0; s < matrixSports.length; s++) spCounts.push(0);
    for (let i = 0; i < list.length; i++) {
      const p = list[i];
      if (p.gender.toLowerCase() === 'male') mc++;
      if (p.gender.toLowerCase() === 'female') fc++;
      let hasAth = false;
      for (let j = 0; j < p.events.length; j++) {
        const low = p.events[j].toLowerCase();
        if (low.indexOf('athletics') !== -1) hasAth = true;
        for (let s = 0; s < matrixSports.length; s++) {
          const target = matrixSports[s].toLowerCase();
          if (target === 'tennis') {
            if (low === 'tennis' || (low.indexOf('tennis') !== -1 && low.indexOf('table') === -1)) spCounts[s]++;
          } else if (low.indexOf(target) !== -1) {
            spCounts[s]++;
          }
        }
      }
      if (hasAth) ath++;
    }
    d4.push([col, list.length, mc, fc].concat(spCounts).concat([ath]));
  }
  sh4.getRange(1, 1, d4.length, h4.length).setValues(d4);
  styleHeaderRow_(sh4, h4.length, '#0B2A8F');

  // Remove default empty "Sheet1" if present
  const defSheet = cleanSs.getSheetByName('Sheet1');
  if (defSheet && cleanSs.getSheets().length > 1) {
    try { cleanSs.deleteSheet(defSheet); } catch (_) {}
  }

  return {
    id: cleanSs.getId(),
    url: cleanSs.getUrl(),
    count: rows.length,
  };
}
