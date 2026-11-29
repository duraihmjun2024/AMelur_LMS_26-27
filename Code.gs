const DRIVE_FOLDER_ID = '1hr9EXGweLgDhYTyDwP-MyHJcc6-Ua2Fp';
const SHEET_NAME = 'VoiceQA_Audio_Records';
const ADMIN_USERS = ['admin', 'durai', 'pups_admin']; // Add admin IDs or emails in lowercase

function doGet(e) {
  return ContentService
    .createTextOutput(JSON.stringify({ status: 'ok', service: 'VoiceQA-Standalone Audio Bridge' }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents || '{}');
    const action = payload.action || 'uploadAudio';

    if (action === 'uploadAudio') {
      return handleUploadAudio(payload);
    }
    if (action === 'recallAudio') {
      return handleRecallAudio(payload);
    }

    return jsonResponse({ success: false, error: 'Unsupported action: ' + action });
  } catch (err) {
    return jsonResponse({ success: false, error: err.message || String(err) });
  }
}

function handleUploadAudio(payload) {
  const folder = DriveApp.getFolderById(DRIVE_FOLDER_ID);
  const userId = String(payload.userId || '').trim();
  const userEmail = String(payload.userEmail || '').trim().toLowerCase();
  const level = Number(payload.level || 1);
  const trial = Number(payload.trial || 1);
  const questionIndex = Number(payload.questionIndex || 0);
  const mode = String(payload.mode || 'STT').toUpperCase(); // 'TTS' or 'STT'
  const mimeType = String(payload.mimeType || 'audio/webm');
  const base64Data = String(payload.base64Data || '');

  if (!userId) {
    return jsonResponse({ success: false, error: 'User ID is required before saving audio.' });
  }
  if (!base64Data) {
    return jsonResponse({ success: false, error: 'No audio recording data received.' });
  }

  const safeUser = userId.replace(/[^a-zA-Z0-9_-]/g, '_');
  const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Kolkata', 'yyyyMMdd_HHmmss');
  const ext = mimeType.includes('mp4') ? 'm4a' : 'webm';
  const fileName = `VoiceQA_L${level}_T${trial}_Q${questionIndex + 1}_${mode}_${safeUser}_${timestamp}.${ext}`;

  const decoded = Utilities.base64Decode(base64Data);
  const blob = Utilities.newBlob(decoded, mimeType, fileName);
  const file = folder.createFile(blob);

  // Keep file private to Drive owner/shared folder; serve controlled base64 to authorized user/admin
  file.setDescription(JSON.stringify({
    ownerUserId: userId,
    ownerEmail: userEmail,
    level: level,
    trial: trial,
    questionIndex: questionIndex,
    mode: mode,
    createdAt: new Date().toISOString()
  }));

  const sheet = getOrCreateSheet();
  sheet.appendRow([
    new Date(),
    userId,
    userEmail,
    level,
    trial,
    questionIndex + 1,
    mode,
    file.getId(),
    fileName,
    file.getUrl()
  ]);

  return jsonResponse({
    success: true,
    fileId: file.getId(),
    fileName: fileName,
    fileUrl: file.getUrl(),
    ownerUserId: userId,
    mode: mode,
    questionIndex: questionIndex
  });
}

function handleRecallAudio(payload) {
  const requesterId = String(payload.requesterId || '').trim();
  const requesterEmail = String(payload.requesterEmail || '').trim().toLowerCase();
  const fileId = String(payload.fileId || '').trim();
  const level = Number(payload.level || 1);
  const trial = Number(payload.trial || 1);
  const questionIndex = Number(payload.questionIndex || 0);
  const mode = String(payload.mode || 'STT').toUpperCase();

  if (!requesterId && !requesterEmail) {
    return jsonResponse({ success: false, error: 'Sign in with User ID or Email to recall audio.' });
  }

  const record = findAudioRecord(fileId, level, trial, questionIndex, mode);
  if (!record) {
    return jsonResponse({ success: false, error: 'No saved recording found for this item yet.' });
  }

  const isAdmin = isAdminUser(requesterId, requesterEmail);
  const isOwner =
    (requesterId && record.ownerUserId && requesterId.toLowerCase() === record.ownerUserId.toLowerCase()) ||
    (requesterEmail && record.ownerEmail && requesterEmail === record.ownerEmail.toLowerCase());

  if (!isAdmin && !isOwner) {
    return jsonResponse({
      success: false,
      error: 'Access denied: Only the submitting user or an Admin can recall this audio.'
    });
  }

  const file = DriveApp.getFileById(record.fileId);
  const blob = file.getBlob();
  const base64Audio = Utilities.base64Encode(blob.getBytes());

  return jsonResponse({
    success: true,
    fileId: record.fileId,
    fileName: record.fileName,
    mimeType: blob.getContentType() || 'audio/webm',
    base64Audio: base64Audio,
    ownerUserId: record.ownerUserId,
    mode: record.mode
  });
}

function findAudioRecord(fileId, level, trial, questionIndex, mode) {
  const sheet = getOrCreateSheet();
  const values = sheet.getDataRange().getValues();
  for (let i = values.length - 1; i >= 1; i--) {
    const row = values[i];
    const rowFileId = String(row[7] || '');
    const rowLevel = Number(row[3] || 0);
    const rowTrial = Number(row[4] || 0);
    const rowQNum = Number(row[5] || 0);
    const rowMode = String(row[6] || '').toUpperCase();

    if (fileId && rowFileId === fileId) {
      return {
        ownerUserId: String(row[1] || ''),
        ownerEmail: String(row[2] || ''),
        fileId: rowFileId,
        fileName: String(row[8] || ''),
        mode: rowMode
      };
    }
    if (!fileId && rowLevel === level && rowTrial === trial && rowQNum === (questionIndex + 1) && rowMode === mode) {
      return {
        ownerUserId: String(row[1] || ''),
        ownerEmail: String(row[2] || ''),
        fileId: rowFileId,
        fileName: String(row[8] || ''),
        mode: rowMode
      };
    }
  }
  return null;
}

function isAdminUser(userId, userEmail) {
  const idLower = (userId || '').toLowerCase();
  const emailLower = (userEmail || '').toLowerCase();
  return ADMIN_USERS.some(admin => {
    const a = admin.toLowerCase();
    return (idLower && idLower === a) || (emailLower && emailLower === a);
  });
}

function getOrCreateSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss) {
    let sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
      sheet.appendRow([
        'Timestamp', 'OwnerUserId', 'OwnerEmail', 'Level', 'Trial',
        'QuestionNumber', 'Mode', 'FileId', 'FileName', 'FileUrl'
      ]);
    }
    return sheet;
  }
  const files = DriveApp.getFilesByName('VoiceQA_Standalone_Log');
  if (files.hasNext()) {
    return SpreadsheetApp.open(files.next()).getSheets()[0];
  }
  const created = SpreadsheetApp.create('VoiceQA_Standalone_Log');
  const firstSheet = created.getSheets()[0];
  firstSheet.setName(SHEET_NAME);
  firstSheet.appendRow([
    'Timestamp', 'OwnerUserId', 'OwnerEmail', 'Level', 'Trial',
    'QuestionNumber', 'Mode', 'FileId', 'FileName', 'FileUrl'
  ]);
  return firstSheet;
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
