const AUDIO_DRIVE_FOLDER_ID = "1hr9EXGweLgDhYTyDwP-MyHJcc6-Ua2Fp";
const ADMIN_EMAILS = ["duraihmjun2024@gmail.com"];
const RECALL_PASSWORDS = ["DURAI"];
const CANONICAL_GAME_CODE = "514";

function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  const action = String(params.action || "").trim();

  if (action === "getDashboard") {
    return jsonResponse(getStudentDashboardData(params));
  }

  if (action === "getRecallAudio") {
    return jsonResponse(getAuthorizedRecallAudio(params));
  }

  const page = String(params.page || "").trim().toLowerCase();
  const templateFile = (page === "514" || page === "m514" || page === "m514a")
    ? "T2_NovW3_M514a"
    : "index";

  const tpl = HtmlService.createTemplateFromFile(templateFile);
  tpl.initialGameCode = CANONICAL_GAME_CODE;
  return tpl.evaluate()
    .setTitle("514 - Measurements | AMelur-LMS-26-27T2")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    const data = JSON.parse(raw);
    const action = String(data.action || "").trim();

    if (action === "saveVoiceRecording") {
      return jsonResponse(saveSeparateVoiceRecording(data));
    }

    if (action === "saveGameRecord") {
      return jsonResponse(saveGameRecord(data));
    }

    if (action === "getRecallAudio") {
      return jsonResponse(getAuthorizedRecallAudio(data));
    }

    return jsonResponse({ ok: false, error: "Unknown action: " + action });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}

function normalizeGameCode(rawCode) {
  const clean = String(rawCode || "").trim().toUpperCase();
  if (!clean || clean === "514" || clean === "M514" || clean === "M514A") {
    return CANONICAL_GAME_CODE;
  }
  return clean;
}

function getOrCreateSheet(ss, sheetName, headers) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    if (headers && headers.length) {
      sheet.appendRow(headers);
      sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold");
    }
  }
  return sheet;
}

/**
 * Saves each TTS/STT recorded audio clip as a separate file inside
 * Drive folder 1hr9EXGweLgDhYTyDwP-MyHJcc6-Ua2Fp and logs metadata to VoiceAudioLog.
 */
function saveSeparateVoiceRecording(data) {
  const gameCode = normalizeGameCode(data.gameCode);
  const folderId = String(data.folderId || AUDIO_DRIVE_FOLDER_ID).trim();
  const folder = DriveApp.getFolderById(folderId);

  const shortCode = String(data.shortCode || data.studentId || "GUEST").trim().toUpperCase();
  const dbStuId = String(data.dbStuId || shortCode).trim().toUpperCase();
  const studentName = String(data.studentName || "Student").trim();
  const level = Number(data.level || 1);
  const trial = Number(data.trial || 1);
  const promptKey = String(data.promptKey || "Prompt").trim();
  const promptText = String(data.promptText || "").trim();
  const mimeType = String(data.mimeType || "audio/webm").trim();
  const base64Data = String(data.audioBase64 || "").trim();

  if (!base64Data) {
    return { ok: false, error: "Missing audioBase64 payload" };
  }

  const safePrompt = promptKey.replace(/[^a-zA-Z0-9_-]/g, "_");
  const fileName = String(
    data.fileName ||
    `${gameCode}_L${level}_T${trial}_${shortCode}_${safePrompt}_${Date.now()}.webm`
  ).trim();

  const bytes = Utilities.base64Decode(base64Data);
  const blob = Utilities.newBlob(bytes, mimeType, fileName);
  const file = folder.createFile(blob);
  const fileId = file.getId();
  const fileUrl = file.getUrl();

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const audioSheet = getOrCreateSheet(ss, "VoiceAudioLog", [
    "Timestamp",
    "GameCode",
    "Level",
    "Trial",
    "PromptKey",
    "PromptText",
    "ShortCode",
    "DbStuId",
    "StudentName",
    "FileName",
    "FileId",
    "FileUrl",
    "FolderId"
  ]);

  audioSheet.appendRow([
    new Date(),
    gameCode,
    level,
    trial,
    promptKey,
    promptText,
    shortCode,
    dbStuId,
    studentName,
    fileName,
    fileId,
    fileUrl,
    folderId
  ]);

  return {
    ok: true,
    gameCode: gameCode,
    promptKey: promptKey,
    fileName: fileName,
    fileId: fileId,
    fileUrl: fileUrl
  };
}

/**
 * Logs level/trial progress, saves a screenshot PNG to Drive on every trial submission,
 * and links any separately recorded prompt audio clips.
 */
function saveGameRecord(data) {
  const gameCode = normalizeGameCode(data.gameCode);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = getOrCreateSheet(ss, "GameRecords", [
    "Timestamp",
    "GameCode",
    "LevelTag",
    "Level",
    "Trial",
    "Score",
    "MaxScore",
    "ElapsedSeconds",
    "ShortCode",
    "DbStuId",
    "StudentName",
    "School",
    "SessionId",
    "RecordedClipsJson",
    "ScreenshotFileName",
    "ScreenshotUrl"
  ]);

  const shortCode = String(data.shortCode || data.studentId || "GUEST").trim().toUpperCase();
  const dbStuId = String(data.dbStuId || shortCode).trim().toUpperCase();
  const studentName = String(data.studentName || "Student").trim();
  const school = String(data.school || "PUPS Anjalam Melur").trim();
  const levelTag = String(data.levelTag || ("Level" + (data.level || 1) + "-" + gameCode)).trim();
  const level = Number(data.level || 1);
  const trial = Number(data.trial || 1);
  const score = Number(data.score || 0);
  const maxScore = Number(data.maxScore || 4);
  const elapsedSeconds = Number(data.elapsedSeconds || 0);
  const sessionId = String(data.sessionId || "").trim();
  const clipsJson = JSON.stringify(data.recordedAudioClips || {});

  let screenshotFileName = "";
  let screenshotUrl = "";
  const screenshotBase64 = String(data.screenshotBase64 || "").trim();
  if (screenshotBase64) {
    const folderId = String(data.folderId || AUDIO_DRIVE_FOLDER_ID).trim();
    const folder = DriveApp.getFolderById(folderId);
    screenshotFileName = String(
      data.screenshotFileName ||
      `${gameCode}_L${level}_T${trial}_${shortCode}_${Date.now()}.png`
    ).trim();
    const imgBytes = Utilities.base64Decode(screenshotBase64);
    const imgBlob = Utilities.newBlob(imgBytes, "image/png", screenshotFileName);
    const imgFile = folder.createFile(imgBlob);
    screenshotUrl = imgFile.getUrl();
  }

  logSheet.appendRow([
    new Date(),
    gameCode,
    levelTag,
    level,
    trial,
    score,
    maxScore,
    elapsedSeconds,
    shortCode,
    dbStuId,
    studentName,
    school,
    sessionId,
    clipsJson,
    screenshotFileName,
    screenshotUrl
  ]);

  return {
    ok: true,
    gameCode: gameCode,
    levelTag: levelTag,
    trial: trial,
    score: score,
    screenshotFileName: screenshotFileName,
    screenshotUrl: screenshotUrl
  };
}

/**
 * Restricted Recall: checks recall password ("durai") or Admin access and returns saved prompt audio files.
 */
function getAuthorizedRecallAudio(params) {
  const recallPwd = String(params.recallPassword || "").trim().toUpperCase();
  const reqEmail = String(Session.getActiveUser().getEmail() || params.email || "").trim().toLowerCase();
  const isAdmin = ADMIN_EMAILS.indexOf(reqEmail) !== -1 || String(params.role || "").toUpperCase() === "ADMIN";
  const hasRecallPwd = RECALL_PASSWORDS.indexOf(recallPwd) !== -1;

  if (!hasRecallPwd && !isAdmin) {
    return { ok: false, error: "Invalid file recall password", items: [] };
  }

  const gameCode = normalizeGameCode(params.gameCode);
  const reqShortCode = String(params.shortCode || params.studentId || "").trim().toUpperCase();

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const audioSheet = ss.getSheetByName("VoiceAudioLog");
  if (!audioSheet) {
    return { ok: true, items: [] };
  }

  const rows = audioSheet.getDataRange().getValues();
  const items = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    const rowGame = normalizeGameCode(r[1]);
    const rowShortCode = String(r[6] || "").trim().toUpperCase();
    if (rowGame !== gameCode) continue;
    if (!isAdmin && !hasRecallPwd && (!reqShortCode || rowShortCode !== reqShortCode)) continue;

    items.push({
      timestamp: r[0],
      gameCode: rowGame,
      level: r[2],
      trial: r[3],
      promptKey: r[4],
      promptText: r[5],
      shortCode: rowShortCode,
      studentName: r[8],
      fileName: r[9],
      fileId: r[10],
      fileUrl: r[11]
    });
  }

  return { ok: true, items: items };
}

function getStudentDashboardData(params) {
  const gameCode = normalizeGameCode(params.gameCode);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = ss.getSheetByName("GameRecords");
  if (!logSheet) {
    return { ok: true, gameCode: gameCode, records: [] };
  }
  const rows = logSheet.getDataRange().getValues();
  const records = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (normalizeGameCode(r[1]) === gameCode) {
      records.push({
        timestamp: r[0],
        gameCode: CANONICAL_GAME_CODE,
        levelTag: r[2],
        level: r[3],
        trial: r[4],
        score: r[5],
        maxScore: r[6],
        elapsedSeconds: r[7],
        shortCode: r[8],
        studentName: r[10]
      });
    }
  }
  return { ok: true, gameCode: gameCode, records: records };
}

function testDriveAudioFolder() {
  const folder = DriveApp.getFolderById(AUDIO_DRIVE_FOLDER_ID);
  const testFile = folder.createFile(
    Utilities.newBlob("test-audio-check", "audio/webm", "514_test_check.webm")
  );
  Logger.log("Created file ID: " + testFile.getId() + " | URL: " + testFile.getUrl());
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}