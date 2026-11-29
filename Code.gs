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
    let data = {};
    try {
      data = JSON.parse(raw);
    } catch (parseErr) {
      data = (e && e.parameter) ? e.parameter : {};
    }
    const action = String(data.action || "").trim();

    if (action === "saveVoiceRecording" || action === "saveVoiceQA") {
      return jsonResponse(saveSeparateVoiceRecording(data));
    }

    if (action === "saveGameRecord" || action === "saveGameData") {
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

function formatDateYMD(dt) {
  const d = (dt instanceof Date && !isNaN(dt.getTime())) ? dt : new Date(dt);
  if (isNaN(d.getTime())) return String(dt || "");
  return Utilities.formatDate(d, Session.getScriptTimeZone() || "Asia/Kolkata", "yyyy-MM-dd");
}

function formatTimeHMS(dt) {
  const d = (dt instanceof Date && !isNaN(dt.getTime())) ? dt : new Date(dt);
  if (isNaN(d.getTime())) return String(dt || "");
  return Utilities.formatDate(d, Session.getScriptTimeZone() || "Asia/Kolkata", "HH:mm:ss");
}

function formatElapsedSeconds(sec) {
  const s = Math.max(0, Math.floor(Number(sec) || 0));
  const hrs = String(Math.floor(s / 3600)).padStart(2, "0");
  const mins = String(Math.floor((s % 3600) / 60)).padStart(2, "0");
  const secs = String(s % 60).padStart(2, "0");
  return `${hrs}:${mins}:${secs}`;
}

/**
 * Saves each TTS/STT/TTS-adjacent recorded audio clip as a separate file inside
 * Drive folder 1hr9EXGweLgDhYTyDwP-MyHJcc6-Ua2Fp and logs metadata to VoiceAudioLog.
 */
function saveSeparateVoiceRecording(data) {
  const gameCode = normalizeGameCode(data.gameCode);
  const folderId = String(data.folderId || AUDIO_DRIVE_FOLDER_ID).trim();
  const folder = DriveApp.getFolderById(folderId);

  const shortCode = String(data.shortCode || data.studentId || "GUEST").trim().toUpperCase();
  const dbStuId = String(data.dbStuId || shortCode).trim().toUpperCase();
  const studentName = String(data.studentName || data.name || "Student").trim();
  const level = Number(data.level || 1);
  const trial = Number(data.trial || 1);
  const promptKey = String(data.promptKey || "Prompt").trim();
  const promptText = String(data.promptText || "").trim();
  const mimeType = String(data.mimeType || data.audioMime || "audio/webm").trim();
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
 * Logs level/trial progress, saves a full-screen screenshot PNG to Drive on every trial submission,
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
    "ScreenshotUrl",
    "UsedTimeStr",
    "SubmittedDate",
    "SubmittedTime"
  ]);

  const now = new Date();
  const shortCode = String(data.shortCode || data.studentId || "GUEST").trim().toUpperCase();
  const dbStuId = String(data.dbStuId || shortCode).trim().toUpperCase();
  const studentName = String(data.studentName || data.name || "Student").trim();
  const school = String(data.school || "PUPS Anjalam Melur").trim();
  const level = Number(data.level || 1);
  const trial = Number(data.trial || 1);
  const levelTag = String(data.levelTag || ("Level" + level + "-M05-4." + level)).trim();
  const score = Number(data.score || 0);
  const maxScore = Number(data.maxScore || 4);
  const elapsedSeconds = Number(data.elapsedSeconds || 0);
  const usedTimeStr = String(data.usedTime || formatElapsedSeconds(elapsedSeconds)).trim();
  const submittedDate = String(data.submittedDate || formatDateYMD(now)).trim();
  const submittedTime = String(data.submittedTime || formatTimeHMS(now)).trim();
  const sessionId = String(data.sessionId || "").trim();
  const clipsJson = typeof data.recordedAudioClips === "string"
    ? data.recordedAudioClips
    : JSON.stringify(data.recordedAudioClips || {});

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
    now,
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
    screenshotUrl,
    usedTimeStr,
    submittedDate,
    submittedTime
  ]);

  return {
    ok: true,
    gameCode: gameCode,
    levelTag: levelTag,
    trial: trial,
    score: score,
    usedTime: usedTimeStr,
    submittedDate: submittedDate,
    submittedTime: submittedTime,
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

/**
 * Builds per-student, per-trial submission history (Sub1..Sub3 Date, Time, UsedTime)
 * across L1-T1 through L8-T3 while also returning raw records.
 */
function getStudentDashboardData(params) {
  const gameCode = normalizeGameCode(params.gameCode);
  const filterShort = String(params.shortCode || params.studentId || "").trim().toUpperCase();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = ss.getSheetByName("GameRecords");
  if (!logSheet) {
    return { ok: true, gameCode: gameCode, records: [], trialHistoryByStudent: {} };
  }
  const rows = logSheet.getDataRange().getValues();
  const records = [];
  const trialHistoryByStudent = {};

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (normalizeGameCode(r[1]) !== gameCode) continue;
    const sc = String(r[8] || "").trim().toUpperCase();
    if (filterShort && sc !== filterShort && String(r[9] || "").trim().toUpperCase() !== filterShort) {
      continue;
    }

    const lvl = Number(r[3] || 1);
    const trl = Number(r[4] || 1);
    const ltKey = `L${lvl}-T${trl}`;
    const elapsedSec = Number(r[7] || 0);
    const usedTime = String(r[16] || formatElapsedSeconds(elapsedSec)).trim();
    const subDate = String(r[17] || formatDateYMD(r[0])).trim();
    const subTime = String(r[18] || formatTimeHMS(r[0])).trim();

    const recObj = {
      timestamp: r[0],
      gameCode: CANONICAL_GAME_CODE,
      levelTag: r[2],
      level: lvl,
      trial: trl,
      trialKey: ltKey,
      score: r[5],
      maxScore: r[6],
      elapsedSeconds: elapsedSec,
      usedTime: usedTime,
      submittedDate: subDate,
      submittedTime: subTime,
      shortCode: sc,
      studentName: r[10],
      screenshotUrl: r[15] || ""
    };
    records.push(recObj);

    if (sc) {
      if (!trialHistoryByStudent[sc]) {
        trialHistoryByStudent[sc] = {};
      }
      if (!trialHistoryByStudent[sc][ltKey]) {
        trialHistoryByStudent[sc][ltKey] = [];
      }
      if (trialHistoryByStudent[sc][ltKey].length < 3) {
        trialHistoryByStudent[sc][ltKey].push({
          subIndex: trialHistoryByStudent[sc][ltKey].length + 1,
          date: subDate,
          time: subTime,
          usedTime: usedTime,
          score: r[5],
          maxScore: r[6],
          screenshotUrl: r[15] || ""
        });
      }
    }
  }

  return {
    ok: true,
    gameCode: gameCode,
    records: records,
    trialHistoryByStudent: trialHistoryByStudent
  };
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
