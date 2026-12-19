// =====================================================================
// Physics Interactive System 2026-2027 — Hardened Backend v5.2
// Teacher: Assem Alatrash
// Features:
//  - Slide_Log automatic open-time tracking for checkpoint slides & activities
//  - REVIEW mode allows indefinite make-up submissions tagged OUTSIDE_CLASS
//  - LOCKED hides activity; CLOSED allows view-only with no submissions
//  - Parent report computes delaySeconds & lists missed opened slides
//  - 15-second cooldown for student login (5 fails), 10-min for Teacher/Parent
//  - Automatic onEdit cache invalidation + Teacher Preview Mode
// =====================================================================

const TEACHER_PIN = "2468159";
const VERIFY_SECRET = "ASSEM_PHYS_2026_HMAC_SECRET_V3";
const QUIZ_MAX_ATTEMPTS = 4;

const SHEET_STUDENTS = "Students";
const SHEET_RESULTS = "Results";
const SHEET_LIVE = "Live_Participation";
const SHEET_SESSION = "Session_Control";
const SHEET_SLIDE_LOG = "Slide_Log";
const SHEET_FEEDBACK = "Feedback_Log";
const FEEDBACK_COOLDOWN_SEC = 21600; // 1 message every 6 hours
const FEEDBACK_MAX_LEN = 500;
const IN_CLASS_MAX_DELAY_SEC = 3600; // 60 minutes for live lessons & checkpoints
const QUIZ_IN_CLASS_MAX_DELAY_SEC = 5400; // 90 minutes for quizzes
const SESSION_STALE_GAP_MS = 3 * 60 * 60 * 1000; // 3 hours separates different class sessions

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function norm(val) {
  return String(val === null || val === undefined ? "" : val).trim();
}

function normUpper(val) {
  return norm(val).toUpperCase().replace(/\s+/g, " ");
}

function normId(val) {
  return norm(val).toUpperCase().replace(/\s+/g, "");
}

function safeCellText(val) {
  const s = norm(val).replace(/[\r\n\t]+/g, " ");
  if (!s) return "";
  if (/^[=+\-@]/.test(s)) {
    return "'" + s;
  }
  return s;
}

function isValidPersonName(name) {
  const s = norm(name);
  if (s.length < 2 || s.length > 60) return false;
  if (/[<>="'`@;{}()[\]\\/]/.test(s)) return false;
  return /^[\p{L}\p{M} .'\-]+$/u.test(s);
}

function isValidIdFormat(sid) {
  const s = normId(sid);
  return /^[A-Z0-9_-]{4,30}$/.test(s);
}

function isValidCodeFormat(code) {
  const s = norm(code);
  return /^[A-Za-z0-9 _.-]{2,60}$/.test(s);
}

function toIsoAndMs(val) {
  if (val instanceof Date) {
    return { iso: val.toISOString(), ms: val.getTime() };
  }
  const s = norm(val);
  if (!s) return { iso: "", ms: 0 };
  const parsed = Date.parse(s);
  if (!isNaN(parsed)) {
    return { iso: new Date(parsed).toISOString(), ms: parsed };
  }
  return { iso: s, ms: 0 };
}

// ---------- Cached Student Roster (6 Hours) ----------
function getStudentRosterMap(ss) {
  const cache = CacheService.getScriptCache();
  const cached = cache.get("ROSTER_MAP_V3");
  if (cached) {
    try { return JSON.parse(cached); } catch (e) {}
  }
  const map = {};
  const sheet = ss.getSheetByName(SHEET_STUDENTS);
  if (sheet && sheet.getLastRow() >= 2) {
    const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getValues();
    for (let i = 0; i < rows.length; i++) {
      const sid = normId(rows[i][0]);
      if (!sid) continue;
      map[sid] = {
        studentId: sid,
        studentName: norm(rows[i][1]),
        grade: norm(rows[i][2]),
        section: norm(rows[i][3]),
        className: norm(rows[i][4]),
        status: norm(rows[i][5])
      };
    }
  }
  try {
    cache.put("ROSTER_MAP_V3", JSON.stringify(map), 21600);
  } catch (e) {}
  return map;
}

function invalidateRosterCache() {
  try { CacheService.getScriptCache().remove("ROSTER_MAP_V3"); } catch (e) {}
}

// ---------- Automatic Cache Invalidation on Manual Sheet Edits ----------
function onEdit(e) {
  try {
    if (!e || !e.range) return;
    const sheet = e.range.getSheet();
    const name = sheet.getName();
    if (name === SHEET_STUDENTS) {
      invalidateRosterCache();
    } else if (name === SHEET_SESSION) {
      const row = e.range.getRow();
      if (row >= 2) {
        const vals = sheet.getRange(row, 1, 1, 2).getValues()[0];
        const labCode = norm(vals[0]);
        const className = norm(vals[1]);
        if (labCode && className) {
          CacheService.getScriptCache().remove(sessionCacheKey(labCode, className));
        }
      }
    }
  } catch (err) {}
}

// ---------- Slide_Log Helper (Auto-creates sheet if missing) ----------
function getOrCreateSlideLogSheet(ss) {
  let sheet = ss.getSheetByName(SHEET_SLIDE_LOG);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_SLIDE_LOG);
    sheet.appendRow(["LabCode", "Class", "Slide", "OpenedAt"]);
    sheet.getRange(1, 1, 1, 4).setFontWeight("bold");
  }
  return sheet;
}


// ---------- Feedback_Log Helper (Auto-creates sheet if missing) ----------
function getOrCreateFeedbackSheet(ss) {
  let sheet = ss.getSheetByName(SHEET_FEEDBACK);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_FEEDBACK);
    sheet.appendRow([
      "Timestamp", "FeedbackID", "Role", "SenderName", "StudentID",
      "Class", "SourcePage", "LabCode", "Slide", "Category", "Message", "Status"
    ]);
    sheet.getRange(1, 1, 1, 12).setFontWeight("bold");
  }
  return sheet;
}

function hasAnyClassSubmissionForSlide(ss, labCode, className, slideLabel) {
  const targetLab = normUpper(labCode);
  const targetCls = normUpper(className);
  const targetSlide = normUpper(slideLabel);
  if (targetSlide === "ACTIVITY") {
    const resSheet = ss.getSheetByName(SHEET_RESULTS);
    if (!resSheet || resSheet.getLastRow() < 2) return false;
    const rows = resSheet.getRange(2, 4, resSheet.getLastRow() - 1, 2).getValues();
    for (let i = 0; i < rows.length; i++) {
      if (normUpper(rows[i][0]) === targetCls && normUpper(rows[i][1]) === targetLab) return true;
    }
    return false;
  }
  const liveSheet = ss.getSheetByName(SHEET_LIVE);
  if (!liveSheet || liveSheet.getLastRow() < 2) return false;
  const rows = liveSheet.getRange(2, 4, liveSheet.getLastRow() - 1, 3).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (normUpper(rows[i][0]) === targetCls && normUpper(rows[i][1]) === targetLab && normUpper(rows[i][2]) === targetSlide) {
      return true;
    }
  }
  return false;
}

function logOpenedSlides(ss, labCode, className, slideLabels, nowDate) {
  if (!labCode || !className || !slideLabels || !slideLabels.length) return;
  const sheet = getOrCreateSlideLogSheet(ss);
  const nowMs = nowDate instanceof Date ? nowDate.getTime() : Date.now();
  const existingMap = {};
  if (sheet.getLastRow() >= 2) {
    const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getValues();
    for (let i = 0; i < rows.length; i++) {
      const k = normUpper(rows[i][0]) + "__" + normUpper(rows[i][1]) + "__" + normUpper(rows[i][2]);
      existingMap[k] = { rowIdx: i + 2, openedMs: toIsoAndMs(rows[i][3]).ms };
    }
  }
  const toAppend = [];
  for (let i = 0; i < slideLabels.length; i++) {
    const lbl = norm(slideLabels[i]);
    if (!lbl) continue;
    const k = normUpper(labCode) + "__" + normUpper(className) + "__" + normUpper(lbl);
    const prev = existingMap[k];
    if (!prev) {
      existingMap[k] = { rowIdx: -1, openedMs: nowMs };
      toAppend.push([safeCellText(labCode), safeCellText(className), safeCellText(lbl), nowDate]);
    } else if (
      prev.rowIdx >= 2 &&
      prev.openedMs &&
      (nowMs - prev.openedMs) > SESSION_STALE_GAP_MS &&
      !hasAnyClassSubmissionForSlide(ss, labCode, className, lbl)
    ) {
      // Refresh stale pre-class/preview open timestamp if no student has answered yet
      sheet.getRange(prev.rowIdx, 4).setValue(nowDate);
      prev.openedMs = nowMs;
    }
  }
  if (toAppend.length) {
    sheet.getRange(sheet.getLastRow() + 1, 1, toAppend.length, 4).setValues(toAppend);
  }
}

function getSlideOpenMs(ss, labCode, className, slideLabel) {
  const sheet = ss.getSheetByName(SHEET_SLIDE_LOG);
  if (!sheet || sheet.getLastRow() < 2) return 0;
  const targetLab = normUpper(labCode);
  const targetCls = normUpper(className);
  const targetSlide = normUpper(slideLabel);
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getValues();
  for (let i = rows.length - 1; i >= 0; i--) {
    if (
      normUpper(rows[i][0]) === targetLab &&
      normUpper(rows[i][1]) === targetCls &&
      normUpper(rows[i][2]) === targetSlide
    ) {
      return toIsoAndMs(rows[i][3]).ms || 0;
    }
  }
  return 0;
}

function getLatestLessonOpenMs(ss, labCode, className, beforeMs) {
  const sheet = ss.getSheetByName(SHEET_SLIDE_LOG);
  if (!sheet || sheet.getLastRow() < 2) return 0;
  const targetLab = normUpper(labCode);
  const targetCls = normUpper(className);
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getValues();
  let latestMs = 0;
  for (let i = 0; i < rows.length; i++) {
    if (normUpper(rows[i][0]) !== targetLab || normUpper(rows[i][1]) !== targetCls) continue;
    const ms = toIsoAndMs(rows[i][3]).ms || 0;
    if (ms && (!beforeMs || ms <= beforeMs + 60000) && ms > latestMs) {
      latestMs = ms;
    }
  }
  return latestMs;
}


// ---------- Live Checkpoint Single-Submission Protection ----------
function liveSubCacheKey(studentId, labCode, slide) {
  return "LSUB_" + normId(studentId) + "__" + normUpper(labCode) + "__" + norm(slide);
}

function getSubmittedLiveSlidesMap(ss, studentId, labCode) {
  const map = {};
  if (!studentId || !labCode) return map;
  const targetId = normId(studentId);
  const targetLab = normUpper(labCode);
  const liveSheet = ss.getSheetByName(SHEET_LIVE);
  if (!liveSheet || liveSheet.getLastRow() < 2) return map;
  const numCols = Math.min(9, Math.max(8, liveSheet.getLastColumn()));
  const lData = liveSheet.getRange(2, 1, liveSheet.getLastRow() - 1, numCols).getValues();
  for (let i = 0; i < lData.length; i++) {
    if (normId(lData[i][1]) === targetId && normUpper(lData[i][4]) === targetLab) {
      const sl = norm(lData[i][5]);
      if (sl && !map[sl]) {
        map[sl] = {
          status: normUpper(lData[i][6]),
          answer: norm(lData[i][7]),
          timingStatus: (numCols >= 9 && normUpper(lData[i][8]) === "OUTSIDE_CLASS") ? "OUTSIDE_CLASS" : "IN_CLASS"
        };
      }
    }
  }
  return map;
}

function hasSubmittedLiveSlide(ss, studentId, labCode, slide) {
  // Short 10-second double-click guard only; Google Sheets is the live source of truth
  const cache = CacheService.getScriptCache();
  const key = liveSubCacheKey(studentId, labCode, slide);
  if (cache.get(key) === "1") return true;
  const liveSheet = ss.getSheetByName(SHEET_LIVE);
  if (!liveSheet || liveSheet.getLastRow() < 2) return false;
  const targetId = normId(studentId);
  const targetLab = normUpper(labCode);
  const targetSlide = norm(slide);
  const rows = liveSheet.getRange(2, 2, liveSheet.getLastRow() - 1, 5).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (normId(rows[i][0]) === targetId && normUpper(rows[i][3]) === targetLab && norm(rows[i][4]) === targetSlide) {
      return true;
    }
  }
  return false;
}

// ---------- Rate Limit Helper ----------
function checkRateLimit(bucketKey, maxFails, windowSec) {
  const cache = CacheService.getScriptCache();
  const key = "RL_" + bucketKey;
  const count = Number(cache.get(key) || 0);
  return count < maxFails;
}

function recordRateFail(bucketKey, windowSec) {
  const cache = CacheService.getScriptCache();
  const key = "RL_" + bucketKey;
  const count = Number(cache.get(key) || 0) + 1;
  cache.put(key, String(count), windowSec);
  return count;
}

function clearRateFail(bucketKey) {
  try { CacheService.getScriptCache().remove("RL_" + bucketKey); } catch (e) {}
}

// ---------- Session Control State (LOCKED / LIVE / REVIEW / CLOSED) ----------
function sessionCacheKey(labCode, className) {
  return "SESS_" + normUpper(labCode) + "__" + normUpper(className);
}

function getSessionState(ss, labCode, className) {
  const cache = CacheService.getScriptCache();
  const key = sessionCacheKey(labCode, className);
  const cached = cache.get(key);
  if (cached) {
    try { return JSON.parse(cached); } catch (e) {}
  }

  // Default: Lessons start LIVE at Slide 1; Homework & Quizzes start LOCKED (hidden)
  const isLesson = /-LESSON$/i.test(norm(labCode));
  let state = isLesson
    ? { mode: "LIVE", maxSlide: 1, gateCode: "", lastUpdated: "" }
    : { mode: "LOCKED", maxSlide: 0, gateCode: "", lastUpdated: "" };

  const sheet = ss.getSheetByName(SHEET_SESSION);
  if (sheet && sheet.getLastRow() >= 2) {
    const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getValues();
    const targetLab = normUpper(labCode);
    const targetCls = normUpper(className);
    for (let i = data.length - 1; i >= 0; i--) {
      if (normUpper(data[i][0]) === targetLab && normUpper(data[i][1]) === targetCls) {
        const rawMode = normUpper(data[i][2]);
        const validMode = (rawMode === "LOCKED" || rawMode === "REVIEW" || rawMode === "LIVE" || rawMode === "CLOSED")
          ? rawMode : (isLesson ? "LIVE" : "LOCKED");
        const rawMaxSlide = data[i][3];
        const parsedMaxSlide = (rawMaxSlide !== "" && rawMaxSlide !== null && rawMaxSlide !== undefined && !isNaN(Number(rawMaxSlide)))
          ? Number(rawMaxSlide)
          : (validMode === "LOCKED" ? 0 : (isLesson ? 1 : 99));
        state = {
          mode: validMode,
          maxSlide: parsedMaxSlide,
          gateCode: norm(data[i][4]),
          lastUpdated: norm(data[i][5])
        };
        break;
      }
    }
  }
  cache.put(key, JSON.stringify(state), 120);
  return state;
}

// ---------- Strict Student Verification & Pending Auto-Registration ----------
function verifyOrRegisterStudent(ss, studentId, studentName, claimedClassName) {
  const cleanId = normId(studentId);
  const cleanName = norm(studentName);
  const cleanNameUpper = normUpper(studentName);
  const cleanClass = norm(claimedClassName);
  const cleanClassUpper = normUpper(claimedClassName);

  if (!isValidIdFormat(cleanId) || !isValidPersonName(cleanName) || !isValidCodeFormat(cleanClass)) {
    return {
      ok: false,
      error: "IDENTITY_MISMATCH: Invalid Student Name, Class, or ID format. Use letters only for name and your official Classera ID."
    };
  }

  const rosterMap = getStudentRosterMap(ss);
  const existing = rosterMap[cleanId];

  if (existing) {
    if (normUpper(existing.status) === "REJECTED") {
      return {
        ok: false,
        error: "IDENTITY_MISMATCH: This account is not approved. Please contact Teacher Assem Alatrash."
      };
    }
    if (normUpper(existing.studentName) !== cleanNameUpper) {
      return {
        ok: false,
        error: "IDENTITY_MISMATCH: This Student ID belongs to another registered student. Check your Name and ID."
      };
    }
    return {
      ok: true,
      officialName: existing.studentName,
      officialClass: existing.className || cleanClass
    };
  }

  const allIds = Object.keys(rosterMap);
  for (let i = 0; i < allIds.length; i++) {
    const st = rosterMap[allIds[i]];
    if (normUpper(st.className) === cleanClassUpper && normUpper(st.studentName) === cleanNameUpper) {
      return {
        ok: false,
        error: "NAME_ID_MISMATCH: The Student ID does not match our official record for this student name."
      };
    }
  }

  let grade = "";
  let section = "";
  if (cleanClass.indexOf("12") !== -1) {
    grade = "Grade 12";
    section = "Physics";
  } else {
    const match = cleanClass.match(/G(\d+)([A-Z])/i);
    if (match) {
      grade = "Grade " + match[1];
      section = match[2].toUpperCase();
    }
  }
  const sheet = ss.getSheetByName(SHEET_STUDENTS);
  if (sheet) {
    sheet.appendRow([
      safeCellText(cleanId),
      safeCellText(cleanName),
      safeCellText(grade),
      safeCellText(section),
      safeCellText(cleanClass),
      "Pending Approval (New)"
    ]);
    invalidateRosterCache();
  }
  return {
    ok: true,
    officialName: cleanName,
    officialClass: cleanClass
  };
}

function findDuplicateSubmission(resSheet, studentId, labCode, submissionId) {
  if (!submissionId || !resSheet || resSheet.getLastRow() < 2) return null;
  const targetId = normId(studentId);
  const targetLab = normUpper(labCode);
  const targetSub = norm(submissionId);
  const rows = resSheet.getRange(2, 2, resSheet.getLastRow() - 1, 9).getValues();
  for (let i = rows.length - 1; i >= 0; i--) {
    if (normId(rows[i][0]) === targetId && normUpper(rows[i][3]) === targetLab) {
      const breakdown = norm(rows[i][6]);
      if (breakdown.indexOf("[SUB:" + targetSub + "]") !== -1) {
        const m = breakdown.match(/\[Attempt #(\d+)\]/);
        return {
          verificationCode: norm(rows[i][8]),
          attemptNumber: m ? Number(m[1]) : 1
        };
      }
    }
  }
  return null;
}

function findExistingLessonResult(resSheet, studentId, labCode) {
  if (!resSheet || resSheet.getLastRow() < 2) return null;
  const targetId = normId(studentId);
  const targetLab = normUpper(labCode);
  const rows = resSheet.getRange(2, 1, resSheet.getLastRow() - 1, 10).getValues();
  for (let i = rows.length - 1; i >= 0; i--) {
    if (
      normId(rows[i][1]) === targetId &&
      normUpper(rows[i][4]) === targetLab &&
      normUpper(rows[i][5]) === "LESSON"
    ) {
      const rawBreakdown = norm(rows[i][7]);
      return {
        rowIdx: i + 2,
        totalScore: norm(rows[i][6]),
        breakdown: rawBreakdown,
        verificationCode: norm(rows[i][9]),
        isOutside: rawBreakdown.indexOf("[OUTSIDE_CLASS]") !== -1
      };
    }
  }
  return null;
}

function countStudentLabAttempts(resSheet, studentId, labCode) {
  if (!resSheet || resSheet.getLastRow() < 2) return 0;
  const targetId = normId(studentId);
  const targetLab = normUpper(labCode);
  const data = resSheet.getRange(2, 2, resSheet.getLastRow() - 1, 4).getValues();
  let count = 0;
  for (let i = 0; i < data.length; i++) {
    if (normId(data[i][0]) === targetId && normUpper(data[i][3]) === targetLab) {
      count++;
    }
  }
  return count;
}

function generateServerVerificationCode(studentId, labCode, totalScore, attemptNum) {
  const payload = normId(studentId) + "|" + normUpper(labCode) + "|" + norm(totalScore) + "|A" + attemptNum;
  const rawSig = Utilities.computeHmacSha256Signature(payload, VERIFY_SECRET);
  let hex = "";
  for (let i = 0; i < rawSig.length; i++) {
    const b = (rawSig[i] + 256) % 256;
    hex += (b < 16 ? "0" : "") + b.toString(16);
  }
  return "VRF-" + hex.slice(0, 10).toUpperCase();
}

function isValidScoreString(scoreStr) {
  const s = norm(scoreStr);
  if (!s) return false;
  const lessonMatch = s.match(/^Participation:\s*(\d{1,3})%\s*\|\s*Accuracy:\s*(\d{1,3})%$/);
  if (lessonMatch) {
    return Number(lessonMatch[1]) <= 100 && Number(lessonMatch[2]) <= 100;
  }
  const pctMatch = s.match(/^(\d{1,3})%$/);
  if (pctMatch) {
    return Number(pctMatch[1]) <= 100;
  }
  return false;
}

// ---------- GET Endpoints ----------
function doGet(e) {
  try {
    const params = (e && e.parameter) ? e.parameter : {};
    const action = norm(params.action);
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // 0. Teacher Preview Mode Verification
    if (action === "verifyTeacherPreview") {
      if (!checkRateLimit("TEACHER_PIN", 6, 600)) {
        return jsonResponse({ ok: false, error: "Too many PIN attempts. Wait 10 minutes." });
      }
      if (norm(params.teacherPin) !== TEACHER_PIN) {
        recordRateFail("TEACHER_PIN", 600);
        return jsonResponse({ ok: false, error: "Invalid Teacher PIN" });
      }
      clearRateFail("TEACHER_PIN");
      return jsonResponse({ ok: true, preview: true, teacher: "Assem Alatrash" });
    }

    // 1. Poll session state
    if (action === "getSession") {
      const labCode = norm(params.labCode);
      const className = norm(params.className);
      if (!labCode || !className) {
        return jsonResponse({ ok: false, error: "Missing session parameters." });
      }
      const state = getSessionState(ss, labCode, className);
      return jsonResponse({ ok: true, ...state });
    }

    // 2. Strict Login Gate Verification (5 attempts -> 15 seconds cooldown)
    if (action === "verifyStudent") {
      const studentId = normId(params.studentId);
      const studentName = norm(params.studentName);
      const className = norm(params.className);
      const labCode = norm(params.labCode);

      const rlKey = "LOGIN_" + normUpper(className) + "_" + normUpper(studentName);
      if (!checkRateLimit(rlKey, 5, 15)) {
        return jsonResponse({ ok: false, error: "Too many failed sign-in attempts. Please wait 15 seconds." });
      }

      const check = verifyOrRegisterStudent(ss, studentId, studentName, className);
      if (!check.ok) {
        recordRateFail(rlKey, 15);
        return jsonResponse(check);
      }
      clearRateFail(rlKey);

      const session = labCode ? getSessionState(ss, labCode, check.officialClass) : null;
      const isLessonLab = Boolean(labCode && /-LESSON$/i.test(labCode));
      const submittedSlides = isLessonLab
        ? getSubmittedLiveSlidesMap(ss, studentId, labCode)
        : null;
      let lessonResult = null;
      if (isLessonLab) {
        const resSheet = ss.getSheetByName(SHEET_RESULTS);
        const existingLes = findExistingLessonResult(resSheet, studentId, labCode);
        if (existingLes) {
          lessonResult = {
            recorded: true,
            verificationCode: existingLes.verificationCode,
            totalScore: existingLes.totalScore,
            timingStatus: existingLes.isOutside ? "OUTSIDE_CLASS" : "IN_CLASS"
          };
        }
      }
      return jsonResponse({
        ok: true,
        studentId: studentId,
        officialName: check.officialName,
        officialClass: check.officialClass,
        session: session,
        submittedSlides: submittedSlides,
        lessonResult: lessonResult
      });
    }

    // 3. Get class student names ONLY (from 6-hour cache)
    if (action === "getClassRoster") {
      const className = normUpper(params.className);
      if (!className) return jsonResponse({ ok: true, students: [] });
      const rosterMap = getStudentRosterMap(ss);
      const names = [];
      Object.keys(rosterMap).forEach(function(sid) {
        const st = rosterMap[sid];
        if (normUpper(st.className) === className && st.status !== "Rejected") {
          names.push(st.studentName);
        }
      });
      names.sort();
      return jsonResponse({ ok: true, students: names });
    }

    // 4. Parent Portal: Verified Student Report with Timing Deltas & Missed Checkpoints
    if (action === "getParentReport") {
      const className = normUpper(params.className);
      const studentName = normUpper(params.studentName);
      const studentId = normId(params.studentId);

      if (!className || !studentName || !studentId) {
        return jsonResponse({ ok: false, error: "Please select class, student name, and enter Student ID." });
      }

      const rlKey = "PARENT_" + className + "_" + studentName;
      if (!checkRateLimit(rlKey, 5, 600)) {
        return jsonResponse({ ok: false, error: "Too many failed attempts. Please wait 10 minutes before trying again." });
      }

      const rosterMap = getStudentRosterMap(ss);
      const st = rosterMap[studentId];
      if (!st || normUpper(st.studentName) !== studentName || normUpper(st.className) !== className) {
        recordRateFail(rlKey, 600);
        return jsonResponse({ ok: false, error: "Student Name and Student ID do not match our records." });
      }
      clearRateFail(rlKey);

      // Load Slide_Log for this student's class
      const slideOpenMap = {};       // "LAB__SLIDE" -> { labCode, slide, openedAt, openedMs }
      const activityOpenMap = {};    // "LAB" -> { openedAt, openedMs }
      const openedCheckpoints = [];  // All checkpoint slides opened for this class

      const logSheet = ss.getSheetByName(SHEET_SLIDE_LOG);
      if (logSheet && logSheet.getLastRow() >= 2) {
        const logRows = logSheet.getRange(2, 1, logSheet.getLastRow() - 1, 4).getValues();
        for (let i = 0; i < logRows.length; i++) {
          if (normUpper(logRows[i][1]) !== className) continue;
          const lc = norm(logRows[i][0]);
          const sl = norm(logRows[i][2]);
          const tObj = toIsoAndMs(logRows[i][3]);
          const lcUp = normUpper(lc);
          const slUp = normUpper(sl);

          if (!activityOpenMap[lcUp] || (tObj.ms && tObj.ms < activityOpenMap[lcUp].openedMs)) {
            activityOpenMap[lcUp] = { openedAt: tObj.iso, openedMs: tObj.ms };
          }
          if (slUp === "ACTIVITY") {
            activityOpenMap[lcUp] = { openedAt: tObj.iso, openedMs: tObj.ms };
          } else {
            const key = lcUp + "__" + slUp;
            if (!slideOpenMap[key]) {
              const rec = { labCode: lc, slide: sl, openedAt: tObj.iso, openedMs: tObj.ms };
              slideOpenMap[key] = rec;
              openedCheckpoints.push(rec);
            }
          }
        }
      }

      // Load Results (LESSON, HW, QUIZ)
      const results = [];
      const lessonIdxByLab = {};
      const resSheet = ss.getSheetByName(SHEET_RESULTS);
      if (resSheet && resSheet.getLastRow() >= 2) {
        const rData = resSheet.getRange(2, 1, resSheet.getLastRow() - 1, 10).getValues();
        for (let i = 0; i < rData.length; i++) {
          if (normId(rData[i][1]) === studentId) {
            const rawBreakdown = norm(rData[i][7]);
            let isOutside = rawBreakdown.indexOf("[OUTSIDE_CLASS]") !== -1;
            const stageVal = normUpper(rData[i][5]);
            let cleanBreakdown = rawBreakdown
              .replace(/\s*\[SUB:[^\]]+\]/g, "")
              .replace(/\s*\[OUTSIDE_CLASS\]/g, "")
              .trim();
            if (stageVal === "LESSON") {
              cleanBreakdown = cleanBreakdown.replace(/\s*\[Attempt #\d+\]/g, "").trim();
            }
            const subTime = toIsoAndMs(rData[i][0]);
            const lc = norm(rData[i][4]);
            const lcUp = normUpper(lc);
            let openInfo = activityOpenMap[lcUp] || null;
            let delaySeconds = null;

            if (stageVal === "LESSON" && subTime.ms) {
              // Anchor lesson timing to the active class session (latest checkpoint opened <= submission)
              let latestCp = null;
              for (let c = 0; c < openedCheckpoints.length; c++) {
                const cp = openedCheckpoints[c];
                if (normUpper(cp.labCode) !== lcUp || !cp.openedMs) continue;
                if (cp.openedMs <= subTime.ms + 60000) {
                  if (!latestCp || cp.openedMs > latestCp.openedMs) latestCp = cp;
                }
              }
              if (latestCp) {
                let sessionStartCp = latestCp;
                for (let c = 0; c < openedCheckpoints.length; c++) {
                  const cp = openedCheckpoints[c];
                  if (normUpper(cp.labCode) !== lcUp || !cp.openedMs) continue;
                  if (cp.openedMs <= latestCp.openedMs && (latestCp.openedMs - cp.openedMs) <= SESSION_STALE_GAP_MS) {
                    if (cp.openedMs < sessionStartCp.openedMs) sessionStartCp = cp;
                  }
                }
                openInfo = sessionStartCp;
                delaySeconds = Math.max(0, Math.round((subTime.ms - sessionStartCp.openedMs) / 1000));
                const delaySinceLatest = Math.max(0, Math.round((subTime.ms - latestCp.openedMs) / 1000));
                if (delaySinceLatest > IN_CLASS_MAX_DELAY_SEC) {
                  isOutside = true;
                }
              } else if (openInfo && openInfo.openedMs) {
                delaySeconds = Math.max(0, Math.round((subTime.ms - openInfo.openedMs) / 1000));
                if (delaySeconds > IN_CLASS_MAX_DELAY_SEC) {
                  isOutside = true;
                }
              }
            } else if (openInfo && openInfo.openedMs && subTime.ms) {
              delaySeconds = Math.max(0, Math.round((subTime.ms - openInfo.openedMs) / 1000));
              if (stageVal === "QUIZ" && delaySeconds > QUIZ_IN_CLASS_MAX_DELAY_SEC) {
                isOutside = true;
              }
            }

            const recObj = {
              timestamp: subTime.iso,
              labCode: lc,
              stage: stageVal,
              totalScore: norm(rData[i][6]),
              breakdown: cleanBreakdown,
              tier: norm(rData[i][8]),
              verificationCode: norm(rData[i][9]),
              timingStatus: isOutside ? "OUTSIDE_CLASS" : "IN_CLASS",
              openedAt: openInfo ? openInfo.openedAt : "",
              delaySeconds: delaySeconds
            };

            if (stageVal === "LESSON") {
              if (lessonIdxByLab[lcUp] !== undefined) {
                results[lessonIdxByLab[lcUp]] = recObj;
              } else {
                lessonIdxByLab[lcUp] = results.length;
                results.push(recObj);
              }
            } else {
              results.push(recObj);
            }
          }
        }
      }

      // Load Live_Participation (up to 9 columns; col 9 = timingMode)
      const liveLogs = [];
      const answeredSlideKeys = {};
      const liveSheet = ss.getSheetByName(SHEET_LIVE);
      if (liveSheet && liveSheet.getLastRow() >= 2) {
        const numCols = Math.min(9, Math.max(8, liveSheet.getLastColumn()));
        const lData = liveSheet.getRange(2, 1, liveSheet.getLastRow() - 1, numCols).getValues();
        for (let i = 0; i < lData.length; i++) {
          if (normId(lData[i][1]) === studentId) {
            const lc = norm(lData[i][4]);
            const sl = norm(lData[i][5]);
            const key = normUpper(lc) + "__" + normUpper(sl);
            if (answeredSlideKeys[key]) continue;
            const ansTime = toIsoAndMs(lData[i][0]);
            const openInfo = slideOpenMap[key] || null;
            let delaySeconds = null;
            if (openInfo && openInfo.openedMs && ansTime.ms) {
              delaySeconds = Math.max(0, Math.round((ansTime.ms - openInfo.openedMs) / 1000));
            }
            const col9 = numCols >= 9 ? normUpper(lData[i][8]) : "";
            const isOutsideLive = col9 === "OUTSIDE_CLASS" || (delaySeconds !== null && delaySeconds > IN_CLASS_MAX_DELAY_SEC);
            const timingStatus = isOutsideLive ? "OUTSIDE_CLASS" : "IN_CLASS";
            answeredSlideKeys[key] = true;
            liveLogs.push({
              timestamp: ansTime.iso,
              sortMs: ansTime.ms || i,
              labCode: lc,
              slide: sl,
              status: normUpper(lData[i][6]),
              answered: true,
              timingStatus: timingStatus,
              openedAt: openInfo ? openInfo.openedAt : "",
              delaySeconds: delaySeconds
            });
          }
        }
      }

      // Merge opened checkpoint slides that the student did NOT answer
      for (let i = 0; i < openedCheckpoints.length; i++) {
        const cp = openedCheckpoints[i];
        const key = normUpper(cp.labCode) + "__" + normUpper(cp.slide);
        if (!answeredSlideKeys[key]) {
          liveLogs.push({
            timestamp: cp.openedAt,
            sortMs: cp.openedMs || 0,
            labCode: cp.labCode,
            slide: cp.slide,
            status: "MISSING",
            answered: false,
            timingStatus: "MISSING",
            openedAt: cp.openedAt,
            delaySeconds: null
          });
        }
      }

      liveLogs.sort(function(a, b) { return (b.sortMs || 0) - (a.sortMs || 0); });

      return jsonResponse({
        ok: true,
        student: {
          studentId: st.studentId,
          studentName: st.studentName,
          grade: st.grade,
          section: st.section,
          className: st.className
        },
        results: results.reverse(),
        liveParticipation: liveLogs
      });
    }

    // 5. Verify Certificate Code
    if (action === "verifyCertificate") {
      const code = normUpper(params.code);
      if (!/^VRF-[A-F0-9]{10}$/.test(code)) {
        return jsonResponse({ ok: false, error: "Invalid verification code format." });
      }
      const resSheet = ss.getSheetByName(SHEET_RESULTS);
      if (resSheet && resSheet.getLastRow() >= 2) {
        const rData = resSheet.getRange(2, 1, resSheet.getLastRow() - 1, 10).getValues();
        for (let i = rData.length - 1; i >= 0; i--) {
          if (normUpper(rData[i][9]) === code) {
            return jsonResponse({
              ok: true,
              verified: true,
              timestamp: rData[i][0] instanceof Date ? rData[i][0].toISOString() : norm(rData[i][0]),
              studentName: norm(rData[i][2]),
              className: norm(rData[i][3]),
              labCode: norm(rData[i][4]),
              stage: norm(rData[i][5]),
              totalScore: norm(rData[i][6]),
              tier: norm(rData[i][8])
            });
          }
        }
      }
      return jsonResponse({ ok: false, verified: false, error: "Certificate code not found." });
    }

    // 6. Teacher Dashboard: Live 3-List Participation Board
    if (action === "getLiveBoard") {
      if (!checkRateLimit("TEACHER_PIN", 6, 600)) {
        return jsonResponse({ ok: false, error: "Too many PIN attempts. Wait 10 minutes." });
      }
      if (norm(params.teacherPin) !== TEACHER_PIN) {
        recordRateFail("TEACHER_PIN", 600);
        return jsonResponse({ ok: false, error: "Invalid Teacher PIN" });
      }
      clearRateFail("TEACHER_PIN");

      const labCode = normUpper(params.labCode);
      const className = normUpper(params.className);
      const slide = norm(params.slide);

      const rosterMap = getStudentRosterMap(ss);
      const roster = [];
      Object.keys(rosterMap).forEach(function(sid) {
        const st = rosterMap[sid];
        if (normUpper(st.className) === className && st.status !== "Rejected") {
          roster.push({ studentId: st.studentId, studentName: st.studentName });
        }
      });

      const submissions = {};
      const liveSheet = ss.getSheetByName(SHEET_LIVE);
      if (liveSheet && liveSheet.getLastRow() >= 2) {
        const lData = liveSheet.getRange(2, 1, liveSheet.getLastRow() - 1, 8).getValues();
        for (let i = 0; i < lData.length; i++) {
          if (
            normUpper(lData[i][3]) === className &&
            normUpper(lData[i][4]) === labCode &&
            norm(lData[i][5]) === slide
          ) {
            const sid = normId(lData[i][1]) || normUpper(lData[i][2]);
            const ts = lData[i][0] instanceof Date ? lData[i][0].getTime() : i;
            if (!submissions[sid]) {
              submissions[sid] = {
                studentId: normId(lData[i][1]),
                studentName: norm(lData[i][2]),
                status: normUpper(lData[i][6]),
                timeMs: ts
              };
            }
          }
        }
      }

      const correctList = [];
      const incorrectList = [];
      const pendingList = [];
      const seenIds = {};

      roster.forEach(function(stu) {
        seenIds[stu.studentId] = true;
        const sub = submissions[stu.studentId] || submissions[normUpper(stu.studentName)];
        if (!sub) {
          pendingList.push(stu);
        } else if (sub.status === "CORRECT") {
          correctList.push({ studentId: stu.studentId, studentName: stu.studentName, timeMs: sub.timeMs });
        } else {
          incorrectList.push({ studentId: stu.studentId, studentName: stu.studentName, timeMs: sub.timeMs });
        }
      });

      Object.keys(submissions).forEach(function(k) {
        const sub = submissions[k];
        if (sub.studentId && !seenIds[sub.studentId]) {
          if (sub.status === "CORRECT") {
            correctList.push({ studentId: sub.studentId, studentName: sub.studentName, timeMs: sub.timeMs });
          } else {
            incorrectList.push({ studentId: sub.studentId, studentName: sub.studentName, timeMs: sub.timeMs });
          }
        }
      });

      correctList.sort(function(a, b) { return a.timeMs - b.timeMs; });
      incorrectList.sort(function(a, b) { return a.timeMs - b.timeMs; });

      const session = getSessionState(ss, labCode, className);
      return jsonResponse({
        ok: true,
        session: session,
        totalStudents: roster.length,
        correct: correctList,
        incorrect: incorrectList,
        pending: pendingList
      });
    }


    // 7. Teacher Dashboard: Feedback & Suggestions Inbox
    if (action === "getFeedbackList") {
      if (!checkRateLimit("TEACHER_PIN", 6, 600)) {
        return jsonResponse({ ok: false, error: "Too many PIN attempts. Wait 10 minutes." });
      }
      if (norm(params.teacherPin) !== TEACHER_PIN) {
        recordRateFail("TEACHER_PIN", 600);
        return jsonResponse({ ok: false, error: "Invalid Teacher PIN" });
      }
      clearRateFail("TEACHER_PIN");

      const items = [];
      let newCount = 0;
      const fbSheet = ss.getSheetByName(SHEET_FEEDBACK);
      if (fbSheet && fbSheet.getLastRow() >= 2) {
        const rows = fbSheet.getRange(2, 1, fbSheet.getLastRow() - 1, 12).getValues();
        for (let i = rows.length - 1; i >= 0; i--) {
          const fbId = norm(rows[i][1]);
          if (!fbId) continue;
          const status = normUpper(rows[i][11]) === "REVIEWED" ? "REVIEWED" : "NEW";
          if (status === "NEW") newCount++;
          items.push({
            timestamp: toIsoAndMs(rows[i][0]).iso,
            feedbackId: fbId,
            role: norm(rows[i][2]) || "Student",
            senderName: norm(rows[i][3]),
            studentId: norm(rows[i][4]),
            className: norm(rows[i][5]),
            sourcePage: norm(rows[i][6]),
            labCode: norm(rows[i][7]),
            slide: norm(rows[i][8]),
            category: norm(rows[i][9]),
            message: norm(rows[i][10]),
            status: status
          });
        }
      }
      return jsonResponse({ ok: true, items: items, newCount: newCount, total: items.length });
    }

    return jsonResponse({ ok: true, status: "Physics Interactive System 2026-2027 API v5.2 Online" });
  } catch (err) {
    return jsonResponse({ ok: false, error: "Server request failed. Please try again." });
  }
}

// ---------- POST Endpoints ----------
function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    const data = JSON.parse(raw);
    const action = norm(data.action) || "submitResult";
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const now = new Date();

    // 1. Teacher updates session mode (LOCKED / LIVE / REVIEW / CLOSED) or Max Open Slide
    if (action === "updateSession") {
      if (!checkRateLimit("TEACHER_PIN", 6, 600)) {
        return jsonResponse({ ok: false, error: "Too many PIN attempts. Wait 10 minutes." });
      }
      if (norm(data.teacherPin) !== TEACHER_PIN) {
        recordRateFail("TEACHER_PIN", 600);
        return jsonResponse({ ok: false, error: "Invalid Teacher PIN" });
      }
      clearRateFail("TEACHER_PIN");

      const labCode = norm(data.labCode);
      const className = norm(data.className);
      const rawMode = normUpper(data.mode);
      const mode = (rawMode === "LOCKED" || rawMode === "REVIEW" || rawMode === "CLOSED") ? rawMode : "LIVE";
      const maxSlide = mode === "LOCKED" ? 0 : (Number(data.maxSlide) || 1);
      const gateCode = norm(data.gateCode);
      const updatedStr = Utilities.formatDate(now, Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");

      const lock = LockService.getScriptLock();
      lock.waitLock(10000);
      try {
        const sheet = ss.getSheetByName(SHEET_SESSION);
        let updated = false;
        if (sheet.getLastRow() >= 2) {
          const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getValues();
          for (let i = 0; i < rows.length; i++) {
            if (normUpper(rows[i][0]) === normUpper(labCode) && normUpper(rows[i][1]) === normUpper(className)) {
              sheet.getRange(i + 2, 3, 1, 4).setValues([[mode, maxSlide, gateCode, updatedStr]]);
              updated = true;
              break;
            }
          }
        }
        if (!updated) {
          sheet.appendRow([safeCellText(labCode), safeCellText(className), mode, maxSlide, safeCellText(gateCode), updatedStr]);
        }

        // Log open timestamp in Slide_Log when opened LIVE (Slide 1 excluded until teacher clicks Start Question Timer)
        if (mode === "LIVE") {
          const isLesson = /-LESSON$/i.test(labCode);
          if (isLesson) {
            const cpList = Array.isArray(data.checkpointSlides)
              ? data.checkpointSlides
                  .map(function(n) { return String(n); })
                  .filter(function(s) { return Number(s) > 1; })
              : [];
            if (cpList.length) {
              logOpenedSlides(ss, labCode, className, cpList, now);
            }
          } else {
            logOpenedSlides(ss, labCode, className, ["ACTIVITY"], now);
          }
        }
      } finally {
        lock.releaseLock();
      }

      const cache = CacheService.getScriptCache();
      cache.put(
        sessionCacheKey(labCode, className),
        JSON.stringify({ mode: mode, maxSlide: maxSlide, gateCode: gateCode, lastUpdated: updatedStr }),
        120
      );

      return jsonResponse({ ok: true, mode: mode, maxSlide: maxSlide, lastUpdated: updatedStr });
    }

    // 1b. Teacher explicitly starts/resets the response timer for a question slide after explaining it
    if (action === "startQuestionTimer") {
      if (!checkRateLimit("TEACHER_PIN", 6, 600)) {
        return jsonResponse({ ok: false, error: "Too many PIN attempts. Wait 10 minutes." });
      }
      if (norm(data.teacherPin) !== TEACHER_PIN) {
        recordRateFail("TEACHER_PIN", 600);
        return jsonResponse({ ok: false, error: "Invalid Teacher PIN" });
      }
      clearRateFail("TEACHER_PIN");

      const labCode = norm(data.labCode);
      const className = norm(data.className);
      const slideLabel = norm(data.slide);
      if (!labCode || !className || !slideLabel) {
        return jsonResponse({ ok: false, error: "Missing slide timer parameters." });
      }

      const lock = LockService.getScriptLock();
      lock.waitLock(10000);
      try {
        const sheet = getOrCreateSlideLogSheet(ss);
        const targetLab = normUpper(labCode);
        const targetCls = normUpper(className);
        const targetSlide = normUpper(slideLabel);
        let updatedRow = false;
        if (sheet.getLastRow() >= 2) {
          const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getValues();
          for (let i = rows.length - 1; i >= 0; i--) {
            if (
              normUpper(rows[i][0]) === targetLab &&
              normUpper(rows[i][1]) === targetCls &&
              normUpper(rows[i][2]) === targetSlide
            ) {
              if (!hasAnyClassSubmissionForSlide(ss, labCode, className, slideLabel)) {
                sheet.getRange(i + 2, 4).setValue(now);
              }
              updatedRow = true;
              break;
            }
          }
        }
        if (!updatedRow) {
          sheet.appendRow([safeCellText(labCode), safeCellText(className), safeCellText(slideLabel), now]);
        }
      } finally {
        lock.releaseLock();
      }

      return jsonResponse({ ok: true, labCode: labCode, className: className, slide: slideLabel, startedAt: now.toISOString() });
    }

    // 2. Live Checkpoint Submission (Allows LIVE=IN_CLASS and REVIEW=OUTSIDE_CLASS)
    if (action === "submitLiveCheckpoint") {
      const labCode = norm(data.labCode);
      if (!isValidCodeFormat(labCode)) {
        return jsonResponse({ ok: false, error: "Invalid lab code." });
      }
      const check = verifyOrRegisterStudent(ss, data.studentId, data.studentName, data.className);
      if (!check.ok) return jsonResponse(check);

      const realClass = check.officialClass;
      const state = getSessionState(ss, labCode, realClass);
      if (state.mode === "LOCKED") return jsonResponse({ ok: false, error: "SESSION_LOCKED" });
      if (state.mode === "CLOSED") return jsonResponse({ ok: false, error: "SESSION_CLOSED" });

      const cleanSlide = norm(data.slide);
      if (hasSubmittedLiveSlide(ss, data.studentId, labCode, cleanSlide)) {
        return jsonResponse({ ok: false, error: "ALREADY_SUBMITTED" });
      }

      let isOutsideLive = state.mode === "REVIEW";
      if (!isOutsideLive) {
        const slideOpenedMs = getSlideOpenMs(ss, labCode, realClass, cleanSlide);
        if (slideOpenedMs && (now.getTime() - slideOpenedMs) > IN_CLASS_MAX_DELAY_SEC * 1000) {
          isOutsideLive = true;
        }
      }
      const timingMode = isOutsideLive ? "OUTSIDE_CLASS" : "IN_CLASS";
      const statusVal = normUpper(data.status) === "CORRECT" ? "CORRECT" : "INCORRECT";
      const liveSheet = ss.getSheetByName(SHEET_LIVE);
      liveSheet.appendRow([
        now,
        safeCellText(normId(data.studentId)),
        safeCellText(check.officialName),
        safeCellText(realClass),
        safeCellText(labCode),
        safeCellText(cleanSlide),
        statusVal,
        safeCellText(norm(data.answer).slice(0, 120)),
        timingMode
      ]);
      try {
        // 10-second double-click protection only so row deletions in Sheets take effect immediately
        CacheService.getScriptCache().put(liveSubCacheKey(data.studentId, labCode, cleanSlide), "1", 10);
      } catch (e) {}
      return jsonResponse({ ok: true, timingStatus: timingMode });
    }

    // 3. Final Official Score Submission (Allows LIVE=IN_CLASS and REVIEW=OUTSIDE_CLASS)
    if (action === "submitResult") {
      const labCode = norm(data.labCode);
      const stage = normUpper(data.stage);
      const totalScore = norm(data.totalScore);
      const submissionId = norm(data.submissionId).replace(/[^A-Za-z0-9_-]/g, "").slice(0, 40);

      if (!isValidCodeFormat(labCode) || ["LESSON", "HW", "QUIZ"].indexOf(stage) === -1) {
        return jsonResponse({ ok: false, error: "Invalid submission parameters." });
      }
      if (!isValidScoreString(totalScore)) {
        return jsonResponse({ ok: false, error: "Invalid score format." });
      }

      const check = verifyOrRegisterStudent(ss, data.studentId, data.studentName, data.className);
      if (!check.ok) return jsonResponse(check);

      const realClass = check.officialClass;
      const state = getSessionState(ss, labCode, realClass);
      if (state.mode === "LOCKED") return jsonResponse({ ok: false, error: "SESSION_LOCKED" });
      if (state.mode === "CLOSED") return jsonResponse({ ok: false, error: "SESSION_CLOSED" });

      let isOutside = state.mode === "REVIEW";
      if (!isOutside) {
        if (stage === "LESSON") {
          const refOpenMs = getLatestLessonOpenMs(ss, labCode, realClass, now.getTime());
          if (refOpenMs && (now.getTime() - refOpenMs) > IN_CLASS_MAX_DELAY_SEC * 1000) {
            isOutside = true;
          }
        } else if (stage === "QUIZ") {
          const actOpenMs = getSlideOpenMs(ss, labCode, realClass, "ACTIVITY");
          if (actOpenMs && (now.getTime() - actOpenMs) > QUIZ_IN_CLASS_MAX_DELAY_SEC * 1000) {
            isOutside = true;
          }
        }
      }

      const lock = LockService.getScriptLock();
      lock.waitLock(12000);
      try {
        const resSheet = ss.getSheetByName(SHEET_RESULTS);

        if (submissionId) {
          const dup = findDuplicateSubmission(resSheet, data.studentId, labCode, submissionId);
          if (dup) {
            return jsonResponse({
              ok: true,
              duplicate: true,
              verificationCode: dup.verificationCode,
              attemptNumber: dup.attemptNumber,
              timingStatus: isOutside ? "OUTSIDE_CLASS" : "IN_CLASS",
              maxAttempts: stage === "QUIZ" ? QUIZ_MAX_ATTEMPTS : (stage === "LESSON" ? 1 : 99)
            });
          }
        }

        if (stage === "LESSON") {
          const existingLes = findExistingLessonResult(resSheet, data.studentId, labCode);
          if (existingLes) {
            if (existingLes.totalScore === totalScore) {
              return jsonResponse({
                ok: true,
                duplicate: true,
                verificationCode: existingLes.verificationCode,
                attemptNumber: 1,
                timingStatus: existingLes.isOutside ? "OUTSIDE_CLASS" : "IN_CLASS",
                maxAttempts: 1
              });
            }
            const updatedVCode = generateServerVerificationCode(data.studentId, labCode, totalScore, 1);
            const subTagUp = submissionId ? (" [SUB:" + submissionId + "]") : "";
            const outsideTagUp = isOutside ? " [OUTSIDE_CLASS]" : "";
            const updatedBreakdown = norm(data.breakdown).slice(0, 220) + " [Attempt #1]" + outsideTagUp + subTagUp;
            resSheet.getRange(existingLes.rowIdx, 7).setNumberFormat("@");
            resSheet.getRange(existingLes.rowIdx, 1, 1, 10).setValues([[
              now,
              safeCellText(normId(data.studentId)),
              safeCellText(check.officialName),
              safeCellText(realClass),
              safeCellText(labCode),
              stage,
              safeCellText(totalScore),
              safeCellText(updatedBreakdown),
              safeCellText(norm(data.tier).slice(0, 40)),
              updatedVCode
            ]]);
            return jsonResponse({
              ok: true,
              updated: true,
              verificationCode: updatedVCode,
              attemptNumber: 1,
              timingStatus: isOutside ? "OUTSIDE_CLASS" : "IN_CLASS",
              maxAttempts: 1
            });
          }
        }

        const existingAttempts = countStudentLabAttempts(resSheet, data.studentId, labCode);
        if (stage === "QUIZ" && existingAttempts >= QUIZ_MAX_ATTEMPTS) {
          return jsonResponse({
            ok: false,
            error: "MAX_ATTEMPTS_REACHED",
            attemptsUsed: existingAttempts
          });
        }

        const attemptNum = existingAttempts + 1;
        const serverVCode = generateServerVerificationCode(data.studentId, labCode, totalScore, attemptNum);
        const subTag = submissionId ? (" [SUB:" + submissionId + "]") : "";
        const outsideTag = isOutside ? " [OUTSIDE_CLASS]" : "";
        const breakdownWithMeta = norm(data.breakdown).slice(0, 220) + " [Attempt #" + attemptNum + "]" + outsideTag + subTag;

        const nextRow = resSheet.getLastRow() + 1;
        resSheet.getRange(nextRow, 7).setNumberFormat("@");
        resSheet.getRange(nextRow, 1, 1, 10).setValues([[
          now,
          safeCellText(normId(data.studentId)),
          safeCellText(check.officialName),
          safeCellText(realClass),
          safeCellText(labCode),
          stage,
          safeCellText(totalScore),
          safeCellText(breakdownWithMeta),
          safeCellText(norm(data.tier).slice(0, 40)),
          serverVCode
        ]]);

        return jsonResponse({
          ok: true,
          verificationCode: serverVCode,
          attemptNumber: attemptNum,
          timingStatus: isOutside ? "OUTSIDE_CLASS" : "IN_CLASS",
          maxAttempts: stage === "QUIZ" ? QUIZ_MAX_ATTEMPTS : 99
        });
      } finally {
        lock.releaseLock();
      }
    }


    // 4. Student / Parent Feedback Submission (Max 1 message per 6 hours, max 500 chars)
    if (action === "submitFeedback") {
      const role = normUpper(data.role) === "PARENT" ? "Parent" : "Student";
      const senderName = norm(data.senderName).replace(/[\r\n\t]+/g, " ");
      const studentId = normId(data.studentId || "");
      const className = norm(data.className || "General");
      const sourcePage = norm(data.sourcePage || "index").slice(0, 30);
      const labCode = norm(data.labCode || "").slice(0, 60);
      const slide = norm(data.slide || "").slice(0, 20);
      const category = norm(data.category || "General Note").slice(0, 60);
      const message = norm(data.message).replace(/\r\n/g, "\n");

      const isParentPage = (role === "Parent" || sourcePage.toLowerCase() === "parent-portal");
      if (!isValidPersonName(senderName)) {
        return jsonResponse({
          ok: false,
          error: isParentPage
            ? "Please enter a valid name (letters and spaces only). / يرجى إدخال اسم صحيح (حروف ومسافات فقط)."
            : "Please enter a valid name (letters and spaces only)."
        });
      }
      if (!message || message.length < 3) {
        return jsonResponse({
          ok: false,
          error: isParentPage
            ? "Please write your message before sending. / يرجى كتابة رسالتك قبل الإرسال."
            : "Please write your message before sending."
        });
      }
      if (message.length > FEEDBACK_MAX_LEN) {
        return jsonResponse({
          ok: false,
          error: isParentPage
            ? "Message cannot exceed 500 characters. / الحد الأقصى للرسالة 500 حرف."
            : "Message cannot exceed 500 characters."
        });
      }

      const rlBucket = "FB_" + normUpper(className) + "_" + (studentId || normUpper(senderName));
      if (!checkRateLimit(rlBucket, 1, FEEDBACK_COOLDOWN_SEC)) {
        return jsonResponse({
          ok: false,
          error: isParentPage
            ? "RATE_LIMIT_6H: You already sent feedback recently. Only 1 message every 6 hours is allowed. / لقد أرسلت ملاحظة بالفعل؛ يُسمح برسالة واحدة كل 6 ساعات."
            : "RATE_LIMIT_6H: You already sent feedback recently. Only 1 message every 6 hours is allowed."
        });
      }

      const feedbackId = "FB-" + Utilities.formatDate(now, Session.getScriptTimeZone(), "yyyyMMddHHmmss") + "-" + Math.floor(100 + Math.random() * 900);
      const lock = LockService.getScriptLock();
      lock.waitLock(8000);
      try {
        const fbSheet = getOrCreateFeedbackSheet(ss);
        fbSheet.appendRow([
          now,
          feedbackId,
          role,
          safeCellText(senderName),
          safeCellText(studentId),
          safeCellText(className),
          safeCellText(sourcePage),
          safeCellText(labCode),
          safeCellText(slide),
          safeCellText(category),
          safeCellText(message.slice(0, FEEDBACK_MAX_LEN)),
          "NEW"
        ]);
      } finally {
        lock.releaseLock();
      }
      recordRateFail(rlBucket, FEEDBACK_COOLDOWN_SEC);
      return jsonResponse({ ok: true, feedbackId: feedbackId });
    }

    // 5. Teacher Dashboard: Mark Feedback Reviewed / New
    if (action === "markFeedbackReviewed") {
      if (!checkRateLimit("TEACHER_PIN", 6, 600)) {
        return jsonResponse({ ok: false, error: "Too many PIN attempts. Wait 10 minutes." });
      }
      if (norm(data.teacherPin) !== TEACHER_PIN) {
        recordRateFail("TEACHER_PIN", 600);
        return jsonResponse({ ok: false, error: "Invalid Teacher PIN" });
      }
      clearRateFail("TEACHER_PIN");

      const targetId = norm(data.feedbackId);
      const targetStatus = normUpper(data.status) === "NEW" ? "NEW" : "REVIEWED";
      if (!targetId) {
        return jsonResponse({ ok: false, error: "Missing feedbackId" });
      }

      const lock = LockService.getScriptLock();
      lock.waitLock(8000);
      try {
        const fbSheet = ss.getSheetByName(SHEET_FEEDBACK);
        if (!fbSheet || fbSheet.getLastRow() < 2) {
          return jsonResponse({ ok: false, error: "Feedback not found" });
        }
        const ids = fbSheet.getRange(2, 2, fbSheet.getLastRow() - 1, 1).getValues();
        for (let i = 0; i < ids.length; i++) {
          if (norm(ids[i][0]) === targetId) {
            fbSheet.getRange(i + 2, 12).setValue(targetStatus);
            return jsonResponse({ ok: true, feedbackId: targetId, status: targetStatus });
          }
        }
        return jsonResponse({ ok: false, error: "Feedback ID not found" });
      } finally {
        lock.releaseLock();
      }
    }

    return jsonResponse({ ok: false, error: "Unknown action" });
  } catch (err) {
    return jsonResponse({ ok: false, error: "Server busy or invalid request. Please try again." });
  }
}
