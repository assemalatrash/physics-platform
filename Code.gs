// =====================================================================
// Physics Interactive System 2026-2027 — Hardened Backend v3
// Teacher: Assem Alatrash
// =====================================================================

const TEACHER_PIN = "2468159";
const VERIFY_SECRET = "ASSEM_PHYS_2026_HMAC_SECRET_V3";
const QUIZ_MAX_ATTEMPTS = 4;

const SHEET_STUDENTS = "Students";
const SHEET_RESULTS = "Results";
const SHEET_LIVE = "Live_Participation";
const SHEET_SESSION = "Session_Control";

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

// Prevent Google Sheets Formula Injection (=, +, -, @, tab, CR)
function safeCellText(val) {
  const s = norm(val).replace(/[\r\n\t]+/g, " ");
  if (!s) return "";
  if (/^[=+\-@]/.test(s)) {
    return "'" + s;
  }
  return s;
}

// Validate student name: letters (any script), marks, spaces, dots, apostrophes, hyphens (2..60 chars)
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

// ---------- Cached Student Roster (6 Hours) ----------
function getStudentRosterMap(ss) {
  const cache = CacheService.getScriptCache();
  const cached = cache.get("ROSTER_MAP_V3");
  if (cached) {
    try { return JSON.parse(cached); } catch (e) {}
  }
  const map = {}; // studentId -> { studentId, studentName, grade, section, className, status }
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
    cache.put("ROSTER_MAP_V3", JSON.stringify(map), 21600); // 6 hours
  } catch (e) {}
  return map;
}

function invalidateRosterCache() {
  try { CacheService.getScriptCache().remove("ROSTER_MAP_V3"); } catch (e) {}
}

// ---------- Rate Limit Helper (Brute-force protection) ----------
function checkRateLimit(bucketKey, maxFails, windowSec) {
  const cache = CacheService.getScriptCache();
  const key = "RL_" + bucketKey;
  const count = Number(cache.get(key) || 0);
  if (count >= maxFails) return false;
  return true;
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

// ---------- Session Control State ----------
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

  const isLesson = /-LESSON$/i.test(norm(labCode));
  let state = { mode: "LIVE", maxSlide: isLesson ? 1 : 99, gateCode: "", lastUpdated: "" };

  const sheet = ss.getSheetByName(SHEET_SESSION);
  if (sheet && sheet.getLastRow() >= 2) {
    const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getValues();
    const targetLab = normUpper(labCode);
    const targetCls = normUpper(className);
    for (let i = data.length - 1; i >= 0; i--) {
      if (normUpper(data[i][0]) === targetLab && normUpper(data[i][1]) === targetCls) {
        state = {
          mode: normUpper(data[i][2]) || "LIVE",
          maxSlide: Number(data[i][3]) || 1,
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

  // 1. Existing Student ID in roster -> enforce exact name & authoritative class from Students sheet!
  if (existing) {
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

  // 2. Check if another student in the same class already has this exact name under a different ID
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

  // 3. Brand-new student -> register with Pending Approval status and refresh cache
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
  const rows = resSheet.getRange(2, 2, resSheet.getLastRow() - 1, 9).getValues(); // cols B..J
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

function countStudentLabAttempts(resSheet, studentId, labCode) {
  if (!resSheet || resSheet.getLastRow() < 2) return 0;
  const targetId = normId(studentId);
  const targetLab = normUpper(labCode);
  const data = resSheet.getRange(2, 2, resSheet.getLastRow() - 1, 4).getValues(); // cols B..E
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
  // Lesson format: "Participation: 100% | Accuracy: 88%"
  const lessonMatch = s.match(/^Participation:\s*(\d{1,3})%\s*\|\s*Accuracy:\s*(\d{1,3})%$/);
  if (lessonMatch) {
    return Number(lessonMatch[1]) <= 100 && Number(lessonMatch[2]) <= 100;
  }
  // Homework/Quiz format: "85%"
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

    // 2. Get class student names ONLY (from 6-hour cache)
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

    // 3. Parent Portal: Verified Student Report with Rate Limiting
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

      const results = [];
      const resSheet = ss.getSheetByName(SHEET_RESULTS);
      if (resSheet && resSheet.getLastRow() >= 2) {
        const rData = resSheet.getRange(2, 1, resSheet.getLastRow() - 1, 10).getValues();
        for (let i = 0; i < rData.length; i++) {
          if (normId(rData[i][1]) === studentId) {
            const cleanBreakdown = norm(rData[i][7]).replace(/\s*\[SUB:[^\]]+\]/g, "");
            results.push({
              timestamp: rData[i][0] instanceof Date ? rData[i][0].toISOString() : norm(rData[i][0]),
              labCode: norm(rData[i][4]),
              stage: norm(rData[i][5]),
              totalScore: norm(rData[i][6]),
              breakdown: cleanBreakdown,
              tier: norm(rData[i][8]),
              verificationCode: norm(rData[i][9])
            });
          }
        }
      }

      const liveLogs = [];
      const liveSheet = ss.getSheetByName(SHEET_LIVE);
      if (liveSheet && liveSheet.getLastRow() >= 2) {
        const lData = liveSheet.getRange(2, 1, liveSheet.getLastRow() - 1, 8).getValues();
        for (let i = 0; i < lData.length; i++) {
          if (normId(lData[i][1]) === studentId) {
            liveLogs.push({
              timestamp: lData[i][0] instanceof Date ? lData[i][0].toISOString() : norm(lData[i][0]),
              labCode: norm(lData[i][4]),
              slide: norm(lData[i][5]),
              status: norm(lData[i][6])
            });
          }
        }
      }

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
        liveParticipation: liveLogs.reverse()
      });
    }

    // 4. Verify Certificate Code (Public Verification Endpoint)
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

    // 5. Teacher Dashboard: Live 3-List Participation Board (with PIN rate limit)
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

    return jsonResponse({ ok: true, status: "Physics Interactive System 2026-2027 API v3 Online" });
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

    // 1. Teacher updates session mode (LIVE/REVIEW) or Max Open Slide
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
      const mode = normUpper(data.mode) === "REVIEW" ? "REVIEW" : "LIVE";
      const maxSlide = Number(data.maxSlide) || 1;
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

    // 2. Live Checkpoint Submission (NO LockService needed -> instant for 40+ students!)
    if (action === "submitLiveCheckpoint") {
      const labCode = norm(data.labCode);
      if (!isValidCodeFormat(labCode)) {
        return jsonResponse({ ok: false, error: "Invalid lab code." });
      }
      const check = verifyOrRegisterStudent(ss, data.studentId, data.studentName, data.className);
      if (!check.ok) return jsonResponse(check);

      // Use authoritative class from Students sheet so students cannot bypass REVIEW lock
      const realClass = check.officialClass;
      const state = getSessionState(ss, labCode, realClass);
      if (state.mode === "REVIEW") {
        return jsonResponse({ ok: false, error: "SESSION_CLOSED_REVIEW" });
      }

      const statusVal = normUpper(data.status) === "CORRECT" ? "CORRECT" : "INCORRECT";
      const liveSheet = ss.getSheetByName(SHEET_LIVE);
      liveSheet.appendRow([
        now,
        safeCellText(normId(data.studentId)),
        safeCellText(check.officialName),
        safeCellText(realClass),
        safeCellText(labCode),
        safeCellText(norm(data.slide)),
        statusVal,
        safeCellText(norm(data.answer).slice(0, 120))
      ]);
      return jsonResponse({ ok: true });
    }

    // 3. Final Official Score Submission (Compact critical-section lock + idempotency)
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

      // Verify identity & get authoritative class BEFORE acquiring lock
      const check = verifyOrRegisterStudent(ss, data.studentId, data.studentName, data.className);
      if (!check.ok) return jsonResponse(check);

      const realClass = check.officialClass;
      const state = getSessionState(ss, labCode, realClass);
      if (state.mode === "REVIEW") {
        return jsonResponse({ ok: false, error: "SESSION_CLOSED_REVIEW" });
      }

      const lock = LockService.getScriptLock();
      lock.waitLock(12000);
      try {
        const resSheet = ss.getSheetByName(SHEET_RESULTS);

        // Idempotency check: if this submissionId was already recorded, return same result without burning an attempt
        if (submissionId) {
          const dup = findDuplicateSubmission(resSheet, data.studentId, labCode, submissionId);
          if (dup) {
            return jsonResponse({
              ok: true,
              duplicate: true,
              verificationCode: dup.verificationCode,
              attemptNumber: dup.attemptNumber,
              maxAttempts: stage === "QUIZ" ? QUIZ_MAX_ATTEMPTS : 99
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
        const breakdownWithMeta = norm(data.breakdown).slice(0, 240) + " [Attempt #" + attemptNum + "]" + subTag;

        const nextRow = resSheet.getLastRow() + 1;
        // Force Column G (totalScore) to Plain Text ('@') so "100%" stays "100%" and never becomes numeric 1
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
          maxAttempts: stage === "QUIZ" ? QUIZ_MAX_ATTEMPTS : 99
        });
      } finally {
        lock.releaseLock();
      }
    }

    return jsonResponse({ ok: false, error: "Unknown action" });
  } catch (err) {
    return jsonResponse({ ok: false, error: "Server busy or invalid request. Please try again." });
  }
}
