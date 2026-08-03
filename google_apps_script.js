/**
 * Google Apps Script for WebappExam API Backend
 * 
 * Instructions:
 * 1. Open your Google Sheet.
 * 2. Click Extensions -> Apps Script.
 * 3. Delete any code in the editor and paste this code.
 * 4. Create 4 sheets (tabs) in your Google Sheet with the exact names:
 *    "Users", "Subjects", "Questions", "Scores".
 * 5. Add headers to each sheet exactly as described in the DB Schema.
 * 6. Click Deploy -> New deployment.
 * 7. Choose type: "Web app".
 * 8. Set Execute as: "Me" and Who has access: "Anyone".
 * 9. Click Deploy, authorize permissions, and copy the Web App URL.
 */

var DISABLED_FEATURE_ACTIONS = {
  getExamSets: true,
  getExamSetQuestions: true,
  createExamSet: true,
  publishExamSet: true,
  importQuestionFile: true,
  getImportJobs: true,
  approveImportJob: true
};

function disabledFeatureResponse() {
  return { success: false, message: "ระบบนำเข้าข้อสอบและชุดข้อสอบแข่งขันถูกปิดใช้งาน" };
}

// Handle CORS and preflight requests
function doGet(e) {
  var response = { success: false, message: "รองรับเฉพาะ POST API เพื่อป้องกันข้อมูลรับรองใน URL" };
  
  return ContentService.createTextOutput(JSON.stringify(response))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  var response = { success: false, message: "Invalid post action" };
  
  try {
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error("ไม่พบข้อมูล POST");
    }
    var postData = JSON.parse(e.postData.contents);
    if (!postData || typeof postData !== "object") {
      throw new Error("รูปแบบข้อมูล POST ไม่ถูกต้อง");
    }
    var action = postData.action;
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    
    if (action === "login") {
      response = handleLogin(ss, postData.studentId, postData.password);
      if (response.success) {
        response.sessionToken = createSessionToken({
          studentId: response.studentId,
          name: response.name,
          role: response.role
        });
      }
    } else {
      var session = getSessionFromToken(postData.sessionToken);
      if (!session) {
        response = { success: false, message: "เซสชันหมดอายุ กรุณาเข้าสู่ระบบใหม่" };
      } else if (action === "getSubjects") {
        response = handleGetSubjects(ss);
      } else if (DISABLED_FEATURE_ACTIONS[action]) {
        response = disabledFeatureResponse();
      } else if (action === "getQuestions") {
        response = handleGetQuestions(ss, postData.subjectCode);
      } else if (action === "getLeaderboard") {
        response = handleGetLeaderboard(ss);
      } else if (action === "submitQuiz") {
        response = handleSubmitQuiz(
          ss,
          session.studentId,
          session.name,
          postData.subjectCode,
          postData.mode,
          postData.durationSeconds,
          postData.answers
        );
      }
    }
  } catch (err) {
    response = { success: false, message: err.toString() };
  }
  
  return ContentService.createTextOutput(JSON.stringify(response))
    .setMimeType(ContentService.MimeType.JSON);
}

function createSessionToken(user) {
  var payload = {
    studentId: String(user.studentId),
    name: String(user.name || ""),
    role: String(user.role || "student"),
    exp: Date.now() + (12 * 60 * 60 * 1000)
  };
  var encoded = Utilities.base64EncodeWebSafe(JSON.stringify(payload), Utilities.Charset.UTF_8).replace(/=+$/, "");
  var signature = Utilities.base64EncodeWebSafe(
    Utilities.computeHmacSha256Signature(encoded, getSessionSigningSecret(), Utilities.Charset.UTF_8)
  ).replace(/=+$/, "");
  return encoded + "." + signature;
}

function getSessionFromToken(token) {
  if (!token) return null;
  try {
    var parts = String(token).split(".");
    if (parts.length !== 2) return null;
    var expected = Utilities.base64EncodeWebSafe(
      Utilities.computeHmacSha256Signature(parts[0], getSessionSigningSecret(), Utilities.Charset.UTF_8)
    ).replace(/=+$/, "");
    if (parts[1] !== expected) return null;
    var session = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString("UTF-8"));
    if (!session.exp || Number(session.exp) <= Date.now()) return null;
    return session;
  } catch (err) {
    return null;
  }
}

function getSessionSigningSecret() {
  var properties = PropertiesService.getScriptProperties();
  var secret = properties.getProperty("SESSION_SIGNING_SECRET");
  if (secret) return secret;
  var lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    secret = properties.getProperty("SESSION_SIGNING_SECRET");
    if (!secret) {
      secret = Utilities.getUuid() + Utilities.getUuid();
      properties.setProperty("SESSION_SIGNING_SECRET", secret);
    }
    return secret;
  } finally {
    lock.releaseLock();
  }
}

function readRowsByHeaders(sheet) {
  var values = sheet.getDataRange().getValues();
  if (!values || values.length === 0) return { headers: [], rows: [] };
  return { headers: values[0].map(function (v) { return String(v).trim(); }), rows: values.slice(1) };
}

function readDisplayRowsByHeaders(sheet) {
  var values = sheet.getDataRange().getDisplayValues();
  if (!values || values.length === 0) return { headers: [], rows: [] };
  return { headers: values[0].map(function (v) { return String(v).trim(); }), rows: values.slice(1) };
}

function headerIndex(headers, name) { return headers.indexOf(name); }

// Resolves the Scores layout without changing an existing sheet.  Older
// workbooks have an intentionally blank F1 while Score, Mode and Duration
// remain in the original positions; treat that layout only when G/H match
// exactly so an unrelated sheet can never be misread as a score sheet.
function resolveScoresSchema(headers) {
  var normalized = (headers || []).map(function (value) {
    var text = String(value === null || value === undefined ? "" : value).replace(/^\uFEFF/, "").trim();
    var compact = text.replace(/[\s_-]+/g, "").toLowerCase();
    var aliases = {
      timestamp: "Timestamp", date: "Timestamp", "วันที่": "Timestamp",
      studentid: "StudentID", studentcode: "StudentID", "รหัสนักเรียน": "StudentID",
      name: "Name", fullname: "Name", "ชื่อ": "Name", "ชื่อนามสกุล": "Name",
      subjectcode: "SubjectCode", subject: "SubjectCode", "รหัสวิชา": "SubjectCode",
      score: "Score", "คะแนน": "Score",
      total: "TotalQuestions", totalquestion: "TotalQuestions", totalquestions: "TotalQuestions", questioncount: "TotalQuestions", "จำนวนข้อสอบ": "TotalQuestions", "จำนวนข้อที่ทำ": "TotalQuestions",
      mode: "Mode", "รูปแบบ": "Mode",
      duration: "DurationSeconds", durationsecond: "DurationSeconds", durationseconds: "DurationSeconds", "เวลา": "DurationSeconds", "เวลาที่ใช้": "DurationSeconds"
    };
    return aliases[compact] || text;
  });
  var core = ["Timestamp", "StudentID", "Name", "SubjectCode", "Score", "TotalQuestions"];
  var canonical = {};
  for (var i = 0; i < core.length; i++) {
    canonical[core[i]] = normalized.indexOf(core[i]);
    if (canonical[core[i]] < 0) { canonical = null; break; }
  }
  if (canonical) {
    var modeIdx = normalized.indexOf("Mode");
    var durationIdx = normalized.indexOf("DurationSeconds");
    return {
      valid: true,
      kind: modeIdx >= 0 ? "canonical" : "legacy_core",
      width: normalized.length,
      timestamp: canonical.Timestamp,
      studentId: canonical.StudentID,
      name: canonical.Name,
      subjectCode: canonical.SubjectCode,
      score: canonical.Score,
      totalQuestions: canonical.TotalQuestions,
      mode: modeIdx,
      durationSeconds: durationIdx
    };
  }

  // Positional compatibility for the original six-column Scores layout.
  // Only use this if the first five columns identify the layout exactly and
  // column F is not an optional mode/duration column.
  var hasCorePrefix = normalized.length >= 6 &&
    normalized[0] === "Timestamp" && normalized[1] === "StudentID" &&
    normalized[2] === "Name" && normalized[3] === "SubjectCode" &&
    normalized[4] === "Score" &&
    normalized[5] !== "Mode" && normalized[5] !== "DurationSeconds";
  var hasUnexpectedTail = normalized.slice(6).some(function (header) {
    return header !== "" && header !== "Mode" && header !== "DurationSeconds";
  });
  if (hasCorePrefix && !hasUnexpectedTail) {
    return {
      valid: true,
      kind: "legacy_positional_total",
      width: normalized.length,
      timestamp: 0,
      studentId: 1,
      name: 2,
      subjectCode: 3,
      score: 4,
      totalQuestions: 5,
      mode: normalized.indexOf("Mode"),
      durationSeconds: normalized.indexOf("DurationSeconds")
    };
  }

  var isLegacy = normalized.length >= 8 &&
    normalized[0] === "Timestamp" && normalized[1] === "StudentID" &&
    normalized[2] === "Name" && normalized[3] === "SubjectCode" &&
    normalized[4] === "Score" && normalized[5] === "" &&
    normalized[6] === "Mode" && normalized[7] === "DurationSeconds";
  if (isLegacy) {
    return {
      valid: true,
      kind: "legacy_blank_f1",
      width: normalized.length,
      timestamp: 0,
      studentId: 1,
      name: 2,
      subjectCode: 3,
      score: 4,
      totalQuestions: 5,
      mode: 6,
      durationSeconds: 7
    };
  }

  // Some early sheets left the TotalQuestions header blank and did not yet
  // have Mode/DurationSeconds. The sixth column is still unambiguously the
  // total because the first five headers match the score schema exactly.
  var isLegacyCoreBlankTotal = normalized.length === 6 &&
    normalized[0] === "Timestamp" && normalized[1] === "StudentID" &&
    normalized[2] === "Name" && normalized[3] === "SubjectCode" &&
    normalized[4] === "Score" && normalized[5] === "";
  if (isLegacyCoreBlankTotal) {
    return {
      valid: true,
      kind: "legacy_blank_total_only",
      width: normalized.length,
      timestamp: 0,
      studentId: 1,
      name: 2,
      subjectCode: 3,
      score: 4,
      totalQuestions: 5,
      mode: -1,
      durationSeconds: -1
    };
  }

  return { valid: false, message: "โครงสร้างชีต Scores ไม่ถูกต้อง กรุณาตรวจสอบหัวคอลัมน์" };
}

function isNonNegativeInteger(value) {
  return typeof value === "number" && isFinite(value) && Math.floor(value) === value && value >= 0;
}

function buildScoreRow(schema, record) {
  var row = [];
  for (var i = 0; i < schema.width; i++) row.push("");
  row[schema.timestamp] = record.timestamp;
  row[schema.studentId] = record.studentId;
  row[schema.name] = record.name;
  row[schema.subjectCode] = record.subjectCode;
  row[schema.score] = record.score;
  row[schema.totalQuestions] = record.totalQuestions;
  if (schema.mode >= 0) row[schema.mode] = record.mode;
  if (schema.durationSeconds >= 0) row[schema.durationSeconds] = record.durationSeconds;
  return row;
}

// Google Sheets returns date cells as JavaScript Date objects. Serialize them
// explicitly so the browser never displays an ISO timestamp as an answer.
function serializeSheetValue(value) {
  if (Object.prototype.toString.call(value) === "[object Date]" && !isNaN(value.getTime())) {
    var tz = Session.getScriptTimeZone() || "Asia/Bangkok";
    // Keep the year stored in the sheet unchanged. This supports both
    // Gregorian and Buddhist-year data without silently shifting the date.
    return Utilities.formatDate(value, tz, "dd/MM/yyyy");
  }
  return value === null || value === undefined ? "" : String(value);
}

// 1. LOGIN HANDLER
function handleLogin(ss, studentId, password) {
  if (!studentId || !password) {
    return { success: false, message: "กรุณากรอกรหัสนักเรียนและรหัสผ่าน" };
  }
  
  var sheet = ss.getSheetByName("Users");
  if (!sheet) return { success: false, message: "ไม่พบชีต Users" };
  
  var data = sheet.getDataRange().getDisplayValues();
  if (!data || data.length === 0 || !data[0]) {
    return { success: false, message: "ชีต Users ยังไม่มี header" };
  }
  // Columns: StudentID, Password, Name
  var headers = data[0];
  var idIdx = headers.indexOf("StudentID");
  var pwIdx = headers.indexOf("Password");
  var nameIdx = headers.indexOf("Name");
  var roleIdx = headers.indexOf("Role");
  
  if (idIdx === -1 || pwIdx === -1 || nameIdx === -1) {
    return { success: false, message: "โครงสร้างตาราง Users ไม่ถูกต้อง" };
  }
  
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    if (String(row[idIdx]).trim() === String(studentId).trim()) {
      if (String(row[pwIdx]).trim() === String(password).trim()) {
        var role = roleIdx === -1 || !row[roleIdx] ? "student" : String(row[roleIdx]).trim().toLowerCase();
        if (["student", "instructor", "admin"].indexOf(role) === -1) role = "student";
        return { 
          success: true, 
          studentId: String(row[idIdx]).trim(),
          name: row[nameIdx],
          role: role
        };
      } else {
        return { success: false, message: "รหัสผ่านไม่ถูกต้อง" };
      }
    }
  }
  
  return { success: false, message: "ไม่พบรหัสนักเรียนนี้ในระบบ" };
}

// 2. GET SUBJECTS HANDLER
function handleGetSubjects(ss) {
  var sheet = ss.getSheetByName("Subjects");
  if (!sheet) return { success: false, message: "ไม่พบชีต Subjects" };
  
  var data = sheet.getDataRange().getValues();
  if (!data || data.length === 0 || !data[0]) {
    return { success: false, message: "ชีต Subjects ยังไม่มี header" };
  }
  // Columns: SubjectCode, SubjectName, Status
  var headers = data[0];
  var codeIdx = headers.indexOf("SubjectCode");
  var nameIdx = headers.indexOf("SubjectName");
  var statusIdx = headers.indexOf("Status");
  
  if (codeIdx === -1 || nameIdx === -1 || statusIdx === -1) {
    return { success: false, message: "โครงสร้างตาราง Subjects ไม่ถูกต้อง" };
  }
  
  var subjects = [];
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    if (String(row[statusIdx]).trim().toLowerCase() === "open") {
      subjects.push({
        subjectCode: row[codeIdx],
        subjectName: row[nameIdx]
      });
    }
  }
  
  return { success: true, subjects: subjects };
}

// 3. GET QUESTIONS HANDLER (Security: Excludes CorrectAnswer, Topic, Rationale)
function handleGetQuestions(ss, subjectCode) {
  if (!subjectCode) {
    return { success: false, message: "กรุณาระบุรหัสวิชา" };
  }
  
  var sheet = ss.getSheetByName("Questions");
  if (!sheet) return { success: false, message: "ไม่พบชีต Questions" };
  
  var data = sheet.getDataRange().getDisplayValues();
  if (!data || data.length === 0 || !data[0]) {
    return { success: false, message: "ชีต Questions ยังไม่มี header" };
  }
  // Columns: SubjectCode, QuestionID, QuestionText, ChoiceA, ChoiceB, ChoiceC, ChoiceD
  var headers = data[0];
  var subCodeIdx = headers.indexOf("SubjectCode");
  var idIdx = headers.indexOf("QuestionID");
  var textIdx = headers.indexOf("QuestionText");
  var choiceAIdx = headers.indexOf("ChoiceA");
  var choiceBIdx = headers.indexOf("ChoiceB");
  var choiceCIdx = headers.indexOf("ChoiceC");
  var choiceDIdx = headers.indexOf("ChoiceD");
  
  if (subCodeIdx === -1 || idIdx === -1 || textIdx === -1 || choiceAIdx === -1 || choiceBIdx === -1 || choiceCIdx === -1 || choiceDIdx === -1) {
    return { success: false, message: "โครงสร้างตาราง Questions ไม่ถูกต้อง" };
  }
  
  var questions = [];
  var seenQuestionIds = {};
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    if (String(row[subCodeIdx]).trim() === String(subjectCode).trim()) {
      var questionId = String(row[idIdx]).trim();
      if (!questionId) continue;
      if (seenQuestionIds[questionId]) {
        return { success: false, message: "พบ QuestionID ซ้ำในวิชา " + subjectCode + ": " + questionId };
      }
      seenQuestionIds[questionId] = true;
      questions.push({
        questionId: serializeSheetValue(row[idIdx]),
        questionText: serializeSheetValue(row[textIdx]),
        choices: [
          serializeSheetValue(row[choiceAIdx]),
          serializeSheetValue(row[choiceBIdx]),
          serializeSheetValue(row[choiceCIdx]),
          serializeSheetValue(row[choiceDIdx])
        ]
      });
    }
  }
  
  return { success: true, questions: questions };
}

// 4. SUBMIT & GRADE QUIZ HANDLER
function handleSubmitQuiz(ss, studentId, name, subjectCode, mode, durationSeconds, answers) {
  if (!studentId || !subjectCode || !mode || !Array.isArray(answers) || answers.length === 0 || answers.length > 100) {
    return { success: false, message: "ข้อมูลการส่งข้อสอบไม่ครบถ้วน" };
  }
  if (mode !== "Exam" && mode !== "Practice") {
    return { success: false, message: "รูปแบบการสอบไม่ถูกต้อง" };
  }
  if (String(subjectCode).trim().indexOf("SET:") === 0) {
    return disabledFeatureResponse();
  }
  var seenQuestionIds = {};
  for (var a = 0; a < answers.length; a++) {
    if (!answers[a] || !answers[a].questionId || seenQuestionIds[String(answers[a].questionId)]) {
      return { success: false, message: "รายการคำถามซ้ำหรือไม่ถูกต้อง" };
    }
    seenQuestionIds[String(answers[a].questionId)] = true;
  }
  
  var qSheet = ss.getSheetByName("Questions");
  if (!qSheet) return { success: false, message: "ไม่พบชีต Questions" };
  
  var qData = qSheet.getDataRange().getDisplayValues();
  if (!qData || qData.length === 0 || !qData[0]) {
    return { success: false, message: "ชีต Questions ยังไม่มี header" };
  }
  var qHeaders = qData[0];
  var qSubjectIdx = qHeaders.indexOf("SubjectCode");
  var qIdIdx = qHeaders.indexOf("QuestionID");
  var qTextIdx = qHeaders.indexOf("QuestionText");
  var qChoiceAIdx = qHeaders.indexOf("ChoiceA");
  var qChoiceBIdx = qHeaders.indexOf("ChoiceB");
  var qChoiceCIdx = qHeaders.indexOf("ChoiceC");
  var qChoiceDIdx = qHeaders.indexOf("ChoiceD");
  var qAnsIdx = qHeaders.indexOf("CorrectAnswer");
  var qTopicIdx = qHeaders.indexOf("Topic");
  var qRationaleIdx = qHeaders.indexOf("Rationale");
  if (qSubjectIdx === -1 || qIdIdx === -1 || qTextIdx === -1 || qChoiceAIdx === -1 || qChoiceBIdx === -1 || qChoiceCIdx === -1 || qChoiceDIdx === -1 || qAnsIdx === -1) {
    return { success: false, message: "โครงสร้างตาราง Questions ไม่ถูกต้อง" };
  }
  
  // A quiz may only be graded against rows from its subject. Without this
  // scope, duplicate IDs can overwrite the attempted question.
  var normalizedSubjectCode = String(subjectCode).trim();

  // Build a scoped map and reject duplicate IDs rather than overwriting them.
  var qMap = {};
  for (var i = 1; i < qData.length; i++) {
    var row = qData[i];
    var qId = String(row[qIdIdx]).trim();
    if (!qId) continue;
    var belongsToQuiz = String(row[qSubjectIdx]).trim() === normalizedSubjectCode;
    if (!belongsToQuiz) continue;
    if (qMap[qId]) {
      return { success: false, message: "พบ QuestionID ซ้ำในขอบเขตข้อสอบ: " + qId + " กรุณาแก้ไขในชีต Questions" };
    }
    qMap[qId] = {
      text: serializeSheetValue(row[qTextIdx]),
      choices: [serializeSheetValue(row[qChoiceAIdx]), serializeSheetValue(row[qChoiceBIdx]), serializeSheetValue(row[qChoiceCIdx]), serializeSheetValue(row[qChoiceDIdx])],
      correctAnswer: serializeSheetValue(row[qAnsIdx]).trim(),
      topic: qTopicIdx !== -1 ? row[qTopicIdx] : "ทั่วไป",
      rationale: qRationaleIdx !== -1 ? row[qRationaleIdx] : "ไม่มีคำอธิบายเพิ่มเติม"
    };
  }
  
  var score = 0;
  var totalQuestions = answers.length;
  var results = [];
  var incorrectTopics = [];

  for (var v = 0; v < answers.length; v++) {
    if (!qMap[String(answers[v].questionId).trim()]) {
      return { success: false, message: "พบรหัสข้อสอบที่ไม่มีอยู่ในคลัง" };
    }
  }
  
  for (var j = 0; j < answers.length; j++) {
    var studentAns = answers[j];
    var dbQ = qMap[studentAns.questionId];
    
    if (dbQ) {
      var isCorrect = String(studentAns.selectedAnswer).trim() === dbQ.correctAnswer;
      if (isCorrect) {
        score++;
      } else {
        if (incorrectTopics.indexOf(dbQ.topic) === -1) {
          incorrectTopics.push(dbQ.topic);
        }
      }
      
      results.push({
        questionId: studentAns.questionId,
        questionText: dbQ.text,
        choices: dbQ.choices,
        selectedAnswer: studentAns.selectedAnswer,
        correct: isCorrect,
        topic: dbQ.topic,
        rationale: dbQ.rationale
      });
    }
  }
  
  // 5. SAVE SCORE TO SHEET
  var scoreSheet = ss.getSheetByName("Scores");
  if (scoreSheet) {
    var scoreData = scoreSheet.getDataRange().getValues();
    var scoreSchema = resolveScoresSchema(scoreData && scoreData[0] ? scoreData[0] : []);
    if (!scoreSchema.valid) return { success: false, message: scoreSchema.message };
    var timestamp = new Date();
    var safeDuration = Number(durationSeconds);
    if (!isNonNegativeInteger(safeDuration)) safeDuration = 0;
    var scoreRow = buildScoreRow(scoreSchema, {
      timestamp: timestamp,
      studentId: String(studentId),
      name: name || "ไม่ระบุชื่อ",
      subjectCode: String(subjectCode),
      score: score,
      totalQuestions: totalQuestions,
      mode: mode,
      durationSeconds: safeDuration
    });
    scoreSheet.getRange(scoreSheet.getLastRow() + 1, 1, 1, scoreSchema.width).setValues([scoreRow]);
  }
  
  var passed = score >= (totalQuestions * 0.6); // 60% Passing grade
  
  // Guided Feedback Response based on Mode
  if (mode === "Exam") {
    // Exam mode: Return ONLY score and the topics of wrong questions (No exact answers or explanations)
    return {
      success: true,
      score: score,
      totalQuestions: totalQuestions,
      passed: passed,
      incorrectTopics: incorrectTopics
    };
  } else {
    // Practice mode: Return detailed results including explanations/rationales for active learning
    return {
      success: true,
      score: score,
      totalQuestions: totalQuestions,
      passed: passed,
      results: results
    };
  }
}

// 6. GET LEADERBOARD HANDLER
function handleGetLeaderboard(ss) {
  var sheet = ss.getSheetByName("Scores");
  if (!sheet) return { success: false, message: "ไม่พบชีต Scores" };
  
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) {
    return { success: true, leaderboard: [] };
  }
  
  var schema = resolveScoresSchema(data[0]);
  if (!schema.valid) return { success: false, message: schema.message };
  
  var subSheet = ss.getSheetByName("Subjects");
  var subMap = {};
  if (subSheet) {
    var subData = subSheet.getDataRange().getValues();
    for (var k = 1; k < subData.length; k++) {
      subMap[subData[k][0]] = subData[k][1];
    }
  }
  
  var records = [];
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    // Filter only Exam mode
    var mode = schema.mode >= 0 ? String(row[schema.mode] || "").trim() : "Exam";
    if (mode.toLowerCase() === "practice") continue;
    if (mode.toLowerCase() !== "exam") continue;

    var rawScore = Number(row[schema.score]);
    var rawTotal = Number(row[schema.totalQuestions]);
    var rawDuration = schema.durationSeconds >= 0 ? Number(row[schema.durationSeconds]) : 99999;
    if (!isNonNegativeInteger(rawScore) || !isNonNegativeInteger(rawTotal) || rawTotal === 0 || rawScore > rawTotal || !isNonNegativeInteger(rawDuration)) continue;
    var percent = rawScore / rawTotal;
    
    records.push({
      studentId: row[schema.studentId],
      name: row[schema.name],
      subjectCode: row[schema.subjectCode],
      subjectName: subMap[row[schema.subjectCode]] || row[schema.subjectCode],
      score: rawScore,
      totalQuestions: rawTotal,
      percentage: percent,
      timestamp: row[schema.timestamp],
      durationSeconds: rawDuration
    });
  }
  
  // Sort algorithm:
  // 1. Highest Percentage score first
  // 2. If equal, lowest DurationSeconds first
  // 3. If equal, oldest Timestamp first (first-come first-served)
  records.sort(function(a, b) {
    if (b.percentage !== a.percentage) {
      return b.percentage - a.percentage;
    }
    if (a.durationSeconds !== b.durationSeconds) {
      return a.durationSeconds - b.durationSeconds;
    }
    return new Date(a.timestamp) - new Date(b.timestamp);
  });
  
  // Take Top 10 records
  var leaderboard = [];
  var limit = Math.min(records.length, 10);
  for (var j = 0; j < limit; j++) {
    var rec = records[j];
    leaderboard.push({
      rank: j + 1,
      name: rec.name,
      subjectName: rec.subjectName,
      score: rec.score,
      totalQuestions: rec.totalQuestions,
      durationSeconds: rec.durationSeconds
    });
  }
  
  return { success: true, leaderboard: leaderboard };
}
