/**
 * =========================================================================
 * Google Apps Script — Get INVOLVED! M1 Online Exercise & E-Certificate
 * ระบบแบบฝึกหัดออนไลน์และเกียรติบัตรอิเล็กทรอนิกส์ Get INVOLVED! ม.1 (TWP nex)
 * Entity: ENT-TWP | Version: v2.1.0 (2026-12-20)
 * Compliant with Antigravity WebApp Master Standard v2.2.3
 * =========================================================================
 * การติดตั้ง (4 ขั้นตอน):
 * 1. เปิด Google Sheets -> Extensions -> Apps Script -> วางโค้ดนี้ -> Save
 * 2. รันฟังก์ชัน setupAllSheets() 1 ครั้ง เพื่อสร้างชีตทั้งหมดแบบไม่ลบข้อมูลเดิม
 * 3. ตั้งรหัสครูฝั่ง Server (ทางเลือก) ด้วย setTeacherPasscodeAdmin("รหัสใหม่")
 * 4. Deploy -> New deployment -> Web app -> Execute as: Me -> Access: Anyone
 * =========================================================================
 */

const APP_CONFIG = {
  ENTITY_ID: "ENT-TWP",
  APP_VERSION: "v2.1.0",
  RELEASE_DATE: "2026-12-20",
  GRADE_LEVEL: "ม.1",
  GRADE_CODE: "M1",
  COURSE_TITLE: "Get INVOLVED! ม.1",
  TIMEZONE: "Asia/Bangkok",
  HEADER_PRIMARY: "#1E3A8A",
  HEADER_ACCENT: "#1565C0"
};

const SHEET_STUDENTS   = "Students_DB";
const SHEET_NAME_BASE  = "Name_base";
const SHEET_LOGIN_LOGS = "Login_Logs";
const SHEET_SCORES     = "Scores_Log";
const SHEET_CERTS      = "Certificates";
const SHEET_CONFIG     = "Teacher_Config";
const REQUIRED_TABS    = [SHEET_NAME_BASE, SHEET_STUDENTS, SHEET_LOGIN_LOGS, SHEET_SCORES, SHEET_CERTS, SHEET_CONFIG];

const AUTH_MAX_ATTEMPTS = 5;
const AUTH_LOCKOUT_SEC  = 300;
const TOKEN_TTL_SEC     = 3600;
const IDEMPOTENT_TTL    = 300;

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("🎓 ระบบ TWP nex " + APP_CONFIG.GRADE_LEVEL)
    .addItem("⚡ ตั้งค่าและสร้างชีตทั้งหมด (Setup Database)", "setupAllSheets")
    .addItem("🔓 ปลดล็อกการเข้าสู่ระบบครู (Reset Auth Lockout)", "resetAuthLockout")
    .addToUi();
}

function nowBangkok_() {
  return Utilities.formatDate(new Date(), APP_CONFIG.TIMEZONE, "yyyy-MM-dd HH:mm:ss");
}

function todayISO_() {
  return Utilities.formatDate(new Date(), APP_CONFIG.TIMEZONE, "yyyy-MM-dd");
}

function safeTextCell_(val) {
  const s = String(val === undefined || val === null ? "" : val).trim();
  if (!s) return "";
  if (/^[=+\-@]/.test(s) || /^0\d+$/.test(s)) return "'" + s;
  return s;
}

function jsonResponse(payload) {
  const isOk = payload.ok !== undefined
    ? Boolean(payload.ok)
    : (payload.status === "ok" || payload.status === "success");
  const out = Object.assign({
    ok: isOk,
    code: payload.code || (isOk ? "OK" : "ERR_REQUEST"),
    status: payload.status || (isOk ? "success" : "error"),
    message: payload.message || "",
    data: payload.data !== undefined ? payload.data : null,
    meta: {
      appVersion: APP_CONFIG.APP_VERSION,
      releaseDate: APP_CONFIG.RELEASE_DATE,
      entityId: APP_CONFIG.ENTITY_ID,
      gradeLevel: APP_CONFIG.GRADE_LEVEL,
      timestamp: nowBangkok_()
    }
  }, payload);
  return ContentService
    .createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

function withScriptLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    return jsonResponse({
      ok: false, status: "error", code: "ERR_LOCK_TIMEOUT",
      message: "ระบบกำลังประมวลผลคำขอจำนวนมาก กรุณาลองใหม่อีกครั้งในอีกสักครู่"
    });
  }
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function checkIdempotency_(requestId) {
  if (!requestId) return false;
  const cache = CacheService.getScriptCache();
  const key = "REQ_" + String(requestId).slice(0, 64);
  if (cache.get(key)) return true;
  cache.put(key, "1", IDEMPOTENT_TTL);
  return false;
}

/**
 * สร้างและจัดรูปแบบชีตทั้ง 6 แท็บแบบ Additive-Only (ไม่ลบข้อมูลเดิม และไม่ฝัง PII)
 */
function setupAllSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const specs = [
    {
      name: SHEET_NAME_BASE, color: APP_CONFIG.HEADER_PRIMARY,
      headers: ["รหัสนักเรียน (StudentID)", "ชื่อ-นามสกุล (FullName)", "โรงเรียน (School)", "ระดับชั้น (GradeClass)", "เลขที่ (No)", "อีเมล (Email)"]
    },
    {
      name: SHEET_STUDENTS, color: APP_CONFIG.HEADER_PRIMARY,
      headers: ["รหัสนักเรียน (StudentID)", "ชื่อ-นามสกุล (FullName)", "โรงเรียน (School)", "ระดับชั้น/ห้อง (GradeClass)", "เลขที่ (No)", "อีเมลสำหรับเข้าสู่ระบบ (Email)", "รหัสผ่าน (Password)", "สถานะบัญชี (Status)", "วันที่สร้างบัญชี (CreatedAt)", "is_deleted", "deleted_at", "deleted_by"]
    },
    {
      name: SHEET_LOGIN_LOGS, color: "#0D9488",
      headers: ["วันเวลาที่เข้าระบบ (Timestamp)", "รหัสนักเรียน (StudentID)", "อีเมล (Email)", "ชื่อ-นามสกุล (FullName)", "โรงเรียน (School)", "ระดับชั้น (GradeClass)", "ประเภทการเข้าใช้งาน (LoginType)"]
    },
    {
      name: SHEET_SCORES, color: APP_CONFIG.HEADER_ACCENT,
      headers: ["วันเวลา (Timestamp)", "รหัสการส่งงาน (SubmissionID)", "อีเมลนักเรียน (Email)", "ชื่อ-นามสกุล (FullName)", "โรงเรียน (School)", "ระดับชั้น (GradeClass)", "เลขที่ (No)", "บทเรียน (Unit)", "คะแนนที่ได้ (Score)", "คะแนนเต็ม (TotalScore)", "ร้อยละ (%)", "สถานะการทำ (Status)", "บันทึกนักเรียน (StudentNote)", "คำแนะนำจากครู (TeacherFeedback)", "วันที่ครูตรวจ (FeedbackDate)", "คำตอบ JSON (Answers)", "is_deleted", "deleted_at", "deleted_by"]
    },
    {
      name: SHEET_CERTS, color: "#047857",
      headers: ["รหัสเกียรติบัตร (CertID)", "อีเมล (Email)", "ชื่อ-นามสกุล (FullName)", "โรงเรียน (School)", "ระดับชั้น (GradeClass)", "จำนวนบทที่ผ่าน (UnitsCompleted)", "คะแนนเฉลี่ยรวม (%)", "วันที่ออกเกียรติบัตร (IssuedDate)", "สถานะการรับ (DeliveryStatus)"]
    },
    {
      name: SHEET_CONFIG, color: "#475569",
      headers: ["คีย์การตั้งค่า (ConfigKey)", "ค่า (ConfigValue)", "คำอธิบาย (Description)"]
    }
  ];

  specs.forEach(function(spec) {
    let sh = ss.getSheetByName(spec.name);
    if (!sh) {
      sh = ss.insertSheet(spec.name);
      sh.getRange(1, 1, 1, spec.headers.length).setValues([spec.headers]);
      formatHeaderRow_(sh, spec.headers.length, spec.color);
    } else {
      // Additive column check on right only (preserve schema contract)
      const lastCol = Math.max(sh.getLastColumn(), 1);
      const currentHeaders = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h) { return String(h || "").trim(); });
      if (currentHeaders.length < spec.headers.length) {
        const missing = spec.headers.slice(currentHeaders.length);
        sh.getRange(1, currentHeaders.length + 1, 1, missing.length).setValues([missing]);
        formatHeaderRow_(sh, spec.headers.length, spec.color);
      }
    }
  });

  // Ensure default Teacher_Config rows (additive only)
  const sheetCfg = ss.getSheetByName(SHEET_CONFIG);
  if (sheetCfg && sheetCfg.getLastRow() < 2) {
    const props = PropertiesService.getScriptProperties();
    if (!props.getProperty("TEACHER_PIN")) {
      props.setProperty("TEACHER_PIN", "1234");
    }
    sheetCfg.getRange(2, 1, 3, 3).setValues([
      ["ENTITY_ID", APP_CONFIG.ENTITY_ID, "รหัสหน่วยงาน (Entity Governance)"],
      ["GRADE_LEVEL", APP_CONFIG.GRADE_LEVEL, "ระดับชั้นของระบบแบบฝึกหัด"],
      ["SYSTEM_VERSION", APP_CONFIG.APP_VERSION, "เวอร์ชันระบบปัจจุบัน"]
    ]);
  }
  return ss;
}

function formatHeaderRow_(sheet, colCount, hexColor) {
  const range = sheet.getRange(1, 1, 1, colCount);
  range.setBackground(hexColor);
  range.setFontColor("#FFFFFF");
  range.setFontWeight("bold");
  range.setHorizontalAlignment("center");
  range.setVerticalAlignment("middle");
  sheet.setRowHeight(1, 36);
  sheet.setFrozenRows(1);
}

/**
 * ฟังก์ชันสำหรับผู้ดูแลระบบรีเซ็ตการล็อกรหัสผ่านครู (Brute-force lockout reset)
 */
function resetAuthLockout() {
  const cache = CacheService.getScriptCache();
  cache.remove("AUTH_FAIL_TEACHER");
  cache.remove("AUTH_LOCK_TEACHER");
  return { ok: true, message: "ปลดล็อกระบบยืนยันตัวตนครูเรียบร้อยแล้ว" };
}

/**
 * ฟังก์ชันสำหรับผู้ดูแลระบบตั้งรหัสผ่านครูใน Script Properties โดยตรง
 */
function setTeacherPasscodeAdmin(newPin) {
  const clean = String(newPin || "").trim();
  if (clean.length < 4) throw new Error("รหัสผ่านต้องมีความยาวอย่างน้อย 4 ตัวอักษร");
  PropertiesService.getScriptProperties().setProperty("TEACHER_PIN", clean);
  resetAuthLockout();
  return { ok: true, message: "อัปเดตรหัสผ่านครูใน ScriptProperties สำเร็จ" };
}

function getTeacherPinServer_(ss) {
  const props = PropertiesService.getScriptProperties();
  const propPin = props.getProperty("TEACHER_PIN");
  if (propPin && String(propPin).trim()) return String(propPin).trim();

  // Backward-compatible read from legacy Teacher_Config row if exists
  const sheetConfig = ss.getSheetByName(SHEET_CONFIG);
  if (sheetConfig && sheetConfig.getLastRow() >= 2) {
    const data = sheetConfig.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === "TEACHER_PIN" && String(data[i][1]).trim()) {
        const legacyPin = String(data[i][1]).trim();
        props.setProperty("TEACHER_PIN", legacyPin);
        return legacyPin;
      }
    }
  }
  // Initialize default only on server ScriptProperties
  props.setProperty("TEACHER_PIN", "1234");
  return "1234";
}

function verifyTeacherAuth_(ss, inputPin) {
  const cache = CacheService.getScriptCache();
  if (cache.get("AUTH_LOCK_TEACHER")) {
    return {
      ok: false, code: "ERR_AUTH_LOCKED",
      message: "กรอกรหัสผ่านผิดเกินกำหนด ระบบล็อกชั่วคราว 5 นาที (หรือรัน resetAuthLockout ใน Apps Script)"
    };
  }
  const expected = getTeacherPinServer_(ss);
  if (String(inputPin || "").trim() === expected) {
    cache.remove("AUTH_FAIL_TEACHER");
    const token = Utilities.getUuid();
    cache.put("TEACHER_TOKEN_" + token, "1", TOKEN_TTL_SEC);
    return { ok: true, code: "OK", token: token };
  }
  const fails = Number(cache.get("AUTH_FAIL_TEACHER") || 0) + 1;
  cache.put("AUTH_FAIL_TEACHER", String(fails), AUTH_LOCKOUT_SEC);
  if (fails >= AUTH_MAX_ATTEMPTS) {
    cache.put("AUTH_LOCK_TEACHER", "1", AUTH_LOCKOUT_SEC);
    return {
      ok: false, code: "ERR_AUTH_LOCKED",
      message: "กรอกรหัสผ่านผิดครบ 5 ครั้ง ระบบล็อกชั่วคราว 5 นาที เพื่อความปลอดภัย"
    };
  }
  return {
    ok: false, code: "ERR_AUTH_INVALID",
    message: "รหัสผ่านคุณครูไม่ถูกต้อง (เหลือโอกาสอีก " + (AUTH_MAX_ATTEMPTS - fails) + " ครั้ง)"
  };
}

function isValidTeacherToken_(token) {
  if (!token) return false;
  return Boolean(CacheService.getScriptCache().get("TEACHER_TOKEN_" + String(token).trim()));
}

/**
 * =========================================================================
 * GET REQUEST ROUTER (pingHealth, getStudents, getSubmissions, getLoginLogs, getCertificates)
 * =========================================================================
 */
function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    const action = params.action || "pingHealth";
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    if (action === "pingHealth" || action === "ping") {
      const missingTabs = REQUIRED_TABS.filter(function(name) { return !ss.getSheetByName(name); });
      const sheetReady = missingTabs.length === 0;
      const shStudents = ss.getSheetByName(SHEET_STUDENTS);
      const shScores = ss.getSheetByName(SHEET_SCORES);
      return jsonResponse({
        ok: true,
        status: "ok",
        code: "OK",
        message: "เชื่อมต่อกับระบบ Google Sheet TWP nex " + APP_CONFIG.GRADE_LEVEL + " สำเร็จสมบูรณ์",
        version: APP_CONFIG.APP_VERSION,
        time: nowBangkok_(),
        data: {
          status: sheetReady ? "healthy" : "needs_setup",
          entityId: APP_CONFIG.ENTITY_ID,
          gradeLevel: APP_CONFIG.GRADE_LEVEL,
          sheetReady: sheetReady,
          missingTabs: missingTabs,
          counts: {
            students: shStudents ? Math.max(0, shStudents.getLastRow() - 1) : 0,
            scores: shScores ? Math.max(0, shScores.getLastRow() - 1) : 0
          }
        }
      });
    }

    if (action === "getLoginLogs") {
      const sheetLogins = ss.getSheetByName(SHEET_LOGIN_LOGS);
      if (!sheetLogins || sheetLogins.getLastRow() < 2) {
        return jsonResponse({ ok: true, status: "success", logs: [], data: [] });
      }
      const data = sheetLogins.getDataRange().getValues();
      const logs = [];
      for (let i = 1; i < data.length; i++) {
        const r = data[i];
        logs.push({
          timestamp: r[0], studentId: r[1], email: r[2],
          studentName: r[3], school: r[4], gradeClass: r[5], loginType: r[6]
        });
      }
      logs.reverse();
      return jsonResponse({ ok: true, status: "success", logs: logs, data: logs });
    }

    if (action === "getSubmissions") {
      const sheetScores = ss.getSheetByName(SHEET_SCORES);
      if (!sheetScores || sheetScores.getLastRow() < 2) {
        return jsonResponse({ ok: true, status: "success", submissions: [], data: [] });
      }
      const data = sheetScores.getDataRange().getValues();
      const submissions = [];
      for (let i = 1; i < data.length; i++) {
        const r = data[i];
        if (String(r[16] || "").toLowerCase() === "true") continue; // soft-deleted
        submissions.push({
          timestamp: r[0], submissionId: r[1], email: r[2], studentName: r[3],
          school: r[4], gradeClass: r[5], studentNo: r[6], unit: r[7],
          score: r[8], totalScore: r[9], percentage: r[10], status: r[11],
          studentNote: r[12], teacherFeedback: r[13], teacherFeedbackDate: r[14]
        });
      }
      submissions.reverse();
      return jsonResponse({ ok: true, status: "success", submissions: submissions, data: submissions });
    }

    if (action === "getStudents") {
      const studentsMap = {};
      const nbList = getStudentsFromNameBase_(ss);
      nbList.forEach(function(s) {
        if (s.email) studentsMap[s.email.toLowerCase()] = Object.assign({}, s, { source: "Name_base" });
      });

      const sheetStudents = ss.getSheetByName(SHEET_STUDENTS);
      if (sheetStudents && sheetStudents.getLastRow() >= 2) {
        const data = sheetStudents.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
          const r = data[i];
          if (String(r[9] || "").toLowerCase() === "true") continue; // soft-deleted
          const email = String(r[5] || "").trim().toLowerCase();
          const obj = {
            studentId: r[0], name: r[1], school: r[2], gradeClass: r[3],
            studentNo: r[4], email: r[5], status: r[7] || "Active",
            createdAt: r[8], source: "Students_DB"
          };
          if (email) {
            studentsMap[email] = obj;
          } else if (r[1]) {
            studentsMap["row_" + i] = obj;
          }
        }
      }
      const students = Object.keys(studentsMap).map(function(k) { return studentsMap[k]; });
      return jsonResponse({ ok: true, status: "success", students: students, data: students });
    }

    if (action === "getCertificates") {
      const sheetCerts = ss.getSheetByName(SHEET_CERTS);
      if (!sheetCerts || sheetCerts.getLastRow() < 2) {
        return jsonResponse({ ok: true, status: "success", certificates: [], data: [] });
      }
      const data = sheetCerts.getDataRange().getValues();
      const certs = [];
      for (let i = 1; i < data.length; i++) {
        const r = data[i];
        certs.push({
          certId: r[0], email: r[1], studentName: r[2], school: r[3],
          gradeClass: r[4], unitsCompleted: r[5], avgPercentage: r[6],
          issuedDate: r[7], emailStatus: r[8]
        });
      }
      certs.reverse();
      return jsonResponse({ ok: true, status: "success", certificates: certs, data: certs });
    }

    if (action === "checkStudentProgress") {
      const email = String(params.email || "").trim().toLowerCase();
      if (!email) return jsonResponse({ ok: false, status: "error", code: "ERR_VALIDATION", message: "ต้องระบุ email" });
      const progress = getStudentUnitProgress_(ss, email);
      return jsonResponse({ ok: true, status: "success", progress: progress, data: progress });
    }

    if (action === "lookupStudentByEmail") {
      const email = String(params.email || "").trim().toLowerCase();
      if (!email) return jsonResponse({ ok: false, status: "error", code: "ERR_VALIDATION", message: "ต้องระบุ email" });
      const found = findStudentByEmail_(ss, email);
      return jsonResponse({
        ok: true, status: "success",
        found: Boolean(found),
        student: found ? {
          studentId: found.studentId, name: found.name, school: found.school,
          gradeClass: found.gradeClass, studentNo: found.studentNo, email: found.email,
          hasPassword: Boolean(found.hasPassword)
        } : null
      });
    }

    return jsonResponse({ ok: false, status: "error", code: "ERR_UNKNOWN_ACTION", message: "ไม่รู้จัก action: " + action });
  } catch (error) {
    return jsonResponse({ ok: false, status: "error", code: "ERR_SERVER", message: error.toString() });
  }
}

/**
 * =========================================================================
 * POST REQUEST ROUTER (All writes protected by LockService + Validation)
 * =========================================================================
 */
function doPost(e) {
  try {
    const payload = (e && e.postData && e.postData.contents)
      ? JSON.parse(e.postData.contents)
      : ((e && e.parameter) || {});
    const action = payload.action || "submitScore";
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    if (action === "pingHealth" || action === "ping") {
      return doGet({ parameter: { action: "pingHealth" } });
    }

    // Teacher Auth (Server-Side Passcode + Brute-force Lockout)
    if (action === "teacherLogin" || action === "verifyPasscode") {
      const authRes = verifyTeacherAuth_(ss, payload.pin || payload.passcode);
      if (authRes.ok) {
        return jsonResponse({
          ok: true, status: "success", code: "OK",
          token: authRes.token, message: "เข้าสู่ระบบคุณครูสำเร็จ"
        });
      }
      return jsonResponse({ ok: false, status: "error", code: authRes.code, message: authRes.message });
    }

    if (action === "logout") {
      if (payload.token) CacheService.getScriptCache().remove("TEACHER_TOKEN_" + String(payload.token).trim());
      return jsonResponse({ ok: true, status: "success", message: "ออกจากระบบเรียบร้อยแล้ว" });
    }

    if (action === "updateTeacherPin") {
      return withScriptLock_(function() {
        const oldPin = String(payload.oldPin || "").trim();
        const newPin = String(payload.newPin || "").trim();
        const tokenValid = isValidTeacherToken_(payload.token);
        const currentPin = getTeacherPinServer_(ss);
        if (!tokenValid && oldPin !== currentPin) {
          return jsonResponse({ ok: false, status: "error", code: "ERR_AUTH_INVALID", message: "รหัสผ่านเดิมไม่ถูกต้องหรือเซสชันหมดอายุ" });
        }
        if (newPin.length < 4) {
          return jsonResponse({ ok: false, status: "error", code: "ERR_VALIDATION", message: "รหัสผ่านใหม่ต้องยาวอย่างน้อย 4 ตัวอักษร" });
        }
        PropertiesService.getScriptProperties().setProperty("TEACHER_PIN", newPin);
        resetAuthLockout();
        return jsonResponse({ ok: true, status: "success", message: "เปลี่ยนรหัสผ่านคุณครูฝั่ง Server สำเร็จแล้ว" });
      });
    }

    // Ensure required sheets exist BEFORE acquiring short lock
    if (!ss.getSheetByName(SHEET_STUDENTS) || !ss.getSheetByName(SHEET_SCORES)) {
      setupAllSheets();
    }

    if (action === "studentLogin") {
      const email = String(payload.email || "").trim().toLowerCase();
      const password = String(payload.password || "").trim();
      if (!email || !password) {
        return jsonResponse({ ok: false, status: "error", code: "ERR_VALIDATION", message: "กรุณาระบุอีเมลและรหัสผ่านให้ครบถ้วน" });
      }
      return withScriptLock_(function() {
        const sheetStudents = ss.getSheetByName(SHEET_STUDENTS);
        const data = sheetStudents.getDataRange().getValues();
        let matched = null;
        for (let i = 1; i < data.length; i++) {
          const r = data[i];
          if (String(r[9] || "").toLowerCase() === "true") continue;
          if (String(r[5] || "").trim().toLowerCase() === email) {
            const st = String(r[7] || "Active").trim().toLowerCase();
            if (st === "suspended" || st === "ระงับ") {
              return jsonResponse({ ok: false, status: "error", code: "ERR_SUSPENDED", message: "บัญชีนี้ถูกระงับการใช้งาน กรุณาติดต่อคุณครูผู้สอน" });
            }
            let storedPw = String(r[6] || "").trim();
            let firstTime = false;
            if (!storedPw) {
              sheetStudents.getRange(i + 1, 7).setValue(safeTextCell_(password));
              storedPw = password;
              firstTime = true;
            }
            if (storedPw === password) {
              matched = {
                studentId: r[0], name: r[1], school: r[2],
                gradeClass: r[3], studentNo: r[4], email: r[5]
              };
              recordLoginLog_(ss, matched, firstTime ? "เข้าสู่ระบบครั้งแรก (ตั้งรหัสผ่าน)" : "เข้าสู่ระบบปกติ");
              break;
            }
          }
        }
        if (!matched) {
          const nb = getStudentsFromNameBase_(ss).find(function(s) { return s.email && s.email.toLowerCase() === email; });
          if (nb) {
            const newId = nb.studentId || ("STD-" + Utilities.formatDate(new Date(), APP_CONFIG.TIMEZONE, "yyMM") + "-" + Math.floor(100 + Math.random() * 900));
            const row = [safeTextCell_(newId), safeTextCell_(nb.name), safeTextCell_(nb.school), safeTextCell_(nb.gradeClass || APP_CONFIG.GRADE_LEVEL), safeTextCell_(nb.studentNo || "-"), email, safeTextCell_(password), "Active", nowBangkok_(), false, "", ""];
            sheetStudents.getRange(sheetStudents.getLastRow() + 1, 1, 1, row.length).setValues([row]);
            matched = { studentId: newId, name: nb.name, school: nb.school, gradeClass: nb.gradeClass || APP_CONFIG.GRADE_LEVEL, studentNo: nb.studentNo || "-", email: email };
            recordLoginLog_(ss, matched, "เข้าสู่ระบบครั้งแรก (ซิงค์จาก Name_base)");
          }
        }
        if (!matched) {
          return jsonResponse({ ok: false, status: "error", code: "ERR_AUTH_INVALID", message: "อีเมลหรือรหัสผ่านไม่ถูกต้อง หรือยังไม่มีรายชื่อในฐานข้อมูล" });
        }
        const progress = getStudentUnitProgress_(ss, email);
        return jsonResponse({ ok: true, status: "success", message: "เข้าสู่ระบบสำเร็จ", student: matched, progress: progress });
      });
    }

    if (action === "recordLoginLog" || action === "logAccess") {
      return withScriptLock_(function() {
        recordLoginLog_(ss, payload.student || {}, payload.loginType || "เข้าสู่ระบบ");
        return jsonResponse({ ok: true, status: "success", message: "บันทึกประวัติการเข้าระบบเรียบร้อยแล้ว", timestamp: nowBangkok_() });
      });
    }

    if (action === "studentRegister") {
      const email = String(payload.email || "").trim().toLowerCase();
      const password = String(payload.password || "").trim();
      const name = String(payload.name || "").trim();
      const school = String(payload.school || "").trim();
      const gradeClass = String(payload.gradeClass || APP_CONFIG.GRADE_LEVEL).trim();
      const studentNo = String(payload.studentNo || "").trim();
      if (!email || !password || !name) {
        return jsonResponse({ ok: false, status: "error", code: "ERR_VALIDATION", message: "กรุณากรอกข้อมูลสำคัญ (อีเมล, รหัสผ่าน, ชื่อ-สกุล) ให้ครบถ้วน" });
      }
      if (checkIdempotency_(payload.requestId)) {
        return jsonResponse({ ok: true, status: "success", code: "OK_DUPLICATE_IGNORED", message: "คำขอนี้ถูกบันทึกไปแล้ว" });
      }
      return withScriptLock_(function() {
        const sh = ss.getSheetByName(SHEET_STUDENTS);
        const data = sh.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
          if (String(data[i][9] || "").toLowerCase() === "true") continue;
          if (String(data[i][5] || "").trim().toLowerCase() === email) {
            return jsonResponse({ ok: false, status: "error", code: "ERR_DUPLICATE", message: "อีเมลนี้ลงทะเบียนในระบบแล้ว กรุณาเข้าสู่ระบบด้วยรหัสผ่าน" });
          }
        }
        const studentId = "STD-" + Utilities.formatDate(new Date(), APP_CONFIG.TIMEZONE, "yyMM") + "-" + Math.floor(100 + Math.random() * 900);
        const row = [studentId, safeTextCell_(name), safeTextCell_(school), safeTextCell_(gradeClass), safeTextCell_(studentNo), email, safeTextCell_(password), "Active", nowBangkok_(), false, "", ""];
        sh.getRange(sh.getLastRow() + 1, 1, 1, row.length).setValues([row]);
        return jsonResponse({
          ok: true, status: "success", message: "ลงทะเบียนนักเรียนสำเร็จ",
          student: { studentId: studentId, name: name, school: school, gradeClass: gradeClass, studentNo: studentNo, email: email }
        });
      });
    }

    if (action === "batchImportStudents") {
      if (!isValidTeacherToken_(payload.token) && String(payload.pin || "") !== getTeacherPinServer_(ss)) {
        return jsonResponse({ ok: false, status: "error", code: "ERR_UNAUTHORIZED", message: "กรุณายืนยันสิทธิ์คุณครูก่อนนำเข้ารายชื่อ" });
      }
      const students = Array.isArray(payload.students) ? payload.students : [];
      if (students.length === 0) {
        return jsonResponse({ ok: false, status: "error", code: "ERR_VALIDATION", message: "ไม่พบข้อมูลรายชื่อนักเรียนในคำขอ" });
      }
      return withScriptLock_(function() {
        const sh = ss.getSheetByName(SHEET_STUDENTS);
        const data = sh.getDataRange().getValues();
        const emailRowMap = {};
        const idRowMap = {};
        for (let i = 1; i < data.length; i++) {
          const rEmail = String(data[i][5] || "").trim().toLowerCase();
          const rId = String(data[i][0] || "").trim();
          if (rEmail) emailRowMap[rEmail] = i;
          if (rId) idRowMap[rId] = i;
        }
        const nowStr = nowBangkok_();
        const rowsToAppend = [];
        let updatedCount = 0;
        students.forEach(function(s) {
          const sid = String(s.studentId || ("STD-" + Math.floor(1000 + Math.random() * 9000))).trim();
          const name = safeTextCell_(s.name || "");
          const school = safeTextCell_((s.school || "") + (s.province ? (" (" + s.province + ")") : ""));
          const gradeClass = safeTextCell_(s.gradeClass || APP_CONFIG.GRADE_LEVEL);
          const studentNo = safeTextCell_(s.studentNo || "");
          const email = String(s.email || "").trim().toLowerCase();
          const pw = safeTextCell_(s.password || "");
          const status = safeTextCell_(s.status || "Active");
          const createdAt = s.createdAt || nowStr;

          const existingIdx = (email && emailRowMap[email] !== undefined) ? emailRowMap[email] : idRowMap[sid];
          if (existingIdx !== undefined) {
            const keepPw = pw || String(data[existingIdx][6] || "");
            data[existingIdx] = [sid, name, school, gradeClass, studentNo, email, keepPw, status, createdAt, false, "", ""];
            updatedCount++;
          } else {
            rowsToAppend.push([sid, name, school, gradeClass, studentNo, email, pw, status, createdAt, false, "", ""]);
          }
        });
        if (updatedCount > 0 && data.length > 1) {
          const padded = data.slice(1).map(function(r) {
            const copy = r.slice(0, 12);
            while (copy.length < 12) copy.push("");
            return copy;
          });
          sh.getRange(2, 1, padded.length, 12).setValues(padded);
        }
        if (rowsToAppend.length > 0) {
          sh.getRange(sh.getLastRow() + 1, 1, rowsToAppend.length, 12).setValues(rowsToAppend);
        }
        return jsonResponse({
          ok: true, status: "success",
          message: "นำเข้ารายชื่อนักเรียนสำเร็จ (เพิ่มใหม่ " + rowsToAppend.length + " คน, อัปเดต " + updatedCount + " คน)",
          insertedCount: rowsToAppend.length, updatedCount: updatedCount
        });
      });
    }

    if (action === "submitScore") {
      if (checkIdempotency_(payload.requestId)) {
        return jsonResponse({ ok: true, status: "success", code: "OK_DUPLICATE_IGNORED", message: "บันทึกคะแนนนี้เรียบร้อยแล้ว (ป้องกันส่งซ้ำ)" });
      }
      const score = Number(payload.score);
      const totalScore = Number(payload.totalScore);
      if (isNaN(score) || isNaN(totalScore) || score < 0 || totalScore <= 0 || score > totalScore) {
        return jsonResponse({ ok: false, status: "error", code: "ERR_VALIDATION", message: "ค่าคะแนนไม่ถูกต้อง" });
      }
      return withScriptLock_(function() {
        const sh = ss.getSheetByName(SHEET_SCORES);
        const ts = nowBangkok_();
        const subId = String(payload.submissionId || ("SUB-" + Utilities.formatDate(new Date(), APP_CONFIG.TIMEZONE, "yyyyMMdd-HHmmss") + "-" + Math.floor(1000 + Math.random() * 9000)));
        const email = String(payload.email || payload.studentEmail || "").trim().toLowerCase();
        const pct = ((score / totalScore) * 100).toFixed(1) + "%";
        const status = payload.isEarlyExit ? "เลิกทำก่อน" : "ทำครบ 100%";
        const answersJson = typeof payload.answers === "object" ? JSON.stringify(payload.answers) : String(payload.answers || "");
        const rowData = [
          ts, subId, email, safeTextCell_(payload.studentName), safeTextCell_(payload.school),
          safeTextCell_(payload.gradeClass || APP_CONFIG.GRADE_LEVEL), safeTextCell_(payload.studentNo),
          safeTextCell_(payload.unit), score, totalScore, pct, status,
          safeTextCell_(payload.studentNote), safeTextCell_(payload.teacherFeedback),
          safeTextCell_(payload.teacherFeedbackDate), answersJson, false, "", ""
        ];

        const data = sh.getDataRange().getValues();
        let existingRow = -1;
        for (let i = 1; i < data.length; i++) {
          if (String(data[i][1]) === subId) { existingRow = i + 1; break; }
        }
        if (existingRow > 0) {
          sh.getRange(existingRow, 1, 1, rowData.length).setValues([rowData]);
        } else {
          sh.getRange(sh.getLastRow() + 1, 1, 1, rowData.length).setValues([rowData]);
        }

        let certData = null;
        if (email) {
          certData = checkAndIssueCertificate_(ss, email, payload.studentName || "", payload.school || "", payload.gradeClass || APP_CONFIG.GRADE_LEVEL);
        }
        return jsonResponse({
          ok: true, status: "success", message: "บันทึกผลคะแนนเรียบร้อยแล้ว",
          submissionId: subId, timestamp: ts, certificate: certData
        });
      });
    }

    if (action === "updateTeacherFeedback") {
      if (!isValidTeacherToken_(payload.token) && String(payload.pin || "") !== getTeacherPinServer_(ss)) {
        return jsonResponse({ ok: false, status: "error", code: "ERR_UNAUTHORIZED", message: "กรุณายืนยันสิทธิ์คุณครูก่อนบันทึกคำแนะนำ" });
      }
      return withScriptLock_(function() {
        const sh = ss.getSheetByName(SHEET_SCORES);
        if (!sh) return jsonResponse({ ok: false, status: "error", message: "ไม่พบชีต Scores_Log" });
        const subId = String(payload.submissionId || "").trim();
        const data = sh.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
          if (String(data[i][1]) === subId) {
            sh.getRange(i + 1, 14, 1, 2).setValues([[safeTextCell_(payload.feedback), nowBangkok_()]]);
            return jsonResponse({ ok: true, status: "success", message: "บันทึกคำแนะนำจากครูสำเร็จแล้ว" });
          }
        }
        return jsonResponse({ ok: false, status: "error", code: "ERR_NOT_FOUND", message: "ไม่พบรหัสการส่งงานนี้ในระบบ" });
      });
    }

    if (action === "sendCertificateEmail") {
      return withScriptLock_(function() {
        const sh = ss.getSheetByName(SHEET_CERTS);
        const certId = String(payload.certId || "").trim();
        const email = String(payload.email || "").trim().toLowerCase();
        if (sh && sh.getLastRow() >= 2) {
          const data = sh.getDataRange().getValues();
          for (let i = 1; i < data.length; i++) {
            if (String(data[i][0]).trim() === certId || String(data[i][1]).trim().toLowerCase() === email) {
              sh.getRange(i + 1, 9).setValue("ออกเกียรติบัตรแล้ว (" + nowBangkok_() + ")");
              break;
            }
          }
        }
        return jsonResponse({ ok: true, status: "success", message: "อัปเดตสถานะเกียรติบัตรเรียบร้อยแล้ว (นักเรียนดาวน์โหลด HD PNG จากหน้าเว็บได้ทันที)" });
      });
    }

    return jsonResponse({ ok: false, status: "error", code: "ERR_UNKNOWN_ACTION", message: "ไม่รู้จัก action: " + action });
  } catch (error) {
    return jsonResponse({ ok: false, status: "error", code: "ERR_SERVER", message: error.toString() });
  }
}

function getStudentUnitProgress_(ss, email) {
  const sh = ss.getSheetByName(SHEET_SCORES);
  const completed = { unit5: false, unit6: false, unit7: false, unit8: false };
  const scoresByUnit = {};
  if (sh && sh.getLastRow() >= 2) {
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      const r = data[i];
      if (String(r[16] || "").toLowerCase() === "true") continue;
      if (String(r[2] || "").trim().toLowerCase() === email) {
        const unitStr = String(r[7] || "").toLowerCase();
        const statusStr = String(r[11] || "");
        const pct = parseFloat(String(r[10] || "0").replace("%", "")) || 0;
        if (!statusStr.includes("เลิกทำก่อน") && !unitStr.includes("ทำเฉพาะ")) {
          ["unit5", "unit6", "unit7", "unit8"].forEach(function(k, idx) {
            const num = String(idx + 5);
            if (unitStr.includes("unit " + num) || unitStr.includes("บทที่ " + num)) {
              completed[k] = true;
              scoresByUnit[k] = Math.max(scoresByUnit[k] || 0, pct);
            }
          });
        }
      }
    }
  }
  const doneCount = Object.keys(completed).filter(function(k) { return completed[k]; }).length;
  const vals = Object.keys(scoresByUnit).map(function(k) { return scoresByUnit[k]; });
  const avg = vals.length > 0 ? (vals.reduce(function(a, b) { return a + b; }, 0) / vals.length).toFixed(1) : "0.0";
  return {
    completedUnits: completed,
    completedCount: doneCount,
    isAllCompleted: doneCount === 4,
    averagePercentage: avg
  };
}

function checkAndIssueCertificate_(ss, email, studentName, school, gradeClass) {
  const progress = getStudentUnitProgress_(ss, email);
  if (!progress.isAllCompleted) return null;
  const sh = ss.getSheetByName(SHEET_CERTS);
  if (!sh) return null;

  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][1] || "").trim().toLowerCase() === email) {
      return {
        certId: data[i][0], email: email, studentName: data[i][2],
        school: data[i][3], gradeClass: data[i][4],
        avgPercentage: data[i][6], issuedDate: data[i][7], isNew: false
      };
    }
  }
  const certId = "TWP-GI-" + APP_CONFIG.GRADE_CODE + "-" + Utilities.formatDate(new Date(), APP_CONFIG.TIMEZONE, "yyyyMMdd") + "-" + Math.floor(1000 + Math.random() * 9000);
  const issuedDate = todayISO_();
  sh.getRange(sh.getLastRow() + 1, 1, 1, 9).setValues([[
    certId, email, safeTextCell_(studentName), safeTextCell_(school),
    safeTextCell_(gradeClass), "4 / 4 Units (Unit 5-8)",
    progress.averagePercentage + "%", issuedDate, "พร้อมดาวน์โหลด HD PNG"
  ]]);
  return {
    certId: certId, email: email, studentName: studentName, school: school,
    gradeClass: gradeClass, avgPercentage: progress.averagePercentage + "%",
    issuedDate: issuedDate, isNew: true
  };
}

function getStudentsFromNameBase_(ss) {
  const sh = ss.getSheetByName(SHEET_NAME_BASE);
  if (!sh || sh.getLastRow() < 2) return [];
  const data = sh.getDataRange().getValues();
  const headers = data[0].map(function(h) { return String(h || "").trim().toLowerCase(); });
  const findCol = function(keys, fallback) {
    const idx = headers.findIndex(function(h) { return keys.some(function(k) { return h.indexOf(k) !== -1; }); });
    return idx !== -1 ? idx : fallback;
  };
  const colId     = findCol(["studentid", "รหัส", "id"], 0);
  const colName   = findCol(["fullname", "name", "ชื่อ"], 1);
  const colSchool = findCol(["school", "โรงเรียน"], 2);
  const colGrade  = findCol(["grade", "class", "ระดับชั้น", "ชั้น"], 3);
  const colNo     = findCol(["no", "เลขที่"], 4);
  const colEmail  = findCol(["email", "อีเมล", "mail"], 5);

  const out = [];
  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    const email = String(r[colEmail] || "").trim().toLowerCase();
    const name = String(r[colName] || "").trim();
    if (!email && !name) continue;
    out.push({
      studentId: String(r[colId] || ("NB-" + i)).trim(),
      name: name,
      school: String(r[colSchool] || "").trim(),
      gradeClass: String(r[colGrade] || APP_CONFIG.GRADE_LEVEL).trim(),
      studentNo: String(r[colNo] || "-").trim(),
      email: email,
      status: "Active"
    });
  }
  return out;
}

function findStudentByEmail_(ss, email) {
  const sh = ss.getSheetByName(SHEET_STUDENTS);
  if (sh && sh.getLastRow() >= 2) {
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      const r = data[i];
      if (String(r[9] || "").toLowerCase() === "true") continue;
      if (String(r[5] || "").trim().toLowerCase() === email) {
        return {
          studentId: r[0], name: r[1], school: r[2], gradeClass: r[3],
          studentNo: r[4], email: r[5], hasPassword: Boolean(String(r[6] || "").trim())
        };
      }
    }
  }
  const nb = getStudentsFromNameBase_(ss).find(function(s) { return s.email === email; });
  return nb ? Object.assign({}, nb, { hasPassword: false }) : null;
}

function recordLoginLog_(ss, student, loginType) {
  const sh = ss.getSheetByName(SHEET_LOGIN_LOGS);
  if (!sh) return;
  const row = [
    nowBangkok_(),
    safeTextCell_(student.studentId || "-"),
    String(student.email || "-").trim().toLowerCase(),
    safeTextCell_(student.name || "(นักเรียน)"),
    safeTextCell_(student.school || "-"),
    safeTextCell_(student.gradeClass || APP_CONFIG.GRADE_LEVEL),
    safeTextCell_(loginType || "เข้าสู่ระบบ")
  ];
  sh.getRange(sh.getLastRow() + 1, 1, 1, row.length).setValues([row]);
}
