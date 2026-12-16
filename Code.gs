/**
 * Google Apps Script สำหรับระบบอบรมออนไลน์
 * รองรับ:
 * 1. บันทึกผลการอบรมของผู้เรียน (doPost - โครงสร้างเดิม { name, id, progress, score, status })
 * 2. ลงทะเบียนผู้เรียนและตรวจสอบการเข้าสู่ระบบ (Users sheet)
 * 3. บันทึก/ดึงการตั้งค่าวิดีโอและข้อสอบจากหน้า Admin (action: saveConfig / getConfig)
 * 4. ดึงรายชื่อผู้เรียนทั้งหมดเพื่อทำ Backup (action: getRecords)
 *
 * วิธีติดตั้ง:
 * 1. เปิด Google Sheets ที่ต้องการเก็บข้อมูล > เมนู Extensions > Apps Script
 * 2. วางโค้ดนี้ลงใน Code.gs แล้วกดบันทึก
 * 3. กด Deploy > New deployment > เลือกประเภท Web app
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 4. คัดลอก Web App URL (ลงท้ายด้วย /exec) ไปใส่ในตัวแปร GOOGLE_SCRIPT_URL ใน index.html
 */

function doPost(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const data = JSON.parse(e.postData.contents);

    // 1. ลงทะเบียนผู้เรียนใหม่
    if (data.action === "registerUser") {
      let usersSheet = ss.getSheetByName("Users");
      if (!usersSheet) {
        usersSheet = ss.insertSheet("Users");
        usersSheet.appendRow(["วันที่สมัคร", "Username", "PasswordHash", "ชื่อ-นามสกุล", "รหัสพนักงาน / หน่วยงาน", "Role"]);
      }
      const lastRow = usersSheet.getLastRow();
      if (lastRow >= 2) {
        const existingUsernames = usersSheet.getRange(2, 2, lastRow - 1, 1).getValues().flat();
        if (existingUsernames.includes(data.username)) {
          return ContentService
            .createTextOutput(JSON.stringify({ result: "error", message: "ชื่อผู้ใช้นี้ถูกใช้งานแล้ว" }))
            .setMimeType(ContentService.MimeType.JSON);
        }
      }
      usersSheet.appendRow([
        new Date(),
        data.username || "",
        data.passwordHash || "",
        data.name || "",
        data.id || "",
        "learner"
      ]);
      return ContentService
        .createTextOutput(JSON.stringify({ result: "success", action: "registerUser" }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // 2. แอดมินบันทึกการตั้งค่าวิดีโอและข้อสอบ
    if (data.action === "saveConfig") {
      let configSheet = ss.getSheetByName("Config");
      if (!configSheet) {
        configSheet = ss.insertSheet("Config");
        configSheet.appendRow(["videoUrl", "quizzesJson", "updatedAt"]);
      }
      const payloadJson = JSON.stringify({
        courseInfo: data.courseInfo || null,
        lessons: data.lessons || null,
        quizzes: data.quizzes || []
      });
      if (configSheet.getLastRow() < 2) {
        configSheet.appendRow([data.videoUrl || "", payloadJson, new Date()]);
      } else {
        configSheet.getRange(2, 1, 1, 3).setValues([
          [data.videoUrl || "", payloadJson, new Date()]
        ]);
      }
      return ContentService
        .createTextOutput(JSON.stringify({ result: "success", action: "saveConfig" }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // 2.5 บันทึกความคืบหน้ารายบุคคล (ดูค้างไว้ / บทเรียนที่ผ่านแล้ว)
    if (data.action === "saveProgress") {
      let progSheet = ss.getSheetByName("Progress");
      if (!progSheet) {
        progSheet = ss.insertSheet("Progress");
        progSheet.appendRow(["userKey", "name", "progressJson", "updatedAt"]);
      }
      const key = String(data.userKey || "").trim();
      const progJson = JSON.stringify(data.progressData || {});
      const lastRow = progSheet.getLastRow();
      let foundRow = -1;
      if (lastRow >= 2) {
        const keys = progSheet.getRange(2, 1, lastRow - 1, 1).getValues().flat();
        const idx = keys.findIndex(k => String(k) === key);
        if (idx !== -1) foundRow = idx + 2;
      }
      if (foundRow !== -1) {
        progSheet.getRange(foundRow, 1, 1, 4).setValues([[key, data.name || "", progJson, new Date()]]);
      } else {
        progSheet.appendRow([key, data.name || "", progJson, new Date()]);
      }
      return ContentService
        .createTextOutput(JSON.stringify({ result: "success", action: "saveProgress" }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // 3. ผู้เรียนส่งผลการอบรม + ออกรหัสใบประกาศ (e-Certificate)
    const sheet = ss.getSheets()[0];
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(["วัน-เวลาที่บันทึก", "ชื่อ-นามสกุล", "รหัสพนักงาน / หน่วยงาน", "ความคืบหน้า", "คะแนน", "สถานะ", "รหัสใบประกาศ"]);
    }

    const sequence = sheet.getLastRow(); // แถว 1 คือหัวตาราง -> ผู้ผ่านลำดับที่ 1, 2, 3...
    const dateCode = data.eventDateCode || "10122026";
    const certId = "UTMB-" + dateCode + "-" + String(sequence).padStart(3, "0");

    sheet.appendRow([
      new Date(),
      data.name || "",
      data.id || "",
      data.progress || "",
      data.score || "",
      data.status || "",
      certId
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ result: "success", certId: certId, sequence: sequence }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ result: "error", message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : "";
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // ตรวจสอบการเข้าสู่ระบบผู้เรียนจากชีต Users
    if (action === "loginUser") {
      const username = (e.parameter.username || "").trim();
      const passwordHash = (e.parameter.passwordHash || "").trim();
      const usersSheet = ss.getSheetByName("Users");
      if (!usersSheet || usersSheet.getLastRow() < 2) {
        return ContentService
          .createTextOutput(JSON.stringify({ result: "error", message: "ไม่พบบัญชีผู้ใช้" }))
          .setMimeType(ContentService.MimeType.JSON);
      }
      const rows = usersSheet.getRange(2, 1, usersSheet.getLastRow() - 1, 6).getValues();
      const found = rows.find(r => String(r[1]) === username && String(r[2]) === passwordHash);
      if (!found) {
        return ContentService
          .createTextOutput(JSON.stringify({ result: "error", message: "ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง" }))
          .setMimeType(ContentService.MimeType.JSON);
      }
      return ContentService
        .createTextOutput(JSON.stringify({
          result: "success",
          user: {
            username: found[1],
            name: found[3],
            id: found[4],
            role: found[5] || "learner"
          }
        }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // ดึงการตั้งค่าวิดีโอและข้อสอบ
    if (action === "getConfig") {
      const configSheet = ss.getSheetByName("Config");
      if (!configSheet || configSheet.getLastRow() < 2) {
        return ContentService
          .createTextOutput(JSON.stringify({ result: "empty" }))
          .setMimeType(ContentService.MimeType.JSON);
      }
      const row = configSheet.getRange(2, 1, 1, 3).getValues()[0];
      const parsed = row[1] ? JSON.parse(row[1]) : {};
      return ContentService
        .createTextOutput(JSON.stringify({
          result: "success",
          videoUrl: row[0] || "",
          courseInfo: parsed.courseInfo || null,
          lessons: parsed.lessons || null,
          quizzes: Array.isArray(parsed) ? parsed : (parsed.quizzes || [])
        }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // ดึงความคืบหน้ารายบุคคล (สำหรับเรียนต่อจากที่ค้างไว้ / จำบทที่ผ่านแล้ว)
    if (action === "getProgress") {
      const key = String(e.parameter.userKey || "").trim();
      const progSheet = ss.getSheetByName("Progress");
      if (!progSheet || progSheet.getLastRow() < 2) {
        return ContentService
          .createTextOutput(JSON.stringify({ result: "empty" }))
          .setMimeType(ContentService.MimeType.JSON);
      }
      const rows = progSheet.getRange(2, 1, progSheet.getLastRow() - 1, 4).getValues();
      const row = rows.find(r => String(r[0]) === key);
      if (!row) {
        return ContentService
          .createTextOutput(JSON.stringify({ result: "empty" }))
          .setMimeType(ContentService.MimeType.JSON);
      }
      return ContentService
        .createTextOutput(JSON.stringify({
          result: "success",
          progressData: row[2] ? JSON.parse(row[2]) : {}
        }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // ดึงข้อมูลผู้เรียนทั้งหมดเพื่อ Backup
    if (action === "getRecords") {
      const sheet = ss.getSheets()[0];
      const lastRow = sheet.getLastRow();
      if (lastRow < 2) {
        return ContentService
          .createTextOutput(JSON.stringify({ result: "success", records: [] }))
          .setMimeType(ContentService.MimeType.JSON);
      }
      const numCols = Math.max(6, sheet.getLastColumn());
      const rows = sheet.getRange(2, 1, lastRow - 1, numCols).getValues();
      const records = rows.map(r => ({
        timestamp: r[0] ? Utilities.formatDate(new Date(r[0]), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss") : "",
        name: r[1] || "",
        id: r[2] || "",
        progress: r[3] || "",
        score: r[4] || "",
        status: r[5] || "",
        certId: r[6] || ""
      }));
      return ContentService
        .createTextOutput(JSON.stringify({ result: "success", records: records }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    return ContentService
      .createTextOutput(JSON.stringify({ result: "ok", message: "Apps Script is running" }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ result: "error", message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
