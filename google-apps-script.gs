/**
 * OR Workload Forms — Google Sheets Cloud Sync API (Google Apps Script)
 * รองรับการบันทึก เรียกดูย้อนหลัง ค้นหา และสรุปเคสผ่าตัด/รายชื่อทีม จากทุกเครื่อง ฟรี 100%
 *
 * วิธีติดตั้ง (ทำครั้งเดียว ใช้ได้ทุกเครื่อง):
 * 1. สร้างไฟล์ Google Sheets ใหม่ในบัญชี Google ของหน่วยงาน (ตั้งไฟล์เป็นส่วนตัว Private)
 * 2. ไปที่เมนู ส่วนขยาย (Extensions) -> Apps Script
 * 3. ลบโค้ดเดิมทั้งหมด แล้ววางโค้ดไฟล์นี้ลงไป กดบันทึก (Ctrl+S)
 * 4. ตั้งรหัสลับ (API_KEY):
 *    - กดไอคอนฟันเฟือง "การตั้งค่าโปรเจกต์" (Project Settings) ด้านซ้าย
 *    - เลื่อนลงไปที่ "คุณสมบัติสคริปต์" (Script Properties) -> กด "เพิ่มคุณสมบัติสคริปต์"
 *    - ช่อง "คุณสมบัติ" (Property): API_KEY
 *    - ช่อง "ค่า" (Value): ตั้งรหัสลับของหน่วยงาน (เช่น รหัส 8+ ตัวอักษรที่รู้เฉพาะในหน่วยงาน)
 *    - กดบันทึกคุณสมบัติสคริปต์
 * 5. กดปุ่ม "ทำให้ใช้งานได้" (Deploy) มุมขวาบน -> "การทำให้ใช้งานได้รายการใหม่" (New deployment)
 *    - เลือกประเภท (ไอคอนฟันเฟือง): "เว็บแอป" (Web app)
 *    - ดำเนินการในฐานะ (Execute as): "ฉัน" (Me)
 *    - ผู้ที่มีสิทธิ์เข้าถึง (Who has access): "ทุกคน" (Anyone)
 *      (ปลอดภัยเพราะต้องส่งรหัส API_KEY ทุกคำขอ และตัวไฟล์ Google Sheet ยังเป็นส่วนตัว)
 *    - กด "ทำให้ใช้งานได้" -> อนุญาตสิทธิ์ (Authorize access)
 *    - คัดลอก "URL ของเว็บแอป" (ลงท้ายด้วย /exec) ไปวางในหน้าเว็บปุ่ม "☁ ประวัติ/คลาวด์ -> ⚙ ตั้งค่า"
 */

const SHEET_SUMMARY = "สรุปเวร_WorkLoad";
const SHEET_CASES = "รายชื่อเคสผ่าตัด";
const SHEET_RECORDS = "Records_JSON";
const TZ = "Asia/Bangkok";

const HEADERS_SUMMARY = [
  "รหัสใบ", "ฟอร์ม", "วันที่", "เดือน", "พ.ศ.", "เวร", "ทีม",
  "รายชื่อทีม", "เคสเล็ก", "เคสใหญ่", "รวมเคส", "สรุปค่าตอบแทน", "อัปเดตล่าสุด"
];
const HEADERS_CASES = [
  "รหัสใบ", "ฟอร์ม", "วันที่", "เดือน", "พ.ศ.", "เวร", "ทีม", "ลำดับ",
  "ชื่อ-สกุลผู้ป่วย", "HN", "AN", "Diag", "Operation", "เวลาเริ่ม", "เวลาสิ้นสุด",
  "ประเภทเคส", "รายชื่อทีมผ่าตัด", "อัปเดตล่าสุด"
];
const HEADERS_RECORDS = [
  "id", "formType", "formName", "dateText", "year", "month", "day", "shift",
  "label", "smallCount", "bigCount", "totalCases", "staffSummary",
  "searchIndex", "updatedAt", "payloadJson"
];

function doGet() {
  return jsonOut_({
    ok: true,
    service: "OR Workload Forms Cloud Sync API",
    message: "API พร้อมใช้งาน — กรุณาเชื่อมต่อผ่านหน้าเว็บโปรแกรมแบบฟอร์มห้องผ่าตัด"
  });
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "";
    if (!raw) return jsonOut_({ ok: false, error: "ไม่พบข้อมูลคำขอ (empty body)" });

    let req;
    try {
      req = JSON.parse(raw);
    } catch (err) {
      return jsonOut_({ ok: false, error: "รูปแบบ JSON ไม่ถูกต้อง" });
    }

    const expectedKey = (PropertiesService.getScriptProperties().getProperty("API_KEY") || "").trim();
    if (!expectedKey) {
      return jsonOut_({
        ok: false,
        error: "ยังไม่ได้ตั้งค่า API_KEY ใน Apps Script (ไปที่ Project Settings -> Script Properties -> เพิ่ม API_KEY)"
      });
    }
    const providedKey = String(req.key || "").trim();
    if (!providedKey || providedKey !== expectedKey) {
      return jsonOut_({ ok: false, error: "รหัสลับเชื่อมต่อ (API_KEY) ไม่ถูกต้อง" });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const action = String(req.action || "").trim();

    if (action === "ping") {
      const sheets = ensureSheets_(ss);
      const count = Math.max(0, sheets.records.getLastRow() - 1);
      return jsonOut_({
        ok: true,
        sheetName: ss.getName(),
        recordCount: count,
        message: "เชื่อมต่อ Google Sheets สำเร็จ"
      });
    }

    if (action === "list") {
      const sheets = ensureSheets_(ss);
      return jsonOut_(handleList_(sheets.records, req));
    }

    if (action === "get") {
      const sheets = ensureSheets_(ss);
      return jsonOut_(handleGet_(sheets.records, req));
    }

    if (action === "save") {
      const lock = LockService.getScriptLock();
      lock.waitLock(15000);
      try {
        const sheets = ensureSheets_(ss);
        return jsonOut_(handleSave_(sheets, req));
      } finally {
        lock.releaseLock();
      }
    }

    if (action === "delete") {
      const lock = LockService.getScriptLock();
      lock.waitLock(15000);
      try {
        const sheets = ensureSheets_(ss);
        return jsonOut_(handleDelete_(sheets, req));
      } finally {
        lock.releaseLock();
      }
    }

    return jsonOut_({ ok: false, error: "ไม่รู้จักคำสั่ง: " + action });
  } catch (err) {
    return jsonOut_({ ok: false, error: err && err.message ? err.message : String(err) });
  }
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function formatThaiNow_(ms) {
  return Utilities.formatDate(new Date(ms), TZ, "dd/MM/yyyy HH:mm:ss");
}

function ensureSheet_(ss, name, headers, textCols) {
  let sh = ss.getSheetByName(name);
  let created = false;
  if (!sh) {
    sh = ss.insertSheet(name);
    created = true;
  }
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.getRange(1, 1, 1, headers.length)
      .setFontWeight("bold")
      .setBackground("#1e3a8a")
      .setFontColor("#ffffff")
      .setHorizontalAlignment("center");
    sh.setFrozenRows(1);
    if (textCols && textCols.length) {
      textCols.forEach(function (colIdx) {
        sh.getRange(2, colIdx, Math.max(1, sh.getMaxRows() - 1), 1).setNumberFormat("@");
      });
    }
    if (created) {
      try { sh.autoResizeColumns(1, Math.min(headers.length, 14)); } catch (e) {}
    }
  }
  return sh;
}

function ensureSheets_(ss) {
  const summary = ensureSheet_(ss, SHEET_SUMMARY, HEADERS_SUMMARY, [1, 3, 5, 13]);
  const cases = ensureSheet_(ss, SHEET_CASES, HEADERS_CASES, [1, 3, 5, 10, 11, 14, 15, 18]);
  const records = ensureSheet_(ss, SHEET_RECORDS, HEADERS_RECORDS, [1, 4, 5, 7, 15, 16]);
  return { summary: summary, cases: cases, records: records };
}

function findRowById_(sheet, id) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) return i + 2;
  }
  return -1;
}

function deleteRowsById_(sheet, id) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  let deleted = 0;
  for (let i = ids.length - 1; i >= 0; i--) {
    if (String(ids[i][0]) === String(id)) {
      sheet.deleteRow(i + 2);
      deleted++;
    }
  }
  return deleted;
}

function handleSave_(sheets, req) {
  const id = String(req.id || "").trim();
  if (!id) return { ok: false, error: "ไม่พบรหัสเอกสาร (id)" };

  const payloadStr = typeof req.payload === "string"
    ? req.payload
    : JSON.stringify(req.payload || {});
  if (payloadStr.length > 48000) {
    return { ok: false, error: "ขนาดข้อมูลเกินขีดจำกัดต่อเซลล์ของ Google Sheets (48 KB)" };
  }

  const nowMs = Date.now();
  const nowStr = formatThaiNow_(nowMs);
  const recSheet = sheets.records;
  const existingRow = findRowById_(recSheet, id);

  if (existingRow >= 2 && !req.force) {
    const serverUpdatedAt = Number(recSheet.getRange(existingRow, 15).getValue() || 0);
    const baseUpdatedAt = Number(req.baseCloudUpdatedAt || 0);
    if (serverUpdatedAt > 0 && baseUpdatedAt > 0 && serverUpdatedAt > baseUpdatedAt) {
      return {
        ok: false,
        conflict: true,
        serverUpdatedAt: serverUpdatedAt,
        serverUpdatedText: formatThaiNow_(serverUpdatedAt),
        error: "พบข้อมูลใหม่กว่าบน Google Sheets (อัปเดตเมื่อ " + formatThaiNow_(serverUpdatedAt) + ")"
      };
    }
  }

  const recRow = [
    id,
    String(req.formType || ""),
    String(req.formName || ""),
    String(req.dateText || ""),
    String(req.year || ""),
    String(req.month || ""),
    String(req.day || ""),
    String(req.shift || ""),
    String(req.label || ""),
    Number(req.smallCount || 0),
    Number(req.bigCount || 0),
    Number(req.totalCases || 0),
    String(req.staffSummary || ""),
    String(req.searchIndex || ""),
    String(nowMs),
    payloadStr
  ];

  if (existingRow >= 2) {
    recSheet.getRange(existingRow, 1, 1, recRow.length).setValues([recRow]);
  } else {
    const nextRow = recSheet.getLastRow() + 1;
    recSheet.getRange(nextRow, 1, 1, recRow.length).setValues([recRow]);
  }

  // อัปเดตตารางสรุปเวร (ลบแถวเก่าของ id นี้แล้วเขียนใหม่)
  deleteRowsById_(sheets.summary, id);
  const sumRows = Array.isArray(req.summaryRows) ? req.summaryRows : [];
  if (sumRows.length) {
    const outSum = sumRows.map(function (r) {
      return [
        id,
        String(req.formName || ""),
        String(r.day || req.day || ""),
        String(r.month || req.month || ""),
        String(r.year || req.year || ""),
        String(r.shift || req.shift || ""),
        String(r.team || ""),
        String(r.staff || ""),
        Number(r.small || 0),
        Number(r.big || 0),
        Number(r.total || 0),
        String(r.paySummary || ""),
        nowStr
      ];
    });
    const startR = sheets.summary.getLastRow() + 1;
    sheets.summary.getRange(startR, 1, outSum.length, 1).setNumberFormat("@");
    sheets.summary.getRange(startR, 3, outSum.length, 1).setNumberFormat("@");
    sheets.summary.getRange(startR, 5, outSum.length, 1).setNumberFormat("@");
    sheets.summary.getRange(startR, 1, outSum.length, HEADERS_SUMMARY.length).setValues(outSum);
  }

  // อัปเดตตารางรายชื่อเคสผ่าตัด (ลบแถวเก่าของ id นี้แล้วเขียนใหม่)
  deleteRowsById_(sheets.cases, id);
  const caseRows = Array.isArray(req.caseRows) ? req.caseRows : [];
  if (caseRows.length) {
    const outCases = caseRows.map(function (c) {
      return [
        id,
        String(req.formName || ""),
        String(c.day || req.day || ""),
        String(c.month || req.month || ""),
        String(c.year || req.year || ""),
        String(c.shift || req.shift || ""),
        String(c.team || ""),
        Number(c.seq || 0),
        String(c.patientName || ""),
        String(c.hn || ""),
        String(c.an || ""),
        String(c.diagnosis || ""),
        String(c.operation || ""),
        String(c.opStart || ""),
        String(c.opEnd || ""),
        String(c.caseType || ""),
        String(c.staff || ""),
        nowStr
      ];
    });
    const startC = sheets.cases.getLastRow() + 1;
    sheets.cases.getRange(startC, 1, outCases.length, 1).setNumberFormat("@");
    sheets.cases.getRange(startC, 3, outCases.length, 1).setNumberFormat("@");
    sheets.cases.getRange(startC, 5, outCases.length, 1).setNumberFormat("@");
    sheets.cases.getRange(startC, 10, outCases.length, 2).setNumberFormat("@");
    sheets.cases.getRange(startC, 14, outCases.length, 2).setNumberFormat("@");
    sheets.cases.getRange(startC, 1, outCases.length, HEADERS_CASES.length).setValues(outCases);
  }

  return {
    ok: true,
    id: id,
    updatedAt: nowMs,
    updatedText: nowStr,
    summaryCount: sumRows.length,
    caseCount: caseRows.length
  };
}

function handleList_(recSheet, req) {
  const lastRow = recSheet.getLastRow();
  if (lastRow < 2) return { ok: true, items: [], total: 0 };

  // อ่านเฉพาะคอลัมน์ 1..15 (ข้าม payloadJson คอลัมน์ 16 เพื่อความเร็ว)
  const vals = recSheet.getRange(2, 1, lastRow - 1, 15).getValues();
  const filterType = String(req.formType || "").trim();
  const q = String(req.q || "").trim().toLowerCase();

  const items = [];
  for (let i = 0; i < vals.length; i++) {
    const r = vals[i];
    const id = String(r[0] || "").trim();
    if (!id) continue;
    const formType = String(r[1] || "");
    if (filterType && filterType !== "all" && formType !== filterType) continue;
    const searchIdx = String(r[13] || "").toLowerCase();
    if (q && searchIdx.indexOf(q) === -1) continue;
    const updatedAt = Number(r[14] || 0);
    items.push({
      id: id,
      formType: formType,
      formName: String(r[2] || ""),
      dateText: String(r[3] || ""),
      year: String(r[4] || ""),
      month: String(r[5] || ""),
      day: String(r[6] || ""),
      shift: String(r[7] || ""),
      label: String(r[8] || ""),
      smallCount: Number(r[9] || 0),
      bigCount: Number(r[10] || 0),
      totalCases: Number(r[11] || 0),
      staffSummary: String(r[12] || ""),
      searchIndex: searchIdx,
      updatedAt: updatedAt,
      updatedText: updatedAt ? formatThaiNow_(updatedAt) : ""
    });
  }

  items.sort(function (a, b) { return (b.updatedAt || 0) - (a.updatedAt || 0); });
  return { ok: true, items: items, total: items.length };
}

function handleGet_(recSheet, req) {
  const id = String(req.id || "").trim();
  if (!id) return { ok: false, error: "กรุณาระบุ id" };
  const rowIdx = findRowById_(recSheet, id);
  if (rowIdx < 2) return { ok: false, error: "ไม่พบเอกสารนี้บน Google Sheets (อาจถูกลบไปแล้ว)" };

  const row = recSheet.getRange(rowIdx, 1, 1, 16).getValues()[0];
  let payload = null;
  try {
    payload = JSON.parse(String(row[15] || "{}"));
  } catch (err) {
    return { ok: false, error: "ข้อมูล JSON บน Google Sheets เสียหาย" };
  }
  return {
    ok: true,
    id: String(row[0]),
    formType: String(row[1]),
    formName: String(row[2]),
    updatedAt: Number(row[14] || 0),
    payload: payload
  };
}

function handleDelete_(sheets, req) {
  const id = String(req.id || "").trim();
  if (!id) return { ok: false, error: "กรุณาระบุ id" };
  const d1 = deleteRowsById_(sheets.records, id);
  deleteRowsById_(sheets.summary, id);
  deleteRowsById_(sheets.cases, id);
  return { ok: true, id: id, deleted: d1 };
}
