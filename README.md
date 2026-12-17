ระบบจัดตารางเวรยามพร้อมระบบสลับเวร (Google Sheets + Apps Script + Bootstrap 5)ระบบจัดการตารางเวรยามแบบไม่ต้องเช่าเซิร์ฟเวอร์ ใช้ Google Sheets เป็นฐานข้อมูล, Google Apps Script (Code.gs) เป็นระบบหลังบ้าน/แจ้งเตือน LINE Messaging API, และ HTML5 + Bootstrap 5 + SweetAlert2 (index.html) เป็นหน้าเว็บ (รองรับการโฮสต์บน GitHub Pages ฟรี)ความสามารถหลักจัดตารางเวรอัตโนมัติรายเดือน หมุนเวียนตามลำดับรายชื่อในชีต Staffระบบสลับเวร พร้อมตรวจสอบ รหัส PIN แอดมิน และป้องกันการลงเวรซ้ำทั้งกะกลางวันและกลางคืนในวันเดียวกันบันทึกประวัติการสลับเวรลงชีต SwapLogs อัตโนมัติแจ้งเตือนตารางเวรประจำวันเข้ากลุ่ม LINE Messaging API (ทั้งกดส่งเองจากหน้าเว็บ และตั้ง Trigger อัตโนมัติทุกวัน)โครงสร้าง Google Sheetsชื่อแผ่นงาน (Sheet)หัวคอลัมน์ (แถวที่ 1)StaffID, Name, Position, Phone, OrderRosterDate, DayShift, NightShift, Status, NoteSwapLogsTimestamp, RosterDate, Shift, OldStaff, NewStaff, ActionByหมายเหตุ: สามารถรันฟังก์ชัน setupSheets() ใน Code.gs ครั้งแรกเพื่อสร้างแผ่นงานและหัวคอลัมน์ให้อัตโนมัติ1. โค้ดหลังบ้าน (Code.gs)ไปที่ ส่วนขยาย (Extensions) > Apps Script ลบโค้ดเดิมออก แล้ววางโค้ดด้านล่างนี้:// ==========================================
// 1. ตั้งค่าระบบ (แก้ไขได้ตามต้องการ)
// ==========================================
const ADMIN_PIN = "1234"; // รหัส PIN สำหรับยืนยันการสลับเวร สร้างตาราง และส่ง LINE
const SHEET_STAFF = "Staff";
const SHEET_ROSTER = "Roster";
const SHEET_LOGS = "SwapLogs";

// ==========================================
// 2. ตั้งค่า LINE Messaging API
// ==========================================
const LINE_CHANNEL_ACCESS_TOKEN = "ใส่_CHANNEL_ACCESS_TOKEN_ที่นี่";
const LINE_GROUP_ID = "ใส่_GROUP_ID_ที่นี่";

/**
 * ฟังก์ชันช่วยสร้าง Sheet และหัวคอลัมน์อัตโนมัติ (กดรันครั้งแรกครั้งเดียว)
 */
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  const configs = [
    { name: SHEET_STAFF, headers: ["ID", "Name", "Position", "Phone", "Order"] },
    { name: SHEET_ROSTER, headers: ["Date", "DayShift", "NightShift", "Status", "Note"] },
    { name: SHEET_LOGS, headers: ["Timestamp", "RosterDate", "Shift", "OldStaff", "NewStaff", "ActionBy"] }
  ];
  
  configs.forEach(cfg => {
    let sheet = ss.getSheetByName(cfg.name);
    if (!sheet) {
      sheet = ss.insertSheet(cfg.name);
    }
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(cfg.headers);
      sheet.getRange(1, 1, 1, cfg.headers.length).setFontWeight("bold").setBackground("#e9ecef");
    }
  });
}

/**
 * ดึงข้อมูลส่งออกไปให้หน้าเว็บ (GET Request)
 */
function doGet(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const staffSheet = ss.getSheetByName(SHEET_STAFF);
  const rosterSheet = ss.getSheetByName(SHEET_ROSTER);
  const logSheet = ss.getSheetByName(SHEET_LOGS);

  const staffData = getSheetDataAsObjects(staffSheet);
  const rosterData = getSheetDataAsObjects(rosterSheet);
  const logData = getSheetDataAsObjects(logSheet).reverse().slice(0, 20); // 20 ประวัติล่าสุด

  const result = {
    status: "success",
    staff: staffData,
    roster: rosterData,
    logs: logData
  };

  return responseJSON(result);
}

/**
 * รับคำสั่งจากหน้าเว็บ (POST Request)
 */
function doPost(e) {
  try {
    const params = JSON.parse(e.postData.contents);
    const action = params.action;
    const pin = String(params.pin || "").trim();

    // ตรวจสอบรหัส PIN
    if (pin !== ADMIN_PIN) {
      return responseJSON({ status: "error", message: "รหัส PIN ไม่ถูกต้อง" });
    }

    if (action === "swap") {
      return handleSwapShift(params);
    } else if (action === "generate") {
      return handleGenerateRoster(params);
    } else if (action === "notifyLine") {
      return handleNotifyLine(params.date);
    } else {
      return responseJSON({ status: "error", message: "ไม่พบคำสั่งที่ระบุ" });
    }
  } catch (err) {
    return responseJSON({ status: "error", message: "เกิดข้อผิดพลาด: " + err.message });
  }
}

/**
 * จัดการการสลับเวร
 */
function handleSwapShift(params) {
  const { date, shift, oldStaff, newStaff, note } = params;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rosterSheet = ss.getSheetByName(SHEET_ROSTER);
  const logSheet = ss.getSheetByName(SHEET_LOGS);

  const data = rosterSheet.getDataRange().getValues();
  let updated = false;

  for (let i = 1; i < data.length; i++) {
    const rowDate = formatDateStr(data[i][0]);
    if (rowDate === date) {
      const colIndex = (shift === "Day") ? 2 : 3;      // Col B = DayShift, Col C = NightShift
      const otherColIndex = (shift === "Day") ? 3 : 2;
      const otherStaff = data[i][otherColIndex - 1];

      // ป้องกันการเข้าเวรซ้ำทั้งกะกลางวันและกลางคืนในวันเดียวกัน
      if (otherStaff === newStaff) {
        return responseJSON({
          status: "error",
          message: `${newStaff} เข้าเวรอีกกะในวันเดียวกันแล้ว ไม่สามารถลงซ้ำได้`
        });
      }

      rosterSheet.getRange(i + 1, colIndex).setValue(newStaff);
      rosterSheet.getRange(i + 1, 4).setValue("มีการสลับเวร");
      if (note) {
        rosterSheet.getRange(i + 1, 5).setValue(note);
      }
      updated = true;
      break;
    }
  }

  if (!updated) {
    return responseJSON({ status: "error", message: "ไม่พบวันที่ที่ต้องการสลับเวรในระบบ" });
  }

  // บันทึกประวัติลง SwapLogs
  const now = Utilities.formatDate(new Date(), "Asia/Bangkok", "yyyy-MM-dd HH:mm:ss");
  const shiftLabel = (shift === "Day") ? "กะกลางวัน" : "กะกลางคืน";
  logSheet.appendRow([now, date, shiftLabel, oldStaff, newStaff, "Admin (PIN)"]);

  return responseJSON({ status: "success", message: "บันทึกการสลับเวรเรียบร้อยแล้ว" });
}

/**
 * จัดตารางเวรอัตโนมัติรายเดือน (หมุนเวียนตามลำดับ Order)
 */
function handleGenerateRoster(params) {
  const year = parseInt(params.year, 10);
  const month = parseInt(params.month, 10); // 1 - 12

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const staffSheet = ss.getSheetByName(SHEET_STAFF);
  const rosterSheet = ss.getSheetByName(SHEET_ROSTER);

  const staffList = getSheetDataAsObjects(staffSheet)
    .filter(s => s.Name)
    .sort((a, b) => Number(a.Order || 0) - Number(b.Order || 0));

  if (staffList.length < 2) {
    return responseJSON({ status: "error", message: "ต้องมีรายชื่อเจ้าหน้าที่อย่างน้อย 2 คนในชีต Staff" });
  }

  const daysInMonth = new Date(year, month, 0).getDate();
  const existingData = rosterSheet.getDataRange().getValues();
  const existingDates = new Set();
  for (let i = 1; i < existingData.length; i++) {
    existingDates.add(formatDateStr(existingData[i][0]));
  }

  let dayIdx = 0;
  let newRows = [];

  for (let d = 1; d <= daysInMonth; d++) {
    const dateStr = `${year}-${String(month).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
    if (existingDates.has(dateStr)) continue; // ข้ามวันที่มีข้อมูลอยู่แล้ว

    const dayStaff = staffList[dayIdx % staffList.length].Name;
    const nightStaff = staffList[(dayIdx + 1) % staffList.length].Name;

    newRows.push([dateStr, dayStaff, nightStaff, "ปกติ", ""]);
    dayIdx = (dayIdx + 1) % staffList.length;
  }

  if (newRows.length > 0) {
    rosterSheet.getRange(rosterSheet.getLastRow() + 1, 1, newRows.length, 5).setValues(newRows);
  }

  return responseJSON({ status: "success", message: `สร้างตารางเวรเพิ่มสำเร็จ ${newRows.length} วัน` });
}

/**
 * ส่งข้อความแจ้งเตือนตารางเวรประจำวันเข้ากลุ่ม LINE
 */
function handleNotifyLine(targetDateStr) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rosterSheet = ss.getSheetByName(SHEET_ROSTER);
  const rosterData = getSheetDataAsObjects(rosterSheet);

  const dateToFind = targetDateStr || Utilities.formatDate(new Date(), "Asia/Bangkok", "yyyy-MM-dd");
  const found = rosterData.find(r => formatDateStr(r.Date) === dateToFind);

  if (!found) {
    return responseJSON({ status: "error", message: `ไม่พบข้อมูลตารางเวรของวันที่ ${dateToFind}` });
  }

  const messageText = [
    `📅 แจ้งเตือนเวรยามประจำวันที่ ${formatThaiDateForLine(dateToFind)}`,
    `☀️ กะกลางวัน: ${found.DayShift || "-"}`,
    `🌙 กะกลางคืน: ${found.NightShift || "-"}`,
    `📌 สถานะ: ${found.Status || "ปกติ"}`,
    found.Note ? `📝 หมายเหตุ: ${found.Note}` : ""
  ].filter(Boolean).join("\n");

  const sent = pushLineTextMessage(LINE_GROUP_ID, messageText);
  if (sent) {
    return responseJSON({ status: "success", message: `ส่งแจ้งเตือนเวรวันที่ ${dateToFind} เข้ากลุ่ม LINE แล้ว` });
  } else {
    return responseJSON({ status: "error", message: "ส่งข้อความเข้า LINE ไม่สำเร็จ กรุณาตรวจสอบ Token และ Group ID" });
  }
}

/**
 * ฟังก์ชันสำหรับตั้ง Time-driven Trigger ให้ส่งอัตโนมัติทุกวัน
 */
function sendDailyRosterNotification() {
  const todayStr = Utilities.formatDate(new Date(), "Asia/Bangkok", "yyyy-MM-dd");
  handleNotifyLine(todayStr);
}

/**
 * ส่ง HTTP Request ไปยัง LINE Messaging API
 */
function pushLineTextMessage(toId, text) {
  if (!LINE_CHANNEL_ACCESS_TOKEN || LINE_CHANNEL_ACCESS_TOKEN.includes("ใส่_") || !toId || toId.includes("ใส่_")) {
    Logger.log("ยังไม่ได้ตั้งค่า LINE_CHANNEL_ACCESS_TOKEN หรือ LINE_GROUP_ID");
    return false;
  }

  const url = "https://api.line.me/v2/bot/message/push";
  const payload = {
    to: toId,
    messages: [{ type: "text", text: text }]
  };

  const options = {
    method: "post",
    contentType: "application/json",
    headers: {
      Authorization: "Bearer " + LINE_CHANNEL_ACCESS_TOKEN
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  const res = UrlFetchApp.fetch(url, options);
  const code = res.getResponseCode();
  Logger.log("LINE API Response Code: " + code + " | Body: " + res.getContentText());
  return code >= 200 && code < 300;
}

/**
 * Helper Functions
 */
function getSheetDataAsObjects(sheet) {
  if (!sheet || sheet.getLastRow() < 2) return [];
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  return data.slice(1).map(row => {
    let obj = {};
    headers.forEach((h, i) => {
      let val = row[i];
      if (val instanceof Date) {
        val = formatDateStr(val);
      }
      obj[h] = val;
    });
    return obj;
  });
}

function formatDateStr(dateVal) {
  if (!dateVal) return "";
  if (dateVal instanceof Date) {
    return Utilities.formatDate(dateVal, "Asia/Bangkok", "yyyy-MM-dd");
  }
  return String(dateVal).trim();
}

function formatThaiDateForLine(dateStr) {
  const months = ["ม.ค.", "ก.พ.", "มี.ค.", "เม.ย.", "พ.ค.", "มิ.ย.", "ก.ค.", "ส.ค.", "ก.ย.", "ต.ค.", "พ.ย.", "ธ.ค."];
  const parts = String(dateStr).split("-");
  if (parts.length !== 3) return dateStr;
  const y = parseInt(parts[0], 10) + 543;
  const m = months[parseInt(parts[1], 10) - 1] || parts[1];
  const d = parseInt(parts[2], 10);
  return `${d} ${m} ${y}`;
}

function responseJSON(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
2. โค้ดหน้าเว็บ (index.html)บันทึกเป็นไฟล์ index.html แล้วนำ Web App URL จาก Google Apps Script มาวางแทนที่ "ใส่ลิงก์_WEB_APP_URL_ที่นี่":<!DOCTYPE html>
<html lang="th">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>ระบบจัดตารางเวรยาม</title>
  <!-- Google Fonts: Prompt -->
  <link href="https://fonts.googleapis.com/css2?family=Prompt:wght@300;400;500;600;700&display=swap" rel="stylesheet">
  <!-- Bootstrap 5 -->
  <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css" rel="stylesheet">
  <!-- Bootstrap Icons -->
  <link href="https://cdn.jsdelivr.net/npm/bootstrap-icons@1.11.3/font/bootstrap-icons.min.css" rel="stylesheet">
  <!-- SweetAlert2 -->
  <script src="https://cdn.jsdelivr.net/npm/sweetalert2@11"></script>
  <style>
    body {
      font-family: 'Prompt', sans-serif;
      background-color: #f4f6f9;
      color: #2c3e50;
    }
    .navbar-brand { font-weight: 600; }
    .card {
      border: none;
      border-radius: 14px;
      box-shadow: 0 4px 12px rgba(0, 0, 0, 0.05);
    }
    .badge-day {
      background-color: #fff3cd;
      color: #856404;
      border: 1px solid #ffeeba;
      font-weight: 500;
    }
    .badge-night {
      background-color: #d1ecf1;
      color: #0c5460;
      border: 1px solid #bee5eb;
      font-weight: 500;
    }
    .today-row {
      background-color: #e8f4fd !important;
      border-left: 4px solid #0d6efd;
    }
    .table th {
      font-weight: 600;
      background-color: #f8f9fa;
    }
  </style>
</head>
<body>

<nav class="navbar navbar-expand-lg navbar-dark bg-primary shadow-sm mb-4">
  <div class="container">
    <a class="navbar-brand" href="#">
      <i class="bi bi-calendar-check me-2"></i>ระบบจัดตารางเวรยาม
    </a>
    <div class="d-flex flex-wrap gap-2">
      <button class="btn btn-success btn-sm" onclick="notifyTodayLine()">
        <i class="bi bi-send-fill me-1"></i>แจ้งเตือน LINE วันนี้
      </button>
      <button class="btn btn-light btn-sm" onclick="openGenerateModal()">
        <i class="bi bi-magic me-1"></i>สร้างตารางอัตโนมัติ
      </button>
      <button class="btn btn-outline-light btn-sm" onclick="fetchData()">
        <i class="bi bi-arrow-clockwise"></i> รีเฟรช
      </button>
    </div>
  </div>
</nav>

<div class="container pb-5">
  <!-- Filter & Search -->
  <div class="card mb-4">
    <div class="card-body">
      <div class="row g-3 align-items-end">
        <div class="col-md-3">
          <label class="form-label small text-muted mb-1">เลือกเดือน</label>
          <input type="month" id="monthFilter" class="form-control" onchange="renderRoster()">
        </div>
        <div class="col-md-5">
          <label class="form-label small text-muted mb-1">ค้นหาชื่อเจ้าหน้าที่</label>
          <input type="text" id="searchInput" class="form-control" placeholder="พิมพ์ชื่อเพื่อค้นหา..." oninput="renderRoster()">
        </div>
        <div class="col-md-4 text-md-end">
          <span class="badge badge-day me-2 p-2"><i class="bi bi-sun-fill me-1"></i>กะกลางวัน</span>
          <span class="badge badge-night p-2"><i class="bi bi-moon-stars-fill me-1"></i>กะกลางคืน</span>
        </div>
      </div>
    </div>
  </div>

  <!-- Roster Table -->
  <div class="card mb-4">
    <div class="card-header bg-white py-3 d-flex justify-content-between align-items-center">
      <h5 class="mb-0 fw-semibold"><i class="bi bi-table me-2 text-primary"></i>ตารางเวรประจำเดือน</h5>
      <span id="totalRows" class="badge bg-secondary">0 วัน</span>
    </div>
    <div class="table-responsive">
      <table class="table table-hover align-middle mb-0">
        <thead>
          <tr>
            <th class="ps-3">วันที่</th>
            <th>กะกลางวัน</th>
            <th>กะกลางคืน</th>
            <th>สถานะ / หมายเหตุ</th>
            <th class="text-end pe-3">จัดการ</th>
          </tr>
        </thead>
        <tbody id="rosterBody">
          <tr><td colspan="5" class="text-center py-4 text-muted">กำลังโหลดข้อมูล...</td></tr>
        </tbody>
      </table>
    </div>
  </div>

  <!-- Swap Logs -->
  <div class="card">
    <div class="card-header bg-white py-3">
      <h6 class="mb-0 fw-semibold"><i class="bi bi-clock-history me-2 text-secondary"></i>ประวัติการสลับเวรล่าสุด</h6>
    </div>
    <div class="table-responsive">
      <table class="table table-sm table-striped align-middle mb-0">
        <thead>
          <tr>
            <th class="ps-3">เวลาทำรายการ</th>
            <th>วันที่เวร</th>
            <th>กะ</th>
            <th>เดิม</th>
            <th>เปลี่ยนเป็น</th>
          </tr>
        </thead>
        <tbody id="logsBody">
          <tr><td colspan="5" class="text-center py-3 text-muted">ไม่มีประวัติ</td></tr>
        </tbody>
      </table>
    </div>
  </div>
</div>

<!-- Modal สลับเวร -->
<div class="modal fade" id="swapModal" tabindex="-1">
  <div class="modal-dialog modal-dialog-centered">
    <div class="modal-content">
      <div class="modal-header">
        <h5 class="modal-title fw-semibold"><i class="bi bi-arrow-left-right me-2 text-primary"></i>ขอสลับเวร</h5>
        <button type="button" class="btn-close" data-bs-dismiss="modal"></button>
      </div>
      <div class="modal-body">
        <div class="mb-3">
          <label class="form-label small text-muted">วันที่</label>
          <input type="text" id="swapDate" class="form-control" readonly>
        </div>
        <div class="mb-3">
          <label class="form-label small text-muted">เลือกกะที่ต้องการสลับ</label>
          <select id="swapShift" class="form-select" onchange="updateOldStaff()">
            <option value="Day">กะกลางวัน</option>
            <option value="Night">กะกลางคืน</option>
          </select>
        </div>
        <div class="mb-3">
          <label class="form-label small text-muted">เจ้าหน้าที่เดิม</label>
          <input type="text" id="swapOldStaff" class="form-control" readonly>
        </div>
        <div class="mb-3">
          <label class="form-label small text-muted">เปลี่ยนเป็นเจ้าหน้าที่</label>
          <select id="swapNewStaff" class="form-select"></select>
        </div>
        <div class="mb-3">
          <label class="form-label small text-muted">หมายเหตุ (ถ้ามี)</label>
          <input type="text" id="swapNote" class="form-control" placeholder="เช่น ติดราชการ, แลกเวรส่วนตัว">
        </div>
      </div>
      <div class="modal-footer">
        <button type="button" class="btn btn-secondary" data-bs-dismiss="modal">ยกเลิก</button>
        <button type="button" class="btn btn-primary" onclick="confirmSwap()">ยืนยันการสลับเวร</button>
      </div>
    </div>
  </div>
</div>

<script src="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/js/bootstrap.bundle.min.js"></script>
<script>
  // ==========================================
  // ใส่ Web App URL จาก Google Apps Script ที่นี่
  // ==========================================
  const SCRIPT_URL = "ใส่ลิงก์_WEB_APP_URL_ที่นี่";

  let appData = { staff: [], roster: [], logs: [] };
  let swapModalInstance;
  let currentDayRow = null;

  document.addEventListener("DOMContentLoaded", () => {
    swapModalInstance = new bootstrap.Modal(document.getElementById("swapModal"));
    // ตั้งค่าเดือนเริ่มต้นเป็นเดือนปัจจุบัน
    const today = new Date();
    const ym = `${today.getFullYear()}-${String(today.getMonth() + 1).padStart(2, '0')}`;
    document.getElementById("monthFilter").value = ym;

    if (SCRIPT_URL === "ใส่ลิงก์_WEB_APP_URL_ที่นี่") {
      Swal.fire("แจ้งเตือน", "กรุณาใส่ SCRIPT_URL ของ Google Apps Script ในไฟล์ index.html ก่อนใช้งาน", "warning");
      return;
    }
    fetchData();
  });

  async function fetchData() {
    Swal.fire({ title: "กำลังโหลดข้อมูล...", allowOutsideClick: false, didOpen: () => Swal.showLoading() });
    try {
      const res = await fetch(SCRIPT_URL);
      const json = await res.json();
      if (json.status === "success") {
        appData = json;
        renderRoster();
        renderLogs();
      } else {
        throw new Error(json.message || "โหลดข้อมูลไม่สำเร็จ");
      }
      Swal.close();
    } catch (err) {
      Swal.fire("เกิดข้อผิดพลาด", err.message, "error");
    }
  }

  function renderRoster() {
    const tbody = document.getElementById("rosterBody");
    const monthVal = document.getElementById("monthFilter").value;
    const searchVal = document.getElementById("searchInput").value.trim().toLowerCase();
    const todayStr = new Date().toLocaleDateString("sv-SE", { timeZone: "Asia/Bangkok" });

    const filtered = appData.roster.filter(row => {
      const matchMonth = !monthVal || String(row.Date).startsWith(monthVal);
      const matchSearch = !searchVal ||
        String(row.DayShift).toLowerCase().includes(searchVal) ||
        String(row.NightShift).toLowerCase().includes(searchVal);
      return matchMonth && matchSearch;
    }).sort((a, b) => a.Date.localeCompare(b.Date));

    document.getElementById("totalRows").textContent = `${filtered.length} วัน`;

    if (filtered.length === 0) {
      tbody.innerHTML = `<tr><td colspan="5" class="text-center py-4 text-muted">ไม่พบตารางเวรในเดือนที่เลือก</td></tr>`;
      return;
    }

    tbody.innerHTML = filtered.map(row => {
      const isToday = row.Date === todayStr;
      const statusBadge = row.Status === "มีการสลับเวร"
        ? `<span class="badge bg-warning text-dark">${row.Status}</span>`
        : `<span class="badge bg-success-subtle text-success">${row.Status || "ปกติ"}</span>`;
      const noteText = row.Note ? `<div class="small text-muted mt-1">${row.Note}</div>` : "";

      return `
        <tr class="${isToday ? 'today-row' : ''}">
          <td class="ps-3 fw-medium">
            ${formatThaiDate(row.Date)}
            ${isToday ? '<span class="badge bg-primary ms-1">วันนี้</span>' : ''}
          </td>
          <td><span class="badge badge-day px-2 py-1"><i class="bi bi-sun-fill me-1"></i>${row.DayShift}</span></td>
          <td><span class="badge badge-night px-2 py-1"><i class="bi bi-moon-stars-fill me-1"></i>${row.NightShift}</span></td>
          <td>${statusBadge}${noteText}</td>
          <td class="text-end pe-3">
            <button class="btn btn-outline-primary btn-sm" onclick='openSwapModal(${JSON.stringify(row)})'>
              <i class="bi bi-arrow-left-right me-1"></i>สลับเวร
            </button>
          </td>
        </tr>
      `;
    }).join("");
  }

  function renderLogs() {
    const tbody = document.getElementById("logsBody");
    if (!appData.logs || appData.logs.length === 0) {
      tbody.innerHTML = `<tr><td colspan="5" class="text-center py-3 text-muted">ยังไม่มีประวัติการสลับเวร</td></tr>`;
      return;
    }
    tbody.innerHTML = appData.logs.map(log => `
      <tr>
        <td class="ps-3 small text-muted">${log.Timestamp}</td>
        <td>${formatThaiDate(log.RosterDate)}</td>
        <td>${log.Shift}</td>
        <td class="text-danger">${log.OldStaff}</td>
        <td class="text-success fw-medium">${log.NewStaff}</td>
      </tr>
    `).join("");
  }

  function openSwapModal(row) {
    currentDayRow = row;
    document.getElementById("swapDate").value = row.Date;
    document.getElementById("swapShift").value = "Day";
    document.getElementById("swapNote").value = "";

    const newStaffSelect = document.getElementById("swapNewStaff");
    newStaffSelect.innerHTML = appData.staff.map(s => `<option value="${s.Name}">${s.Name}</option>`).join("");

    updateOldStaff();
    swapModalInstance.show();
  }

  function updateOldStaff() {
    if (!currentDayRow) return;
    const shift = document.getElementById("swapShift").value;
    document.getElementById("swapOldStaff").value = shift === "Day" ? currentDayRow.DayShift : currentDayRow.NightShift;
  }

  async function confirmSwap() {
    const payload = {
      action: "swap",
      date: document.getElementById("swapDate").value,
      shift: document.getElementById("swapShift").value,
      oldStaff: document.getElementById("swapOldStaff").value,
      newStaff: document.getElementById("swapNewStaff").value,
      note: document.getElementById("swapNote").value.trim()
    };

    if (payload.oldStaff === payload.newStaff) {
      return Swal.fire("แจ้งเตือน", "กรุณาเลือกเจ้าหน้าที่คนใหม่ที่ไม่ซ้ำกับคนเดิม", "warning");
    }

    const { value: pin } = await Swal.fire({
      title: "ยืนยันรหัส PIN แอดมิน",
      input: "password",
      inputPlaceholder: "กรอกรหัส PIN (ค่าเริ่มต้น 1234)",
      showCancelButton: true,
      confirmButtonText: "ยืนยัน",
      cancelButtonText: "ยกเลิก"
    });

    if (!pin) return;
    payload.pin = pin;

    await sendPostRequest(payload, () => swapModalInstance.hide());
  }

  async function openGenerateModal() {
    const monthVal = document.getElementById("monthFilter").value;
    if (!monthVal) return;
    const [year, month] = monthVal.split("-");

    const { value: pin } = await Swal.fire({
      title: `สร้างตารางเวรเดือน ${month}/${year}`,
      text: "ระบบจะหมุนเวียนรายชื่อจากชีต Staff เฉพาะวันที่ยังไม่มีข้อมูล",
      input: "password",
      inputPlaceholder: "กรอกรหัส PIN แอดมิน",
      showCancelButton: true,
      confirmButtonText: "สร้างตาราง",
      cancelButtonText: "ยกเลิก"
    });

    if (!pin) return;
    await sendPostRequest({ action: "generate", year, month, pin });
  }

  async function notifyTodayLine() {
    const todayStr = new Date().toLocaleDateString("sv-SE", { timeZone: "Asia/Bangkok" });
    const { value: pin } = await Swal.fire({
      title: `ส่งแจ้งเตือนเวรวันที่ ${todayStr}`,
      text: "ยืนยันส่งข้อความตารางเวรวันนี้เข้ากลุ่ม LINE",
      input: "password",
      inputPlaceholder: "กรอกรหัส PIN แอดมิน",
      showCancelButton: true,
      confirmButtonText: "ส่งแจ้งเตือน",
      cancelButtonText: "ยกเลิก"
    });

    if (!pin) return;
    await sendPostRequest({ action: "notifyLine", date: todayStr, pin });
  }

  async function sendPostRequest(payload, onSuccess) {
    Swal.fire({ title: "กำลังดำเนินการ...", allowOutsideClick: false, didOpen: () => Swal.showLoading() });
    try {
      const res = await fetch(SCRIPT_URL, {
        method: "POST",
        headers: { "Content-Type": "text/plain;charset=utf-8" },
        body: JSON.stringify(payload)
      });
      const json = await res.json();
      if (json.status === "success") {
        if (onSuccess) onSuccess();
        await Swal.fire("สำเร็จ", json.message, "success");
        fetchData();
      } else {
        Swal.fire("ไม่สำเร็จ", json.message, "error");
      }
    } catch (err) {
      Swal.fire("เกิดข้อผิดพลาด", err.message, "error");
    }
  }

  function formatThaiDate(dateStr) {
    if (!dateStr) return "";
    const months = ["ม.ค.", "ก.พ.", "มี.ค.", "เม.ย.", "พ.ค.", "มิ.ย.", "ก.ค.", "ส.ค.", "ก.ย.", "ต.ค.", "พ.ย.", "ธ.ค."];
    const [y, m, d] = dateStr.split("-");
    return `${parseInt(d, 10)} ${months[parseInt(m, 10) - 1]} ${parseInt(y, 10) + 543}`;
  }
</script>
</body>
</html>
3. ขั้นตอนการติดตั้งและใช้งานเตรียม Google Sheets:สร้างไฟล์ Google Sheets ใหม่ ไปที่ ส่วนขยาย (Extensions) > Apps Scriptวางโค้ด Code.gs แล้วกดบันทึกเลือกฟังก์ชัน setupSheets แล้วกด เรียกใช้ (Run) ครั้งแรกครั้งเดียวเพื่อสร้างชีต Staff, Roster, SwapLogsกรอกรายชื่อเจ้าหน้าที่ในชีต Staff ตั้งแต่แถวที่ 2 เป็นต้นไป โดยระบุลำดับ Order ตามรอบการวนเวรตั้งค่า LINE Messaging API (ถ้าใช้งานแจ้งเตือน):สร้าง Messaging API Channel บน LINE Developers Consoleนำ Channel access token และ Group ID มาใส่ในตัวแปร LINE_CHANNEL_ACCESS_TOKEN และ LINE_GROUP_ID ใน Code.gsเปลี่ยนค่า ADMIN_PIN ตามต้องการ (ค่าเริ่มต้น "1234")Deploy Web App:กด การทำให้ใช้งานได้ (Deploy) > การทำให้ใช้งานได้รายการใหม่ (New deployment)เลือกประเภท เว็บแอป (Web app)ตั้งค่า Execute as: Me และ Who has access: Anyoneคัดลอก Web App URL มาใส่แทนที่ "ใส่ลิงก์_WEB_APP_URL_ที่นี่" ในไฟล์ index.htmlอัปโหลดหน้าเว็บ:อัปโหลดไฟล์ index.html ขึ้น GitHub Pages หรือเปิดใช้งานผ่านเว็บโฮสต์ที่ต้องการตั้งเวลาแจ้งเตือนอัตโนมัติ (Time-driven Trigger):ในหน้า Apps Script ไปที่เมนูรูปนาฬิกา (Triggers) ด้านซ้าย > กด + Add Triggerเลือกฟังก์ชัน sendDailyRosterNotificationเลือก Event source เป็น Time-driven > Day timer และช่วงเวลาที่ต้องการส่งทุกวัน แล้วกด Save
