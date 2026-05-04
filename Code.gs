/**
 * ============================================================
 *  HOMEWORK SCHEDULER — Google Apps Script Backend
 *  Struktur Sheet: ID | Nama Tugas | Mapel | Deadline |
 *                  Prioritas | Status | Timestamp
 * ============================================================
 *
 *  CARA DEPLOY:
 *  1. Buka script.google.com → buat project baru
 *  2. Paste seluruh kode ini
 *  3. Ganti SPREADSHEET_ID dengan ID spreadsheet kamu
 *     (ambil dari URL: docs.google.com/spreadsheets/d/[ID]/edit)
 *  4. Klik Deploy → New Deployment → Web App
 *     - Execute as  : Me
 *     - Who has access : Anyone
 *  5. Klik Deploy → izinkan akses → copy URL
 *  6. Paste URL ke index.html pada variabel API_URL
 *
 *  CATATAN: Setiap kali kode diubah, buat deployment BARU
 *  (bukan edit deployment lama) agar perubahan aktif.
 * ============================================================
 */

// ── KONFIGURASI ──────────────────────────────────────────────
const SPREADSHEET_ID = "1ZCXHjrR9-4r05t5BNVk43gM35wLHwmgn7WEJm49R1oM"; // ← ganti ini
const SHEET_NAME     = "Tugas";

// ── HELPER ───────────────────────────────────────────────────
function getSheet() {
  const ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  let   sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(["ID", "Nama Tugas", "Mapel", "Deadline",
                     "Prioritas", "Status", "Timestamp"]);
    sheet.setFrozenRows(1);

    const headerRange = sheet.getRange(1, 1, 1, 7);
    headerRange.setBackground("#FFB399")
               .setFontWeight("bold")
               .setHorizontalAlignment("center");

    sheet.setColumnWidth(1, 160);
    sheet.setColumnWidth(2, 200);
    sheet.setColumnWidth(3, 150);
    sheet.setColumnWidth(4, 110);
    sheet.setColumnWidth(5, 90);
    sheet.setColumnWidth(6, 90);
    sheet.setColumnWidth(7, 180);
  }
  return sheet;
}

function generateId() {
  return "PR-" + new Date().getTime();
}

function jsonResponse(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// ── ROUTER ───────────────────────────────────────────────────
// Semua request masuk lewat doGet dengan parameter ?action=...
// Ini menghindari masalah CORS pada browser saat fetch ke Apps Script.
function doGet(e) {
  try {
    const action = e.parameter.action || "get";

    if (action === "get")    return handleGet();
    if (action === "add")    return handleAdd(e.parameter);
    if (action === "update") return handleUpdate(e.parameter);
    if (action === "delete") return handleDelete(e.parameter);

    return jsonResponse({ success: false, message: "Action tidak dikenal: " + action });
  } catch (err) {
    return jsonResponse({ success: false, message: err.message });
  }
}

// Tetap sediakan doPost untuk kompatibilitas
function doPost(e) {
  try {
    let payload = {};
    if (e.postData && e.postData.contents) {
      payload = JSON.parse(e.postData.contents);
    } else {
      payload = e.parameter || {};
    }

    const action = payload.action || "get";

    if (action === "get")    return handleGet();
    if (action === "add")    return handleAdd(payload);
    if (action === "update") return handleUpdate(payload);
    if (action === "delete") return handleDelete(payload);

    return jsonResponse({ success: false, message: "Action tidak dikenal: " + action });
  } catch (err) {
    return jsonResponse({ success: false, message: err.message });
  }
}

// ── GET — ambil semua data ────────────────────────────────────
function handleGet() {
  const sheet  = getSheet();
  const values = sheet.getDataRange().getValues();
  const rows   = values.slice(1); // buang baris header
  return jsonResponse({ success: true, data: rows });
}

// ── ADD — tambah baris baru ───────────────────────────────────
function handleAdd(params) {
  const nama      = params.nama      || "";
  const mapel     = params.mapel     || "";
  const deadline  = params.deadline  || "";
  const prioritas = params.prioritas || "Sedang";

  if (!nama || !mapel || !deadline) {
    return jsonResponse({ success: false, message: "Field nama, mapel, dan deadline wajib diisi" });
  }

  const sheet     = getSheet();
  const id        = generateId();
  const status    = "Belum";
  const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm:ss");

  sheet.appendRow([id, nama, mapel, deadline, prioritas, status, timestamp]);

  return jsonResponse({ success: true, message: "Tugas berhasil ditambahkan", id });
}

// ── UPDATE STATUS ─────────────────────────────────────────────
function handleUpdate(params) {
  const id     = params.id     || "";
  const status = params.status || "";

  if (!id || !status) {
    return jsonResponse({ success: false, message: "Parameter id dan status wajib ada" });
  }

  const sheet = getSheet();
  const data  = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) {
      sheet.getRange(i + 1, 6).setValue(status); // kolom F = Status
      return jsonResponse({ success: true, message: "Status berhasil diperbarui" });
    }
  }

  return jsonResponse({ success: false, message: "ID tidak ditemukan: " + id });
}

// ── DELETE ────────────────────────────────────────────────────
function handleDelete(params) {
  const id = params.id || "";

  if (!id) {
    return jsonResponse({ success: false, message: "Parameter id wajib ada" });
  }

  const sheet = getSheet();
  const data  = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      return jsonResponse({ success: true, message: "Tugas berhasil dihapus" });
    }
  }

  return jsonResponse({ success: false, message: "ID tidak ditemukan: " + id });
}
