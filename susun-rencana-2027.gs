const SPREADSHEET_ID = ""; // Isi ID Google Sheet kamu (dari URL /d/<ID>/edit)
const SHEET_NAME = "Susun Rencana 2027";
const CONFIG_SHEET = "Admin Config";

function doGet() {
  const ss = getSpreadsheet_();
  const sheet = getOrCreateDataSheet_(ss);
  const lastRow = sheet.getLastRow();
  const items = [];

  if (lastRow >= 2) {
    const rows = sheet.getRange(2, 1, lastRow - 1, 13).getValues();
    for (let i = rows.length - 1; i >= 0; i--) {
      const r = rows[i];
      if (!r[0]) continue;
      items.push({
        id: Number(r[0]),
        createdAt: String(r[1] || ""),
        nama: String(r[2] || ""),
        ig: String(r[3] || ""),
        wa: String(r[4] || "-"),
        peran: String(r[5] || ""),
        waktu: String(r[6] || ""),
        kapasitas: String(r[7] || ""),
        pilar: String(r[8] || ""),
        target: String(r[9] || ""),
        kondisi: String(r[10] || ""),
        alasan: String(r[11] || "-"),
        done: String(r[12] || "").toLowerCase() === "ya",
      });
    }
  }

  return jsonOut_({
    status: "success",
    items: items,
    videoUrl: getConfigValue_(ss, "videoBedahUrl"),
  });
}

function doPost(e) {
  let payload = {};
  try {
    payload = JSON.parse((e && e.postData && e.postData.contents) || "{}");
  } catch (err) {
    return jsonOut_({ status: "error", message: "Format JSON tidak valid." });
  }

  const action = payload.action || "create";
  const ss = getSpreadsheet_();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const sheet = getOrCreateDataSheet_(ss);

    if (action === "create" && payload.record) {
      const rec = payload.record;
      const nextRow = sheet.getLastRow() + 1;
      sheet.getRange(nextRow, 5).setNumberFormat("@");
      sheet.getRange(nextRow, 1, 1, 13).setValues([[
        Number(rec.id || Date.now()),
        String(rec.createdAt || ""),
        String(rec.nama || ""),
        String(rec.ig || ""),
        String(rec.wa || "-"),
        String(rec.peran || ""),
        String(rec.waktu || ""),
        String(rec.kapasitas || ""),
        String(rec.pilar || ""),
        String(rec.target || ""),
        String(rec.kondisi || ""),
        String(rec.alasan || "-"),
        rec.done ? "Ya" : "Belum",
      ]]);
      return jsonOut_({ status: "success" });
    }

    if (action === "toggle") {
      const rowIdx = findRowById_(sheet, payload.id);
      if (rowIdx > 0) {
        sheet.getRange(rowIdx, 13).setValue(payload.done ? "Ya" : "Belum");
      }
      return jsonOut_({ status: "success" });
    }

    if (action === "delete") {
      const rowIdx = findRowById_(sheet, payload.id);
      if (rowIdx > 0) {
        sheet.deleteRow(rowIdx);
      }
      return jsonOut_({ status: "success" });
    }

    if (action === "clear") {
      const lastRow = sheet.getLastRow();
      if (lastRow >= 2) {
        sheet.deleteRows(2, lastRow - 1);
      }
      return jsonOut_({ status: "success" });
    }

    if (action === "saveVideoUrl") {
      setConfigValue_(ss, "videoBedahUrl", String(payload.videoUrl || ""));
      return jsonOut_({ status: "success" });
    }

    return jsonOut_({ status: "error", message: "Aksi tidak dikenali." });
  } finally {
    lock.releaseLock();
  }
}

function getSpreadsheet_() {
  return SPREADSHEET_ID ? SpreadsheetApp.openById(SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
}

function getOrCreateDataSheet_(ss) {
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      "ID", "Waktu", "Nama", "IG/TikTok/YT", "WhatsApp",
      "Peran", "Jam Fokus", "Kapasitas/Hari", "Pilar",
      "Judul Target 2027", "Kondisi Awal", "Alasan", "Sudah Disusun"
    ]);
  }
  return sheet;
}

function findRowById_(sheet, targetId) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (Number(ids[i][0]) === Number(targetId)) return i + 2;
  }
  return -1;
}

function getConfigValue_(ss, key) {
  const sheet = ss.getSheetByName(CONFIG_SHEET);
  if (!sheet || sheet.getLastRow() < 1) return "";
  const rows = sheet.getRange(1, 1, sheet.getLastRow(), 2).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) === key) return String(rows[i][1] || "");
  }
  return "";
}

function setConfigValue_(ss, key, value) {
  let sheet = ss.getSheetByName(CONFIG_SHEET);
  if (!sheet) sheet = ss.insertSheet(CONFIG_SHEET);
  const lastRow = sheet.getLastRow();
  if (lastRow >= 1) {
    const rows = sheet.getRange(1, 1, lastRow, 2).getValues();
    for (let i = 0; i < rows.length; i++) {
      if (String(rows[i][0]) === key) {
        sheet.getRange(i + 1, 2).setValue(value);
        return;
      }
    }
  }
  sheet.appendRow([key, value]);
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
