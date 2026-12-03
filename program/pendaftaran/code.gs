/**
 * BACKEND PENDAFTARAN — TANTANGAN 7 HARI PAGI PRODUKTIF
 * Pasang pada Google Spreadsheet > Extensions > Apps Script.
 *
 * Sheet: Pendaftar
 * Kolom: id, batch, nama, no_hp, sosial_media, motivasi, tanggal_daftar
 *
 * Batas 1.000 pendaftar per batch dijaga di SERVER menggunakan LockService,
 * jadi dua pendaftaran bersamaan tidak bisa melewati kuota.
 */
const SHEET_NAME = "Pendaftar";
const CAPACITY_PER_BATCH = 1000;
const DEFAULT_BATCH = "Batch 1";

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(["id","batch","nama","no_hp","sosial_media","motivasi","tanggal_daftar"]);
    sh.setFrozenRows(1);
  }
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents || "{}");
    const batch = String(body.batch || DEFAULT_BATCH).trim();
    let result;
    if (body.action === "status") result = getStatus_(batch);
    else if (body.action === "register") result = register_(body, batch);
    else throw new Error("Aksi tidak dikenal.");
    return output_({ok:true, ...result});
  } catch (err) {
    return output_({ok:false,error:String(err.message || err)});
  }
}

function output_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
function sheet_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sh) throw new Error("Sheet Pendaftar belum dibuat. Jalankan fungsi setup() dahulu.");
  return sh;
}
function countBatch_(sh, batch) {
  if (sh.getLastRow() < 2) return 0;
  const values = sh.getRange(2,2,sh.getLastRow()-1,1).getDisplayValues();
  return values.filter(r => String(r[0]).trim() === batch).length;
}
function getStatus_(batch) {
  const sh = sheet_();
  return {batch:batch,count:countBatch_(sh,batch),capacity:CAPACITY_PER_BATCH};
}
function normalizePhone_(s) { return String(s || "").replace(/\D/g,""); }

function register_(b, batch) {
  const name = String(b.name || "").trim();
  const phone = String(b.phone || "").trim();
  const social = String(b.social || "").trim();
  const motivation = String(b.motivation || "").trim();
  if (!name || !phone || !social || !motivation) throw new Error("Semua kolom wajib diisi.");
  if (name.length < 3) throw new Error("Nama lengkap belum valid.");
  if (normalizePhone_(phone).length < 9) throw new Error("Nomor WhatsApp belum valid.");
  if (motivation.length < 10) throw new Error("Motivasi terlalu singkat.");

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_();
    const current = countBatch_(sh,batch);
    if (current >= CAPACITY_PER_BATCH) throw new Error("Maaf, kuota " + batch + " sudah penuh (1.000 peserta).");

    // Cegah nomor yang sama mendaftar berulang pada batch yang sama.
    if (sh.getLastRow() >= 2) {
      const rows = sh.getRange(2,1,sh.getLastRow()-1,7).getValues();
      const normalized = normalizePhone_(phone);
      const duplicate = rows.some(r => String(r[1]) === batch && normalizePhone_(r[3]) === normalized);
      if (duplicate) throw new Error("Nomor WhatsApp ini sudah terdaftar pada batch ini.");
    }
    const id = Utilities.getUuid();
    sh.appendRow([id,batch,name,phone,social,motivation,new Date()]);
    return {batch:batch,count:current+1,capacity:CAPACITY_PER_BATCH,participantId:id};
  } finally {
    lock.releaseLock();
  }
}
