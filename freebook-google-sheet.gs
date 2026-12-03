const SPREADSHEET_ID = "1eTux5gpDBpBIDMygDmaqqlDJ8hjhw7gDddcVqqIBNd4";
const SHEET_NAME = "Klaim Ebook Gratis";

function doGet() {
  return jsonOutput_("ready", "Endpoint penyimpanan klaim aktif.");
}

function doPost(e) {
  if (!e || !e.parameter) {
    return jsonOutput_("error", "Data formulir tidak ditemukan.");
  }

  const params = e.parameter;
  if (String(params.website || "").trim()) {
    return jsonOutput_("error", "Data formulir tidak valid. Silakan kembali dan periksa isian.");
  }

  const name = String(params.name || "").trim();
  const email = String(params.email || "").trim().toLowerCase();
  const phone = String(params.phone || "").trim();
  const phoneDigits = phone.replace(/\D/g, "");

  const validationError = validateClaimData_(name, email, phone, phoneDigits);
  if (validationError) {
    return jsonOutput_("error", validationError);
  }

  const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    let sheet = spreadsheet.getSheetByName(SHEET_NAME);
    if (!sheet) {
      sheet = spreadsheet.insertSheet(SHEET_NAME);
    }
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(["Waktu", "Nama Lengkap", "Email", "Nomor WhatsApp", "Izin Informasi"]);
    }
    if (hasExistingClaim_(sheet, email, phone)) {
      return jsonOutput_("success");
    }

    const nextRow = sheet.getLastRow() + 1;
    sheet.getRange(nextRow, 4).setNumberFormat("@");
    sheet.getRange(nextRow, 1, 1, 5).setValues([[
      new Date(),
      safeSheetValue_(name),
      safeSheetValue_(email),
      phone,
      params.marketingConsent === "yes" ? "Ya" : "Tidak"
    ]]);
  } finally {
    lock.releaseLock();
  }

  return jsonOutput_("success");
}

function jsonOutput_(status, message) {
  const result = { status: status };
  if (message) result.message = message;
  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

function hasExistingClaim_(sheet, email, phone) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return false;

  const normalizedEmail = email.trim().toLowerCase();
  const normalizedPhone = normalizePhoneForComparison_(phone);
  const savedClaims = sheet.getRange(2, 3, lastRow - 1, 2).getValues();

  return savedClaims.some(function(row) {
    const savedEmail = String(row[0] || "").trim().toLowerCase();
    const savedPhone = normalizePhoneForComparison_(row[1]);
    return savedEmail === normalizedEmail || (normalizedPhone && savedPhone === normalizedPhone);
  });
}

function normalizePhoneForComparison_(value) {
  const digits = String(value || "").replace(/\D/g, "");
  if (digits.indexOf("62") === 0) return digits.slice(2);
  if (digits.indexOf("0") === 0) return digits.slice(1);
  return digits;
}

function validateClaimData_(name, email, phone, phoneDigits) {
  const namePattern = /^\p{L}[\p{L}\p{M}.'’\-]*(?:\s+[\p{L}][\p{L}\p{M}.'’\-]*)+$/u;
  const normalizedName = name.toLowerCase().replace(/[\s.'’\-]/g, "");
  const placeholderNames = ["asdf", "asdfasdf", "qwerty", "qwertyqwerty", "test", "testtest", "testing", "testingtesting", "dummy", "username", "yourname", "namalengkap", "namakamu", "johndoe"];
  if (name.length > 120 || !namePattern.test(name)) {
    return "Masukkan nama lengkap yang valid, minimal dua kata.";
  }
  if (placeholderNames.indexOf(normalizedName) !== -1 || /^(.)\1{3,}$/u.test(normalizedName)) {
    return "Masukkan nama lengkap yang valid.";
  }

  const emailPattern = /^[^\s@]+@[^\s@]+\.[A-Za-z]{2,}$/;
  const emailParts = email.split("@");
  const emailLocalPart = emailParts[0] || "";
  const emailDomain = emailParts[1] || "";
  const placeholderEmails = ["test", "testing", "fake", "example", "yourname", "email", "qwerty"];
  if (email.length > 254 || !emailPattern.test(email)) {
    return "Masukkan alamat email dengan format yang valid.";
  }
  if (placeholderEmails.indexOf(emailLocalPart) !== -1 || /(^|\.)example\./.test(emailDomain) || emailDomain === "test.com") {
    return "Gunakan email aktif, bukan alamat contoh.";
  }

  const phonePattern = /^\+?[\d()\s.-]+$/;
  const placeholderPhones = ["12345678", "1234567890", "0123456789", "9876543210", "87654321"];
  if (!phonePattern.test(phone) || phoneDigits.length < 8 || phoneDigits.length > 15) {
    return "Masukkan nomor WhatsApp dengan 8 sampai 15 digit.";
  }
  if (/^(\d)\1+$/.test(phoneDigits) || placeholderPhones.indexOf(phoneDigits) !== -1) {
    return "Masukkan nomor WhatsApp yang valid.";
  }

  return "";
}

function safeSheetValue_(value) {
  return /^[=+\-@]/.test(value) ? "'" + value : value;
}
