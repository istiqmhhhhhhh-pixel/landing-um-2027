const SPREADSHEET_ID = PropertiesService.getScriptProperties().getProperty("SPREADSHEET_ID");
const DRIVE_FOLDER_ID = PropertiesService.getScriptProperties().getProperty("DRIVE_FOLDER_ID");
const ADMIN_TOKEN = PropertiesService.getScriptProperties().getProperty("ADMIN_TOKEN");
const ORDER_HEADERS = [
  "Timestamp", "Nama", "No. HP", "Jumlah Buku", "Metode Pembayaran",
  "Harga per Buku", "Total Pembayaran", "Kode Affiliate", "Bukti Transfer",
  "Status Pembayaran", "Rincian Produk", "Komisi Affiliate", "Lunas?",
  "Tanggal", "Bulan", "Tahun"
];
const AFFILIATE_HEADERS = [
  "Timestamp", "Nama Affiliate", "Kode Affiliate", "Nama Bank",
  "Nomor Rekening", "Nama Pemilik Rekening", "Total Order Lifetime",
  "Total Pendapatan Lifetime", "Total Komisi Lifetime"
];
const DAILY_SUMMARY_HEADERS = ["Tanggal", "Jumlah Order", "Total Pendapatan", "Komisi Affiliate"];
const MONTHLY_SUMMARY_HEADERS = ["Bulan", "Jumlah Order", "Total Pendapatan", "Komisi Affiliate"];
const YEARLY_SUMMARY_HEADERS = ["Tahun", "Jumlah Order", "Total Pendapatan", "Komisi Affiliate"];
const AFFILIATE_MONTHLY_HEADERS = [
  "Bulan", "Nama Affiliate", "Kode Affiliate", "Jumlah Order",
  "Total Pendapatan", "Komisi Affiliate"
];

function setCustomAdminToken() {
  const response = SpreadsheetApp.getUi().prompt(
    "Atur sandi admin",
    "Masukkan sandi khusus minimal 12 karakter. Sandi tidak akan ditampilkan di log.",
    SpreadsheetApp.getUi().ButtonSet.OK_CANCEL
  );
  if (response.getSelectedButton() !== SpreadsheetApp.getUi().Button.OK) return;

  const token = response.getResponseText().trim();
  if (token.length < 12 || token.length > 200) {
    throw new Error("Sandi admin harus berisi 12 sampai 200 karakter.");
  }
  PropertiesService.getScriptProperties().setProperty("ADMIN_TOKEN", token);
  SpreadsheetApp.getUi().alert("Sandi admin berhasil diperbarui. Gunakan sandi baru untuk login dashboard.");
}

function setup() {
  if (!SPREADSHEET_ID) throw new Error("Properti SPREADSHEET_ID belum diatur.");
  const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
  initializeOrderSpreadsheet_(spreadsheet);
  installOrderEditTrigger_(spreadsheet);
  deduplicateAffiliates();
  updateOrderSummaries_();
  updateAffiliateSummary();
  updateAffiliateMonthlySummary();
}

function installOrderEditTrigger_(spreadsheet) {
  const alreadyInstalled = ScriptApp.getProjectTriggers().some(trigger =>
    trigger.getHandlerFunction() === "onEdit" &&
    trigger.getEventType() === ScriptApp.EventType.ON_EDIT &&
    trigger.getTriggerSourceId() === spreadsheet.getId()
  );
  if (!alreadyInstalled) {
    ScriptApp.newTrigger("onEdit")
      .forSpreadsheet(spreadsheet)
      .onEdit()
      .create();
  }
}

function createFreshOrderSpreadsheet() {
  const properties = PropertiesService.getScriptProperties();
  const newSpreadsheet = SpreadsheetApp.create("Produktif Jalur Langit - Data Order & Affiliate");
  initializeOrderSpreadsheet_(newSpreadsheet);
  properties.setProperty("SPREADSHEET_ID", newSpreadsheet.getId());
  updateOrderSummariesForSpreadsheet_(newSpreadsheet);
  updateAffiliateSummaryForSpreadsheet_(newSpreadsheet);
  updateAffiliateMonthlySummaryForSpreadsheet_(newSpreadsheet);
  Logger.log("Spreadsheet baru siap: " + newSpreadsheet.getUrl());
  return newSpreadsheet.getUrl();
}

function initializeOrderSpreadsheet_(spreadsheet) {
  const firstSheet = spreadsheet.getSheets()[0];
  if (firstSheet && firstSheet.getName() === "Sheet1") firstSheet.setName("Orders");
  migrateOrderSheetForManualPayment_(spreadsheet.getSheetByName("Orders"));
  ensureSheet(spreadsheet, "Orders", ORDER_HEADERS);
  ensureSheet(spreadsheet, "Affiliates", AFFILIATE_HEADERS);
  ensureSheet(spreadsheet, "Daily Summary", DAILY_SUMMARY_HEADERS);
  ensureSheet(spreadsheet, "Monthly Summary", MONTHLY_SUMMARY_HEADERS);
  ensureSheet(spreadsheet, "Yearly Summary", YEARLY_SUMMARY_HEADERS);
  ensureSheet(spreadsheet, "Affiliate Monthly", AFFILIATE_MONTHLY_HEADERS);
}

function rebuildAffiliateReports() {
  if (!SPREADSHEET_ID) throw new Error("Properti SPREADSHEET_ID belum diatur.");
  const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
  initializeOrderSpreadsheet_(spreadsheet);
  updateOrderSummaries_();
  updateAffiliateSummary();
  updateAffiliateMonthlySummary();
}
function ensureSheet(spreadsheet, name, headers) {
  const sheet = spreadsheet.getSheetByName(name) || spreadsheet.insertSheet(name);
  if (sheet.getLastRow() === 0) sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  else sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.setFrozenRows(1);
  if (name === "Orders") {
    const filter = sheet.getFilter();
    if (filter && filter.getRange().getNumColumns() !== headers.length) filter.remove();
    if (!sheet.getFilter()) sheet.getRange(1, 1, sheet.getMaxRows(), headers.length).createFilter();
    sheet.getRange("A:A").setNumberFormat("yyyy-mm-dd hh:mm:ss");
    sheet.getRange("L:L").setNumberFormat('"Rp"#,##0');
    const checkboxRule = SpreadsheetApp.newDataValidation().requireCheckbox().build();
    const lastOrderRow = Math.max(sheet.getLastRow(), 2);
    const existingLunasRange = sheet.getRange(2, 13, lastOrderRow - 1, 1);
    const existingLunasValues = existingLunasRange.getValues();
    const normalizedLunasValues = existingLunasValues.map(([value]) => {
      if (typeof value !== "string") return [value];
      const normalizedValue = value.trim().toUpperCase();
      if (normalizedValue === "TRUE") return [true];
      if (normalizedValue === "FALSE") return [false];
      return [value];
    });
    existingLunasRange.setValues(normalizedLunasValues);
    sheet.getRange(2, 13, sheet.getMaxRows() - 1, 1).setDataValidation(checkboxRule);
    sheet.getRange("N:P").setNumberFormat("@");
  } else if (name === "Affiliates") {
    sheet.getRange("E:E").setNumberFormat("@");
  }
}

function migrateOrderSheetForManualPayment_(sheet) {
  if (!sheet || sheet.getLastRow() === 0 || sheet.getLastColumn() < 14) return;
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0];
  if (headers[11] === "Tanggal" && headers[12] === "Bulan" && headers[13] === "Tahun") {
    sheet.insertColumnsBefore(12, 2);
  }
}

function onEdit(event) {
  const range = event && event.range;
  const sheet = range && range.getSheet();
  if (!sheet || sheet.getName() !== "Orders" || range.getRow() < 2 || range.getColumn() !== 13) return;
  updateOrderSummariesForSpreadsheet_(event.source);
  updateAffiliateSummaryForSpreadsheet_(event.source);
  updateAffiliateMonthlySummaryForSpreadsheet_(event.source);
}
function doGet() {   return jsonResponse({ ok: true, message: "Order endpoint aktif." }); }
function doPost(event) {
  try {
    const body = JSON.parse(event.postData.contents || "{}");
    if (body.type === "adminData") {
      if (!ADMIN_TOKEN || body.token !== ADMIN_TOKEN) {
        return jsonResponse({ ok: false, error: "Unauthorized" });
      }
      return jsonResponse({ ok: true, data: getAdminData() });
    }
    if (body.type === "validateAffiliate") {
      const canonicalCode = resolveAffiliateCode_(body.code);
      const valid = isAffiliateCodeValid(canonicalCode);
      return jsonResponse({ ok: true, valid, code: valid ? canonicalCode : "" });
    }
    if (body.type === "affiliateLeaderboard") {
      return jsonResponse({ ok: true, data: getPublicAffiliateLeaderboard_(body) });
    }
    if (body.type === "uploadProof") {
      const proofUrl = uploadPaymentProof(body.proof);
      return jsonResponse({ ok: true, proofUrl });
    }
    if (body.type === "affiliate") {
      return jsonResponse({ ok: true, code: saveAffiliate(body) });
    }
    if (body.type === "updateAffiliate") {
      const code = updateAffiliateProfile(body);
      return jsonResponse({ ok: true, code });
    }
    if (body.type === "order") {
      saveOrder(body);
      return jsonResponse({ ok: true });
    }
    throw new Error("Tipe data tidak dikenal.");
  } catch (error) {
    return jsonResponse({ ok: false, error: error.message });
  }
}
function getAdminData() {
  const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
  initializeOrderSpreadsheet_(spreadsheet);
  updateOrderSummariesForSpreadsheet_(spreadsheet);
  updateAffiliateSummaryForSpreadsheet_(spreadsheet);
  updateAffiliateMonthlySummaryForSpreadsheet_(spreadsheet);
  return {
    orders: readSheet(spreadsheet.getSheetByName("Orders")),
    dailySummary: readSheet(spreadsheet.getSheetByName("Daily Summary")),
    summary: readSheet(spreadsheet.getSheetByName("Monthly Summary")),
    yearlySummary: readSheet(spreadsheet.getSheetByName("Yearly Summary")),
    affiliates: readSheet(spreadsheet.getSheetByName("Affiliates")),
    affiliateMonthly: readSheet(spreadsheet.getSheetByName("Affiliate Monthly"))
  };
}
function getPublicAffiliateLeaderboard_(options) {
  const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
  const affiliateSheet = spreadsheet.getSheetByName("Affiliates");
  const orderSheet = spreadsheet.getSheetByName("Orders");
  if (!affiliateSheet || !orderSheet) throw new Error("Data affiliate atau order belum disiapkan.");

  const timezone = Session.getScriptTimeZone();
  const requestedPeriod = options && options.period;
  const period = ["daily", "monthly", "yearly"].includes(requestedPeriod) ? requestedPeriod : "monthly";
  const today = Utilities.formatDate(new Date(), timezone, "yyyy-MM-dd");
  const currentMonth = Utilities.formatDate(new Date(), timezone, "yyyy-MM");
  const currentYear = Utilities.formatDate(new Date(), timezone, "yyyy");
  const selectedDate = period === "daily"
    ? String(options.date || today).trim()
    : "";
  const selectedMonth = period === "monthly"
    ? String(options.month || currentMonth).trim()
    : "";
  const selectedYear = period === "yearly"
    ? String(options.year || currentYear).trim()
    : "";
  if (period === "daily" && !/^\d{4}-\d{2}-\d{2}$/.test(selectedDate)) {
    throw new Error("Format tanggal rekap tidak valid.");
  }
  if (period === "monthly" && !/^\d{4}-\d{2}$/.test(selectedMonth)) {
    throw new Error("Format bulan rekap tidak valid.");
  }
  if (period === "yearly" && !/^\d{4}$/.test(selectedYear)) {
    throw new Error("Format tahun rekap tidak valid.");
  }
  if (period === "daily" && Utilities.formatDate(new Date(selectedDate + "T12:00:00"), timezone, "yyyy-MM-dd") !== selectedDate) {
    throw new Error("Tanggal rekap tidak valid.");
  }
  if (period === "monthly") {
    const monthNumber = Number(selectedMonth.slice(5, 7));
    if (monthNumber < 1 || monthNumber > 12) throw new Error("Bulan rekap tidak valid.");
  }
  const affiliateCodes = affiliateSheet.getLastRow() < 2
    ? []
    : affiliateSheet.getRange(2, 3, affiliateSheet.getLastRow() - 1, 1).getDisplayValues()
      .map(row => String(row[0] || "").trim().toUpperCase())
      .filter(Boolean);
  const codes = {};
  affiliateCodes.forEach(code => {
    codes[code] = { affiliateCode: code, monthCommission: 0, lifetimeCommission: 0 };
  });

  const orders = orderSheet.getLastRow() < 2
    ? []
    : orderSheet.getRange(2, 1, orderSheet.getLastRow() - 1, 16).getValues();
  orders.forEach(row => {
    const code = resolveAffiliateCode_(row[7]);
    if (!code || !isOrderPaid_(row[12])) return;
    if (!codes[code]) codes[code] = { affiliateCode: code, monthCommission: 0, lifetimeCommission: 0 };
    const commission = Math.max(0, Number(row[11]) || 0);
    codes[code].lifetimeCommission += commission;
    const orderDate = getOrderDate_(row[0]);
    if (!orderDate) return;
    const periodPattern = period === "daily" ? "yyyy-MM-dd" : period === "monthly" ? "yyyy-MM" : "yyyy";
    const periodKey = Utilities.formatDate(orderDate, timezone, periodPattern);
    const selectedKey = period === "daily" ? selectedDate : period === "monthly" ? selectedMonth : selectedYear;
    if (periodKey === selectedKey) codes[code].monthCommission += commission;
  });

  return {
    period,
    date: selectedDate,
    month: selectedMonth,
    year: selectedYear,
    rows: Object.values(codes)
      .sort((a, b) => b.monthCommission - a.monthCommission || a.affiliateCode.localeCompare(b.affiliateCode))
      .map(item => ({
        affiliateCode: item.affiliateCode,
        monthCommission: item.monthCommission,
        lifetimeCommission: item.lifetimeCommission
      }))
  };
}
function readSheet(sheet) {   if (!sheet || sheet.getLastRow() === 0) return { headers: [], rows: [] };   const values = sheet.getDataRange().getDisplayValues();   return { headers: values.shift(), rows: values }; }
function deduplicateAffiliates() {   const sheet=SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName("Affiliates");   if(!sheet||sheet.getLastRow()<2)return;   const rows=sheet.getRange(2,1,sheet.getLastRow()-1,6).getValues();   const unique={};   rows.forEach(row=>{const code=String(row[2]||"").trim().toUpperCase();if(code)unique[code]=row;});   const values=Object.values(unique);   sheet.getRange(2,1,sheet.getMaxRows()-1,9).clearContent();   if(sheet.getMaxColumns()>9)sheet.getRange(1,10).clearContent();   if(values.length)sheet.getRange(2,1,values.length,6).setValues(values); }
function resolveAffiliateCode_(rawCode) {
  let code = String(rawCode || "").trim().toUpperCase();
  if (!/^[A-Z0-9_-]{1,40}$/.test(code)) return "";
  const rawAliases = PropertiesService.getScriptProperties().getProperty("AFFILIATE_CODE_ALIASES");
  const aliases = rawAliases ? JSON.parse(rawAliases) : {};
  for (let hops = 0; aliases[code] && hops < 20; hops++) code = String(aliases[code]).trim().toUpperCase();
  return code;
}
function isOrderPaid_(value) {
  return value === true || String(value || "").trim().toUpperCase() === "TRUE";
}
function getOrderDate_(value) {
  const date = value instanceof Date ? value : new Date(value);
  return Number.isNaN(date.getTime()) ? null : date;
}
function getOrderMonth_(value, timezone) {
  const date = getOrderDate_(value);
  return date ? Utilities.formatDate(date, timezone || Session.getScriptTimeZone(), "yyyy-MM") : "";
}
function rememberAffiliateCodeAlias_(aliasCode, canonicalCode) {
  if (!aliasCode || aliasCode === canonicalCode) return;
  const properties = PropertiesService.getScriptProperties();
  const rawAliases = properties.getProperty("AFFILIATE_CODE_ALIASES");
  const aliases = rawAliases ? JSON.parse(rawAliases) : {};
  Object.keys(aliases).forEach(alias => {
    if (String(aliases[alias]).toUpperCase() === aliasCode) aliases[alias] = canonicalCode;
  });
  aliases[aliasCode] = canonicalCode;
  properties.setProperty("AFFILIATE_CODE_ALIASES", JSON.stringify(aliases));
}
function isAffiliateCodeValid(rawCode) {
  const code = resolveAffiliateCode_(rawCode);
  if (!code) return false;
  const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName("Affiliates");
  if (!sheet || sheet.getLastRow() < 2) return false;
  const rows = sheet.getRange(2, 3, sheet.getLastRow() - 1, 1).getDisplayValues();
  return rows.some(row => String(row[0] || "").trim().toUpperCase() === code);
}

function updateAffiliateProfile(data) {
  const code = String(data.code || "").trim().toUpperCase();
  const values = ["name", "bank", "account", "owner"].map(key => String(data[key] || "").trim());
  if (!/^[A-Z0-9_-]{1,40}$/.test(code)) throw new Error("Kode affiliate tidak valid.");
  if (values.some(value => !value) || values.some(value => value.length > 120)) {
    throw new Error("Lengkapi data affiliate dengan benar.");
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  let canonicalCode = code;
  try {
    const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = spreadsheet.getSheetByName("Affiliates");
    if (!sheet || sheet.getLastRow() < 2) throw new Error("Data affiliate tidak ditemukan.");
    const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getValues();
    const rowIndex = rows.findIndex(row => String(row[2] || "").trim().toUpperCase() === code);
    if (rowIndex < 0) throw new Error("Kode affiliate tidak terdaftar.");
    const existingIdentity = rows[rowIndex];
    const identityName = normalizeAffiliateName_(existingIdentity[1]);
    const identityAccount = normalizeAffiliateAccount_(existingIdentity[4]);
    const duplicates = identityName && identityAccount ? rows.map((row, index) => ({
      row,
      index,
      sheetRow: index + 2,
      code: String(row[2] || "").trim().toUpperCase()
    })).filter(item =>
      normalizeAffiliateName_(item.row[1]) === identityName &&
      normalizeAffiliateAccount_(item.row[4]) === identityAccount
    ) : [];
    const keeper = duplicates.length ? duplicates[0] : { index: rowIndex, sheetRow: rowIndex + 2, code };
    canonicalCode = keeper.code;
    sheet.getRange(keeper.sheetRow, 5).setNumberFormat("@");
    sheet.getRange(keeper.sheetRow, 2).setValue(values[0]);
    sheet.getRange(keeper.sheetRow, 4, 1, 3).setValues([[values[1], values[2], values[3]]]);

    const duplicateCodes = duplicates.map(item => item.code).filter(duplicateCode => duplicateCode && duplicateCode !== canonicalCode);
    if (duplicateCodes.length) {
      const orders = spreadsheet.getSheetByName("Orders");
      if (orders && orders.getLastRow() > 1) {
        const orderCodes = orders.getRange(2, 8, orders.getLastRow() - 1, 1).getValues();
        let changed = false;
        const updatedCodes = orderCodes.map(([orderCode]) => {
          const normalizedCode = String(orderCode || "").trim().toUpperCase();
          if (duplicateCodes.includes(normalizedCode)) {
            changed = true;
            return [canonicalCode];
          }
          return [orderCode];
        });
        if (changed) orders.getRange(2, 8, updatedCodes.length, 1).setValues(updatedCodes);
      }
      duplicateCodes.forEach(duplicateCode => rememberAffiliateCodeAlias_(duplicateCode, canonicalCode));
      duplicates.filter(item => item.code !== canonicalCode)
        .map(item => item.sheetRow)
        .sort((a, b) => b - a)
        .forEach(rowNumber => sheet.deleteRow(rowNumber));
    }
  } finally {
    lock.releaseLock();
  }
  updateAffiliateSummary();
  updateAffiliateMonthlySummary();
  return canonicalCode;
}

function normalizeAffiliateName_(value) {
  return String(value || "").trim().replace(/\s+/g, " ").toUpperCase();
}

function normalizeAffiliateAccount_(value) {
  const account = value === null || value === undefined ? "" : String(value).trim();
  return /^\d+$/.test(account) ? account.replace(/^0+(?=\d)/, "") : account;
}

function saveAffiliate(data, allowProvidedCode) {
  const values = ["name", "bank", "account", "owner"].map(key => String(data[key] || "").trim());
  if (values.some(value => !value) || values.some(value => value.length > 120)) {
    throw new Error("Lengkapi data affiliate dengan benar.");
  }

  const lock = LockService.getScriptLock();
  let code;
  lock.waitLock(10000);
  try {
    const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName("Affiliates");
    if (!sheet) throw new Error("Sheet Affiliates belum tersedia. Jalankan setup terlebih dahulu.");
    const rows = sheet.getLastRow() < 2
      ? []
      : sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getValues();
    const sameIdentity = rows.find(row =>
      normalizeAffiliateName_(row[1]) === normalizeAffiliateName_(values[0]) ||
      normalizeAffiliateAccount_(row[4]) === normalizeAffiliateAccount_(values[2])
    );
    if (sameIdentity) {
      const sameProfile = [sameIdentity[1], sameIdentity[3], sameIdentity[4], sameIdentity[5]]
        .every((value, index) => String(value || "").trim() === values[index]);
      if (!sameProfile) throw new Error("Affiliate dengan nama atau rekening ini sudah terdaftar. Gunakan menu Affiliate saya untuk mengedit data agar kode tetap sama.");
      return String(sameIdentity[2]).trim().toUpperCase();
    }

    if (allowProvidedCode) {
      code = String(data.code || "").trim().toUpperCase();
      if (!/^[A-Z0-9_-]{1,40}$/.test(code)) throw new Error("Kode affiliate tidak valid.");
      if (rows.some(row => String(row[2] || "").trim().toUpperCase() === code))
        throw new Error("Kode affiliate sudah terdaftar.");
    } else {
      do {
        code = Utilities.getUuid().replace(/-/g, "").slice(0, 12).toUpperCase();
      } while (rows.some(row => String(row[2] || "").trim().toUpperCase() === code));
    }
    const nextRow = sheet.getLastRow() + 1;
    sheet.getRange(nextRow, 5).setNumberFormat("@");
    sheet.appendRow([new Date(), values[0], code, values[1], values[2], values[3]]);
  } finally {
    lock.releaseLock();
  }
  updateAffiliateSummary();
  updateAffiliateMonthlySummary();
  return code;
}
function seedDemoData() {   clearDemoRows();   const demoAffiliates = [     { name: "DEMO Aulia Rahma", code: "DEMOAULIA1", bank: "BRI", account: "1122334455", owner: "Aulia Rahma" },     { name: "DEMO Fikri Maulana", code: "DEMOFIKRI2", bank: "BSI", account: "6677889900", owner: "Fikri Maulana" },     { name: "DEMO Nisa Putri", code: "DEMONISA3", bank: "BCA", account: "1234509876", owner: "Nisa Putri" }   ];   const demoOrders = [     { timestamp: new Date("2026-07-15T10:00:00"), name: "DEMO Rani Putri", phone: "081234560001", quantity: 1, paymentMethod: "Transfer via BRI", pricePerBook: 32000, total: 32000, affiliateCode: "DEMOAULIA1" },     { timestamp: new Date("2026-07-22T11:00:00"), name: "DEMO Ahmad Fauzan", phone: "081234560002", quantity: 2, paymentMethod: "QRIS", pricePerBook: 35000, total: 70000, affiliateCode: "" },     { timestamp: new Date("2026-08-09T13:00:00"), name: "DEMO Salsabila", phone: "081234560003", quantity: 1, paymentMethod: "Transfer via BRI", pricePerBook: 32000, total: 32000, affiliateCode: "DEMOFIKRI2" },     { timestamp: new Date("2026-08-21T14:00:00"), name: "DEMO Ilham Hakim", phone: "081234560004", quantity: 3, paymentMethod: "QRIS", pricePerBook: 32000, total: 96000, affiliateCode: "DEMONISA3" },     { timestamp: new Date("2026-09-12T15:00:00"), name: "DEMO Zahra Nabila", phone: "081234560005", quantity: 1, paymentMethod: "Transfer via BRI", pricePerBook: 35000, total: 35000, affiliateCode: "DEMOAULIA1" },     { timestamp: new Date("2026-09-20T16:00:00"), name: "DEMO Yusuf Arif", phone: "081234560006", quantity: 2, paymentMethod: "QRIS", pricePerBook: 32000, total: 64000, affiliateCode: "DEMOFIKRI2" }   ];   demoAffiliates.forEach(affiliate => saveAffiliate(affiliate, true));   demoOrders.forEach(order => saveOrder({ ...order, proof: createDemoProof(order.name) }));   updateMonthlySummary();   updateAffiliateSummary();   updateAffiliateMonthlySummary(); }
function clearDemoRows() {   const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);   const orders = spreadsheet.getSheetByName("Orders");   const affiliates = spreadsheet.getSheetByName("Affiliates");   [     { sheet: orders, column: 2 },     { sheet: affiliates, column: 2 }   ].forEach(item => {     if (!item.sheet || item.sheet.getLastRow() < 2) return;     const values = item.sheet.getRange(2, item.column, item.sheet.getLastRow() - 1, 1).getDisplayValues();     for (let index = values.length - 1; index >= 0; index--) {       if (String(values[index][0]).startsWith("DEMO")) item.sheet.deleteRow(index + 2);     }   });   const files=DriveApp.getFolderById(DRIVE_FOLDER_ID).getFiles();   while(files.hasNext()){     const file=files.next();     if(file.getName().startsWith("DEMO"))file.setTrashed(true);   } }
function createDemoProof(orderName) {   const fileName = orderName.replace(/\s+/g, "-") + "-bukti-transfer.txt";   const blob = Utilities.newBlob(     "DUMMY BUKTI TRANSFER\nNama: " + orderName + "\nUntuk pengujian dashboard admin saja.",     "text/plain",     fileName   );   return { name: blob.getName(), mimeType: "text/plain", base64: Utilities.base64Encode(blob.getBytes()) }; }
function saveOrder(data) {
  const affiliateCode = resolveAffiliateCode_(data.affiliateCode);
  if (affiliateCode && !isAffiliateCodeValid(affiliateCode)) throw new Error("Kode affiliate tidak valid.");
  const proofUrl = String(data.proofUrl || "").trim() || saveProofFile(data.proof);
  const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName("Orders");
  const productDetails = (data.cartItems || []).map(item =>
    `${item.productName}${item.category ? ` (${item.category})` : ""} x${Number(item.quantity) || 1}`
  ).join(", ");
  const timestamp = data.timestamp ? new Date(data.timestamp) : new Date();
  if (Number.isNaN(timestamp.getTime())) throw new Error("Waktu pesanan tidak valid.");
  const timezone = Session.getScriptTimeZone();
  const affiliateCommission = affiliateCode ? Math.max(0, Number(data.affiliateCommissionTotal) || 0) : 0;
  sheet.appendRow([
    timestamp, data.name || "", data.phone || "", Number(data.quantity) || 1,
    data.paymentMethod || "", Number(data.pricePerBook) || 0,
    Number(data.total) || 0, affiliateCode, proofUrl,
    proofUrl ? "Bukti diterima" : "Menunggu bukti", productDetails,
    affiliateCommission, false,
    Utilities.formatDate(timestamp, timezone, "yyyy-MM-dd"),
    Utilities.formatDate(timestamp, timezone, "yyyy-MM"),
    Utilities.formatDate(timestamp, timezone, "yyyy")
  ]);
  updateOrderSummaries_();
  updateAffiliateSummary();
  updateAffiliateMonthlySummary();
}
function uploadPaymentProof(proof) {
  const mimeType = String(proof && proof.mimeType || "").toLowerCase();
  if (!proof || !proof.base64 || !/^image\/[a-z0-9.+-]+$|^application\/pdf$/.test(mimeType)) {
    throw new Error("File bukti harus berupa gambar atau PDF.");
  }
  const base64 = String(proof.base64);
  if (base64.length > 14 * 1024 * 1024) throw new Error("Ukuran bukti pembayaran maksimal 10 MB.");
  const bytes = Utilities.base64Decode(base64);
  if (bytes.length > 10 * 1024 * 1024) throw new Error("Ukuran bukti pembayaran maksimal 10 MB.");
  return saveProofFile({
    name: String(proof.name || "bukti-pembayaran").slice(0, 150),
    mimeType,
    base64
  });
}
function updateAffiliateMonthlySummary() {
  updateAffiliateMonthlySummaryForSpreadsheet_(SpreadsheetApp.openById(SPREADSHEET_ID));
}
function updateAffiliateMonthlySummaryForSpreadsheet_(spreadsheet) {
  const target = spreadsheet.getSheetByName("Affiliate Monthly");
  const affiliates = spreadsheet.getSheetByName("Affiliates");
  const orders = spreadsheet.getSheetByName("Orders");
  if (!target || !affiliates || !orders) return;
  const affiliateRows = affiliates.getLastRow() < 2
    ? []
    : affiliates.getRange(2, 1, affiliates.getLastRow() - 1, 6).getValues();
  const names = {};
  affiliateRows.forEach(row => { names[String(row[2] || "").trim().toUpperCase()] = row[1] || ""; });
  const grouped = {};
  const timezone = Session.getScriptTimeZone();
  const orderRows = orders.getLastRow() < 2
    ? []
    : orders.getRange(2, 1, orders.getLastRow() - 1, 16).getValues();
  orderRows.forEach(row => {
    const code = resolveAffiliateCode_(row[7]);
    const month = getOrderMonth_(row[0], timezone);
    if (!code || !isOrderPaid_(row[12]) || !month) return;
    const key = month + "|" + code;
    if (!grouped[key]) grouped[key] = { month, code, orders: 0, revenue: 0, commission: 0 };
    grouped[key].orders += 1;
    grouped[key].revenue += Number(row[6]) || 0;
    grouped[key].commission += Number(row[11]) || 0;
  });
  clearSummaryRows_(target, 6);
  const rows = Object.values(grouped)
    .sort((a, b) => a.month.localeCompare(b.month) || a.code.localeCompare(b.code))
    .map(item => [item.month, names[item.code] || "", item.code, item.orders, item.revenue, item.commission]);
  if (rows.length) target.getRange(2, 1, rows.length, 6).setValues(rows);
}
function updateAffiliateSummary() {
  updateAffiliateSummaryForSpreadsheet_(SpreadsheetApp.openById(SPREADSHEET_ID));
}
function updateAffiliateSummaryForSpreadsheet_(spreadsheet) {
  const affiliates = spreadsheet.getSheetByName("Affiliates");
  const orders = spreadsheet.getSheetByName("Orders");
  if (!affiliates || !orders || affiliates.getLastRow() < 2) return;
  const affiliateRows = affiliates.getRange(2, 1, affiliates.getLastRow() - 1, 6).getValues();
  const orderRows = orders.getLastRow() < 2
    ? []
    : orders.getRange(2, 1, orders.getLastRow() - 1, 16).getValues();
  const stats = {};
  orderRows.forEach(row => {
    const code = resolveAffiliateCode_(row[7]);
    if (!code || !isOrderPaid_(row[12])) return;
    if (!stats[code]) stats[code] = { orders: 0, revenue: 0, commission: 0 };
    stats[code].orders += 1;
    stats[code].revenue += Number(row[6]) || 0;
    stats[code].commission += Number(row[11]) || 0;
  });
  const values = affiliateRows.map(row => {
    const code = String(row[2] || "").trim().toUpperCase();
    const stat = stats[code] || { orders: 0, revenue: 0, commission: 0 };
    return [stat.orders, stat.revenue, stat.commission];
  });
  affiliates.getRange(2, 7, values.length, 3).setValues(values);
  if (affiliates.getMaxColumns() > 9) affiliates.getRange(1, 10, affiliates.getMaxRows(), 1).clearContent();
}
function saveProofFile(proof) {   if (!proof || !proof.base64) return "";   const folder = DriveApp.getFolderById(DRIVE_FOLDER_ID);   const bytes = Utilities.base64Decode(proof.base64);   const blob = Utilities.newBlob(bytes, proof.mimeType || "application/octet-stream", proof.name || "bukti-transfer");   return folder.createFile(blob).getUrl(); }
function updateMonthlySummary() {
  updateOrderSummaries_();
}
function updateOrderSummaries_() {
  updateOrderSummariesForSpreadsheet_(SpreadsheetApp.openById(SPREADSHEET_ID));
}
function updateOrderSummariesForSpreadsheet_(spreadsheet) {
  const orders = spreadsheet.getSheetByName("Orders");
  if (!orders) return;
  const targets = {
    daily: spreadsheet.getSheetByName("Daily Summary"),
    monthly: spreadsheet.getSheetByName("Monthly Summary"),
    yearly: spreadsheet.getSheetByName("Yearly Summary")
  };
  if (!targets.daily || !targets.monthly || !targets.yearly) {
    throw new Error("Sheet rekap belum tersedia. Jalankan setup terlebih dahulu.");
  }
  const rows = orders.getLastRow() < 2
    ? []
    : orders.getRange(2, 1, orders.getLastRow() - 1, 16).getValues();
  const grouped = { daily: {}, monthly: {}, yearly: {} };
  rows.forEach(row => {
    const date = getOrderDate_(row[0]);
    if (!date) return;
    const timezone = Session.getScriptTimeZone();
    const keys = {
      daily: Utilities.formatDate(date, timezone, "yyyy-MM-dd"),
      monthly: Utilities.formatDate(date, timezone, "yyyy-MM"),
      yearly: Utilities.formatDate(date, timezone, "yyyy")
    };
    Object.keys(keys).forEach(period => {
      const key = keys[period];
      if (!grouped[period][key]) grouped[period][key] = { orders: 0, revenue: 0, commission: 0 };
      grouped[period][key].orders += 1;
      if (isOrderPaid_(row[12])) {
        grouped[period][key].revenue += Number(row[6]) || 0;
        grouped[period][key].commission += Number(row[11]) || 0;
      }
    });
  });
  Object.entries(targets).forEach(([period, sheet]) => {
    const headerCount = period === "daily" ? DAILY_SUMMARY_HEADERS.length
      : period === "monthly" ? MONTHLY_SUMMARY_HEADERS.length
      : YEARLY_SUMMARY_HEADERS.length;
    clearSummaryRows_(sheet, headerCount);
    const summaryRows = Object.keys(grouped[period]).sort().map(key => {
      const item = grouped[period][key];
      return [key, item.orders, item.revenue, item.commission];
    });
    if (summaryRows.length) sheet.getRange(2, 1, summaryRows.length, headerCount).setValues(summaryRows);
  });
}
function clearSummaryRows_(sheet, columnCount) {
  if (sheet.getLastRow() > 1) sheet.getRange(2, 1, sheet.getLastRow() - 1, columnCount).clearContent();
}
function jsonResponse(payload) {   return ContentService.createTextOutput(JSON.stringify(payload)).setMimeType(ContentService.MimeType.JSON); }
