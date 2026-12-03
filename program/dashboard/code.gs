/**
 * BACKEND TERPADU — PENDAFTARAN + ABSEN PRODUKTIF PAGI
 * Sheet Pendaftar:
 * id | batch | nama | no_hp | sosial_media | motivasi | tanggal_daftar
 * Sheet Progres:
 * id_peserta | hari | tanggal | checks_json | priorities_json | updated_at
 * Sheet Absen:
 * id_peserta | tanggal | waktu_absen
 */
const SHEET_REG = "Pendaftar";
const SHEET_PROGRESS = "Progres";
const SHEET_ATTENDANCE = "Absen";
const CAPACITY_PER_BATCH = 1000;
const DEFAULT_BATCH = "Batch 1";
const REG_HEADERS = ["id","batch","nama","no_hp","sosial_media","motivasi","tanggal_daftar"];
const LEGACY_REG_HEADERS = ["id","nama","no_hp","sosial_media","motivasi","tanggal_daftar"];
const PROGRESS_HEADERS = ["id_peserta","hari","tanggal","checks_json","priorities_json","updated_at"];
const ATTENDANCE_HEADERS = ["id_peserta","tanggal","waktu_absen"];

function setup() {
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  let r=ss.getSheetByName(SHEET_REG)||ss.insertSheet(SHEET_REG);
  let p=ss.getSheetByName(SHEET_PROGRESS)||ss.insertSheet(SHEET_PROGRESS);
  let a=ss.getSheetByName(SHEET_ATTENDANCE)||ss.insertSheet(SHEET_ATTENDANCE);
  ensureRegistrationSheet_(r);
  ensureHeaders_(p,PROGRESS_HEADERS);
  ensureHeaders_(a,ATTENDANCE_HEADERS);
  r.setFrozenRows(1);p.setFrozenRows(1);a.setFrozenRows(1);
}
function normalizeHeader_(value){return String(value||"").trim().toLowerCase().replace(/[\s_-]+/g,"");}
function headersMatch_(actual,expected){return expected.every((header,index)=>normalizeHeader_(actual[index])===normalizeHeader_(header));}
function ensureRegistrationSheet_(sheet){
 if(sheet.getLastRow()===0){sheet.appendRow(REG_HEADERS);return;}
 const headers=sheet.getRange(1,1,1,Math.max(sheet.getLastColumn(),REG_HEADERS.length)).getDisplayValues()[0];
 if(headersMatch_(headers,REG_HEADERS)){fillMissingBatches_(sheet);return;}
 if(headersMatch_(headers,LEGACY_REG_HEADERS)){
  sheet.insertColumnAfter(1);
  sheet.getRange(1,2).setValue("batch");
  fillMissingBatches_(sheet);
  Logger.log("Kolom batch ditambahkan; pendaftar lama yang belum memiliki batch ditetapkan ke "+DEFAULT_BATCH+".");
  return;
 }
 throw Error("Header sheet Pendaftar tidak dikenali. Pastikan kolomnya: "+REG_HEADERS.join(" | "));
}
function fillMissingBatches_(sheet){
 const lastRow=sheet.getLastRow();
 if(lastRow<2)return;
 const ids=sheet.getRange(2,1,lastRow-1,1).getValues();
 const batches=sheet.getRange(2,2,lastRow-1,1).getValues();
 let changed=false;
 for(let i=0;i<ids.length;i++)if(ids[i][0]&&!String(batches[i][0]||"").trim()){batches[i][0]=DEFAULT_BATCH;changed=true;}
 if(changed)sheet.getRange(2,2,lastRow-1,1).setValues(batches);
}
function ensureHeaders_(sheet,expected){
 if(sheet.getLastRow()===0){sheet.appendRow(expected);return;}
 const headers=sheet.getRange(1,1,1,Math.max(sheet.getLastColumn(),expected.length)).getDisplayValues()[0];
 if(!headersMatch_(headers,expected))throw Error("Header sheet "+sheet.getName()+" tidak dikenali. Pastikan kolomnya: "+expected.join(" | "));
}
function doPost(e){
  try{
    const b=JSON.parse(e.postData.contents||"{}"),a=b.action;let out;
    if(a==="status")out=status_();
    else if(a==="register")out=register_(b);
    else if(a==="listParticipants")out=listParticipants_();
    else if(a==="login")out=login_(b);
    else if(a==="checkin")out=checkin_(b);
    else if(a==="getDashboard")out=dashboard_(b.id);
    else if(a==="saveProgress")out=saveProgress_(b);
    else throw Error("Aksi tidak dikenal.");
    return json_({ok:true,...out});
  }catch(err){const response={ok:false,error:String(err.message||err)};if(err.code)response.code=String(err.code);return json_(response);}
}
function json_(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);}
function sheets_(){const ss=SpreadsheetApp.getActiveSpreadsheet(),r=ss.getSheetByName(SHEET_REG),p=ss.getSheetByName(SHEET_PROGRESS);if(!r||!p)throw Error("Jalankan setup() dahulu.");return {r,p};}
function attendanceSheet_(){const a=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ATTENDANCE);if(!a)throw Error("Jalankan setup() untuk menyiapkan sheet Absen.");return a;}
function norm_(s){return String(s||"").replace(/\D/g,"").replace(/^0/,"62");}
function normName_(s){return String(s||"").trim().toLowerCase().replace(/\s+/g," ");}
function normSocial_(s){
 const value=String(s||"").trim().toLowerCase(),handle=value.match(/@([^/\s?#]+)/);
 if(handle)return handle[1];
 const profile=value.match(/(?:instagram\.com|tiktok\.com|x\.com|twitter\.com|facebook\.com|threads\.net)\/([^/?#\s]+)/);
 return profile?profile[1].replace(/^@/,""):value.replace(/\s+/g,"").replace(/@/g,"");
}
function count_(sh,batch){if(sh.getLastRow()<2)return 0;return sh.getRange(2,2,sh.getLastRow()-1,1).getDisplayValues().filter(x=>x[0]===batch).length;}
function nextRegistrationBatch_(){
 const today=Utilities.formatDate(new Date(),Session.getScriptTimeZone(),"yyyy-MM-dd");
 for(let number=1;;number++){const batch="Batch "+number;if(batchStartDate_(batch)>today)return batch;}
}
function batchDates_(batch){
 const batchStartDate=batchStartDate_(batch),batchEndDate=Utilities.formatDate(new Date(Date.parse(batchStartDate+"T00:00:00Z")+6*86400000),"GMT","yyyy-MM-dd");
 return {batchStartDate,batchEndDate};
}
function status_(){
 const {r}=sheets_(),batch=nextRegistrationBatch_();
 return {batch,...batchDates_(batch),count:count_(r,batch),capacity:CAPACITY_PER_BATCH};
}
function register_(b){
 const name=String(b.name||"").trim(),phone=String(b.phone||"").trim(),social=String(b.social||"").trim(),motivation=String(b.motivation||"").trim();
 if(!name||!phone||!social||!motivation)throw Error("Semua kolom wajib diisi.");
 if(norm_(phone).length<9)throw Error("Nomor WhatsApp tidak valid.");
 const lock=LockService.getScriptLock();lock.waitLock(20000);
 try{
  const batch=nextRegistrationBatch_();
  const {r}=sheets_();
  const rows=r.getLastRow()>1?r.getRange(2,1,r.getLastRow()-1,7).getValues():[];
  const duplicatePhone=rows.find(x=>x[1]===batch&&norm_(x[3])===norm_(phone));
  if(duplicatePhone){
   if(normName_(duplicatePhone[2])===normName_(name))return {alreadyRegistered:true,batch,...batchDates_(batch),participantName:String(duplicatePhone[2]),count:count_(r,batch),capacity:CAPACITY_PER_BATCH};
   throw Error("Nomor WhatsApp sudah terdaftar pada batch ini.");
  }
  const socialKey=normSocial_(social);
  if(!socialKey)throw Error("Username media sosial belum valid.");
  if(rows.some(x=>x[1]===batch&&normSocial_(x[4])===socialKey))throw Error("Username media sosial sudah terdaftar pada batch ini.");
  if(count_(r,batch)>=CAPACITY_PER_BATCH){const fullError=Error("Pendaftaran di "+batch+" sudah penuh. Tunggu batch selanjutnya.");fullError.code="BATCH_FULL";throw fullError;}
  const id=Utilities.getUuid();r.appendRow([id,batch,name,phone,social,motivation,new Date()]);
  return {batch,...batchDates_(batch),count:count_(r,batch),capacity:CAPACITY_PER_BATCH,participantId:id};
 }finally{lock.releaseLock();}
}
function listParticipants_(){const {r}=sheets_(),v=r.getDataRange().getValues();return {participants:v.slice(1).filter(x=>x[0]).map(x=>({id:String(x[0]),name:String(x[2])}))};}
function find_(id){const {r}=sheets_(),v=r.getDataRange().getValues();for(let i=1;i<v.length;i++)if(String(v[i][0])===String(id))return {id:String(v[i][0]),batch:String(v[i][1]||DEFAULT_BATCH).trim(),name:String(v[i][2]),phone:String(v[i][3])};return null;}
function login_(b){const p=find_(b.id);if(!p||norm_(p.phone)!==norm_(b.phone))throw Error("Nama dan nomor WhatsApp tidak cocok.");return {participant:{id:p.id,name:p.name}};}
function dateKey_(v){return v instanceof Date?Utilities.formatDate(v,Session.getScriptTimeZone(),"yyyy-MM-dd"):String(v||"").slice(0,10);}
function batchParticipants_(batch){const {r}=sheets_();return r.getDataRange().getValues().slice(1).filter(x=>x[0]&&String(x[1]||DEFAULT_BATCH).trim()===batch);}
function batchStartDate_(batch){
 const match=/^Batch\s+(\d+)$/i.exec(String(batch||""));
 if(!match)throw Error("Nama batch tidak memiliki jadwal yang valid.");
 const number=Number(match[1]);
 // Batch 1 and 2 use the announced launch dates; later batches recur on the 1st and 15th.
 if(number===1)return "2027-01-01";
 if(number===2)return "2027-01-18";
 if(number<3)throw Error("Nomor batch tidak valid.");
 const monthOffset=1+Math.floor((number-3)/2),monthStart=new Date(Date.UTC(2027,monthOffset,1));
 const month=Utilities.formatDate(monthStart,"GMT","yyyy-MM");
 return month+"-"+(number%2===1?"01":"15");
}
function challengeDay_(startDate,today){
 const start=Date.parse(startDate+"T00:00:00Z"),current=Date.parse(today+"T00:00:00Z");
 const day=Math.floor((current-start)/86400000)+1;
 return day>=1&&day<=7?day:0;
}
function hasAttendanceToday_(id,today){const a=attendanceSheet_();if(a.getLastRow()<2)return false;return a.getRange(2,1,a.getLastRow()-1,2).getValues().some(x=>String(x[0])===String(id)&&dateKey_(x[1])===today);}
function checkin_(b){
 const u=find_(b.id);if(!u)throw Error("Peserta tidak ditemukan.");
 const lock=LockService.getScriptLock();lock.waitLock(20000);
 try{
  const a=attendanceSheet_(),today=Utilities.formatDate(new Date(),Session.getScriptTimeZone(),"yyyy-MM-dd");
  const rows=a.getLastRow()>1?a.getRange(2,1,a.getLastRow()-1,3).getValues():[];
  const checkedIn=rows.some(x=>String(x[0])===u.id&&dateKey_(x[1])===today);
  if(!checkedIn)a.appendRow([u.id,today,new Date()]);
   const batchIds=new Set(batchParticipants_(u.batch).map(x=>String(x[0])));
   const attendees=new Set(rows.filter(x=>batchIds.has(String(x[0]))&&dateKey_(x[1])===today).map(x=>String(x[0])));
  attendees.add(u.id);
   return {participant:{id:u.id,name:u.name,batch:u.batch},alreadyCheckedIn:checkedIn,todayCheckins:attendees.size};
 }finally{lock.releaseLock();}
}
function readProgress_(participantIds){const {p}=sheets_(),v=p.getDataRange().getValues(),o={};for(let i=1;i<v.length;i++){const x=v[i];if(!x[0]||participantIds&&!participantIds.has(String(x[0])))continue;o[String(x[0])+"_"+Number(x[1])]={checks:JSON.parse(x[3]||"{}"),priorities:JSON.parse(x[4]||"[]"),date:dateKey_(x[2])};}return o;}
function dashboard_(id){
 const u=find_(id);if(!u)throw Error("Peserta tidak ditemukan.");
 const today=Utilities.formatDate(new Date(),Session.getScriptTimeZone(),"yyyy-MM-dd");
 const batchStartDate=batchStartDate_(u.batch),batchEndDate=Utilities.formatDate(new Date(Date.parse(batchStartDate+"T00:00:00Z")+6*86400000),"GMT","yyyy-MM-dd");
  const people=batchParticipants_(u.batch),participantIds=new Set(people.map(x=>String(x[0]))),progress=readProgress_(participantIds);
 const a=attendanceSheet_(),attendanceRows=a.getLastRow()>1?a.getRange(2,1,a.getLastRow()-1,3).getValues():[];
  const attendees=[...new Set(attendanceRows.filter(x=>participantIds.has(String(x[0]))&&dateKey_(x[1])===today).map(x=>String(x[0])))];
 if(!attendees.includes(u.id))throw Error("Simpan absen hari ini sebelum membuka checklist.");
 return {participant:{id:u.id,name:u.name,batch:u.batch},batchStartDate,batchEndDate,activeChallengeDay:challengeDay_(batchStartDate,today),totalParticipants:people.length,todayCheckins:attendees.length,attendees,progress,participants:people.map(x=>({id:String(x[0]),name:String(x[2])}))};
}
function saveProgress_(b){
 const u=find_(b.id);if(!u)throw Error("Peserta tidak ditemukan.");
 const today=Utilities.formatDate(new Date(),Session.getScriptTimeZone(),"yyyy-MM-dd");
 if(!hasAttendanceToday_(u.id,today))throw Error("Simpan absen hari ini sebelum mengisi checklist.");
 const day=Number(b.day);if(!Number.isInteger(day)||day<1||day>7)throw Error("Hari challenge tidak valid.");
 const activeDay=challengeDay_(batchStartDate_(u.batch),today);
 if(day!==activeDay)throw Error("Checklist hanya dapat diubah pada hari challenge yang sedang berlangsung.");
 const {p}=sheets_(),v=p.getDataRange().getValues();let row=0;
 for(let i=1;i<v.length;i++)if(String(v[i][0])===u.id&&Number(v[i][1])===day){row=i+1;break;}
 const x=b.progress||{},vals=[u.id,day,today,JSON.stringify(x.checks||{}),JSON.stringify(x.priorities||[]),new Date()];
 if(row)p.getRange(row,1,1,6).setValues([vals]);else p.appendRow(vals);
 return dashboard_(u.id);
}
