// ==========================================
// UTILS.GS - AUDIT LOG & SISTEM CADANGAN
// ==========================================

function getWaktuSekarang() {
  return Utilities.formatDate(new Date(), "GMT+7", "dd/MM/yyyy HH:mm:ss");
}

function catatLog(user, aksi, rincian) {
  try {
    let ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheetLog = ss.getSheetByName(SHEET_LOGS);
    if (!sheetLog) return;
    
    let logId = "LOG-" + new Date().getTime();
    sheetLog.appendRow([
      logId,
      getWaktuSekarang(),
      user || "Anonim",
      aksi || "AKSI_UMUM",
      rincian || "-"
    ]);
  } catch(e) {
    console.error("Gagal mencatat audit log:", e);
  }
}

// Pemicu Cadangan Otomatis Berbasis Waktu (Timer Trigger)
function backupDatabaseOtomatis() {
  try {
    let ss = SpreadsheetApp.getActiveSpreadsheet();
    let todayStr = Utilities.formatDate(new Date(), "GMT+7", "yyyy-MM-dd_HHmm");
    let backupName = "BACKUP_ERP_TAILOR_V2_" + todayStr;

    let folders = DriveApp.getFoldersByName(FOLDER_DRIVE_BACKUP);
    let folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(FOLDER_DRIVE_BACKUP);

    let file = DriveApp.getFileById(ss.getId());
    file.makeCopy(backupName, folder);

    catatLog("SYSTEM", "AUTO_BACKUP", `Berhasil membuat backup database: ${backupName}`);
  } catch(err) {
    console.error("Gagal backup otomatis:", err);
    catatLog("SYSTEM", "AUTO_BACKUP_ERROR", err.message);
  }
}