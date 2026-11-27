// ==========================================
// CONFIG.GS - KONFIGURASI SISTEM ERP
// ==========================================
const SPREADSHEET_ID = SpreadsheetApp.getActiveSpreadsheet().getId();

// Daftar Nama Sheet Database Relasional
const SHEET_CUSTOMERS           = "01_CUSTOMERS";
const SHEET_ORDERS              = "02_ORDERS";
const SHEET_ORDER_ITEMS         = "03_ORDER_ITEMS";
const SHEET_ORDER_PERSONS       = "04_ORDER_PERSONS";
const SHEET_MEASUREMENTS        = "05_MEASUREMENTS";
const SHEET_PAYMENTS            = "06_PAYMENTS";
const SHEET_PRODUCTION          = "07_PRODUCTION";
const SHEET_PRODUCTS            = "08_PRODUCTS";
const SHEET_PRODUCT_MEASUREMENTS= "09_PRODUCT_MEASUREMENTS";
const SHEET_STATUSES            = "10_STATUSES";
const SHEET_MASTER_UKURAN       = "MASTER_UKURAN";
const SHEET_USERS               = "11_USERS";
const SHEET_LOGS                = "12_LOGS";

// Konfigurasi Google Drive untuk Upload Foto Desain
const FOLDER_DRIVE_DESAIN       = "ERP_Tailor_Desain";
const FOLDER_DRIVE_BACKUP       = "ERP_Tailor_Backups";

function buildResponse(status, message, data) {
  return ContentService.createTextOutput(JSON.stringify({
    status: status,
    message: message || "",
    data: data || null,
    timestamp: Utilities.formatDate(new Date(), "GMT+7", "yyyy-MM-dd HH:mm:ss")
  })).setMimeType(ContentService.MimeType.JSON);
}