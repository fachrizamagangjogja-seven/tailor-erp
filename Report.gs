// ==========================================
// REPORT.GS - LAPORAN & AUDIT DATA
// ==========================================

function getLaporan(p) {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  let jenis = p.jenis || "Penjualan";
  let sheetName = "";

  switch (jenis) {
    case "Customer": sheetName = SHEET_CUSTOMERS; break;
    case "Penjualan": sheetName = SHEET_ORDERS; break;
    case "RincianItem": sheetName = SHEET_ORDER_ITEMS; break;
    case "OrderPersons": sheetName = SHEET_ORDER_PERSONS; break;
    case "Ukuran": sheetName = SHEET_MEASUREMENTS; break;
    case "Pembayaran": sheetName = SHEET_PAYMENTS; break;
    case "Produksi": sheetName = SHEET_PRODUCTION; break;
    case "Produk": sheetName = SHEET_PRODUCTS; break;
    case "ProductMeasurements": sheetName = SHEET_PRODUCT_MEASUREMENTS; break;
    case "Statuses": sheetName = SHEET_STATUSES; break;
    case "MasterUkuran": sheetName = SHEET_MASTER_UKURAN; break;
    case "AuditLog": sheetName = SHEET_LOGS; break;
    case "Piutang": sheetName = SHEET_ORDERS; break;
    default: sheetName = SHEET_ORDERS;
  }

  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) return { status: "error", message: `Sheet '${sheetName}' tidak ditemukan.` };

  let rawData = sheet.getDataRange().getValues();
  if (rawData.length <= 1) {
    return { status: "success", data: rawData, jenis: jenis, message: "Data masih kosong." };
  }

  let header = rawData[0];
  let rows = rawData.slice(1);

  // 1. Khusus Laporan Piutang: ambil order yang belum lunas (sisa > 0)
  if (jenis === "Piutang") {
    rows = rows.filter(r => (Number(r[14]) || 0) > 0);
  }

  // 2. DATA TERBARU DI PALING ATAS (Descending)
  // Untuk log aktivitas, pembayaran, produksi, dan order penjualan
  if (["AuditLog", "Produksi", "Pembayaran", "Penjualan", "RincianItem", "Piutang"].includes(jenis)) {
    rows.reverse();
  }

  return {
    status: "success",
    jenis: jenis,
    data: [header].concat(rows)
  };
}

function buildLaporanPiutang(ss) {
  let sheetOrder = ss.getSheetByName(SHEET_ORDERS);
  let sheetCust = ss.getSheetByName(SHEET_CUSTOMERS);
  let dOrder = sheetOrder.getDataRange().getValues();
  let dCust = sheetCust ? sheetCust.getDataRange().getValues() : [];

  let custMap = {};
  for (let c = 1; c < dCust.length; c++) {
    custMap[dCust[c][0]] = {
      nama: dCust[c][2] || "-",
      hp: dCust[c][3] ? dCust[c][3].toString().replace(/^'/, '') : "-"
    };
  }

  let hasil = [
    ["No. Order", "Customer", "No. WhatsApp", "Tanggal Order", "Deadline", "Total Tagihan", "DP / Terbayar", "Sisa Piutang", "Status Bayar"]
  ];

  for (let i = 1; i < dOrder.length; i++) {
    let sisa = Number(dOrder[i][14]) || 0;
    if (sisa > 0) {
      let cInfo = custMap[dOrder[i][2]] || { nama: "-", hp: "-" };
      hasil.push([
        dOrder[i][1],
        cInfo.nama,
        cInfo.hp,
        dOrder[i][3] ? Utilities.formatDate(new Date(dOrder[i][3]), "GMT+7", "dd/MM/yyyy") : "-",
        dOrder[i][4] ? Utilities.formatDate(new Date(dOrder[i][4]), "GMT+7", "dd/MM/yyyy") : "-",
        dOrder[i][12],
        dOrder[i][13],
        sisa,
        dOrder[i][15]
      ]);
    }
  }

  return { status: "success", data: hasil, jenis: "Piutang" };
}