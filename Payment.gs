// ==========================================
// PAYMENT.GS - RIWAYAT PEMBAYARAN & KUITANSI
// ==========================================

function getRiwayatBayar(payload) {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheetPay = ss.getSheetByName(SHEET_PAYMENTS);
  let noOrder = payload.nomor_order;
  if (!sheetPay) return { status: "error", message: "Sheet payments tidak ditemukan." };

  let data = sheetPay.getDataRange().getValues();
  let list = [];
  for (let i = 1; i < data.length; i++) {
    if (data[i][2] === noOrder) {
      list.push({
        payment_id: data[i][0],
        no_kuitansi: data[i][1] || "-",
        waktu: data[i][3] ? (data[i][3] instanceof Date ? Utilities.formatDate(data[i][3], "GMT+7", "dd/MM/yyyy HH:mm") : data[i][3].toString()) : "-",
        jenis: data[i][4] || "Pembayaran",
        nominal: Number(data[i][5]) || 0,
        metode: data[i][6] || "Tunai",
        kasir: data[i][9] || "Kasir"
      });
    }
  }

  return { status: "success", data: list };
}