// ==========================================
// PRODUCTION.GS - DASHBOARD & WORKFLOW
// ==========================================

function getDashboardData() {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheetOrder = ss.getSheetByName(SHEET_ORDERS);
  let sheetCust = ss.getSheetByName(SHEET_CUSTOMERS);
  if (!sheetOrder) return { status: "error", message: "Sheet orders tidak ditemukan." };

  let dataOrder = sheetOrder.getDataRange().getValues();
  let dataCust = sheetCust ? sheetCust.getDataRange().getValues() : [];
  let custMap = {};
  for (let c = 1; c < dataCust.length; c++) {
    custMap[dataCust[c][0]] = dataCust[c][2] || "Pelanggan";
  }

  let countHariIni = 0, rpHariIni = 0;
  let countAktif = 0, rpAktif = 0;
  let countBelumLunas = 0, rpBelumLunas = 0;

  let prodCounts = { potong: 0, jahit: 0, finishing: 0, qc: 0, siapDiambil: 0 };
  let listDeadline = [];
  let notifikasi = [];

  let today = new Date();
  today.setHours(0, 0, 0, 0);
  let todayStr = Utilities.formatDate(today, "GMT+7", "yyyy-MM-dd");

  for (let i = 1; i < dataOrder.length; i++) {
    let row = dataOrder[i];
    let noOrder = row[1];
    if (!noOrder) continue;

    let custName = custMap[row[2]] || "Pelanggan";
    let tglOrder = row[3] ? Utilities.formatDate(new Date(row[3]), "GMT+7", "yyyy-MM-dd") : "";
    let deadline = row[4] ? Utilities.formatDate(new Date(row[4]), "GMT+7", "yyyy-MM-dd") : "";
    let gTotal = Number(row[12]) || 0;
    let sisa = Number(row[14]) || 0;
    let statusBayar = row[15] || "-";
    let statusProd = (row[8] || "").toString();
    let sLower = statusProd.toLowerCase();

    // 1. Order Hari Ini
    if (tglOrder === todayStr) {
      countHariIni++;
      rpHariIni += gTotal;
    }

    // 2. Order Aktif
    if (!sLower.includes("sudah diambil") && !sLower.includes("batal")) {
      countAktif++;
      rpAktif += gTotal;

      // Antrean Produksi
      if (sLower.includes("potong") || sLower.includes("cutting")) prodCounts.potong++;
      else if (sLower.includes("jahit")) prodCounts.jahit++;
      else if (sLower.includes("finish")) prodCounts.finishing++;
      else if (sLower.includes("qc")) prodCounts.qc++;
      else if (sLower.includes("siap diambil")) prodCounts.siapDiambil++;

      // Kalkulasi Deadline
      if (deadline) {
        let dDate = new Date(deadline);
        dDate.setHours(0, 0, 0, 0);
        let diffDays = Math.round((dDate.getTime() - today.getTime()) / (1000 * 60 * 60 * 24));
        let warna = diffDays < 0 ? "badge-merah" : (diffDays <= 2 ? "badge-kuning" : "badge-biru");
        if (sLower.includes("siap diambil")) warna = "badge-hijau";

        listDeadline.push({
          noOrder: noOrder,
          customer: custName,
          deadline: Utilities.formatDate(dDate, "GMT+7", "dd/MM/yyyy"),
          diffDays: diffDays,
          status: statusProd,
          warna: warna
        });

        if (diffDays < 0 && !sLower.includes("siap diambil")) {
          notifikasi.push({ tipe: "danger", pesan: `🚨 <b>${noOrder}</b> (${custName}) TERLAMBAT ${Math.abs(diffDays)} hari! (Deadline: ${Utilities.formatDate(dDate, "GMT+7", "dd/MM/yyyy")})` });
        } else if (diffDays >= 0 && diffDays <= 2 && !sLower.includes("siap diambil")) {
          notifikasi.push({ tipe: "warning", pesan: `⚠️ <b>${noOrder}</b> (${custName}) mendekati deadline (${diffDays} hari lagi).` });
        }
      }
    }

    // 3. Piutang Belum Lunas
    if (sisa > 0) {
      countBelumLunas++;
      rpBelumLunas += sisa;
    }
  }

  listDeadline.sort((a, b) => a.diffDays - b.diffDays);

  return {
    status: "success",
    data: {
      hariIni: { count: countHariIni, nominal: rpHariIni },
      aktif: { count: countAktif, nominal: rpAktif },
      belumLunas: { count: countBelumLunas, nominal: rpBelumLunas },
      produksi: prodCounts,
      deadlineTerdekat: listDeadline.slice(0, 5),
      semuaDeadline: listDeadline,
      notifikasi: notifikasi
    }
  };
}

function updateOrder(p) {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheetOrder = ss.getSheetByName(SHEET_ORDERS);
  let sheetPay = ss.getSheetByName(SHEET_PAYMENTS);
  let sheetProd = ss.getSheetByName(SHEET_PRODUCTION);
  let user = p.user || "Anonim";
  let waktuSekarang = getWaktuSekarang();
  let noOrderTarget = p.nomor_order;

  let dOrder = sheetOrder.getDataRange().getValues();
  let rowIndex = -1;
  let rowData = null;

  for (let i = 1; i < dOrder.length; i++) {
    if (dOrder[i][1] === noOrderTarget) {
      rowIndex = i + 1;
      rowData = dOrder[i];
      break;
    }
  }
  if (rowIndex === -1) return { status: "error", message: "Nomor order tidak ditemukan." };

  let grandTotal = Number(rowData[12]) || 0;
  let dpLama = Number(rowData[13]) || 0;
  let statusBayarLama = rowData[15] || "Belum Bayar";
  let statusProdLama = rowData[8] || "-";

  let statusProdBaru = p.status_produksi ? p.status_produksi : statusProdLama;

  // Kelola Transaksi Pembayaran
  let nominalBayar = Number(p.nominal_bayar) || 0;
  let dpBaru = dpLama;
  let statusBayarBaru = statusBayarLama;

  if (nominalBayar > 0) {
    if (p.tindakan_bayar === "Refund") {
      dpBaru = Math.max(0, dpLama - nominalBayar);
      let payId = "REF-" + new Date().getTime();
      let payRec = "REF-REC-" + ("000" + sheetPay.getLastRow()).slice(-3);
      sheetPay.appendRow([
        payId, payRec, noOrderTarget, waktuSekarang, "Refund", -nominalBayar,
        p.metode_bayar || "Tunai", "-", p.catatan_update || "Pengembalian dana pelanggan",
        user, waktuSekarang
      ]);
    } else {
      dpBaru = dpLama + nominalBayar;
      let payId = "PAY-" + new Date().getTime();
      let payRec = "PAY-REC-" + ("000" + sheetPay.getLastRow()).slice(-3);
      sheetPay.appendRow([
        payId, payRec, noOrderTarget, waktuSekarang, (dpBaru >= grandTotal ? "Pelunasan" : "Cicilan"),
        nominalBayar, p.metode_bayar || "Tunai", "-", p.catatan_update || "Pembayaran cicilan/pelunasan",
        user, waktuSekarang
      ]);
    }

    let sisaBaru = Math.max(0, grandTotal - dpBaru);
    statusBayarBaru = sisaBaru === 0 ? "Lunas" : (dpBaru > 0 ? (dpBaru >= grandTotal ? "Lunas" : "DP") : "Belum Bayar");

    sheetOrder.getRange(rowIndex, 14).setValue(dpBaru);
    sheetOrder.getRange(rowIndex, 15).setValue(sisaBaru);
    sheetOrder.getRange(rowIndex, 16).setValue(statusBayarBaru);
  }

  // Update Status Alur Pengerjaan Produksi
  if (p.status_produksi && p.status_produksi !== statusProdLama) {
    sheetOrder.getRange(rowIndex, 9).setValue(statusProdBaru);
    sheetOrder.getRange(rowIndex, 21).setValue(waktuSekarang);

    if (sheetProd) {
      sheetProd.appendRow([
        "PROD-" + new Date().getTime(), noOrderTarget, statusProdBaru, "Selesai",
        waktuSekarang, waktuSekarang, user, p.catatan_update || "Update alur pengerjaan"
      ]);
    }
  }

  catatLog(user, "UPDATE_ORDER", `Update order ${noOrderTarget}: Status Prod (${statusProdBaru}), Bayar (${nominalBayar})`);
  return { status: "success", message: `Perubahan pesanan ${noOrderTarget} berhasil disimpan!` };
}

function getMasterStatuses() {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_STATUSES);
  if (!sheet) return { status: "error", message: "Sheet 10_STATUSES tidak ditemukan." };

  let data = sheet.getDataRange().getValues();
  let list = [];

  for (let i = 1; i < data.length; i++) {
    let type = (data[i][0] || "production").toString().trim().toLowerCase();
    let code = (data[i][1] || "").toString().trim();
    let name = (data[i][2] || "").toString().trim();
    let seq  = Number(data[i][3]) || i;
    let aktif = (data[i][4] !== undefined && data[i][4] !== null) ? data[i][4].toString().toLowerCase() : "true";

    // Ambil data yang aktif dan memiliki nama status
    if (name && (aktif === "true" || aktif === "ya" || aktif === "1")) {
      list.push({
        status_id: code,
        status_name: name,
        status_type: type,
        sequence: seq
      });
    }
  }

  // Urutkan tahapan sesuai urutan pengerjaan (sequence)
  list.sort((a, b) => a.sequence - b.sequence);
  return { status: "success", data: list };
}

function getTimeline(payload) {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheetProd = ss.getSheetByName(SHEET_PRODUCTION);
  let noOrder = payload.nomor_order;

  let data = sheetProd.getDataRange().getValues();
  let list = [];
  for (let i = 1; i < data.length; i++) {
    if (data[i][1] === noOrder) {
      list.push({
        status: data[i][2] || "-",
        waktu: data[i][4] ? (data[i][4] instanceof Date ? Utilities.formatDate(data[i][4], "GMT+7", "dd/MM/yyyy HH:mm") : data[i][4].toString()) : "-",
        petugas: data[i][6] || "Petugas",
        catatan: data[i][7] || "-"
      });
    }
  }
  return { status: "success", data: list };
}