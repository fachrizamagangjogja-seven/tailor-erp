// ==========================================
// KODE.GS - API GATEWAY ROUTER 
// ==========================================

function doGet(e) {
  if (e && e.parameter && e.parameter.action) {
    let action = e.parameter.action;
    let result = { status: "error", message: "Aksi GET tidak valid." };

    try {
      switch (action) {
        case "getDashboard":
          result = getDashboard();
          break;
        case "getProduk":
          result = getProduk();
          break;
        case "getPendingOrders":
          result = getPendingOrders();
          break;
        case "getMasterUkuran":
          result = getMasterUkuran();
          break;
        case "getMasterStatuses":
          result = getMasterStatuses();
          break;
        default:
          result = { status: "error", message: `Aksi GET '${action}' tidak dikenali.` };
      }
    } catch(err) {
      result = { status: "error", message: "Server Error: " + err.message };
    }

    return buildResponse(result.status, result.message, result.data);
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('TAILOR ERP - Versi 1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function doPost(e) {
  let result = { status: "error", message: "Aksi POST tidak valid." };

  try {
    let data = JSON.parse(e.postData.contents);
    let action = data.action;
    let payload = data.payload || {};

    switch (action) {
      case "cekLogin":
        result = cekLogin(payload);
        break;
      case "buatOrderBaru":
        result = buatOrderBaru(payload);
        break;
      case "cariCustomerLama":
        result = cariCustomerLama(payload);
        break;
      case "cariGlobal":
        result = cariGlobal(payload);
        break;
      case "getDetailOrderPrint":
        result = getDetailOrderPrint(payload);
        break;
      case "simpanUkuran":
        result = simpanUkuran(payload);
        break;
      case "importUkuranBatch":
        result = importUkuranBatch(payload);
        break;
      case "getUkuranByOrder":
        result = getUkuranByOrder(payload);
        break;
      case "hapusUkuran":
        result = hapusUkuran(payload);
        break;
      case "cariRiwayatUkuran":
        result = cariRiwayatUkuran(payload);
        break;
      case "updateOrder":
        // ========================================================
        // VALIDASI SERVER: CEK STATUS LUNAS & CEK OVERPAYMENT
        // ========================================================
        let noOrder = (payload.nomor_order || "").toString().trim();
        let nominalBayar = Number(payload.nominal_bayar) || 0;
        let tindakan = payload.tindakan_bayar || "Reguler";

        if (tindakan === "Reguler" && nominalBayar > 0) {
          let ss = SpreadsheetApp.getActiveSpreadsheet();
          let sheetOrder = ss.getSheetByName("02_ORDERS");
          
          if (sheetOrder) {
            let dataOrders = sheetOrder.getDataRange().getValues();
            let sisaTagihan = 0;
            let orderDitemukan = false;

            for (let i = 1; i < dataOrders.length; i++) {
              if ((dataOrders[i][1] || "").toString().trim() === noOrder) {
                let grandTotal = Number(dataOrders[i][12]) || 0;
                let dp = Number(dataOrders[i][13]) || 0;
                let sisaCol = Number(dataOrders[i][14]);
                
                sisaTagihan = isNaN(sisaCol) ? Math.max(0, grandTotal - dp) : sisaCol;
                orderDitemukan = true;
                break;
              }
            }

            if (orderDitemukan) {
              if (sisaTagihan <= 0) {
                result = { 
                  status: "error", 
                  message: "Gagal: Pesanan ini sudah berstatus LUNAS. Tidak dapat menerima pembayaran lagi." 
                };
                break;
              }

              if (nominalBayar > sisaTagihan) {
                result = { 
                  status: "error", 
                  message: "Gagal: Nominal bayar (Rp " + nominalBayar.toLocaleString('id-ID') + ") melebihi sisa tagihan (Rp " + sisaTagihan.toLocaleString('id-ID') + ")." 
                };
                break;
              }
            }
          }
        }

        result = updateOrder(payload);
        break;
      case "getTimeline":
        result = getTimeline(payload);
        break;
      case "getRiwayatBayar":
        result = getRiwayatBayar(payload);
        break;
      case "getLaporan":
        result = getLaporan(payload);
        break;
      default:
        result = { status: "error", message: `Aksi POST '${action}' tidak dikenali.` };
    }
  } catch(err) {
    result = { status: "error", message: "Kesalahan parsing/server: " + err.message };
  }

  let responsePayload = Object.assign({
    status: result.status,
    message: result.message || "",
    data: result.data || null,
    timestamp: Utilities.formatDate(new Date(), "GMT+7", "yyyy-MM-dd HH:mm:ss")
  }, result);

  return ContentService.createTextOutput(JSON.stringify(responsePayload))
    .setMimeType(ContentService.MimeType.JSON);
}

function getDashboardData() {
  return getDashboard();
}

function getDashboard() {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheetOrder = ss.getSheetByName("02_ORDERS");
  let sheetCust = ss.getSheetByName("01_CUSTOMERS");
  if (!sheetOrder) return { status: "error", message: "Sheet 02_ORDERS tidak ditemukan." };

  let data = sheetOrder.getDataRange().getValues();

  let custMap = {};
  if (sheetCust) {
    let dCust = sheetCust.getDataRange().getValues();
    for (let c = 1; c < dCust.length; c++) {
      let idAsli = (dCust[c][0] || "").toString().trim(); // Col A: CUST-179...
      let idKode = (dCust[c][1] || "").toString().trim(); // Col B: CUST-001
      let namaAsli = (dCust[c][2] || "").toString().trim(); // Col C: Nama Manusia (Rifan)
      if (namaAsli) {
        if (idAsli) {
          custMap[idAsli] = namaAsli;
          custMap[idAsli.toUpperCase()] = namaAsli;
        }
        if (idKode) {
          custMap[idKode] = namaAsli;
          custMap[idKode.toUpperCase()] = namaAsli;
        }
      }
    }
  }

  let today = new Date();
  let todayPrefix = "ORD-" + Utilities.formatDate(today, "GMT+7", "yyMMdd");
  let todayStr = Utilities.formatDate(today, "GMT+7", "yyyy-MM-dd");
  let todayDmy = Utilities.formatDate(today, "GMT+7", "dd/MM/yyyy");

  let countHariIni = 0;
  let nominalHariIni = 0;
  let countAktif = 0;
  let nominalAktif = 0;
  let countPiutang = 0;
  let nominalPiutang = 0;

  let prodCounts = { potong: 0, jahit: 0, finishing: 0, qc: 0, siapDiambil: 0 };
  let semuaDeadline = [];
  let notifikasi = [];
  let todayObj = new Date();
  todayObj.setHours(0, 0, 0, 0);

  for (let i = 1; i < data.length; i++) {
    let row = data[i];
    let noOrder = (row[1] || "").toString().trim();
    if (!noOrder) continue;

    // Bersihkan tanggal order
    let tglRaw = row[3];
    let tglClean = "";
    if (tglRaw instanceof Date) {
      tglClean = Utilities.formatDate(tglRaw, "GMT+7", "yyyy-MM-dd");
    } else {
      tglClean = (tglRaw || "").toString().slice(0, 10);
    }

    let tglCreated = (row[19] || "").toString();
    let grandTotal = Number(row[12]) || 0;
    let dp = Number(row[13]) || 0;
    let sisa = Number(row[14]);
    if (isNaN(sisa)) sisa = Math.max(0, grandTotal - dp);

    let statusProd = (row[8] || "").toString().trim();
    let sProdLower = statusProd.toLowerCase();

    // 1. Hitung Order Hari Ini
    if (noOrder.startsWith(todayPrefix) || tglClean === todayStr || tglCreated.includes(todayStr) || tglCreated.includes(todayDmy)) {
      countHariIni++;
      nominalHariIni += grandTotal;
    }

    // 2. Hitung Pesanan Aktif
    let isBatal = sProdLower.includes("batal");
    let isDiambil = sProdLower.includes("sudah diambil");

    if (!isBatal && !isDiambil) {
      countAktif++;
      nominalAktif += grandTotal;

      if (sisa > 0) {
        countPiutang++;
        nominalPiutang += sisa;
      }

      // Meja Produksi
      if (sProdLower.includes("potong") || sProdLower.includes("cutting")) {
        prodCounts.potong++;
      } else if (sProdLower.includes("jahit") && !sProdLower.includes("revisi")) {
        prodCounts.jahit++;
      } else if (sProdLower.includes("finish")) {
        prodCounts.finishing++;
      } else if (sProdLower.includes("qc")) {
        prodCounts.qc++;
      } else if ((sProdLower.includes("siap") && !sProdLower.includes("siap produksi")) || sProdLower.includes("selesai")) {
        prodCounts.siapDiambil++;
      }

      let deadlineRaw = row[4];
      let diffDays = 0;
      let deadlineTeks = "-";
      let badgeColor = "badge-kuning";

      if (deadlineRaw) {
        let dObj = (deadlineRaw instanceof Date) ? deadlineRaw : new Date(deadlineRaw);
        if (!isNaN(dObj.getTime())) {
          deadlineTeks = Utilities.formatDate(dObj, "GMT+7", "yyyy-MM-dd");
          dObj.setHours(0, 0, 0, 0);
          diffDays = Math.round((dObj.getTime() - todayObj.getTime()) / (1000 * 60 * 60 * 24));
        }
      }

      let isSiapDiambil = (sProdLower.includes("siap") && !sProdLower.includes("siap produksi")) || sProdLower.includes("selesai");

      if (isSiapDiambil) {
        badgeColor = "badge-hijau";
      } else if (diffDays < 0) {
        badgeColor = "badge-merah";
        notifikasi.push({ tipe: "danger", pesan: `🚨 Pesanan ${noOrder} terlambat ${Math.abs(diffDays)} hari!` });
      } else if (diffDays <= 2) {
        badgeColor = "badge-kuning";
        notifikasi.push({ tipe: "warning", pesan: `⚠️ Pesanan ${noOrder} deadline dalam ${diffDays} hari.` });
      } else {
        badgeColor = "badge-biru";
      }

      // Lookup nama customer asli manusia (bukan kode CUST-)
      let custId = (row[2] || "").toString().trim();
      let namaCustomerAsli = custMap[custId] || custMap[custId.toUpperCase()] || "";

      // Cadangan jika di sheet customer belum terdata, cek di sheet 04_ORDER_PERSONS
      if (!namaCustomerAsli) {
        let sheetPersons = ss.getSheetByName("04_ORDER_PERSONS");
        if (sheetPersons) {
          let pData = sheetPersons.getDataRange().getValues();
          for (let p = 1; p < pData.length; p++) {
            if ((pData[p][1] || "").toString().trim() === noOrder && pData[p][3]) {
              namaCustomerAsli = pData[p][3].toString().trim();
              break;
            }
          }
        }
      }

      if (!namaCustomerAsli || namaCustomerAsli.toUpperCase().startsWith("CUST-")) {
        namaCustomerAsli = "Pelanggan";
      }

      semuaDeadline.push({
        noOrder: noOrder,
        customer: namaCustomerAsli,
        deadline: deadlineTeks,
        diffDays: diffDays,
        status: statusProd || "Proses",
        warna: badgeColor
      });
    }
  }

  semuaDeadline.sort((a, b) => a.diffDays - b.diffDays);

  return {
    status: "success",
    data: {
      hariIni: { count: countHariIni, nominal: nominalHariIni },
      aktif: { count: countAktif, nominal: nominalAktif },
      belumLunas: { count: countPiutang, nominal: nominalPiutang },
      produksi: prodCounts,
      deadlineTerdekat: semuaDeadline.slice(0, 5),
      semuaDeadline: semuaDeadline,
      notifikasi: notifikasi
    }
  };
}