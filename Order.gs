// =======================================================
// ORDER.GS - SISTEM ORDER, FOTO DRIVE & DASHBOARD 
// =======================================================

function getDashboardData() {
  return getDashboard();
}

function getDashboard() {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheetOrder = ss.getSheetByName("02_ORDERS");
  if (!sheetOrder) return { status: "error", message: "Sheet 02_ORDERS tidak ditemukan." };

  let data = sheetOrder.getDataRange().getValues();
  let today = new Date();
  
  // Deteksi prefix hari ini: misal "ORD-261006"
  let todayPrefix = "ORD-" + Utilities.formatDate(today, "GMT+7", "yyMMdd");
  let todayYmd = Utilities.formatDate(today, "GMT+7", "yyyy-MM-dd");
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

    let grandTotal = Number(row[12]) || Number(row[9]) || 0;
    let dp = Number(row[13]) || Number(row[10]) || 0;
    let sisa = Number(row[14]);
    if (isNaN(sisa)) sisa = Math.max(0, grandTotal - dp);

    let statusProd = (row[8] || "").toString().trim();
    let sProdLower = statusProd.toLowerCase();

    // A. HITUNG ORDER HARI INI 
    let tglOrderStr = (row[3] || "").toString();
    let tglCreatedStr = (row[19] || "").toString();

    if (noOrder.startsWith(todayPrefix) || 
        tglOrderStr.includes(todayYmd) || tglOrderStr.includes(todayDmy) ||
        tglCreatedStr.includes(todayYmd) || tglCreatedStr.includes(todayDmy)) {
      countHariIni++;
      nominalHariIni += grandTotal;
    }

    // B. HITUNG PESANAN AKTIF
    let isBatal = sProdLower.includes("batal");
    let isDiambil = sProdLower.includes("sudah diambil");

    if (!isBatal && !isDiambil) {
      countAktif++;
      nominalAktif += grandTotal;

      if (sisa > 0) {
        countPiutang++;
        nominalPiutang += sisa;
      }

      if (sProdLower.includes("potong") || sProdLower.includes("cutting")) prodCounts.potong++;
      else if (sProdLower.includes("jahit") && !sProdLower.includes("revisi")) prodCounts.jahit++;
      else if (sProdLower.includes("finish")) prodCounts.finishing++;
      else if (sProdLower.includes("qc")) prodCounts.qc++;
      else if (sProdLower.includes("siap") || sProdLower.includes("selesai")) prodCounts.siapDiambil++;

      // Hitung selisih deadline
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

      if (sProdLower.includes("siap") || sProdLower.includes("selesai")) {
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

      semuaDeadline.push({
        noOrder: noOrder,
        customer: (row[2] || "Pelanggan").toString(),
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

// 3. FUNGSI AMBIL DAFTAR PESANAN 
function getPendingOrders() {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheetOrder = ss.getSheetByName("02_ORDERS");
  let sheetCust = ss.getSheetByName("01_CUSTOMERS");

  if (!sheetOrder) return { status: "error", message: "Sheet 02_ORDERS tidak ditemukan." };

  let data = sheetOrder.getDataRange().getValues();
  if (data.length <= 1) return { status: "success", data: [] };

  // Ambil data pelanggan dari 01_CUSTOMERS
  let custMap = {};
  if (sheetCust) {
    let custData = sheetCust.getDataRange().getValues();
    for (let c = 1; c < custData.length; c++) {
      let idAsli = (custData[c][0] || "").toString().trim(); // Col A
      let idKode = (custData[c][1] || "").toString().trim(); // Col B (CUST-024)
      let namaAsli = (custData[c][2] || "").toString().trim(); // Col C (Nama Orang)
      let noHp = (custData[c][3] || "").toString().trim();    // Col D

      if (namaAsli) {
        if (idAsli) custMap[idAsli] = { nama: namaAsli, hp: noHp };
        if (idKode) custMap[idKode] = { nama: namaAsli, hp: noHp };
      }
    }
  }

  let list = [];

  for (let i = 1; i < data.length; i++) {
    let row = data[i];
    let noOrder = (row[1] || "").toString().trim();
    if (!noOrder) continue;

    let custId = (row[2] || "").toString().trim();
    let custObj = custMap[custId] || {};
    
    // Pastikan yang tampil adalah nama orang, bukan CUST-xxx
    let namaCustomer = custObj.nama || "";
    if (!namaCustomer || namaCustomer.toUpperCase().startsWith("CUST-")) {
      namaCustomer = "Pelanggan";
    }

    let tglOrder = (row[3] instanceof Date) ? Utilities.formatDate(row[3], "GMT+7", "yyyy-MM-dd") : (row[3] || "-").toString().slice(0, 10);
    let deadline = (row[4] instanceof Date) ? Utilities.formatDate(row[4], "GMT+7", "yyyy-MM-dd") : (row[4] || "-").toString().slice(0, 10);
    let produk = (row[5] || "-").toString().trim();
    let statusProd = (row[8] || "Siap Produksi").toString().trim();

    let grandTotal = Number(row[12]) || 0;
    let dpDibayar = Number(row[13]) || 0;
    let sisaTagihan = Number(row[14]);
    if (isNaN(sisaTagihan)) sisaTagihan = Math.max(0, grandTotal - dpDibayar);

    let statusBayar = (row[15] || row[7] || "").toString().trim();
    if (!statusBayar || !isNaN(Number(statusBayar))) {
      statusBayar = sisaTagihan <= 0 ? "Lunas" : (dpDibayar > 0 ? "DP" : "Belum Bayar");
    }

    // Pindai seluruh kolom pada baris ini untuk menemukan URL Google Drive / Foto
    let linkFotoDesain = "";
    for (let k = 0; k < row.length; k++) {
      let cellStr = (row[k] || "").toString().trim();
      if (cellStr.includes("drive.google.com") || cellStr.startsWith("http://") || cellStr.startsWith("https://")) {
        linkFotoDesain = cellStr;
        break;
      }
    }

    let sProdLower = statusProd.toLowerCase();
    let sBayarLower = statusBayar.toLowerCase();
    let isBatal = sProdLower.includes("batal");
    let isSudahDiambil = sProdLower.includes("sudah diambil");
    let isLunas = sBayarLower === "lunas" || sisaTagihan <= 0;

    if (!(isBatal || (isSudahDiambil && isLunas))) {
      list.push({
        nomor_order: noOrder,
        customer_id: custId,
        nama_customer: namaCustomer,
        no_hp: custObj.hp || "",
        produk: produk,
        status_produksi: statusProd,
        status_bayar: statusBayar,
        grand_total: grandTotal,
        dp_dibayar: dpDibayar,
        sisa_tagihan: sisaTagihan,
        deadline: deadline,
        tgl_order: tglOrder,
        foto_desain: linkFotoDesain
      });
    }
  }

  return { status: "success", data: list };
}

// 4. FUNGSI ORDER BARU DENGAN UPLOAD GOOGLE DRIVE
function buatOrderBaru(p) {
  let lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000); 
  } catch (e) {
    return { status: "error", message: "Server sibuk. Silakan coba kembali." };
  }

  try {
    let ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheetOrder = ss.getSheetByName("02_ORDERS");
    let sheetCust = ss.getSheetByName("01_CUSTOMERS");
    let sheetOrderItems = ss.getSheetByName("03_ORDER_ITEMS");
    let sheetProd = ss.getSheetByName("07_PRODUCTION");
    let sheetPay = ss.getSheetByName("06_PAYMENTS");

    let dataOrder = sheetOrder.getDataRange().getValues();
    let dataCust = sheetCust.getDataRange().getValues();
    
    let user = p.user || "Anonim";
    let waktuSekarang = Utilities.formatDate(new Date(), "GMT+7", "yyyy-MM-dd HH:mm:ss");
    let today = new Date();
    let datePrefix = Utilities.formatDate(today, "GMT+7", "yyMMdd");
    let prefix = "ORD-" + datePrefix + "-";

    // Nomor urut harian
    let maxSeq = 0;
    for (let i = 1; i < dataOrder.length; i++) {
      let existingNo = (dataOrder[i][1] || "").toString();
      if (existingNo.startsWith(prefix)) {
        let parts = existingNo.split("-");
        if (parts.length >= 3) {
          let seq = parseInt(parts[2], 10);
          if (!isNaN(seq) && seq > maxSeq) maxSeq = seq;
        }
      }
    }
    let noOrder = prefix + ("000" + (maxSeq + 1)).slice(-3);

    // Simpan customer jika baru
    let custId = p.customer_id;
    if (!custId) {
      custId = "CUST-" + new Date().getTime();
      let custCode = "CUST-" + ("000" + dataCust.length).slice(-3);
      let rawHp = (p.no_hp || "").toString().trim();
      let noHpSimpan = rawHp ? (rawHp.startsWith("'") ? rawHp : "'" + rawHp) : "-";

      sheetCust.appendRow([
        custId, custCode, p.nama.trim(), noHpSimpan, p.email || "", p.alamat || "",
        p.jenis_customer || "Individual", p.nama_perusahaan || "", "", waktuSekarang, waktuSekarang
      ]);
    }

    // Simpan foto ke Google Drive
    let linkFoto = "";
    if (p.foto_base64 && typeof p.foto_base64 === "string" && p.foto_base64.length > 50) {
      try {
        let folderName = "TAILOR_ERP_DESAIN";
        let folders = DriveApp.getFoldersByName(folderName);
        let folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);

        let base64Data = p.foto_base64;
        let contentType = "image/jpeg";
        if (base64Data.includes("base64,")) {
          let splitMime = base64Data.split("base64,")[0];
          let match = splitMime.match(/:(.*?);/);
          if (match) contentType = match[1];
          base64Data = base64Data.split("base64,")[1];
        }

        let decoded = Utilities.base64Decode(base64Data);
        let namaFile = p.foto_nama || ("desain_" + noOrder + ".jpg");
        let blob = Utilities.newBlob(decoded, contentType, noOrder + "_" + namaFile);
        let file = folder.createFile(blob);
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        linkFoto = file.getUrl();
      } catch (errFoto) {
        console.error("Gagal simpan foto Drive: " + errFoto);
      }
    }

    let items = p.items || [];
    let ringkasanItem = items.map(it => `${it.nama_produk} (${it.qty} pcs)`).join(", ");
    let namaOrderFinal = p.nama_order_judul ? `${p.nama_order_judul} - ${ringkasanItem}` : ringkasanItem;

    let subtotal = Number(p.subtotal) || 0;
    let diskon = Number(p.diskon) || 0;
    let biayaTambahan = Number(p.biaya_tambahan) || 0;
    let grandTotal = Number(p.grand_total) || Math.max(0, subtotal - diskon + biayaTambahan);
    let dpDibayar = Number(p.dp_dibayar) || 0;
    let sisaBayar = Math.max(0, grandTotal - dpDibayar);
    
    let statusBayarText = sisaBayar === 0 ? "Lunas" : (dpDibayar > 0 ? "DP" : "Belum Bayar");
    let statusProduksiAwal = "Menunggu Ukuran";
    let orderId = "ORD-" + new Date().getTime();

    let tglOrderClean = p.tanggal_order || Utilities.formatDate(today, "GMT+7", "yyyy-MM-dd");
    let tglDeadlineClean = p.tanggal_deadline || tglOrderClean;

    sheetOrder.appendRow([
      orderId, noOrder, custId, tglOrderClean, tglDeadlineClean, namaOrderFinal,
      p.jenis_order, statusBayarText, statusProduksiAwal, subtotal, diskon, biayaTambahan,
      grandTotal, dpDibayar, sisaBayar, statusBayarText, p.pengambilan,
      p.catatan || (p.keterangan_order ? `Ket: ${p.keterangan_order}` : ""),
      user, waktuSekarang, waktuSekarang, linkFoto
    ]);

    if (sheetOrderItems && items.length > 0) {
      for (let j = 0; j < items.length; j++) {
        let it = items[j];
        sheetOrderItems.appendRow([
          "ITEM-" + new Date().getTime() + "-" + (j + 1), noOrder, "-", it.nama_produk,
          it.model || "Formal", "-", "-", Number(it.qty) || 1, Number(it.harga) || 0,
          0, Number(it.subtotal) || 0, it.catatan || ""
        ]);
      }
    }

    if (sheetProd) {
      sheetProd.appendRow([
        "PROD-" + new Date().getTime(), noOrder, "Order Dibuat", "Selesai",
        waktuSekarang, waktuSekarang, user, "Pesanan baru dibuat."
      ]);
    }

    if (dpDibayar > 0 && sheetPay) {
      let payRec = "PAY-REC-" + ("000" + sheetPay.getLastRow()).slice(-3);
      sheetPay.appendRow([
        "PAY-" + new Date().getTime(), payRec, noOrder, waktuSekarang, "DP Awal", dpDibayar,
        p.metode_bayar_dp || "Tunai", "-", "Pembayaran DP awal", user, waktuSekarang
      ]);
    }

    if (typeof catatLog === "function") {
      catatLog(user, "ORDER_BARU", `Order baru: ${noOrder}`);
    }

    return { status: "success", message: `Order berhasil disimpan: ${noOrder}`, data: { nomor_order: noOrder } };

  } catch (error) {
    return { status: "error", message: error.message };
  } finally {
    lock.releaseLock();
  }
}

// 5. FUNGSI UPDATE ORDER (Bayar & Status Meja Jahit)
function updateOrder(payload) {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheetOrder = ss.getSheetByName("02_ORDERS");
  let sheetProd = ss.getSheetByName("07_PRODUCTION");
  let sheetPay = ss.getSheetByName("06_PAYMENTS");
  let user = payload.user || "Anonim";
  let noOrder = payload.nomor_order;
  let waktuSekarang = Utilities.formatDate(new Date(), "GMT+7", "yyyy-MM-dd HH:mm:ss");

  if (!sheetOrder) return { status: "error", message: "Sheet 02_ORDERS tidak ditemukan." };

  let dataOrder = sheetOrder.getDataRange().getValues();
  let rowFound = -1;

  for (let i = 1; i < dataOrder.length; i++) {
    if (dataOrder[i][1] === noOrder) {
      rowFound = i + 1;
      break;
    }
  }

  if (rowFound === -1) return { status: "error", message: "Nomor order tidak ditemukan." };

  if (payload.status_produksi) {
    sheetOrder.getRange(rowFound, 9).setValue(payload.status_produksi);
    sheetOrder.getRange(rowFound, 21).setValue(waktuSekarang);

    if (sheetProd) {
      sheetProd.appendRow([
        "PROD-" + new Date().getTime(), noOrder, payload.status_produksi, "Selesai",
        waktuSekarang, waktuSekarang, user, payload.catatan_update || "Update alur produksi"
      ]);
    }
  }

  let nom = Number(payload.nominal_bayar) || 0;
  if (nom > 0) {
    let currentSisa = Number(dataOrder[rowFound - 1][14]) || 0;
    let currentDp = Number(dataOrder[rowFound - 1][13]) || 0;
    let newSisa = Math.max(0, currentSisa - nom);
    let newDp = currentDp + nom;
    let newStatusBayar = newSisa <= 0 ? "Lunas" : "DP";

    sheetOrder.getRange(rowFound, 14).setValue(newDp);
    sheetOrder.getRange(rowFound, 15).setValue(newSisa);
    sheetOrder.getRange(rowFound, 8).setValue(newStatusBayar);
    sheetOrder.getRange(rowFound, 16).setValue(newStatusBayar);

    if (sheetPay) {
      let payRec = "PAY-REC-" + ("000" + sheetPay.getLastRow()).slice(-3);
      sheetPay.appendRow([
        "PAY-" + new Date().getTime(), payRec, noOrder, waktuSekarang, "Pelunasan", nom,
        payload.metode_bayar || "Tunai", user, payload.catatan_update || "Pelunasan kasir", user, waktuSekarang
      ]);
    }
  }

  if (typeof catatLog === "function") {
    catatLog(user, "UPDATE_ORDER", `Update order ${noOrder}`);
  }

  return { status: "success", message: "Perubahan pesanan berhasil disimpan!" };
}

function getProduk() {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // 1. Cari sheet produk dengan toleransi berbagai nama
  let sheet = ss.getSheetByName("08_PRODUCTS") || 
              ss.getSheetByName("08_PRODUK") || 
              ss.getSheetByName("PRODUCTS") || 
              ss.getSheetByName("PRODUK");

  if (!sheet) {
    let allSheets = ss.getSheets();
    for (let s of allSheets) {
      let sName = s.getName().toLowerCase();
      if (sName.includes("produk") || sName.includes("product")) {
        sheet = s;
        break;
      }
    }
  }

  let list = [];

  // 2. Jika sheet ada dan ada datanya, baca dinamis berdasarkan header
  if (sheet && sheet.getLastRow() > 1) {
    let data = sheet.getDataRange().getValues();
    let headers = data[0].map(h => (h || "").toString().toLowerCase().trim());
    
    let colNama = headers.findIndex(h => h.includes("nama") || h.includes("produk") || h.includes("item") || h.includes("name"));
    let colHarga = headers.findIndex(h => h.includes("harga") || h.includes("price") || h.includes("tarif") || h.includes("biaya"));
    let colKat = headers.findIndex(h => h.includes("kategori") || h.includes("category") || h.includes("jenis"));
    let colId = headers.findIndex(h => h.includes("id") || h.includes("kode"));

    if (colNama === -1) colNama = 1;
    if (colHarga === -1) colHarga = (colNama === 1) ? 3 : 2;

    for (let i = 1; i < data.length; i++) {
      let nm = (data[i][colNama] || "").toString().trim();
      if (!nm) {
        for (let c = 0; c < data[i].length; c++) {
          let val = (data[i][c] || "").toString().trim();
          if (val && isNaN(val) && val.length > 2 && !val.toUpperCase().startsWith("PRD-")) {
            nm = val;
            break;
          }
        }
      }

      if (nm) {
        let hrg = Number(data[i][colHarga]) || 0;
        if (hrg === 0) {
          for (let c = 0; c < data[i].length; c++) {
            let valNum = Number(data[i][c]);
            if (!isNaN(valNum) && valNum > 1000) { hrg = valNum; break; }
          }
        }
        let kat = colKat !== -1 ? (data[i][colKat] || "-").toString().trim() : "-";
        let pid = colId !== -1 ? (data[i][colId] || ("PRD-" + i)).toString() : ("PRD-" + i);

        list.push({ id: pid, nama: nm, kategori: kat, harga: hrg });
      }
    }
  }

  // 3. Cadangan Master Produk jika sheet kosong / belum dibuat
  if (list.length === 0) {
    list = [
      { id: "PRD-001", nama: "Setelan Jas Formal", kategori: "Setelan", harga: 750000 },
      { id: "PRD-002", nama: "Jas Formal", kategori: "Jas", harga: 500000 },
      { id: "PRD-003", nama: "Celana Formal", kategori: "Celana", harga: 250000 },
      { id: "PRD-004", nama: "Kemeja Lengan Panjang", kategori: "Kemeja", harga: 200000 },
      { id: "PRD-005", nama: "Kemeja Lengan Pendek", kategori: "Kemeja", harga: 180000 },
      { id: "PRD-006", nama: "Rompi / Vest", kategori: "Rompi", harga: 150000 },
      { id: "PRD-007", nama: "Safari / PDH", kategori: "Seragam", harga: 350000 },
      { id: "PRD-008", nama: "Batik Lengan Panjang", kategori: "Batik", harga: 250000 }
    ];

    // Otomatis masukkan ke Google Sheets agar database terisi
    try {
      if (!sheet) {
        sheet = ss.insertSheet("08_PRODUCTS");
        sheet.appendRow(["product_id", "nama_produk", "kategori", "harga"]);
      } else if (sheet.getLastRow() <= 1) {
        sheet.clearContents();
        sheet.appendRow(["product_id", "nama_produk", "kategori", "harga"]);
      }
      if (sheet.getLastRow() <= 1) {
        list.forEach(p => sheet.appendRow([p.id, p.nama, p.kategori, p.harga]));
      }
    } catch(errSheet) {
      console.warn("Gagal auto-seed sheet:", errSheet);
    }
  }

  return { status: "success", data: list };
}

function getDetailOrderPrint(payload) {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheetOrder = ss.getSheetByName("02_ORDERS");
  let sheetItems = ss.getSheetByName("03_ORDER_ITEMS");
  let sheetCust = ss.getSheetByName("01_CUSTOMERS");
  let noOrder = (payload.nomor_order || "").toString().trim();

  if (!sheetOrder) return { status: "error", message: "Sheet 02_ORDERS tidak ditemukan." };

  let dOrder = sheetOrder.getDataRange().getValues();
  let rowOrder = null;
  for (let i = 1; i < dOrder.length; i++) {
    if ((dOrder[i][1] || "").toString().trim() === noOrder) {
      rowOrder = dOrder[i];
      break;
    }
  }

  if (!rowOrder) return { status: "error", message: "Nomor order tidak ditemukan." };

  // Ambil nama customer asli manusia
  let custName = "Pelanggan";
  if (sheetCust) {
    let dCust = sheetCust.getDataRange().getValues();
    let targetId = (rowOrder[2] || "").toString().trim();
    for (let c = 1; c < dCust.length; c++) {
      let id1 = (dCust[c][0] || "").toString().trim();
      let id2 = (dCust[c][1] || "").toString().trim();
      if (id1 === targetId || id2 === targetId) {
        custName = dCust[c][2] || "Pelanggan";
        break;
      }
    }
  }

  // Ambil rincian produk pesanan
  let items = [];
  if (sheetItems) {
    let dItems = sheetItems.getDataRange().getValues();
    for (let j = 1; j < dItems.length; j++) {
      if ((dItems[j][1] || "").toString().trim() === noOrder) {
        items.push({
          nama_produk: dItems[j][3] || "Produk",
          model: dItems[j][4] || "Formal",
          qty: Number(dItems[j][7]) || 1,
          harga: Number(dItems[j][8]) || 0,
          subtotal: Number(dItems[j][10]) || 0
        });
      }
    }
  }

  // Cadangan jika sheet item belum mencatat rincian
  if (items.length === 0) {
    items.push({
      nama_produk: rowOrder[5] || "Pesanan Tailor",
      model: "Formal",
      qty: 1,
      harga: Number(rowOrder[12]) || 0,
      subtotal: Number(rowOrder[12]) || 0
    });
  }

  let tglOrderStr = rowOrder[3] instanceof Date 
    ? Utilities.formatDate(rowOrder[3], "GMT+7", "dd/MM/yyyy") 
    : (rowOrder[3] || "-").toString().slice(0, 10);

  let grandTotal = Number(rowOrder[12]) || 0;
  let dpDibayar = Number(rowOrder[13]) || 0;
  let sisaTagihan = Number(rowOrder[14]);
  if (isNaN(sisaTagihan)) sisaTagihan = Math.max(0, grandTotal - dpDibayar);

  return {
    status: "success",
    data: {
      nomor_order: noOrder,
      customer: custName,
      tanggal_order: tglOrderStr,
      subtotal: Number(rowOrder[9]) || grandTotal,
      grand_total: grandTotal,
      dp_dibayar: dpDibayar,
      sisa_tagihan: sisaTagihan,
      items: items
    }
  };
}