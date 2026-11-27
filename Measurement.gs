// ==========================================
// MEASUREMENT.GS - MANAJEMEN UKURAN FISIK
// ==========================================

function getMasterUkuran() {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_MASTER_UKURAN);
  if (!sheet) return { status: "error", message: "Sheet MASTER_UKURAN tidak ditemukan." };

  let data = sheet.getDataRange().getValues();
  let list = [];
  for (let i = 1; i < data.length; i++) {
    if (data[i][1]) {
      list.push({
        kategori: data[i][0] || "Umum",
        nama_ukuran: data[i][1],
        satuan: data[i][2] || "cm"
      });
    }
  }
  return { status: "success", data: list };
}


function simpanUkuran(p) {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheetMeas = ss.getSheetByName(SHEET_MEASUREMENTS);
  let sheetPersons = ss.getSheetByName(SHEET_ORDER_PERSONS);
  let sheetOrder = ss.getSheetByName(SHEET_ORDERS);
  let sheetProd = ss.getSheetByName(SHEET_PRODUCTION);
  let user = p.user || "Anonim";
  let waktuSekarang = getWaktuSekarang();

  let personId = "PERS-" + new Date().getTime();
  let nextUrut = 1;
  let detail = p.ukuran_detail || {};

  // 1. Ekstraksi seluruh titik ukur dari form
  let tb = detail["Tinggi Badan"] || "";
  let bb = detail["Berat Badan"] || "";
  let ld = detail["Lingkar Dada"] || detail["Lingkar Badan"] || "";
  let lp = detail["Lingkar Pinggang"] || detail["Lingkar Perut"] || "";
  let lb = detail["Lebar Bahu"] || "";
  let pl = detail["Panjang Tangan / Lengan"] || detail["Panjang Lengan"] || "";
  let pb = detail["Panjang Jas"] || detail["Panjang Kemeja"] || detail["Panjang Jaket"] || detail["Panjang Baju"] || "";
  let pc = detail["Panjang Celana"] || "";
  let lPinggul = detail["Lingkar Pinggul"] || "";
  let paha = detail["Lingkar Paha"] || detail["Paha"] || "";
  let pesak = detail["Pesak"] || detail["Pesak"] || "";
  let lKerung = detail["Lingkar Kerung Lengan"] || "";
  let lBawah = detail["Lingkar Bawah Kaki"] || "";

  // 2. Simpan ke 04_ORDER_PERSONS
  if (sheetPersons) {
    let dPersons = sheetPersons.getDataRange().getValues();
    for (let i = 1; i < dPersons.length; i++) {
      if (dPersons[i][1] === p.nomor_order) nextUrut++;
    }
    sheetPersons.appendRow([
      personId, p.nomor_order, nextUrut, p.nama_orang, "-",
      p.kategori || "Pria", tb, bb, p.ukuran_standar || "Custom",
      p.catatan_ukuran || ""
    ]);
  }

  // 3. Simpan ke 05_MEASUREMENTS (Tepat 28 Kolom A s/d AB)
  let measId = "MEAS-" + new Date().getTime();
  let rowMeasurement = [
    measId,                       // Col A: measurement_id
    p.nomor_order,                // Col B: order_no
    p.nama_orang,                 // Col C: nama_orang
    p.kategori || "Pria",         // Col D: measurement_type (Gender)
    p.jenis_baju,                 // Col E: measurement_name (Pakaian)
    p.ukuran_standar || "Custom", // Col F: value (Size)
    "cm",                         // Col G: unit
    ld,                           // Col H: linkar_badan
    lp,                           // Col I: lingkar_pinggang
    lb,                           // Col J: lebar_bahu
    pl,                           // Col K: panjang_lengan
    pb,                           // Col L: panjang_baju
    pc,                           // Col M: panjang_celana
    waktuSekarang,                // Col N: created_at
    waktuSekarang,                // Col O: updated_at
    tb,                           // Col P: tinggi_badan
    bb,                           // Col Q: berat_badan
    lPinggul,                     // Col R: lingkar_pinggul
    "",                           // Col S: panjang_bahu
    lKerung,                      // Col T: lingkar_lengan (Kerung Lengan)
    "",                           // Col U: panjang_punggung
    paha,                         // Col V: paha
    "",                           // Col W: lutut
    lBawah,                       // Col X: lingkar_bawah (Bawah Kaki)
    pesak,                        // Col Y: pesak
    p.catatan_ukuran || "",       // Col Z: catatan
    JSON.stringify(detail),       // Col AA: ukuran_json (Data Lengkap)
    personId                      // Col AB: person_id
  ];

  sheetMeas.appendRow(rowMeasurement);

  // 4. Update Status Order menjadi 'Siap Produksi' di 02_ORDERS
  if (sheetOrder) {
    let dataOrder = sheetOrder.getDataRange().getValues();
    for (let o = 1; o < dataOrder.length; o++) {
      if (dataOrder[o][1] === p.nomor_order) {
        let statusSekarang = (dataOrder[o][8] || "").toString().toLowerCase();
        if (statusSekarang.includes("menunggu ukuran") || statusSekarang.includes("order baru")) {
          sheetOrder.getRange(o + 1, 9).setValue("Siap Produksi");
          sheetOrder.getRange(o + 1, 21).setValue(waktuSekarang);

          if (sheetProd) {
            sheetProd.appendRow([
              "PROD-" + new Date().getTime(), p.nomor_order, "Siap Produksi", "Selesai",
              waktuSekarang, waktuSekarang, user, `Ukuran selesai diinput (${p.nama_orang}) - Siap masuk meja potong`
            ]);
          }
        }
        break;
      }
    }
  }

  catatLog(user, "SIMPAN_UKURAN", `Menyimpan ukuran: ${p.nama_orang} (${p.nomor_order})`);
  return { status: "success", message: `Data ukuran ${p.nama_orang} berhasil disimpan & status kini 'Siap Produksi'!` };
}

function importUkuranBatch(p) {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheetMeas = ss.getSheetByName(SHEET_MEASUREMENTS);
  let sheetPersons = ss.getSheetByName(SHEET_ORDER_PERSONS);
  let sheetOrder = ss.getSheetByName(SHEET_ORDERS);
  let sheetProd = ss.getSheetByName(SHEET_PRODUCTION);
  let items = p.items || [];
  let user = p.user || "Anonim";
  let waktuSekarang = getWaktuSekarang();

  let nextUrut = 1;
  if (sheetPersons) {
    let dPersons = sheetPersons.getDataRange().getValues();
    for (let i = 1; i < dPersons.length; i++) {
      if (dPersons[i][1] === p.nomor_order) nextUrut++;
    }
  }

  for (let k = 0; k < items.length; k++) {
    let it = items[k];
    let personId = "PERS-" + new Date().getTime() + "-" + (k + 1);
    let measId = "MEAS-" + new Date().getTime() + "-" + (k + 1);
    let detail = it.ukuran_detail || {};

    let tb = detail["Tinggi Badan"] || "";
    let bb = detail["Berat Badan"] || "";
    let ld = it.lingkar_badan || detail["Lingkar Dada"] || "";
    let lp = it.lingkar_pinggang || detail["Lingkar Pinggang"] || "";
    let lb = it.lebar_bahu || detail["Lebar Bahu"] || "";
    let pl = it.panjang_lengan || detail["Panjang Lengan"] || "";
    let pb = it.panjang_baju || detail["Panjang Baju"] || "";
    let pc = it.panjang_celana || detail["Panjang Celana"] || "";
    let paha = it.paha || detail["Paha"] || "";
    let pesak = it.pesak || detail["Pesak"] || "";

    if (sheetPersons) {
      sheetPersons.appendRow([
        personId, p.nomor_order, nextUrut + k, it.nama, "-",
        it.kategori || "Pria", tb, bb, it.ukuran_standar || "Custom",
        it.catatan || ""
      ]);
    }

    sheetMeas.appendRow([
      measId, p.nomor_order, it.nama, it.kategori || "Pria", it.jenis_baju || "Jas",
      it.ukuran_standar || "Custom", "cm", ld, lp, lb, pl, pb, pc,
      waktuSekarang, waktuSekarang, tb, bb, "", "", "", "", paha, "", "", pesak,
      it.catatan || "", JSON.stringify(detail), personId
    ]);
  }

  if (sheetOrder && items.length > 0) {
    let dataOrder = sheetOrder.getDataRange().getValues();
    for (let o = 1; o < dataOrder.length; o++) {
      if (dataOrder[o][1] === p.nomor_order) {
        let statusSekarang = (dataOrder[o][8] || "").toString().toLowerCase();
        if (statusSekarang.includes("menunggu ukuran") || statusSekarang.includes("order baru")) {
          sheetOrder.getRange(o + 1, 9).setValue("Siap Produksi");
          sheetOrder.getRange(o + 1, 21).setValue(waktuSekarang);

          if (sheetProd) {
            sheetProd.appendRow([
              "PROD-" + new Date().getTime(), p.nomor_order, "Siap Produksi", "Selesai",
              waktuSekarang, waktuSekarang, user, `Batch ${items.length} ukuran berhasil diinput`
            ]);
          }
        }
        break;
      }
    }
  }

  catatLog(user, "IMPORT_UKURAN_BATCH", `Menyimpan batch ${items.length} ukuran untuk ${p.nomor_order}`);
  return { status: "success", message: `Berhasil menyimpan ${items.length} anggota & status pesanan 'Siap Produksi'!` };
}

function getUkuranByOrder(p) {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheetMeas = ss.getSheetByName(SHEET_MEASUREMENTS);
  if (!sheetMeas) return { status: "error", message: "Sheet 05_MEASUREMENTS tidak ditemukan." };

  let data = sheetMeas.getDataRange().getValues();
  let list = [];
  let noOrder = (p.nomor_order || "").toString().trim().toLowerCase();

  for (let i = 1; i < data.length; i++) {
    let orderDb = (data[i][1] || "").toString().trim().toLowerCase(); // Kolom B
    let orderDbAlt = (data[i][2] || "").toString().trim().toLowerCase(); // Cadangan jika ada di Kolom C

    if (orderDb === noOrder || orderDbAlt === noOrder) {
      let detailObj = {};
      let rawJson = data[i][26]; // Kolom AA

      if (rawJson) {
        try { detailObj = JSON.parse(rawJson); } catch(e) {}
      }

      // Jika JSON kosong, susun otomatis dari kolom sel
      if (Object.keys(detailObj).length === 0) {
        if (data[i][15]) detailObj["Tinggi Badan"] = data[i][15];
        if (data[i][16]) detailObj["Berat Badan"] = data[i][16];
        if (data[i][7]) detailObj["Lingkar Dada"] = data[i][7];
        if (data[i][8]) detailObj["Lingkar Pinggang"] = data[i][8];
        if (data[i][9]) detailObj["Lebar Bahu"] = data[i][9];
        if (data[i][10]) detailObj["Panjang Lengan"] = data[i][10];
        if (data[i][11]) detailObj["Panjang Baju"] = data[i][11];
        if (data[i][12]) detailObj["Panjang Celana"] = data[i][12];
        if (data[i][21]) detailObj["Paha"] = data[i][21];
        if (data[i][24]) detailObj["Pesak"] = data[i][24];
      }

      list.push({
        measurement_id: data[i][0],
        person_id: data[i][27] || data[i][1],
        nomor_order: data[i][1],
        nama: data[i][2],
        kategori: data[i][3] || "Pria",
        jenis_baju: data[i][4] || "Jas",
        ukuran_standar: data[i][5] || "Custom",
        tinggi_badan: data[i][15] || "",
        berat_badan: data[i][16] || "",
        ukuran_detail: detailObj,
        catatan: data[i][25] || ""
      });
    }
  }

  return { status: "success", data: list };
}

function hapusUkuran(payload) {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheetMeas = ss.getSheetByName(SHEET_MEASUREMENTS);
  let sheetPersons = ss.getSheetByName(SHEET_ORDER_PERSONS);
  let targetMeasId = payload.measurement_id;

  let dMeas = sheetMeas.getDataRange().getValues();
  for (let i = 1; i < dMeas.length; i++) {
    if (dMeas[i][0] === targetMeasId) {
      let personId = dMeas[i][1];
      sheetMeas.deleteRow(i + 1);

      if (sheetPersons) {
        let dPers = sheetPersons.getDataRange().getValues();
        for (let p = 1; p < dPers.length; p++) {
          if (dPers[p][0] === personId) {
            sheetPersons.deleteRow(p + 1);
            break;
          }
        }
      }

      catatLog(payload.user || "Anonim", "HAPUS_UKURAN", `Menghapus ukuran ID: ${targetMeasId}`);
      return { status: "success", message: "Data ukuran berhasil dihapus." };
    }
  }

  return { status: "error", message: "Data ukuran tidak ditemukan." };
}

function cariRiwayatUkuran(payload) {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheetMeas = ss.getSheetByName(SHEET_MEASUREMENTS);
  let q = (payload.kataKunci || "").toString().toLowerCase().trim();

  if (!sheetMeas) return { status: "error", message: "Sheet ukuran tidak ditemukan." };

  let dMeas = sheetMeas.getDataRange().getValues();
  if (dMeas.length <= 1) return { status: "error", message: "Data ukuran masih kosong." };

  let headers = dMeas[0]; // Judul kolom baris 1

  // Cari dari baris paling bawah (riwayat yang paling baru)
  for (let i = dMeas.length - 1; i >= 1; i--) {
    let row = dMeas[i];
    let noOrder = (row[1] || "").toString().toLowerCase(); // Kolom B: person_id / No Order
    let namaOrang = (row[2] || "").toString();              // Kolom C: nama_orang

    // Cocokkan pencarian dengan nomor order atau nama
    if (noOrder.includes(q) || namaOrang.toLowerCase().includes(q)) {
      let detail = {};

      // Ambil seluruh rincian ukuran dari Kolom H (indeks 7) ke kanan
      for (let c = 7; c < headers.length; c++) {
        let colHeader = headers[c].toString().trim();
        // Lewati kolom tanggal
        if (colHeader === "created_at" || colHeader === "updated_at") continue;

        let val = row[c];
        if (val !== "" && val !== undefined && val !== null) {
          detail[colHeader] = val; // Contoh: "lingkar_pinggang", "lebar_bahu"
          detail[colHeader.replace(/_/g, ' ')] = val; // Contoh: "lingkar pinggang"
          detail[colHeader.replace(/_/g, '').toLowerCase()] = val;
        }
      }

      // Deteksi kolom catatan jika suatu saat ditambahkan di sheet
      let idxCatatan = headers.indexOf("catatan");
      let catatanVal = idxCatatan !== -1 ? row[idxCatatan] : "";

      return {
        status: "success",
        data: {
          nama: namaOrang,
          kategori: row[3] || "Pria",          // Kolom D (Gender / Tipe)
          jenis_baju: row[4] || "Jas",         // Kolom E (Jas / Kemeja / Celana)
          ukuran_standar: row[5] || "Custom",  // Kolom F (Custom / S / M / L)
          satuan: row[6] || "cm",              // Kolom G (Unit)
          tinggi_badan: row[15] || "",         // Kolom P
          berat_badan: row[16] || "",          // Kolom Q
          ukuran_detail: detail,
          catatan: catatanVal,                 // Bersih, tidak akan terisi "cm" lagi
          pesan: `Ditemukan riwayat ukuran untuk: ${namaOrang}`
        }
      };
    }
  }

  return { status: "error", message: "Riwayat ukuran tidak ditemukan." };
}