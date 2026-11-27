// ==========================================
// CUSTOMER.GS - MANAJEMEN PELANGGAN
// ==========================================

function cariCustomerLama(payload) {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheetCust = ss.getSheetByName(SHEET_CUSTOMERS);
  if (!sheetCust) return { status: "error", message: "Sheet customers tidak ditemukan." };

  let data = sheetCust.getDataRange().getValues();
  let q = (payload.kataKunci || "").toString().toLowerCase().trim();
  if (!q) return { status: "error", message: "Kata kunci tidak boleh kosong." };

  for (let i = 1; i < data.length; i++) {
    let custId = data[i][0] ? data[i][0].toString() : "";
    let custCode = data[i][1] ? data[i][1].toString() : "";
    let nama = data[i][2] ? data[i][2].toString() : "";
    let noHp = data[i][3] ? data[i][3].toString().replace(/^'/, '') : "";
    let email = data[i][4] ? data[i][4].toString() : "";
    let alamat = data[i][5] ? data[i][5].toString() : "";
    let jenisCust = data[i][6] ? data[i][6].toString() : "Individual";
    let perusahaan = data[i][7] ? data[i][7].toString() : "";

    if (nama.toLowerCase().includes(q) || noHp.toLowerCase().includes(q) || custCode.toLowerCase().includes(q)) {
      return {
        status: "success",
        data: {
          customer_id: custId,
          kode_customer: custCode,
          nama: nama,
          no_hp: noHp,
          email: email,
          alamat: alamat,
          jenis_customer: jenisCust,
          nama_perusahaan: perusahaan,
          pesan: `Ditemukan: ${nama} (${noHp})`
        }
      };
    }
  }

  return { status: "error", message: "Customer tidak ditemukan. Silakan input sebagai customer baru." };
}