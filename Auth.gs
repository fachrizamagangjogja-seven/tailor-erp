// ==========================================
// AUTH.GS - SESUAI STRUKTUR SHEET 11_USERS
// ==========================================
function cekLogin(payload) {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheetUsers = ss.getSheetByName(SHEET_USERS);
  if (!sheetUsers) return { status: "error", message: "Sheet 11_USERS tidak ditemukan!" };

  let data = sheetUsers.getDataRange().getValues();
  if (data.length <= 1) return { status: "error", message: "Data di sheet 11_USERS masih kosong!" };

  let inputUser = (payload.username || "").toString().trim().toLowerCase();
  let inputPass = (payload.password || "").toString().trim();


  let usernameSaja = inputUser.includes("@") ? inputUser.split("@")[0] : inputUser;

  for (let i = 1; i < data.length; i++) {
    let dbNama  = (data[i][1] || "").toString().trim().toLowerCase(); // Kolom B
    let dbEmail = (data[i][2] || "").toString().trim().toLowerCase(); // Kolom C
    let dbRole  = (data[i][3] || "User").toString().trim();           // Kolom D
    let dbAktif = (data[i][4] || "").toString().trim().toLowerCase(); // Kolom E
    let dbPass  = (data[i][5] || "").toString().trim();               // Kolom F

    // Cocokkan username dengan Kolom B (nama) ATAU Kolom C (email)
    let userCocok = (dbNama === inputUser || dbNama === usernameSaja || dbEmail === inputUser);

    if (userCocok) {
      // 1. Cek Password (Kolom F)
      if (dbPass !== inputPass) {
        return { 
          status: "error", 
          message: "Password salah! Pastikan huruf besar/kecil sudah sesuai." 
        };
      }

      // 2. Cek Status Aktif (Kolom E)
      if (dbAktif !== "ya" && dbAktif !== "active" && dbAktif !== "aktif") {
        return { 
          status: "error", 
          message: `Akun '${dbNama}' tidak aktif. Pastikan kolom 'aktif' bernilai 'Ya'.` 
        };
      }

      // Login Berhasil
      catatLog(dbNama, "LOGIN", `Berhasil login sebagai: ${dbRole}`);
      return { 
        status: "success", 
        role: dbRole, 
        user: data[i][1] // nama asli
      };
    }
  }

  return { 
    status: "error", 
    message: `Username '${inputUser}' tidak terdaftar di Kolom B (nama)!` 
  };
}