/**
 * ============================================================================
 * FILE          : setting.gs
 * MODULE        : Service Pengaturan Akun Toko, Direct QRIS, Logo & Auto Clean Drive
 * DEVELOPER     : ardinakadigital@gmail.com
 * UPDATED       : Tahap 2 — Hash password saat update di simpanFieldProfilStore,
 *                 sembunyikan password plaintext di getStoreSettingsData, &
 *                 guard verifySessionToken(token, 'ADMIN')
 * ============================================================================
 */

// HELPER: MENGUBAH LINK DRIVE MENJADI DIRECT IMAGE URL UNTUK HTML <img>
function getDirectImageUrl(url) {
  if (!url || String(url).trim() === "") return "";
  var str = String(url).trim();
  var match = str.match(/\/d\/([a-zA-Z0-9-_]+)/) || str.match(/id=([a-zA-Z0-9-_]+)/) || str.match(/([a-zA-Z0-9-_]{25,})/);
  if (match && match[1]) {
    return "https://lh3.googleusercontent.com/d/" + match[1];
  }
  return str;
}

// HELPER: EKSTRAK FILE ID DARI URL GOOGLE DRIVE
function getDriveFileIdFromUrl(url) {
  if (!url) return null;
  var str = String(url).trim();
  var match = str.match(/\/d\/([a-zA-Z0-9-_]+)/) || str.match(/id=([a-zA-Z0-9-_]+)/);
  return (match && match[1]) ? match[1] : null;
}

// HELPER: MENDAPATKAN FOLDER ID KHUSUS TOKO DARI KOLOM 10 (Link Folder Drive)
function getStoreFolderIdFromRow(sheet, rowNum, namaToko) {
  try {
    var formula = sheet.getRange(rowNum, 10).getFormula();
    var val = sheet.getRange(rowNum, 10).getValue();
    var targetStr = formula || String(val || "");
    var match = targetStr.match(/\/folders\/([a-zA-Z0-9-_]+)/) || targetStr.match(/([a-zA-Z0-9-_]{25,})/);
    if (match && match[1]) {
      return match[1];
    }
  } catch (e) {}

  // Fallback: Cari/Buat Folder Toko di dalam "KU-GADAI-APP"
  try {
    var rootFolders = DriveApp.getFoldersByName("KU-GADAI-APP");
    var rootFolder = rootFolders.hasNext() ? rootFolders.next() : DriveApp.createFolder("KU-GADAI-APP");
    var storeFolders = rootFolder.getFoldersByName(namaToko);
    if (storeFolders.hasNext()) {
      return storeFolders.next().getId();
    } else {
      var newFolder = rootFolder.createFolder(namaToko);
      try { newFolder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
      return newFolder.getId();
    }
  } catch (e) {
    return null;
  }
}

// MEMBACA DATA PROFIL DARI MASTER SHEET (Pendaftaran_Global)
function getStoreSettingsData(dbId, username, sessionToken) {
  try {
    var auth = verifySessionToken(sessionToken, "ADMIN");
    if (!auth.ok) return { status: "FAILED", pesan: auth.pesan };

    var masterSheet = getMasterSheet();
    var lastRow = masterSheet.getLastRow();
    var profileData = null;

    if (lastRow > 1) {
      // Ambil hingga Kolom 14 (Kolom N = Logo URL)
      var data = masterSheet.getRange(2, 1, lastRow - 1, 14).getValues();
      var cleanUser = username ? String(username).trim().toLowerCase() : "";

      for (var i = 0; i < data.length; i++) {
        var dbUser = data[i][5] ? String(data[i][5]).trim().toLowerCase() : "";

        if (cleanUser && dbUser === cleanUser) {
          profileData = {
            rowNum: i + 2,
            namaToko: data[i][1] || "-",
            emailAdmin: data[i][2] || "-",
            noWa: data[i][3] || "-",
            alamat: data[i][4] || "-",
            username: data[i][5] || "-",
            password: "••••••••", // Jangan pernah kirim password/hash ke client
            qrisUrl: getDirectImageUrl(data[i][11] || ""), // Kolom 12 (L)
            bankAccountsJson: data[i][12] || "[]",         // Kolom 13 (M)
            logoUrl: getDirectImageUrl(data[i][13] || "")  // Kolom 14 (N)
          };
          break;
        }
      }
    }

    if (!profileData) {
      return { status: "FAILED", pesan: "Data profil toko (" + username + ") tidak ditemukan di Database Master!" };
    }

    var bankAccounts = [];
    try {
      bankAccounts = JSON.parse(profileData.bankAccountsJson || "[]");
    } catch (e) { bankAccounts = []; }

    return {
      status: "SUCCESS",
      profile: profileData,
      bankAccounts: bankAccounts
    };
  } catch (err) {
    return { status: "FAILED", pesan: "Gagal memuat pengaturan: " + err.toString() };
  }
}

// SIMPAN UPDATE PROFIL VIA DROPDOWN SELECTOR
function simpanFieldProfilStore(username, fieldType, newValue, sessionToken) {
  try {
    var auth = verifySessionToken(sessionToken, "ADMIN");
    if (!auth.ok) return { status: "FAILED", pesan: auth.pesan };

    if (!fieldType || !newValue || String(newValue).trim() === "") {
      return { status: "FAILED", pesan: "Pilih opsi parameter dan isi nilai barunya!" };
    }

    var masterSheet = getMasterSheet();
    var lastRow = masterSheet.getLastRow();
    if (lastRow <= 1) return { status: "FAILED", pesan: "Data toko tidak ditemukan di Master!" };

    var data = masterSheet.getRange(2, 6, lastRow - 1, 1).getValues();
    var cleanTarget = String(username).trim().toLowerCase();
    var cleanVal = String(newValue).trim();

    for (var i = 0; i < data.length; i++) {
      var dbUser = data[i][0] ? String(data[i][0]).trim().toLowerCase() : "";
      if (dbUser === cleanTarget) {
        var rowNum = i + 2;
        var fieldLabel = "";

        if (fieldType === 'namaToko') {
          masterSheet.getRange(rowNum, 2).setValue(cleanVal);
          fieldLabel = "Nama Toko / Usaha";
        } else if (fieldType === 'email') {
          masterSheet.getRange(rowNum, 3).setValue(cleanVal);
          fieldLabel = "Email Admin";
        } else if (fieldType === 'noWa') {
          var cleanWa = formatNoHp62(cleanVal);
          masterSheet.getRange(rowNum, 4).setValue(cleanWa);
          fieldLabel = "Nomor WhatsApp Admin";
        } else if (fieldType === 'alamat') {
          masterSheet.getRange(rowNum, 5).setValue(cleanVal);
          fieldLabel = "Alamat Operasional Toko";
        } else if (fieldType === 'password') {
          if (cleanVal.length < 6) {
            return { status: "FAILED", pesan: "Password baru minimal 6 karakter!" };
          }
          masterSheet.getRange(rowNum, 7).setValue(hashPassword(cleanVal));
          fieldLabel = "Password Akses Admin (terenkripsi SHA-256)";
        } else {
          return { status: "FAILED", pesan: "Parameter update tidak valid!" };
        }

        var currentNamaToko = masterSheet.getRange(rowNum, 2).getValue();

        return {
          status: "SUCCESS",
          pesan: "Berhasil memperbarui " + fieldLabel + "!",
          namaToko: currentNamaToko
        };
      }
    }
    return { status: "FAILED", pesan: "Akun toko tidak ditemukan!" };
  } catch (err) {
    return { status: "FAILED", pesan: "Gagal menyimpan perubahan: " + err.toString() };
  }
}

// UNGGAH LOGO PERUSAHAAN/TOKO -> OTOMATIS TIMPA & HAPUS FILE LAMA DARI DRIVE
function uploadLogoStore(username, base64Data, fileName, sessionToken) {
  try {
    var auth = verifySessionToken(sessionToken, "ADMIN");
    if (!auth.ok) return { status: "FAILED", pesan: auth.pesan };

    var masterSheet = getMasterSheet();
    var lastRow = masterSheet.getLastRow();
    if (lastRow <= 1) return { status: "FAILED", pesan: "Data toko tidak ditemukan!" };

    var data = masterSheet.getRange(2, 1, lastRow - 1, 14).getValues();
    var cleanTarget = String(username).trim().toLowerCase();
    var targetRow = -1;
    var namaToko = "";

    for (var i = 0; i < data.length; i++) {
      var dbUser = data[i][5] ? String(data[i][5]).trim().toLowerCase() : "";
      if (dbUser === cleanTarget) {
        targetRow = i + 2;
        namaToko = data[i][1] || "Toko";
        break;
      }
    }

    if (targetRow === -1) return { status: "FAILED", pesan: "Akun toko tidak ditemukan!" };

    // 1. HAPUS FILE LOGO LAMA DARI GOOGLE DRIVE JIKA ADA (Kolom 14)
    var oldLogoUrl = masterSheet.getRange(targetRow, 14).getValue();
    var oldFileId = getDriveFileIdFromUrl(oldLogoUrl);
    if (oldFileId) {
      try {
        var oldFile = DriveApp.getFileById(oldFileId);
        oldFile.setTrashed(true);
      } catch (e) {
        Logger.log("File logo lama tidak dapat dihapus: " + e.toString());
      }
    }

    // 2. AMBIL FOLDER KHUSUS TOKO DARI KOLOM 10
    var targetFolderId = getStoreFolderIdFromRow(masterSheet, targetRow, namaToko);
    var targetFolder = null;
    if (targetFolderId) {
      try { targetFolder = DriveApp.getFolderById(targetFolderId); } catch (e) {}
    }
    if (!targetFolder) {
      var rootFolders = DriveApp.getFoldersByName("KU-GADAI-APP");
      targetFolder = rootFolders.hasNext() ? rootFolders.next() : DriveApp.createFolder("KU-GADAI-APP");
    }

    // 3. OLAH BERKAS BASE64 & SIMPAN DI FOLDER TOKO
    var splitData = base64Data.split(",");
    var contentType = splitData[0].match(/:(.*?);/)[1];
    var bytes = Utilities.base64Decode(splitData[1]);
    var blob = Utilities.newBlob(bytes, contentType, "LOGO_" + namaToko.replace(/[^a-zA-Z0-9]/g, "_") + "_" + fileName);

    var file = targetFolder.createFile(blob);
    try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}

    // 4. GENERATE DIRECT DISPLAY URL AGAR BISA TAMPIL DI <img> (Disimpan di Kolom 14 / N)
    var directUrl = "https://lh3.googleusercontent.com/d/" + file.getId();
    masterSheet.getRange(targetRow, 14).setValue(directUrl);

    return {
      status: "SUCCESS",
      pesan: "Logo Perusahaan/Toko berhasil diperbarui dan disimpan di Drive Toko!",
      logoUrl: directUrl
    };
  } catch (err) {
    return { status: "FAILED", pesan: "Gagal unggah Logo: " + err.toString() };
  }
}

// UNGGAH FOTO QRIS TOKO -> DENGAN OTOMATISASI SIMPAN DI FOLDER TOKO & HAPUS FILE LAMA
function uploadQrisStore(username, base64Data, fileName, sessionToken) {
  try {
    var auth = verifySessionToken(sessionToken, "ADMIN");
    if (!auth.ok) return { status: "FAILED", pesan: auth.pesan };

    var masterSheet = getMasterSheet();
    var lastRow = masterSheet.getLastRow();
    if (lastRow <= 1) return { status: "FAILED", pesan: "Data toko tidak ditemukan!" };

    var data = masterSheet.getRange(2, 1, lastRow - 1, 12).getValues();
    var cleanTarget = String(username).trim().toLowerCase();
    var targetRow = -1;
    var namaToko = "";

    for (var i = 0; i < data.length; i++) {
      var dbUser = data[i][5] ? String(data[i][5]).trim().toLowerCase() : "";
      if (dbUser === cleanTarget) {
        targetRow = i + 2;
        namaToko = data[i][1] || "Toko";
        break;
      }
    }

    if (targetRow === -1) return { status: "FAILED", pesan: "Akun toko tidak ditemukan!" };

    // 1. HAPUS FILE QRIS LAMA DARI GOOGLE DRIVE JIKA ADA
    var oldQrisUrl = masterSheet.getRange(targetRow, 12).getValue();
    var oldFileId = getDriveFileIdFromUrl(oldQrisUrl);
    if (oldFileId) {
      try {
        var oldFile = DriveApp.getFileById(oldFileId);
        oldFile.setTrashed(true);
      } catch (e) {
        Logger.log("File lama tidak dapat dihapus: " + e.toString());
      }
    }

    // 2. AMBIL FOLDER KHUSUS TOKO DARI KOLOM 10 (Link Folder Drive)
    var targetFolderId = getStoreFolderIdFromRow(masterSheet, targetRow, namaToko);
    var targetFolder = null;
    if (targetFolderId) {
      try { targetFolder = DriveApp.getFolderById(targetFolderId); } catch (e) {}
    }
    if (!targetFolder) {
      var rootFolders = DriveApp.getFoldersByName("KU-GADAI-APP");
      targetFolder = rootFolders.hasNext() ? rootFolders.next() : DriveApp.createFolder("KU-GADAI-APP");
    }

    // 3. OLAH BERKAS BASE64 & SIMPAN DI FOLDER TOKO
    var splitData = base64Data.split(",");
    var contentType = splitData[0].match(/:(.*?);/)[1];
    var bytes = Utilities.base64Decode(splitData[1]);
    var blob = Utilities.newBlob(bytes, contentType, "QRIS_" + namaToko.replace(/[^a-zA-Z0-9]/g, "_") + "_" + fileName);

    var file = targetFolder.createFile(blob);
    try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}

    // 4. GENERATE DIRECT DISPLAY URL AGAR BISA TAMPIL DI <img>
    var directUrl = "https://lh3.googleusercontent.com/d/" + file.getId();
    masterSheet.getRange(targetRow, 12).setValue(directUrl);

    return {
      status: "SUCCESS",
      pesan: "Gambar QRIS Toko berhasil diperbarui & disimpan di Folder Drive Toko!",
      qrisUrl: directUrl
    };
  } catch (err) {
    return { status: "FAILED", pesan: "Gagal unggah QRIS: " + err.toString() };
  }
}

// SIMPAN DAFTAR REKENING BANK TOKO
function simpanBankAccountsStore(username, bankAccountsArray, sessionToken) {
  try {
    var auth = verifySessionToken(sessionToken, "ADMIN");
    if (!auth.ok) return { status: "FAILED", pesan: auth.pesan };

    var masterSheet = getMasterSheet();
    var lastRow = masterSheet.getLastRow();
    if (lastRow <= 1) return { status: "FAILED", pesan: "Data toko tidak ditemukan!" };

    var data = masterSheet.getRange(2, 6, lastRow - 1, 1).getValues();
    var cleanTarget = String(username).trim().toLowerCase();

    for (var i = 0; i < data.length; i++) {
      var dbUser = data[i][0] ? String(data[i][0]).trim().toLowerCase() : "";
      if (dbUser === cleanTarget) {
        var jsonStr = JSON.stringify(bankAccountsArray || []);
        masterSheet.getRange(i + 2, 13).setValue(jsonStr);
        return { status: "SUCCESS", pesan: "Daftar rekening bank berhasil disimpan!" };
      }
    }
    return { status: "FAILED", pesan: "Akun toko tidak ditemukan!" };
  } catch (err) {
    return { status: "FAILED", pesan: "Gagal menyimpan rekening: " + err.toString() };
  }
}
