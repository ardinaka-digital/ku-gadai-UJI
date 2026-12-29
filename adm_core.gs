/**
 * ============================================================================
 * FILE          : adm_core.gs
 * MODULE        : Modul Utama, Konfigurasi Feature Flag, & Helper Sistem
 * DEVELOPER     : ardinakadigital@gmail.com
 * ============================================================================
 */

var CONFIG_FEATURES = {
  ENABLE_INVESTOR_BANK: true,    // Modul Investor & Hutang Bank
  ENABLE_SHAREHOLDER_VIEW: true, // Laporan Khusus Investor & PDF
  ENABLE_DEFICIT_CHECK: true,    // Proteksi Saldo Defisit & Catatan Wajib
  ENABLE_EXPORT_DOCS: true       // Fitur Unduh PDF / Word
};

function getFeatureConfig() {
  return CONFIG_FEATURES;
}

function getScriptTz() {
  try {
    return Session.getScriptTimeZone() || "Asia/Jakarta";
  } catch (e) {
    return "Asia/Jakarta";
  }
}

var HEADERS_TRANSAKSI = [
  "ID Transaksi",      // Col 1 (A)
  "Kode Tagihan",      // Col 2 (B)
  "Tanggal Realisasi", // Col 3 (C)
  "Jatuh Tempo",       // Col 4 (D)
  "NIK",               // Col 5 (E)
  "Nama Nasabah",      // Col 6 (F)
  "No WA",             // Col 7 (G)
  "Nama Darurat",      // Col 8 (H)
  "WA Darurat",        // Col 9 (I)
  "Alamat KTP",        // Col 10 (J)
  "Alamat Domisili",   // Col 11 (K)
  "Nama Agunan",       // Col 12 (L)
  "Tipe/Model",        // Col 13 (M)
  "Taksiran Pasar",    // Col 14 (N)
  "Foto Agunan URL",   // Col 15 (O)
  "Plafon (Rp)",       // Col 16 (P)
  "Bunga (%)",         // Col 17 (Q)
  "Admin (Rp)",        // Col 18 (R)
  "Adendum (Rp)",      // Col 19 (S)
  "Pencairan Bersih",  // Col 20 (T)
  "Biaya Perpanjang",  // Col 21 (U)
  "Status Pinjaman",   // Col 22 (V)
  "Bukti Transfer URL",// Col 23 (W)
  "Catatan Admin",     // Col 24 (X)
  "Jangka Waktu",      // Col 25 (Y)
  "Nominal Bunga"      // Col 26 (Z)
];

var HEADERS_KEUANGAN = [
  "ID Jurnal",         // Col 1 (A)
  "Tanggal Trx",       // Col 2 (B)
  "Tipe Kategori",     // Col 3 (C)
  "Keterangan",        // Col 4 (D)
  "Jumlah (Rp)",       // Col 5 (E)
  "ID Ref Pinjaman",   // Col 6 (F)
  "Operator"           // Col 7 (G)
];

var HEADERS_MODAL = [
  "ID Modal",          // Col 1 (A)
  "Tanggal Input",     // Col 2 (B)
  "Tipe Sumber",       // Col 3 (C) -> INVESTOR / HUTANG_BANK / MODAL_SENDIRI
  "Nama Sumber",       // Col 4 (D) -> Nama Investor / Nama Bank
  "Plafon Modal (Rp)", // Col 5 (E)
  "Bunga/Bagi Hasil(%)",// Col 6 (F)
  "Tenor (Bulan)",     // Col 7 (G)
  "Mulai Kontrak",     // Col 8 (H)
  "Jatuh Tempo",       // Col 9 (I)
  "Status Modal",      // Col 10 (J)-> Aktif / Lunas
  "Catatan"            // Col 11 (K)
];

function safeVal(val, fallback) {
  if (val === null || val === undefined) return fallback || "-";
  var str = String(val).trim();
  if (str === "" || str.toLowerCase() === "undefined" || str.toLowerCase() === "null" || str === "#num!") {
    return fallback || "-";
  }
  return str;
}

function safeNum(val, fallback) {
  if (val === null || val === undefined) return fallback || 0;
  if (typeof val === 'number') return isNaN(val) ? (fallback || 0) : val;
  var clean = String(val).replace(/[^0-9-]/g, '');
  var num = Number(clean);
  return isNaN(num) ? (fallback || 0) : num;
}

function parseDateRobust(val) {
  if (!val || val === "-") return null;
  if (val instanceof Date && !isNaN(val.getTime())) return val;
  var str = String(val).trim();
  var parts = str.split(/[\/\-\.]/);
  if (parts.length === 3) {
    if (parts[0].length === 4) {
      return new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
    } else if (parts[2].length === 4) {
      return new Date(Number(parts[2]), Number(parts[1]) - 1, Number(parts[0]));
    }
  }
  var d = new Date(str);
  return isNaN(d.getTime()) ? null : d;
}

function formatDateSafe(d, tz) {
  if (!d) return "-";
  var dateObj = parseDateRobust(d);
  if (!dateObj || isNaN(dateObj.getTime())) return "-";
  try {
    return Utilities.formatDate(dateObj, tz || getScriptTz(), "dd-MM-yyyy");
  } catch(e) {
    return "-";
  }
}

function hitungTanggalJatuhTempo(startDate, tenorAngka, tenorSatuan) {
  var d = new Date(startDate.getTime());
  var val = Number(tenorAngka) || 7;
  var satuan = String(tenorSatuan).toLowerCase();

  if (satuan === 'hari' || satuan === 'harian') d.setDate(d.getDate() + val);
  else if (satuan === 'minggu' || satuan === 'mingguan') d.setDate(d.getDate() + (val * 7));
  else if (satuan === 'bulan' || satuan === 'bulanan') d.setMonth(d.getMonth() + val);
  else if (satuan === 'tahun' || satuan === 'tahunan') d.setFullYear(d.getFullYear() + val);
  else d.setDate(d.getDate() + val);
  
  return d;
}

function getStoreDbSheet(dbId) {
  if (!dbId || String(dbId).trim() === "") throw new Error("ID Database Toko tidak boleh kosong!");
  var ss = SpreadsheetApp.openById(String(dbId).trim());
  var sheet = ss.getSheetByName("Data_Transaksi");
  if (!sheet) {
    sheet = ss.insertSheet("Data_Transaksi");
    sheet.appendRow(HEADERS_TRANSAKSI);
  }
  return sheet;
}

function getStoreNasabahSheet(dbId) {
  if (!dbId || String(dbId).trim() === "") throw new Error("ID Database Toko tidak boleh kosong!");
  var ss = SpreadsheetApp.openById(String(dbId).trim());
  var sheet = ss.getSheetByName("Data_Nasabah");
  if (!sheet) {
    sheet = ss.insertSheet("Data_Nasabah");
    sheet.appendRow(["NIK", "Nama Nasabah", "No WA", "Nama Darurat", "WA Darurat", "Alamat KTP", "Alamat Domisili", "Tanggal Terdaftar"]);
  }
  return sheet;
}

function getStoreKeuanganSheet(dbId) {
  if (!dbId || String(dbId).trim() === "") throw new Error("ID Database Toko tidak boleh kosong!");
  var ss = SpreadsheetApp.openById(String(dbId).trim());
  var sheet = ss.getSheetByName("Data_Keuangan");
  if (!sheet) {
    sheet = ss.insertSheet("Data_Keuangan");
    sheet.appendRow(HEADERS_KEUANGAN);
  }
  return sheet;
}

function getStoreModalSheet(dbId) {
  if (!dbId || String(dbId).trim() === "") throw new Error("ID Database Toko tidak boleh kosong!");
  var ss = SpreadsheetApp.openById(String(dbId).trim());
  var sheet = ss.getSheetByName("Data_Modal");
  if (!sheet) {
    sheet = ss.insertSheet("Data_Modal");
    sheet.appendRow(HEADERS_MODAL);
  }
  return sheet;
}

function catatJurnalKeuangan(dbId, kategori, keterangan, jumlah, idRef) {
  try {
    var sheet = getStoreKeuanganSheet(dbId);
    var idJurnal = "JRN-" + Math.floor(100000 + Math.random() * 900000);
    var cleanJumlah = safeNum(jumlah, 0);

    sheet.appendRow([
      idJurnal,
      new Date(),
      kategori,
      keterangan,
      cleanJumlah,
      idRef || "-",
      "Admin Toko"
    ]);
  } catch(e) {
    Logger.log("Gagal catat jurnal: " + e.toString());
  }
}

function simpanOrUpdateNasabah(dbId, dataNasabah) {
  var sheet = getStoreNasabahSheet(dbId);
  var lastRow = sheet.getLastRow();
  var cleanNik = safeVal(dataNasabah.nik, "").replace(/[^0-9]/g, '');
  if (!cleanNik) return;

  var nama = safeVal(dataNasabah.namaNasabah, "");
  var wa = safeVal(dataNasabah.noWa, "");
  var namaDarurat = safeVal(dataNasabah.namaDarurat, "-");
  var waDarurat = safeVal(dataNasabah.waDarurat, "-");
  var ktp = safeVal(dataNasabah.alamatKtp, "-");
  var domisili = safeVal(dataNasabah.alamatDomisili, ktp);
  
  if (lastRow > 1) {
    var dataNik = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < dataNik.length; i++) {
      var existNik = String(dataNik[i][0]).replace(/[^0-9]/g, '').trim();
      if (existNik === cleanNik) {
        sheet.getRange(i + 2, 2, 1, 6).setValues([[ nama, "'" + wa, namaDarurat, "'" + waDarurat, ktp, domisili ]]);
        return;
      }
    }
  }
  sheet.appendRow([ "'" + cleanNik, nama, "'" + wa, namaDarurat, "'" + waDarurat, ktp, domisili, new Date() ]);
}